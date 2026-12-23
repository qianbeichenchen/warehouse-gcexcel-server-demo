package demo.warehouse;

import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import com.fasterxml.jackson.databind.node.ObjectNode;
import com.grapecity.documents.excel.IRange;
import com.grapecity.documents.excel.ITable;
import com.grapecity.documents.excel.IWorksheet;
import com.grapecity.documents.excel.OpenFileFormat;
import com.grapecity.documents.excel.SaveFileFormat;
import com.grapecity.documents.excel.Workbook;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.charset.StandardCharsets;
import java.util.AbstractList;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.UUID;
import javax.servlet.http.HttpServletResponse;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.core.io.FileSystemResource;
import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PathVariable;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RestController;

@RestController
public class ReportController {
    private static final Logger log = LoggerFactory.getLogger(ReportController.class);
    private static final Path TEMPLATE = Path.of("public", "templates", "demo.sjs");
    private static final Path SCHEMA = Path.of("public", "shared", "warehouse-schema.json");
    private static final Path EXPORTS = Path.of(".local", "exports");
    private static final int BATCH_SIZE = 2000;
    private final ObjectMapper mapper;
    private Workbook activeWorkbook;
    private JsonNode activeSchema;
    private int activeRows;
    private String sessionId;
    private long revision;

    public ReportController(ObjectMapper mapper) {
        this.mapper = mapper;
        String license = System.getenv("GCEXCEL_LICENSE_KEY");
        if (license != null && !license.isBlank()) Workbook.SetLicenseKey(license);
    }

    // 同一请求内计算并分块读取结果；锁覆盖响应写出，防止工作簿在流式读取期间被修改。
    @PostMapping(value = "/api/report/calculate", produces = "application/x-ndjson")
    public synchronized void calculate(@RequestBody CalculationRequest request,
                                       HttpServletResponse response) throws IOException {
        response.setContentType("application/x-ndjson;charset=UTF-8");
        response.setHeader("Cache-Control", "no-store");
        OutputStream output = response.getOutputStream();
        long started = System.nanoTime();
        boolean mutated = false;
        try {
            validateRows(request.rows());
            List<CellChange> changes = request.changes() == null ? List.of() : request.changes();
            if (request.sessionId() == null) {
                if (request.formulaChange() != null || !changes.isEmpty()) {
                    throw new IllegalArgumentException("请先初始化工作簿");
                }
                initialize(request.rows());
                mutated = true;
            } else {
                if (activeWorkbook == null || !request.sessionId().equals(sessionId)
                        || request.rows() != activeRows || request.revision() != revision) {
                    throw new IllegalArgumentException("工作簿会话已失效，请刷新页面重新初始化");
                }
                // 所有输入先校验，再修改；禁止通过此接口写入计算列。
                for (CellChange change : changes) validateChange(change);
                FormulaChange formula = request.formulaChange();
                String relativeFormula = formula == null ? null : validateFormula(formula);
                activeWorkbook.setEnableCalculation(false);
                mutated = true;
                for (CellChange change : changes) {
                    activeWorkbook.getWorksheets().get(change.sheet())
                            .getRange(change.row(), change.col()).setValue(change.value());
                }
                if (formula != null) {
                    activeWorkbook.getWorksheets().get(formula.sheet())
                            .getRange(1, formula.col(), activeRows, 1).setFormulaR1C1(relativeFormula);
                    ((ObjectNode) findColumn(findMeta(formula.sheet()), formula.col()))
                            .put("formula", formula.formula().trim());
                }
            }
            // 编辑后的公式允许跨行、跨表；完整标脏，避免沿用仅按同行追踪的旧结果。
            activeWorkbook.setEnableCalculation(true);
            activeWorkbook.dirty();
            long calculationStarted = System.nanoTime();
            activeWorkbook.calculate();
            activeWorkbook.waitForCalculationToFinish();
            long calculationMs = elapsed(calculationStarted);
            revision++;
            writeLine(output, Map.of("type", "metadata", "sessionId", sessionId,
                    "revision", revision, "rows", activeRows, "schema", activeSchema));
            for (int start = 0; start < activeRows; start += BATCH_SIZE) {
                int count = Math.min(BATCH_SIZE, activeRows - start);
                for (JsonNode meta : activeSchema.path("sheets")) {
                    IWorksheet sheet = activeWorkbook.getWorksheets().get(meta.path("name").asText());
                    List<ColumnResult> columns = new ArrayList<>();
                    for (JsonNode column : meta.path("columns")) {
                        if (!isFormula(column)) continue;
                        int col = column.path("col").asInt();
                        Object raw = sheet.getRange(start + 1, col, count, 1).getValue();
                        List<Object> values = new ArrayList<>(count);
                        for (int row = 0; row < count; row++) {
                            values.add(jsonValue(raw instanceof Object[][] cells ? cells[row][0] : raw));
                        }
                        columns.add(new ColumnResult(col, values));
                    }
                    writeLine(output, new ResultBatch("values", meta.path("name").asText(), start + 1, columns));
                }
            }
            long elapsedMs = elapsed(started);
            writeLine(output, Map.of("type", "done", "calculationMs", calculationMs, "elapsedMs", elapsedMs));
            log.info("GcExcel rows={}, revision={}, 计算={} ms, 计算及流式回传={} ms",
                    activeRows, revision, calculationMs, elapsedMs);
        } catch (Exception error) {
            // 修改已开始但未完成的请求不能继续使用旧版本号重试，以免产生前后端分歧。
            if (mutated) { activeWorkbook = null; sessionId = null; }
            log.warn("GcExcel 请求失败: {}", error.getMessage());
            writeLine(output, Map.of("type", "error", "resetRequired", mutated,
                    "message", error.getMessage() == null ? "服务端计算失败" : error.getMessage()));
        }
    }

    @PostMapping("/api/report/export")
    public synchronized ResponseEntity<Map<String, String>> export(@RequestBody ExportRequest request) throws IOException {
        if (activeWorkbook == null || !sessionId.equals(request.sessionId())
                || request.revision() != revision || request.rows() != activeRows) {
            return ResponseEntity.status(409).body(Map.of("message", "工作簿会话已失效，请刷新页面重新初始化"));
        }
        long started = System.nanoTime();
        Files.createDirectories(EXPORTS);
        String id = UUID.randomUUID().toString();
        Path temporary = EXPORTS.resolve(id + ".part");
        Path file = EXPORTS.resolve(id + ".xlsx");
        try {
            activeWorkbook.save(temporary.toString(), SaveFileFormat.Xlsx);
            Files.move(temporary, file);
        } finally {
            Files.deleteIfExists(temporary);
        }
        log.info("GcExcel 导出 rows={}, revision={}, 保存={} ms, file={}", activeRows, revision, elapsed(started), file);
        return ResponseEntity.ok().header(HttpHeaders.CACHE_CONTROL, "no-store").body(Map.of(
                "downloadUrl", "/api/report/exports/" + id,
                "fileName", "仓储账单.xlsx"));
    }

    @GetMapping("/api/report/exports/{id}")
    public ResponseEntity<FileSystemResource> download(@PathVariable UUID id) throws IOException {
        Path file = EXPORTS.resolve(id + ".xlsx");
        if (!Files.isRegularFile(file)) return ResponseEntity.notFound().build();
        return ResponseEntity.ok()
                .contentType(MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                .contentLength(Files.size(file))
                .header(HttpHeaders.CACHE_CONTROL, "no-store")
                .header(HttpHeaders.CONTENT_DISPOSITION, ContentDisposition.attachment()
                        .filename("仓储账单.xlsx", StandardCharsets.UTF_8).build().toString())
                .body(new FileSystemResource(file));
    }

    private void initialize(int rows) throws IOException {
        if (!Files.isRegularFile(TEMPLATE)) throw new IllegalStateException("请先在模板页保存 demo.sjs");
        JsonNode schema = mapper.readTree(SCHEMA.toFile());
        Workbook workbook = new Workbook();
        workbook.setEnableCalculation(false);
        workbook.open(TEMPLATE.toString(), OpenFileFormat.Sjs);
        for (JsonNode meta : schema.path("sheets")) fillSheet(workbook, meta, rows);
        activeWorkbook = workbook;
        activeSchema = schema;
        activeRows = rows;
        sessionId = UUID.randomUUID().toString();
        revision = 0;
    }

    private void validateChange(CellChange change) {
        JsonNode column = findColumn(findMeta(change.sheet()), change.col());
        if (column == null || isFormula(column) || change.row() < 1 || change.row() > activeRows
                || (change.value() != null && !(change.value() instanceof String)
                && !(change.value() instanceof Number) && !(change.value() instanceof Boolean))) {
            throw new IllegalArgumentException("无效的基础数据单元格");
        }
    }

    private String validateFormula(FormulaChange change) {
        JsonNode column = findColumn(findMeta(change.sheet()), change.col());
        if (column == null || !isFormula(column)) throw new IllegalArgumentException("只能修改已标记的计算列");
        String formula = change.formula() == null ? "" : change.formula().trim();
        if (!formula.startsWith("=") || formula.length() < 2 || formula.length() > 8192) {
            throw new IllegalArgumentException("请输入以 = 开头的有效公式（最多 8192 字符）");
        }
        // 用独立工作簿解析第2行的公式，再转为相对引用；解析失败不会改动当前工作簿。
        Workbook parser = new Workbook();
        parser.setEnableCalculation(false);
        for (int i = 0; i < activeWorkbook.getWorksheets().getCount(); i++) {
            String name = activeWorkbook.getWorksheets().get(i).getName();
            if (i == 0) parser.getWorksheets().get(0).setName(name);
            else parser.getWorksheets().add().setName(name);
        }
        IRange cell = parser.getWorksheets().get(change.sheet()).getRange(1, change.col());
        try {
            cell.setFormula(formula);
            String relativeFormula = cell.getFormulaR1C1();
            if (relativeFormula == null || relativeFormula.isBlank()) throw new IllegalArgumentException();
            parser.setEnableCalculation(true);
            cell.calculate();
            cell.getValue();
            return relativeFormula;
        } catch (RuntimeException error) {
            throw new IllegalArgumentException("公式无法解析，请检查函数、括号与引用");
        }
    }

    private void fillSheet(Workbook workbook, JsonNode meta, int rows) {
        String name = meta.path("name").asText();
        IWorksheet sheet = workbook.getWorksheets().get(name);
        if (sheet == null) throw new IllegalStateException("模板缺少工作表: " + name);
        ITable table = sheet.getTables().get("tbl_" + name);
        if (table == null) throw new IllegalStateException("模板缺少 Table: tbl_" + name);
        List<Field> fields = new ArrayList<>();
        for (JsonNode column : meta.path("columns")) {
            if (isFormula(column)) { fields.add(null); continue; }
            String field = table.getColumns().get(column.path("col").asInt()).getDataField();
            if (field == null || field.isBlank()) throw new IllegalStateException(name + " 缺少字段映射");
            boolean numeric = !field.matches(".*(单号|编号|手机|电话|邮编|编码).*")
                    && field.matches(".*(数量|金额|费用|处理费|重量|PC|纸箱数据|胶圈数据|泡澡桶|价格).*");
            fields.add(new Field(field, numeric));
        }
        List<Map<String, Object>> source = new AbstractList<>() {
            @Override public Map<String, Object> get(int index) {
                Map<String, Object> values = new HashMap<>();
                for (Field field : fields) if (field != null) values.put(field.name(), value(field, index));
                return values;
            }
            @Override public int size() { return rows; }
        };
        sheet.setDataSource(Map.of("rows", source));
        sheet.setRowCount(rows + 1);
        table.resize(sheet.getRange(0, 0, rows + 1, fields.size()));
        sheet.getRange(1, 0, 1, fields.size()).clearContents();
        // 当前普通 Table 模板需显式写值；分块避免额外分配完整的50万行二维数组。
        for (int start = 0; start < rows; start += BATCH_SIZE) {
            int count = Math.min(BATCH_SIZE, rows - start);
            Object[][] batch = new Object[count][fields.size()];
            for (int row = 0; row < count; row++) for (int col = 0; col < fields.size(); col++) {
                Field field = fields.get(col);
                if (field != null) batch[row][col] = value(field, start + row);
            }
            sheet.getRange(start + 1, 0, count, fields.size()).setValue(batch);
        }
        for (JsonNode column : meta.path("columns")) {
            if (!isFormula(column)) continue;
            int col = column.path("col").asInt();
            IRange first = sheet.getRange(1, col);
            first.setFormula(column.path("formula").asText());
            sheet.getRange(1, col, rows, 1).setFormulaR1C1(first.getFormulaR1C1());
        }
    }

    private JsonNode findMeta(String name) {
        for (JsonNode meta : activeSchema.path("sheets")) if (meta.path("name").asText().equals(name)) return meta;
        return null;
    }
    private static JsonNode findColumn(JsonNode meta, int col) {
        if (meta != null) for (JsonNode column : meta.path("columns")) if (column.path("col").asInt(-1) == col) return column;
        return null;
    }
    private static boolean isFormula(JsonNode column) { return !column.path("formula").asText("").isBlank(); }
    private static void validateRows(int rows) {
        if (rows < 1 || rows > 500000) throw new IllegalArgumentException("行数必须为1到500000");
    }
    private void writeLine(OutputStream output, Object value) throws IOException {
        output.write(mapper.writeValueAsBytes(value)); output.write('\n'); output.flush();
    }
    private static Object jsonValue(Object value) {
        return value == null || value instanceof String || value instanceof Number || value instanceof Boolean ? value : value.toString();
    }
    private static Object value(Field field, int row) {
        if (field.numeric()) {
            if (field.name().contains("重量")) return 0.2 + (row % 40) / 10.0;
            if (field.name().contains("数量")) return 5 + row % 12;
            return row % 3;
        }
        if (field.name().contains("省市区")) return new String[]{"广东省广州市", "浙江省杭州市", "江苏省南京市"}[row % 3];
        return field.name() + (row % 128 + 1);
    }
    private static long elapsed(long start) { return (System.nanoTime() - start) / 1_000_000; }
    private record Field(String name, boolean numeric) {}
    public record CellChange(String sheet, int row, int col, Object value) {}
    public record FormulaChange(String sheet, int col, String formula) {}
    public record ExportRequest(String sessionId, long revision, int rows) {}
    public record CalculationRequest(String sessionId, long revision, int rows, List<CellChange> changes, FormulaChange formulaChange) {}
    public record ColumnResult(int col, List<Object> values) {}
    public record ResultBatch(String type, String sheet, int startRow, List<ColumnResult> columns) {}
}
