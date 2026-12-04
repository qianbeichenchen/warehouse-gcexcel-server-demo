# 仓储账单：服务端计算与整列公式编辑

使用 SpreadJS 显示和编辑基础数据，使用 GcExcel 计算公式，适用于需要将大批量公式计算移至服务端的报表。三张业务表为中通、韵达、顺丰，每张表有 5 个计算列。附带的报价均为演示数据。

![整列公式编辑](docs/images/formula-editor.png)

![内置区域选择模式](docs/images/formula-range-select.png)

## 环境与启动

- Java 17+、Maven 3.9+、Node.js/npm。
- SpreadJS 19.2.1；GcExcel Java 9.2.1；Spring Boot 2.7.18。
- 报表页使用 SpreadJS 核心、IO、中文资源，以及 Designer 19.2.1 的 `RangeSelect` 对话框（初始化同时加载 Shapes、Charts、Print）；模板配置页使用 Designer 及其配套插件。

在项目目录运行：

```sh
npm ci
mvn spring-boot:run
```

打开 http://127.0.0.1:5179/pages/report.html 。首次运行需要下载依赖。

大数据量建议先打包，再根据可用内存设置 JVM 堆，例如：

```sh
mvn package -DskipTests
java -Xmx6g -jar target/warehouse-gcexcel-server-demo-current.jar
```

请在项目目录启动，服务端从相对路径 `public/` 读取模板和静态资源。更换端口可在 Java 命令后追加 `--server.port=5181`。

项目不包含许可证。GcExcel 可通过本地环境变量 `GCEXCEL_LICENSE_KEY` 配置；未配置许可证时，GcExcel、SpreadJS 和 Designer 使用各自试用机制，可能显示试用提示或 Evaluation Version 工作表。正式使用需配置合法许可证。

## 操作

1. 输入每张表的行数（1–500000），点击“公式计算”。初始化后行数固定，前端显示服务端返回的结果值。
2. 修改普通输入格，结束编辑约 400 ms 后自动提交；连续修改会合并。计算期间暂时阻止交互，避免请求结果覆盖后续操作。失败时按页面提示处理。
3. 在计算列的数据格或列头上右键，选择“修改公式”。内置 `RangeSelect` 对话框回显整列公式，始终以 Excel 第 2 行为基准。
4. 在对话框中直接修改公式，按 Enter 或“确定”提交；Esc、“取消”或关闭按钮放弃。需要选择引用时，点击输入框右侧的选区图标，在工作表中拖选区域；按 Enter 返回公式对话框，完成公式后再次确认提交。选区会生成相对引用，也可手工使用 `$` 设置绝对引用。
5. 修改作用于该列全部数据行。相对引用随行调整，绝对引用保持不变；例如将中通 BJ 列设为 `=Q2*2`，下一行按 `=Q3*2` 计算。

计算列只允许通过上述右键入口修改公式，不能双击、键入、删除或粘贴覆盖结果。普通输入格也不接受直接输入公式。公式修改仅对当前服务端会话生效，刷新并初始化后恢复模板配置。

模板配置页提供 `demo.xlsx` 的字段映射配置与 `demo.sjs` 保存。已有 `demo.sjs` 可直接运行，无须先操作模板页。保存后请重新初始化报表。

## 数据与计算流程

- 前后端按同一规则生成基础数据。前端用 `Worksheet.setDataSource(CellBindingSource)` 绑定独立行对象，不在业务单元格中写入公式；计算列标记与公式文本保存在 `warehouse-schema.json` 及当前会话元数据中。
- 服务端用 `setDataSource` 绑定数据。当前普通 Table 模板还需分块 `setValue` 填充基础数据，再设置公式。
- 列公式以第 2 行解析，转换为 R1C1 后设置整列，保留相对和绝对引用语义。
- 每次提交由 GcExcel 对工作簿标脏并完整重算，支持修改后的跨行、跨表依赖；当前没有实现按依赖缩小重算范围。
- `POST /api/report/calculate` 以 NDJSON 返回元数据、每张表每 2000 行的公式结果和完成标记。前端逐块调用 `setArray`，避免一次解析、复制全部结果。
- 输入变更、公式修改使用同一串行请求流程，并校验会话和版本。公式语法校验失败保留原公式；计算中断或结果接收不完整时，需要刷新重新初始化。

## 源码入口

| 文件 | 用途 |
| --- | --- |
| `public/pages/report.js` | 数据绑定、编辑保护、右键菜单、`registerTemplate` / `showDialog` / `RangeSelect`、自动提交与结果回填 |
| `src/main/java/demo/warehouse/ReportController.java` | 会话校验、公式解析、GcExcel 计算及分块响应 |
| `public/shared/warehouse-schema.json` | 业务字段与计算列配置 |
| `public/templates/demo.sjs` | 可直接使用的最小演示模板 |
| `public/templates/demo.xlsx` | 模板配置页的 Excel 输入 |
| `public/pages/template.js` | 模板字段映射与保存 |

## 已验证的交互

已在 2001 行数据下验证首次初始化、分块回填、基础数据自动重算、整列相对引用、绝对跨行引用、跨表依赖、无效公式后的继续编辑、区域拖选、Esc 取消、计算列直接编辑拦截，以及相隔 1920 行的基础数据互不影响。

本版内置 `RangeSelect` 在 2001 行数据下验证公式回显、回车提交、区域选择后返回并编辑公式、取消、错误后重新编辑、计算列保护及关闭对话框后的基础数据自动重算。

## 大数据量实测

2026-12-04，在 Windows、Chrome 158、约 32 GB 系统内存、Java 最大堆 6 GB 的环境中，验证三张业务表各 500000 行、每张表 5 个计算列：

- 完整收到并回填 7500000 个结果值，三张表各为 500001 行（含表头）；首末行结果核对通过，前端计算格无公式。
- 初始化端到端一次实测约 122 秒，接入内置对话框后的复测约 76 秒；复测完成时浏览器 JavaScript 堆约 1.92 GiB。这些数值不是峰值内存，也不是性能保证。
- 公式编辑与基础数据自动重算的完整交互验证使用 2001 行数据；未对 50 万行下连续编辑的耗时作结论。

## 使用范围

本示例在一个服务进程中只保留一个活动报表。新的初始化会使旧页面的会话失效；多用户场景需要独立的工作簿存储与会话管理。报价表在报表页只读，行数与结构固定。

服务端完整重算、结果传输、浏览器回填均有开销，将计算移到服务端不等于浏览器无需内存。控制台分别记录 GcExcel 计算、服务端计算及响应写出、浏览器端到端耗时；端到端计时不包含随后绘制的全部帧。请按目标设备与数据规模评估，不能把小数据量结果直接推定为 50 万行性能。

## 源码仓库

https://github.com/qianbeichenchen/warehouse-gcexcel-server-demo
