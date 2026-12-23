(() => {
  'use strict';
  const S = GC.Spread.Sheets;
  GC.Spread.Common.CultureManager.culture('zh-cn');
  const D = S.Designer;
  const designer = new D.Designer(document.getElementById('ss'), {
    ribbon: [], sidePanels: [], quickAccessBar: [], contextMenu: []
  });
  const spread = designer.getWorkbook();
  window.spread = spread;
  const button = document.getElementById('generateReport');
  const exportButton = document.getElementById('exportExcel');
  const exportLink = document.getElementById('exportDownload');
  const rowInput = document.getElementById('rowCount');
  const status = document.getElementById('reportStatus');
  const pending = new Map();
  const trackedSheets = new WeakSet();
  let schema, ready = false, calculated = false, busy = false, failedSession = false;
  let sessionId = null, revision = 0, rows = 0, autoTimer, editorTarget;

  function configureWorkbook() {
    spread.options.calculationMode = S.CalculationMode.manual;
    spread.options.calcOnDemand = true;
    spread.options.allowUserDragDrop = false;
    spread.options.allowUserDragFill = false;
  }
  configureWorkbook();

  function reportError(error) {
    status.textContent = error.message;
    console.error(error);
  }
  function columnLabel(index) {
    let label = '';
    for (let n = index + 1; n; n = Math.floor((n - 1) / 26)) label = String.fromCharCode(65 + (n - 1) % 26) + label;
    return label;
  }
  function metaFor(sheet) { return schema?.sheets.find(meta => meta.name === sheet.name()); }
  function formulaColumn(sheet, col) { return metaFor(sheet)?.columns.find(column => column.col === col && column.formula); }
  function key(cell) { return cell.sheet + '!' + cell.row + ':' + cell.col; }

  function syntheticRows(meta, count) {
    const fields = meta.columns.filter(c => !c.formula).map(c => ({name: c.dataField,
      numeric: !/单号|编号|手机|电话|邮编|编码/.test(c.dataField) && /数量|金额|费用|处理费|重量|PC|纸箱数据|胶圈数据|泡澡桶|价格/.test(c.dataField)}));
    const pattern = Array.from({length: Math.min(count, 1920)}, (_, i) => {
      const item = {};
      for (const field of fields) item[field.name] = field.numeric
        ? (field.name.includes('重量') ? .2 + i % 40 / 10 : field.name.includes('数量') ? 5 + i % 12 : i % 3)
        : field.name.includes('省市区') ? ['广东省广州市', '浙江省杭州市', '江苏省南京市'][i % 3] : field.name + (i % 128 + 1);
      return item;
    });
    // 显式 Table 字段映射读取继承值；每行拥有独立对象，编辑时只覆盖本行属性。
    return Array.from({length: count}, (_, i) => Object.create(pattern[i % pattern.length]));
  }

  async function loadTemplate() {
    if (ready) return;
    const schemaResponse = await fetch('/shared/warehouse-schema.json', {cache: 'no-store'});
    const templateResponse = await fetch('/templates/demo.sjs', {cache: 'no-store'});
    if (!schemaResponse.ok || !templateResponse.ok) throw new Error('模板或字段配置加载失败');
    schema = await schemaResponse.json();
    const blob = await templateResponse.blob();
    await new Promise((resolve, reject) => spread.open(new File([blob], 'demo.sjs'), resolve, reject));
    configureWorkbook();
    ready = true;
  }

  function setup() {
    spread.suspendPaint(); spread.suspendEvent(); spread.suspendCalcService();
    try {
      for (const sheet of spread.sheets) sheet.options.isProtected = true;
      for (const meta of schema.sheets) {
        console.time('[数据绑定] ' + meta.name);
        const sheet = spread.getSheetFromName(meta.name);
        const table = sheet?.tables.findByName('tbl_' + meta.name);
        if (!table) throw new Error(meta.name + ' 缺少模板 Table');
        // expandBoundRows 会增加绑定行；提前预留50万行会再次扩展为近100万行。
        sheet.setRowCount(2);
        table.autoGenerateColumns(false);
        table.expandBoundRows(true);
        for (const column of meta.columns) if (column.formula) table.setColumnDataFormula(column.col, null);
        sheet.getRange(1, 0, 1, meta.columns.length).clear(S.StorageType.data);
        table.bindingPath('rows');
        sheet.setDataSource(new S.Bindings.CellBindingSource({rows: syntheticRows(meta, rows)}));
        for (const column of meta.columns) {
          sheet.getRange(-1, column.col, -1, 1).locked(!!column.formula);
          // 模板第一个数据行带有单元格级 locked，须覆盖它，列设置才不会被遮蔽。
          sheet.getCell(1, column.col).locked(!!column.formula);
        }
        sheet.getRange(0, 0, 1, meta.columns.length).locked(true);
        bindInputEvents(sheet);
        console.timeEnd('[数据绑定] ' + meta.name);
      }
    } finally { spread.resumeCalcService(false); spread.resumeEvent(); spread.resumePaint(); }
    spread.setActiveSheet('中通');
  }

  function bindInputEvents(sheet) {
    if (trackedSheets.has(sheet)) return;
    trackedSheets.add(sheet);
    sheet.bind(S.Events.EditStarting, (_, args) => {
      if (busy || editorTarget || formulaColumn(sheet, args.col)) args.cancel = true;
    });
    sheet.bind(S.Events.EditEnding, (_, args) => {
      if (/^\s*=/.test(args.editingText || '')) {
        args.cancel = true;
        status.textContent = '基础数据格只能输入值，公式请使用计算列的右键菜单修改。';
      }
    });
    sheet.bind(S.Events.ClipboardPasting, (_, args) => {
      const range = args.cellRange;
      if (busy || editorTarget || !range || range.row < 1 || range.row + range.rowCount > rows + 1
          || metaFor(sheet).columns.some(col => col.formula && col.col >= range.col && col.col < range.col + range.colCount)) {
        args.cancel = true;
        return;
      }
      args.pasteOption = S.ClipboardPasteOptions.values;
    });
    sheet.bind(S.Events.ValueChanged, (_, args) => { recordChange(sheet, args.row, args.col); scheduleCalculation(); });
    sheet.bind(S.Events.RangeChanged, (_, args) => {
      const cells = args.changedCells?.length ? args.changedCells : sheet.getDirtyCells();
      for (const cell of cells) recordChange(sheet, cell.row, cell.col);
      scheduleCalculation();
    });
  }

  function recordChange(sheet, row, col) {
    const column = metaFor(sheet)?.columns.find(c => c.col === col);
    if (!column || column.formula || row < 1 || row > rows) return;
    const change = {sheet: sheet.name(), row, col, value: sheet.getValue(row, col) ?? null};
    pending.set(key(change), change);
  }
  function collectChanges() {
    for (const meta of schema.sheets) {
      const sheet = spread.getSheetFromName(meta.name);
      for (const cell of sheet.getDirtyCells()) recordChange(sheet, cell.row, cell.col);
    }
    for (const cell of pending.values()) cell.value = spread.getSheetFromName(cell.sheet).getValue(cell.row, cell.col) ?? null;
    return [...pending.values()].map(cell => ({...cell}));
  }
  function scheduleCalculation() {
    clearTimeout(autoTimer);
    if (!calculated || busy || editorTarget || failedSession || !pending.size) return;
    autoTimer = setTimeout(() => calculate().catch(reportError), 400);
  }
  function acceptChanges(changes) {
    for (const change of changes) {
      const sheet = spread.getSheetFromName(change.sheet);
      if (Object.is(sheet.getValue(change.row, change.col) ?? null, change.value)) {
        pending.delete(key(change));
        sheet.clearPendingChanges({row: change.row, col: change.col, rowCount: 1, colCount: 1});
      }
    }
  }

  function applyBatch(batch) {
    const sheet = spread.getSheetFromName(batch.sheet);
    for (const column of batch.columns) sheet.setArray(batch.startRow, column.col, column.values.map(value => [value]));
  }

  async function calculate(formulaChange = null) {
    if (busy || failedSession) return false;
    clearTimeout(autoTimer);
    busy = true;
    button.disabled = rowInput.disabled = true;
    exportButton.disabled = true;
    document.body.classList.add('calculating');
    const started = performance.now();
    let streamStarted = false, success = false;
    try {
      if (!calculated) {
        rows = Number(rowInput.value);
        if (!Number.isSafeInteger(rows) || rows < 1 || rows > 500000) throw new Error('每表行数必须为 1 到 500000 的整数');
        status.textContent = '正在加载模板与基础数据…';
        await loadTemplate();
        setup();
      }
      const changes = calculated ? collectChanges() : [];
      if (calculated && !changes.length && !formulaChange) { status.textContent = '没有待计算的修改'; return true; }
      status.textContent = '正在进行服务端公式计算…';
      const response = await fetch('/api/report/calculate', {method: 'POST', headers: {'Content-Type': 'application/json'},
        body: JSON.stringify({sessionId, revision, rows, changes, formulaChange})});
      if (!response.ok) throw new Error('计算请求失败：HTTP ' + response.status);
      streamStarted = true;
      const reader = response.body.getReader(), decoder = new TextDecoder();
      let buffer = '', metadata, done, received = 0;
      // 分块传输只限制临时数组大小；整轮回填完成后再统一绘制，避免每块重复刷新大表。
      spread.suspendPaint(); spread.suspendEvent(); spread.suspendCalcService();
      for (const meta of schema.sheets) spread.getSheetFromName(meta.name).suspendDirty();
      const handleLine = line => {
        if (!line.trim()) return;
        const item = JSON.parse(line);
        if (item.type === 'error') {
          failedSession = item.resetRequired;
          streamStarted = item.resetRequired;
          throw new Error(item.message + (item.resetRequired ? '；请刷新页面重新加载。' : ''));
        }
        if (item.type === 'metadata') metadata = item;
        else if (item.type === 'values') {
          applyBatch(item);
          received += item.columns.reduce((sum, column) => sum + column.values.length, 0);
        } else if (item.type === 'done') done = item;
      };
      try {
        while (true) {
          const chunk = await reader.read();
          if (chunk.done) break;
          buffer += decoder.decode(chunk.value, {stream: true});
          let end;
          while ((end = buffer.indexOf('\n')) >= 0) { handleLine(buffer.slice(0, end)); buffer = buffer.slice(end + 1); }
        }
        buffer += decoder.decode();
        handleLine(buffer);
      } finally {
        reader.releaseLock();
        for (const meta of schema.sheets) spread.getSheetFromName(meta.name).resumeDirty();
        spread.resumeCalcService(false); spread.resumeEvent(); spread.resumePaint();
      }
      if (!done || !metadata || received !== rows * 15) throw new Error('计算结果接收不完整，请刷新页面重新加载。');
      sessionId = metadata.sessionId; revision = metadata.revision; schema = metadata.schema;
      if (!calculated) {
        for (const meta of schema.sheets) spread.getSheetFromName(meta.name).clearPendingChanges();
        pending.clear();
      } else acceptChanges(changes);
      calculated = true; success = true;
      const elapsedMs = performance.now() - started;
      status.textContent = (formulaChange ? '整列公式更新完成' : changes.length ? '基础数据自动重算完成' : '首次计算完成')
        + '，每表 ' + rows + ' 行，' + elapsedMs.toFixed(0) + ' ms';
      console.log('[服务端计算]', {rows, revision, inputChanges: changes.length, formulaChange, receivedValues: received,
        calculationMs: done.calculationMs, serverElapsedMs: done.elapsedMs, browserElapsedMs: elapsedMs});
      return true;
    } catch (error) {
      if (streamStarted) { failedSession = true; status.textContent = '计算或结果接收失败，请刷新页面重新加载。'; }
      throw error;
    } finally {
      busy = false;
      button.disabled = failedSession;
      exportButton.disabled = !calculated || failedSession;
      rowInput.disabled = calculated || failedSession;
      document.body.classList.remove('calculating');
      if (success) scheduleCalculation();
    }
  }

  const formulaDialog = 'serverColumnFormula';
  function openEditor(sheet, col) {
    const column = formulaColumn(sheet, col);
    if (!column || busy || editorTarget || !calculated || failedSession) return;
    clearTimeout(autoTimer);
    const target = {sheet: sheet.name(), col};
    editorTarget = target;
    D.registerTemplate(formulaDialog, {
      title: '修改公式 · ' + sheet.name() + ' · ' + columnLabel(col) + ' 列',
      content: [{type: 'FlexContainer', className: 'server-formula-content', children: [
        {type: 'TextBlock', text: '整列公式（以第 2 行为基准）', margin: '0 0 8px 0'},
        {type: 'RangeSelect', bindingPath: 'sourceFormula', title: '修改公式',
          needSheetName: true, absoluteReference: false, needEqualSign: true,
          margin: '0 0 8px 0'}
      ]}]
    });
    designer.showDialog(formulaDialog, {sourceFormula: column.formula}, async result => {
      if (!result) { editorTarget = null; spread.focus(); scheduleCalculation(); return; }
      try {
        await calculate({...target, formula: result.sourceFormula.trim()});
      } catch (error) { reportError(error); }
      finally { editorTarget = null; spread.focus(); scheduleCalculation(); }
    }, error => {
      editorTarget = null;
      reportError(error);
      scheduleCalculation();
    }, result => {
      const formula = result.sourceFormula?.trim() || '';
      if (formula.startsWith('=') && formula.length > 1) return true;
      D.showMessageBox('请输入以 = 开头的公式', '修改公式', D.MessageBoxIcon.warning);
      return false;
    });
  }
  const oldMenu = spread.contextMenu.onOpenMenu;
  spread.contextMenu.onOpenMenu = function (menuData, items, hitInfo, workbook) {
    if (oldMenu) oldMenu.call(this, menuData, items, hitInfo, workbook);
    const sheet = workbook.getActiveSheet(), hit = hitInfo.worksheetHitInfo;
    const col = hit?.col ?? sheet.getActiveColumnIndex();
    if (calculated && !busy && !editorTarget && !failedSession && hit && formulaColumn(sheet, col)) {
      items.push({text: '修改公式', name: 'editServerFormula', command: 'editServerFormula',
        sheetName: sheet.name(), columnIndex: col});
      menuTarget = {sheet, col};
    } else menuTarget = null;
  };
  let menuTarget;
  spread.commandManager().register('editServerFormula', {canUndo: false, execute() {
    if (menuTarget) openEditor(menuTarget.sheet, menuTarget.col);
    return true;
  }});

  exportButton.onclick = async () => {
    if (!calculated || busy || editorTarget || failedSession) return;
    if (!spread.getActiveSheet().endEdit()) return;
    exportLink.hidden = true;
    try {
      if (!await calculate()) return;
      busy = true;
      button.disabled = exportButton.disabled = true;
      status.textContent = '正在服务端生成 Excel…';
      const response = await fetch('/api/report/export', {method: 'POST', headers: {'Content-Type': 'application/json'},
        body: JSON.stringify({sessionId, revision, rows})});
      if (!response.ok) {
        const error = await response.json().catch(() => ({}));
        throw new Error(error.message || '导出失败：HTTP ' + response.status);
      }
      const result = await response.json();
      exportLink.href = result.downloadUrl;
      exportLink.download = result.fileName;
      exportLink.hidden = false;
      status.textContent = 'Excel 已生成，请点击下载链接';
    } catch (error) { reportError(error); }
    finally {
      busy = false;
      button.disabled = failedSession;
      exportButton.disabled = !calculated || failedSession;
      scheduleCalculation();
    }
  };
  button.onclick = () => calculate().catch(reportError);
  document.getElementById('templatePage').onclick = () => { location.href = './template.html'; };
  window.addEventListener('resize', () => spread.refresh());
})();
