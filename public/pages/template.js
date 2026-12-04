(async () => {
  'use strict';
  GC.Spread.Common.CultureManager.culture('zh-cn');
  const designer = new GC.Spread.Sheets.Designer.Designer(document.getElementById('ss'));
  const spread = designer.getWorkbook();
  spread.options.incrementalCalculation = true;
  window.designer = designer;
  window.spread = spread;
  window.addEventListener('resize', () => spread.refresh());
  let templateName = 'demo.xlsx';
  let loaded = false;
  let configured = false;
  const tableName = name => `tbl_${name}`;

  async function request(url, options) {
    const response = await fetch(url, {
      cache: 'no-store',
      ...options
    });
    if (!response.ok) throw new Error(`HTTP ${response.status}: ${await response.text()}`);
    return response;
  }

  async function loadSchema() {
    return (await request('/shared/warehouse-schema.json')).json();
  }

  async function configureTable(sheet, meta) {
    const columns = meta.columns;
    const name = tableName(meta.name);
    let table = sheet.tables.findByName(name);
    if (!table) {
      for (const existing of sheet.tables.all().slice()) sheet.tables.remove(existing);
      table = sheet.tables.add(name, 0, 0, 2, columns.length);
    }
    table.autoGenerateColumns(false);
    for (const {col, dataField, formula} of columns) {
      table.setColumnDataField(col, formula ? null : dataField);
    }
    sheet.tag({
      ...sheet.tag(),
      warehouseBinding: meta
    });
    return table;
  }

  async function saveWorkbook(spread) {
    // save() defaults to the native .sjs ZIP container. Do not use FileType.ssjson.
    const blob = await new Promise((resolve, reject) => spread.save(resolve, reject, {
      includeStyles: true,
      includeFormulas: true,
      includeBindingSource: false
    }));
    await request('/api/templates/demo.sjs', {
      method: 'POST',
      body: blob,
      headers: {
        'Content-Type': 'application/octet-stream'
      }
    });
    return blob.size;
  }

  async function loadTemplate() {
    loaded = false;
    configured = false;
    const name = templateName;
    const blob = await (await request(`/templates/${encodeURIComponent(name)}`)).blob();
    const start = performance.now();
    await new Promise((resolve, reject) => {
      if (/\.sjs$/i.test(name)) {
        spread.open(new File([blob], name), resolve, reject);
      } else {
        spread.import(blob, resolve, reject, {
          fileType: GC.Spread.Sheets.FileType.excel
        });
      }
    });
    const elapsed = performance.now() - start;
    spread.options.incrementalCalculation = true;
    spread.setActiveSheet(spread.getSheetFromName('中通').name());
    loaded = true;
    console.log('模板导入完成：', name, elapsed, 'ms');
  }

  async function setTableBinding() {
    if (!loaded) throw new Error('请先加载模板');
    configured = false;
    const schema = await loadSchema();
    spread.suspendPaint();
    spread.suspendEvent();
    spread.suspendCalcService();
    try {
      for (const meta of schema.sheets) {
        const sheet = spread.getSheetFromName(meta.name);
        const table = await configureTable(sheet, meta);
        console.log(meta.name, '已设置字段映射：', table.getColumnDataField(0));
      }
      configured = true;
    } finally {
      spread.resumeCalcService();
      spread.resumeEvent();
      spread.resumePaint();
    }
  }

  async function saveTemplate() {
    if (!configured) throw new Error('请先设置 Table 字段绑定');
    const size = await saveWorkbook(spread);
    console.log('已保存 public/templates/demo.sjs：', size, 'bytes');
  }

  document.getElementById('loadTemplate').onclick = () => loadTemplate().catch(console.error);
  document.getElementById('setTableBinding').onclick = () => setTableBinding().catch(console.error);
  document.getElementById('saveTemplate').onclick = () => saveTemplate().catch(console.error);
  document.querySelectorAll('[data-template]').forEach(button => {
    button.onclick = () => {
      templateName = button.dataset.template;
      loaded = false;
      configured = false;
      console.log('已选择模板：', templateName);
    };
  });
  document.getElementById('reportPage').onclick = () => {
    location.href = './report.html';
  };
  console.log('选择模板后点击“加载模板”。默认：', templateName);
})().catch(console.error);
