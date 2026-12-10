(function () {
  'use strict';

  const Sheets = GC.Spread.Sheets;
  const designer = new Sheets.Designer.Designer(document.getElementById('designer'));
  const spread = designer.getWorkbook();
  let template = null;
  let sourceVersion = 0;

  // 起点是普通单元格，不预建 Table；实际导入时使用文件中的标题和模板行。
  const sheet = spread.getActiveSheet();
  sheet.setValue(0, 0, '订单明细');
  sheet.getCell(0, 0).font('bold 16pt Microsoft YaHei');
  sheet.setValue(0, 4, '税率');
  sheet.setValue(0, 5, 0.13);
  sheet.getCell(0, 5).formatter('0%');
  ['商品', '数量', '单价', '含税金额'].forEach((name, col) => sheet.setValue(3, col, name));
  sheet.setArray(4, 0, [['铅笔', 3, 2.5]]);
  sheet.setFormula(4, 3, '=B5*C5*(1+$F$1)');
  sheet.getRange(3, 0, 1, 4).backColor('#294b70').foreColor('white').font('bold 11pt Microsoft YaHei');
  sheet.getRange(4, 0, 1, 4).vAlign(Sheets.VerticalAlign.center);
  sheet.getCell(4, 0).backColor('#eaf3ff').font('bold 12pt Microsoft YaHei');
  sheet.getRange(4, 1, 1, 3).formatter('0.00');
  sheet.getCell(4, 3).backColor('#e8f5e9').foreColor('#176b36');
  sheet.setRowHeight(3, 30);
  sheet.setRowHeight(4, 32);
  [160, 100, 120, 160, 80, 90].forEach((width, col) => sheet.setColumnWidth(col, width));
  sheet.setSelection(3, 0, 2, 4);

  const schema = {
    $schema: 'http://json-schema.org/draft-04/schema#',
    type: 'object',
    properties: {
      records: {
        dataFieldType: 'table', type: 'array',
        items: { type: 'object', properties: {
          product: { type: 'string' }, quantity: { type: 'number' },
          price: { type: 'number' }, amount: { type: 'number' }
        } }
      }
    }
  };
  designer.setData('treeNodeFromJson', JSON.stringify(schema));
  designer.setData('autoGenerateLabel', false);
  Sheets.Designer.getCommand(Sheets.Designer.CommandNames.DesignMode).execute(designer);

  function captureTemplate() {
    const sheet = spread.getActiveSheet();
    if (sheet.isEditing() && !sheet.endEdit()) throw new Error('请先完成单元格编辑。');
    const selections = sheet.getSelections();
    const range = selections[0];
    if (selections.length !== 1 || range.row < 0 || range.col < 0 || range.rowCount !== 2 || range.colCount < 1) {
      throw new Error('请选择连续两行：第一行为标题，第二行为样式 / 公式模板；包含所有数据列及公式列。');
    }
    const columns = [];
    for (let index = 0; index < range.colCount; index++) {
      const col = range.col + index;
      for (let row = range.row; row <= range.row + 1; row++) {
        if (sheet.tables.find(row, col)) throw new Error('请在拖拽建表前采集普通单元格模板。');
        if (sheet.getSpan(row, col)) throw new Error('模板两行内不支持合并单元格。');
      }
      const name = String(sheet.getValue(range.row, col) ?? '').trim();
      if (!name || columns.some(column => column.name.toLowerCase() === name.toLowerCase())) {
        throw new Error('Table 标题必须非空且不重复，请先调整标题。');
      }
      columns.push({
        name,
        header: sheet.getActualStyle(range.row, col, Sheets.SheetArea.viewport, true).clone(),
        data: sheet.getActualStyle(range.row + 1, col, Sheets.SheetArea.viewport, true).clone(),
        formula: sheet.getFormula(range.row + 1, col) || null
      });
    }
    template = {
      sheet, row: range.row, col: range.col, columns,
      headerHeight: sheet.getRowHeight(range.row),
      dataHeight: sheet.getRowHeight(range.row + 1)
    };
    console.log('已采集普通模板，请将右侧 records 表节点拖到标题左上角：', {
      sheet: sheet.name(), headerRow: range.row + 1, columns: columns.map(column => column.name)
    });
    return template;
  }

  function findTemplateTable() {
    if (!template) throw new Error('请先采集标题和模板行，再拖拽字段列表创建 Table。');
    const { sheet, row, col, columns } = template;
    if (spread.getActiveSheet() !== sheet) throw new Error('请切回采集模板所在工作表；导入新文件后需重新采集。');
    const table = sheet.tables.find(row, col);
    const range = table && table.range();
    if (!table || !table.showHeader() || range.row !== row || range.col !== col || range.colCount !== columns.length) {
      throw new Error('请关闭字段列表的“自动生成标签”，将表节点拖到采集区域的标题左上角，且 Table 列数须与模板一致。');
    }
    return table;
  }

  function applyRowHeights(table) {
    const range = table.dataRange();
    template.sheet.setRowHeight(template.row, template.headerHeight);
    for (let row = range.row; row < range.row + range.rowCount; row++) {
      template.sheet.setRowHeight(row, template.dataHeight);
    }
  }

  function applyTemplate() {
    const table = findTemplateTable();
    const { sheet, row, col, columns } = template;
    sheet.suspendPaint();
    try {
      table.autoGenerateColumns(false);
      table.expandBoundRows(true);
      table.bandRows(false);
      // 先恢复标题，再设置公式；保留 Designer 创建的数据字段映射。
      columns.forEach((column, index) => table.setColumnName(index, column.name));
      columns.forEach((column, index) => {
        table.columnLayoutStyle(index, { header: column.header.clone(), data: column.data.clone() });
        if (column.formula) {
          table.setColumnDataField(index, null);
          const expression = Sheets.CalcEngine.formulaToExpression(sheet, column.formula, row + 1, col + index);
          const formula = Sheets.CalcEngine.expressionToFormula(sheet, expression, table.dataRange().row, col + index);
          table.setColumnDataFormula(index, formula);
        }
      });
      applyRowHeights(table);
    } finally {
      sheet.resumePaint();
    }
    console.log('已应用模板：', { table: table.name(), bindingPath: table.bindingPath(), formulaColumns: columns.filter(column => column.formula).length });
    return table;
  }

  // 业务接入入口：传入 CellBindingSource（或符合工作表绑定结构的数据源）。
  // 样式和公式使用采集缓存，避免从已被绑定覆盖的数据行重新读取。
  function bindDataSource(source) {
    const table = applyTemplate();
    template.sheet.setDataSource(source);
    // 空数据区重新长出数据行后，重新以缓存模板建立列公式的基准。
    applyTemplate();
    console.log('setDataSource 完成：', { rows: table.dataRange().rowCount });
    return table;
  }

  function makeRecords(version) {
    const items = version === 0
      ? [['铅笔', 3, 2.5], ['笔记本', 4, 8.8], ['橡皮', 6, 1.2], ['马克笔', 2, 12.5], ['文件夹', 5, 6.4], ['便签纸', 8, 3.1], ['尺子', 3, 4.6], ['签字笔', 10, 2.2]]
      : [['订书机', 2, 18.9], ['胶水', 7, 3.5], ['剪刀', 3, 9.8], ['文件袋', 6, 4.2], ['绘图本', 2, 15.6]];
    return items.map(([product, quantity, price]) => ({ product, quantity, price }));
  }

  document.getElementById('captureTemplate').onclick = () => {
    try { captureTemplate(); } catch (error) { console.error(error); }
  };
  document.getElementById('applyTemplate').onclick = () => {
    try { applyTemplate(); } catch (error) { console.error(error); }
  };
  document.getElementById('bindData').onclick = () => {
    try {
      const table = findTemplateTable();
      const fields = template.columns.map((column, index) => column.formula ? null : table.getColumnDataField(index));
      if (table.bindingPath() !== 'records' || fields.some(field => field && !['product', 'quantity', 'price'].includes(field))) {
        throw new Error('示例按钮仅适用于 records / product、quantity、price；实际文件请调用 bindDataSource(业务数据源)。');
      }
      bindDataSource(new Sheets.Bindings.CellBindingSource({ records: makeRecords(sourceVersion) }));
      sourceVersion = 1 - sourceVersion;
      document.getElementById('bindData').textContent = `3. 绑定 ${sourceVersion === 0 ? 8 : 5} 条示例数据`;
    } catch (error) { console.error(error); }
  };

  designer.bind(Sheets.Designer.Events.FileLoaded, () => {
    template = null;
    console.log('已导入文件，请重新选择标题和相邻模板行并采集。');
  });
  window.designer = designer;
  window.spread = spread;
  window.templateBindingDemo = { captureTemplate, applyTemplate, bindDataSource };
})();
