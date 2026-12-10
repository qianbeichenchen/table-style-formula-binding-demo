(function () {
  'use strict';

  const Sheets = GC.Spread.Sheets;
  const designer = new Sheets.Designer.Designer(document.getElementById('designer'));
  const spread = designer.getWorkbook();
  const TEMPLATE_TABLE_NAME = 'products';
  let template = null;

  const productRecords = [{ products: [
    { product: '铅笔', quantity: 3, price: 2.5 },
    { product: '笔记本', quantity: 4, price: 8.8 },
    { product: '橡皮', quantity: 6, price: 1.2 },
    { product: '马克笔', quantity: 2, price: 12.5 },
    { product: '文件夹', quantity: 5, price: 6.4 },
    { product: '便签纸', quantity: 8, price: 3.1 },
    { product: '尺子', quantity: 3, price: 4.6 },
    { product: '签字笔', quantity: 10, price: 2.2 }
  ] }];

  function ensureProductsDataTable() {
    const dataManager = spread.dataManager();
    if (!dataManager.tables[TEMPLATE_TABLE_NAME]) {
      dataManager.addTable(TEMPLATE_TABLE_NAME, { data: productRecords });
    }
    console.log('DataManager 数据表已就绪：', TEMPLATE_TABLE_NAME, dataManager.tables[TEMPLATE_TABLE_NAME]);
  }

  function captureTemplate() {
    const sheet = spread.getActiveSheet();
    if (sheet.isEditing() && !sheet.endEdit()) throw new Error('请先完成单元格编辑。');
    const selections = sheet.getSelections();
    const selected = selections[0];
    if (selections.length !== 1 || !selected || selected.row < 0 || selected.rowCount !== 2) {
      throw new Error('请选择连续两行：标题行和相邻的样式 / 公式模板行；范围须包含所有数据列和公式列。');
    }

    // 点击行头选择两整行时 col 为 -1；先确定标题的实际列边界。
    // 不修改 getSelections() 返回的对象，采集成功后再收窄 UI 选区供拖拽使用。
    const wholeRows = selected.col === -1;
    let firstCol = wholeRows ? 0 : selected.col;
    let lastCol = wholeRows ? sheet.getColumnCount() - 1 : selected.col + selected.colCount - 1;
    if (wholeRows) {
      const hasTitle = col => String(sheet.getValue(selected.row, col) ?? '').trim() !== '';
      while (firstCol <= lastCol && !hasTitle(firstCol)) firstCol++;
      while (lastCol >= firstCol && !hasTitle(lastCol)) lastCol--;
    }
    if (firstCol < 0 || lastCol < firstCol) throw new Error('选中的标题行没有有效标题，请检查模板范围。');
    const range = new Sheets.Range(selected.row, firstCol, 2, lastCol - firstCol + 1);

    const columns = [];
    for (let index = 0; index < range.colCount; index++) {
      const col = range.col + index;
      for (let row = range.row; row <= range.row + 1; row++) {
        if (sheet.tables.find(row, col)) throw new Error('请在 UI 拖拽创建工作表 Table 前采集模板。');
        if (sheet.getSpan(row, col)) throw new Error('模板两行内暂不支持合并单元格。');
      }
      const name = String(sheet.getValue(range.row, col) ?? '').trim();
      if (!name || columns.some(column => column.name.toLowerCase() === name.toLowerCase())) {
        throw new Error('标题必须非空且不重复，请检查采集范围。');
      }
      columns.push({
        name,
        header: sheet.getActualStyle(range.row, col, Sheets.SheetArea.viewport, true).clone(),
        data: sheet.getActualStyle(range.row + 1, col, Sheets.SheetArea.viewport, true).clone(),
        formula: sheet.getFormula(range.row + 1, col) || null,
        width: sheet.getColumnWidth(col)
      });
    }

    template = {
      sheet,
      row: range.row,
      col: range.col,
      columns,
      headerHeight: sheet.getRowHeight(range.row),
      dataHeight: sheet.getRowHeight(range.row + 1)
    };
    if (wholeRows) sheet.setSelection(range.row, range.col, range.rowCount, range.colCount);
    console.log('已缓存导入文件中的标题、样式和公式：', {
      sheet: sheet.name(), headerRow: range.row + 1, columns: columns.map(column => column.name)
    });
    return template;
  }

  function findBoundTable() {
    if (!template) throw new Error('请先导入 SJS，选择标题行和模板行并采集。');
    const { sheet, row, col, columns } = template;
    if (spread.getActiveSheet() !== sheet) throw new Error('请切回刚才采集模板的工作表。');

    const table = sheet.tables.find(row, col);
    const range = table && table.range();
    if (!table || !range || !table.showHeader() || range.row !== row || range.col !== col || range.colCount !== columns.length) {
      throw new Error('请先在数据选项卡绑定当前工作表到 DataManager 记录，再选中标题和模板两行，将数组字段节点拖到该范围。Table 的位置及列数需与采集区域一致。');
    }

    // Designer 将 Table 绑定到当前 DataManager 记录中的数组字段。
    // 此时 Table 的源是子数组，不能与外层 GC.Data.Table 直接比较。
    const source = sheet.getDataSource();
    const path = table.bindingPath();
    if (!path || !source || typeof source.getValue !== 'function' || !Array.isArray(source.getValue(path))) {
      throw new Error('当前 Table 尚未绑定到工作表数据源中的数组字段。请拖拽字段列表中带表格图标的数组节点。');
    }
    return table;
  }

  function applyTemplate() {
    const table = findBoundTable();
    const { sheet, row, col, columns } = template;
    const dataRange = table.dataRange();

    sheet.suspendPaint();
    try {
      table.autoGenerateColumns(false);
      table.style(null); // Designer 中的 None：清除 Table 主题，保留模板自身样式。
      table.bandRows(false);

      columns.forEach((column, index) => {
        table.setColumnName(index, column.name);
        table.columnLayoutStyle(index, {
          header: column.header.clone(),
          data: column.data.clone()
        });
        sheet.setColumnWidth(col + index, column.width);

        if (column.formula) {
          const expression = Sheets.CalcEngine.formulaToExpression(sheet, column.formula, row + 1, col + index);
          const formula = Sheets.CalcEngine.expressionToFormula(sheet, expression, dataRange.row, col + index);
          table.setColumnDataFormula(index, formula);
        }
      });

      sheet.setRowHeight(row, template.headerHeight);
      for (let dataRow = dataRange.row; dataRow < dataRange.row + dataRange.rowCount; dataRow++) {
        sheet.setRowHeight(dataRow, template.dataHeight);
      }
    } finally {
      sheet.resumePaint();
    }

    console.log('已应用模板到 Designer 创建并绑定的工作表 Table：', JSON.stringify({
      name: table.name(),
      bindingPath: table.bindingPath(),
      theme: table.style() == null ? 'None' : table.getStyleName(),
      rows: dataRange.rowCount,
      formulaColumns: columns.flatMap((column, index) => column.formula ? [{
        name: column.name,
        first: sheet.getFormula(dataRange.row, col + index),
        last: sheet.getFormula(dataRange.row + dataRange.rowCount - 1, col + index)
      }] : [])
    }));
    return table;
  }

  document.getElementById('captureTemplate').addEventListener('click', () => {
    try { captureTemplate(); } catch (error) { console.error('采集模板失败：', error); }
  });
  document.getElementById('applyTemplate').addEventListener('click', () => {
    try { applyTemplate(); } catch (error) { console.error('应用模板失败：', error); }
  });

  // 字段面板使用 HTML 原生拖放，不触发单元格区域的 DragDropBlockCompleted。
  // 在捕获阶段只登记 drop，不取消/替代 Designer 自身的绑定处理。
  document.addEventListener('drop', event => {
    if (!template || !document.getElementById('designer').contains(event.target)) return;
    const captured = template;
    // Designer 的异步 preSetting 完成后才创建并绑定 Table；下一任务再读取结果。
    setTimeout(() => {
      if (template !== captured || spread.getActiveSheet() !== captured.sheet) return;
      if (!captured.sheet.tables.find(captured.row, captured.col)) return;
      try { applyTemplate(); } catch (error) { console.error('拖拽后自动应用模板失败：', error); }
    }, 0);
  }, true);

  designer.bind(Sheets.Designer.Events.FileLoaded, () => {
    template = null;
    ensureProductsDataTable();
    console.log('SJS 已导入。请选中标题行和相邻模板行并采集，再绑定工作表到 products。');
  });

  ensureProductsDataTable();
  window.designer = designer;
  window.spread = spread;
  window.templateBindingDemo = { captureTemplate, applyTemplate };
  console.log('请先通过 Designer 文件菜单导入 SJS 文件。DataManager 的 products 表已预置。');
})();
