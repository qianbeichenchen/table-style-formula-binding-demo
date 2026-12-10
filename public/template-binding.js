(function () {
  'use strict';

  const Sheets = GC.Spread.Sheets;
  const designer = new Sheets.Designer.Designer(document.getElementById('designer'));
  const spread = designer.getWorkbook();
  const TEMPLATE_TABLE_NAME = 'products';
  let template = null;
  let dropVersion = 0;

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
    dropVersion++;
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

    // Designer 可能将 Table 表头放在采集的标题行，也可能放在下一行。
    // 严格匹配列边界，避免修改工作表中的其他 Table。
    const candidates = sheet.tables.all().filter(table => {
      const range = table.range();
      return table.showHeader() && (range.row === row || range.row === row + 1)
        && range.col === col && range.colCount === columns.length;
    });
    if (candidates.length !== 1) {
      throw new Error('未找到唯一匹配的 Table：表头须位于采集的标题行或下一行，起始列和列数须与模板一致。请先绑定工作表，再拖拽数组节点。');
    }
    const table = candidates[0];

    // Designer 将 Table 绑定到当前 DataManager 记录中的数组字段。
    // 此时 Table 的源是子数组，不能与外层 GC.Data.Table 直接比较。
    const source = sheet.getDataSource();
    const path = table.bindingPath();
    const records = path && source && typeof source.getValue === 'function' && source.getValue(path);
    if (!Array.isArray(records)) {
      throw new Error('当前 Table 尚未绑定到工作表数据源中的数组字段。请拖拽字段列表中带表格图标的数组节点。');
    }
    if (table.dataRange().rowCount < records.length) throw new Error('Table 尚未扩展到绑定数组的全部记录，请稍后重试。');
    return table;
  }

  function applyTemplate() {
    dropVersion++; // 手动应用时取消等待中的自动任务，避免重复批量处理。
    const table = findBoundTable();
    const { sheet, row, col, columns } = template;
    const tableRange = table.range();
    const dataRange = table.dataRange();

    spread.suspendPaint();
    spread.suspendEvent();
    spread.suspendCalcService(false); // 保留公式依赖标记，批量完成后统一计算。
    sheet.suspendDirty(); // 暂停记录数据修改。
    try {
      table.autoGenerateColumns(false);
      table.style(null); // Designer 中的 None：清除 Table 主题，保留模板自身样式。
      table.bandRows(false);

      // columns.forEach((column, index) => {
      //   table.setColumnName(index, column.name);
      //   table.columnLayoutStyle(index, {
      //     header: column.header.clone(),
      //     data: column.data.clone()
      //   });
      //   sheet.setColumnWidth(tableRange.col + index, column.width);
      //
      //   if (column.formula) {
      //     const expression = Sheets.CalcEngine.formulaToExpression(sheet, column.formula, row + 1, col + index);
      //     const formula = Sheets.CalcEngine.expressionToFormula(sheet, expression, dataRange.row, dataRange.col + index);
      //     table.setColumnDataFormula(index, formula);
      //   }
      // });

      // 直接从源 sheet 的模板行复制格式。先处理数据，再处理表头，
      // 避免 Table 表头下移到原样式行时，先写表头格式而污染数据复制源。
      const styleRanges = [];
      if (dataRange.rowCount > 0) styleRanges.push({ sourceRow: row + 1, target: dataRange, kind: 'data' });
      styleRanges.push({
        sourceRow: row,
        target: new Sheets.Range(tableRange.row, tableRange.col, 1, columns.length),
        kind: 'header'
      });
      for (const { sourceRow, target, kind } of styleRanges) {
        // UI 绑定可能改写原单元格格式；从已采集的样式还原这一行即可。
        columns.forEach((column, index) => sheet.setStyle(sourceRow, col + index, column[kind].clone()));
        const pasted = spread.commandManager().execute({
          cmd: 'clipboardPaste',
          sheetName: sheet.name(),
          fromSheet: sheet,
          fromRanges: [new Sheets.Range(sourceRow, col, 1, columns.length)],
          pastedRanges: [target],
          isCutting: false,
          clipboardText: '',
          pasteOption: Sheets.ClipboardPasteOptions.formatting
        });
        if (pasted === false) throw new Error('模板格式粘贴失败，请检查目标区域是否受保护。');
      }

      for (let index = 0; index < columns.length; index++) {
        const column = columns[index];
        const targetCol = dataRange.col + index;
        if (column.formula && dataRange.rowCount > 0) {
          // 先将模板公式平移到实际首行，再以共享公式扩展当前数据区域。
          const expression = Sheets.CalcEngine.formulaToExpression(sheet, column.formula, row + 1, col + index);
          const firstFormula = Sheets.CalcEngine.expressionToFormula(sheet, expression, dataRange.row, targetCol);
          // 范围内已有的单元格公式会被覆盖，无需预先清空数据。
          sheet.getRange(dataRange.row, targetCol, dataRange.rowCount, 1).formula(firstFormula, true);
        }
      }

      sheet.setRowHeight(tableRange.row, template.headerHeight);
      for (let dataRow = dataRange.row; dataRow < dataRange.row + dataRange.rowCount; dataRow++) {
        sheet.setRowHeight(dataRow, template.dataHeight);
      }
    } finally {
      sheet.resumeDirty();
      spread.resumeEvent();
      try {
        spread.resumeCalcService(false); // 不强制全工作簿重算。
      } finally {
        spread.resumePaint();
      }
    }

    console.log('已应用模板到 Designer 创建并绑定的工作表 Table：', JSON.stringify({
      name: table.name(),
      mode: 'clipboardPaste + sharedFormula',
      bindingPath: table.bindingPath(),
      theme: table.style() == null ? 'None' : table.getStyleName(),
      headerRow: tableRange.row + 1,
      rows: dataRange.rowCount,
      formulaColumns: columns.flatMap((column, index) => column.formula ? [{
        name: column.name,
        first: dataRange.rowCount ? sheet.getFormula(dataRange.row, dataRange.col + index) : null,
        last: dataRange.rowCount ? sheet.getFormula(dataRange.row + dataRange.rowCount - 1, dataRange.col + index) : null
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
    const version = ++dropVersion;
    const deadline = performance.now() + 5000;
    let previousTable = null;
    let previousRows = -1;

    // 原生绑定可能异步完成。短暂重试并确认 Table 行数稳定后，仅应用一次。
    function completeDrop() {
      if (version !== dropVersion || template !== captured || spread.getActiveSheet() !== captured.sheet) return;
      let table;
      try {
        table = findBoundTable();
      } catch (error) {
        if (performance.now() >= deadline) {
          console.error('拖拽后未能应用模板，可检查绑定后点击手动应用：', error);
          return;
        }
      }
      if (table && table === previousTable && table.dataRange().rowCount === previousRows) {
        try { applyTemplate(); } catch (error) { console.error('拖拽后自动应用模板失败：', error); }
        return;
      }
      previousTable = table;
      previousRows = table ? table.dataRange().rowCount : -1;
      if (performance.now() >= deadline) {
        console.error('拖拽后 Table 尚未稳定，请待绑定完成后点击手动应用。');
        return;
      }
      setTimeout(completeDrop, 50);
    }
    setTimeout(completeDrop, 50);
  }, true);

  designer.bind(Sheets.Designer.Events.FileLoaded, () => {
    template = null;
    dropVersion++;
    ensureProductsDataTable();
    console.log('SJS 已导入。请选中标题行和相邻模板行并采集，再绑定工作表到 products。');
  });

  ensureProductsDataTable();
  window.designer = designer;
  window.spread = spread;
  window.templateBindingDemo = { captureTemplate, applyTemplate };
  console.log('请先通过 Designer 文件菜单导入 SJS 文件。DataManager 的 products 表已预置。');
})();
