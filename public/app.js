(function () {
  'use strict';

  const Sheets = GC.Spread.Sheets;
  const designer = new Sheets.Designer.Designer(document.getElementById('designer'));
  const spread = designer.getWorkbook();
  const TEMPLATE_TABLE_NAME = 'products';
  let template = null;
  let dropVersion = 0;
  document.addEventListener('resetTemplate', () => {
    template = null;
    dropVersion++;
  });

  const productRecords = [{
    products: [{
        product: '铅笔',
        quantity: 3,
        price: 2.5
      },
      {
        product: '笔记本',
        quantity: 4,
        price: 8.8
      },
      {
        product: '橡皮',
        quantity: 6,
        price: 1.2
      },
      {
        product: '马克笔',
        quantity: 2,
        price: 12.5
      },
      {
        product: '文件夹',
        quantity: 5,
        price: 6.4
      },
      {
        product: '便签纸',
        quantity: 8,
        price: 3.1
      },
      {
        product: '尺子',
        quantity: 3,
        price: 4.6
      },
      {
        product: '签字笔',
        quantity: 10,
        price: 2.2
      }
    ]
  }];

  function ensureProductsDataTable() {
    const dataManager = spread.dataManager();
    if (!dataManager.tables[TEMPLATE_TABLE_NAME]) {
      dataManager.addTable(TEMPLATE_TABLE_NAME, {
        data: productRecords
      });
    }
    console.log('DataManager 数据表已就绪：', TEMPLATE_TABLE_NAME, dataManager.tables[TEMPLATE_TABLE_NAME]);
  }

  function captureTemplate() {
    const sheet = spread.getActiveSheet();
    if (sheet.isEditing() && !sheet.endEdit()) sheet.endEdit(true);;
    const selections = sheet.getSelections();
    const selected = selections[0];
    if (selections.length !== 1 || !selected || selected.row < 0 || selected.rowCount !== 1) {
      throw new Error('请选择一行数据样式 / 公式模板，范围须包含全部绑定列和公式列。');
    }
    const wholeRows = selected.col === -1;

    let firstCol = wholeRows ? 0 : selected.col;
    let lastCol = wholeRows ? sheet.getColumnCount() - 1 : selected.col + selected.colCount - 1;
    if (wholeRows) {
      const isUsed = col => sheet.getFormula(selected.row, col) ||
        (sheet.getValue(selected.row, col) !== null && sheet.getValue(selected.row, col) !== undefined && sheet.getValue(selected.row, col) !== '') ||
        sheet.getStyle(selected.row, col);
      while (firstCol <= lastCol && !isUsed(firstCol)) firstCol++;
      while (lastCol >= firstCol && !isUsed(lastCol)) lastCol--;
    }
    if (firstCol < 0 || lastCol < firstCol) throw new Error('未找到样式行的有效列，请选择明确的单行区域。');
    const range = new Sheets.Range(selected.row, firstCol, 1, lastCol - firstCol + 1);

    const columns = [];
    for (let index = 0; index < range.colCount; index++) {
      const col = range.col + index;
      if (sheet.getSpan(range.row, col)) throw new Error('样式行暂不支持合并单元格。');
      columns.push({
        data: sheet.getActualStyle(range.row, col, Sheets.SheetArea.viewport, true).clone(),
        formula: sheet.getFormula(range.row, col) || null,
      });
    }

    template = {
      sheetName: sheet.name(),
      row: range.row,
      col: range.col,
      columns,
      dataHeight: sheet.getRowHeight(range.row)
    };
    dropVersion++;
    if (wholeRows) sheet.setSelection(range.row, range.col, 1, range.colCount);

    console.log('已缓存导入文件中的样式和公式：', {
      sheet: sheet.name(),
      row: range.row + 1,
      columns: columns.length
    });
    return template;
  }

  function findBoundTable() {
    if (!template) throw new Error('请先选择一行数据样式 / 公式模板并采集。');
    const {
      sheetName,
      row,
      col,
      columns
    } = template;
    let sheet = spread.getSheetFromName(sheetName);
    if (!sheet || spread.getActiveSheet().name() !== sheetName) throw new Error('请切回刚才采集模板的工作表。');
    const candidates = sheet.tables.all().filter(table => {
      const range = table.range();
      const dataRow = table.showHeader() ? range.row + 1 : range.row;
      const sameTable = template.tableName ? table.name() === template.tableName :
        dataRow === row || (table.showHeader() && range.row === row);
      return sameTable && range.col === col && range.colCount === columns.length;
    });
    if (candidates.length !== 1) {
      throw new Error('未找到匹配的 Table：数据首行或显示的标题行须位于采集行，起始列和列数须一致。');
    }
    const table = candidates[0];
    const source = sheet.getDataSource();
    const path = table.bindingPath();
    const records = path && source && typeof source.getValue === 'function' && source.getValue(path);
    if (!Array.isArray(records) || table.dataRange().rowCount < records.length) {
      throw new Error('Table 的数组绑定尚未就绪，请等待字段拖拽绑定完成。');
    }
    template.tableName = table.name();
    return table;
  }

  function applyTemplate() {
    // columns.forEach((column, index) => {
    //   table.setColumnName(index, column.name);
    //   table.columnLayoutStyle(index, {
    //     data: column.data.clone()
    //   });
    //
    //   if (column.formula) {
    //     const expression = Sheets.CalcEngine.formulaToExpression(sheet, column.formula, row + 1, col + index);
    //     const formula = Sheets.CalcEngine.expressionToFormula(sheet, expression, dataRange.row, dataRange.col + index);
    //     table.setColumnDataFormula(index, formula);
    //   }
    // });

    dropVersion++; // 手动应用会取消等待中的 drop，避免重复执行。
    const table = findBoundTable();
    const {
      sheetName,
      row,
      col,
      columns
    } = template;
    const dataRange = table.dataRange();

    let sheet = spread.getSheetFromName(sheetName);
    console.time('性能');
    spread.suspendPaint();
    spread.suspendEvent();
    spread.suspendCalcService(false);
    sheet.suspendDirty();
    try {
      table.autoGenerateColumns(false);
      table.style(null);

      if (dataRange.rowCount > 0) {
        columns.forEach((column, index) => sheet.setStyle(row, col + index, column.data.clone()));
        const pasted = spread.commandManager().execute({
          cmd: 'clipboardPaste',
          sheetName: sheet.name(),
          fromSheet: sheet,
          fromRanges: [new Sheets.Range(row, col, 1, columns.length)],
          pastedRanges: [dataRange],
          isCutting: false,
          clipboardText: '',
          pasteOption: Sheets.ClipboardPasteOptions.formatting
        });
        if (pasted === false) throw new Error('模板格式粘贴失败，请检查目标区域是否受保护。');

        for (let index = 0; index < columns.length; index++) {
          const column = columns[index];
          const targetCol = dataRange.col + index;
          if (column.formula && dataRange.rowCount > 0) {
            // 直接以缓存公式作为数据首行公式，后续行由共享公式调整相对引用。
            sheet.getRange(dataRange.row, targetCol, dataRange.rowCount, 1).formula(column.formula, true);
          }
        }
      }
      for (let dataRow = dataRange.row; dataRow < dataRange.row + dataRange.rowCount; dataRow++) {
        sheet.setRowHeight(dataRow, template.dataHeight);
      }
    } finally {
      sheet.resumeDirty();
      spread.resumeEvent();
      // spread.resumeCalcService(false);
      spread.resumePaint();
      console.timeEnd('性能');

    }
    return table;
  }



  document.getElementById('captureTemplate').addEventListener('click', () => {
    try {
      captureTemplate();
    } catch (error) {
      console.error('采集模板失败：', error);
    }
  });

  document.getElementById('calculateFormulas').addEventListener('click', () => {
    console.time('公式计算');
    spread.resumeCalcService(false);
    spread.calculate();
    console.timeEnd('公式计算');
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
      if (version !== dropVersion || template !== captured || spread.getActiveSheet().name() !== captured.sheetName) return;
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
        try {
          applyTemplate();
        } catch (error) {
          console.error('拖拽后自动应用模板失败：', error);
        }
        return;
      }
      if (performance.now() >= deadline && previousTable) {
        console.error('拖拽后 Table 尚未稳定，请待绑定完成后点击手动应用。');
        return;
      }
      previousTable = table;
      previousRows = table ? table.dataRange().rowCount : -1;
      setTimeout(completeDrop, 50);
    }
    setTimeout(completeDrop, 50);
  }, true);

  designer.bind(Sheets.Designer.Events.FileLoaded, () => {
    template = null;
    dropVersion++;
    ensureProductsDataTable();
    console.log('SJS 已导入。请采集一行数据样式 / 公式模板，再通过 UI 绑定工作表及拖拽数组字段。');
  });

  ensureProductsDataTable();
  window.designer = designer;
  window.spread = spread;

})();