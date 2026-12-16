const ExcelJS = require('exceljs');

function autoFitColumns(sheet) {
  for (const column of sheet.columns) {
    let width = 10;
    column.eachCell({ includeEmpty: false }, (cell) => {
      const value = cell.value;
      const text = value && typeof value === 'object'
        ? value.formula || value.text || value.result || ''
        : value;
      width = Math.max(width, String(text ?? '').length + 2);
    });
    column.width = Math.min(50, width);
  }
}

function styleSheet(sheet, headerRow, lastRow) {
  const header = sheet.getRow(headerRow);
  header.height = 24;
  header.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  header.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF263746' } };
  header.alignment = { vertical: 'middle', wrapText: true };
  sheet.views = [{ state: 'frozen', ySplit: headerRow }];
  sheet.autoFilter = { from: { row: headerRow, column: 1 }, to: { row: lastRow, column: sheet.columnCount } };

  for (let rowIndex = headerRow; rowIndex <= lastRow; rowIndex++) {
    const row = sheet.getRow(rowIndex);
    for (let columnIndex = 1; columnIndex <= sheet.columnCount; columnIndex++) {
      const cell = row.getCell(columnIndex);
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFD0D7DE' } },
        left: { style: 'thin', color: { argb: 'FFD0D7DE' } },
        bottom: { style: 'thin', color: { argb: 'FFD0D7DE' } },
        right: { style: 'thin', color: { argb: 'FFD0D7DE' } }
      };
      if (rowIndex > headerRow) cell.alignment = { vertical: 'middle', wrapText: true };
    }
  }
}

function orderTotal(order) {
  return order.items.reduce((sum, item) => sum + Number(item.qty) * Number(item.price), 0);
}

async function streamOrdersExcel(orders, res) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Node Docs Generator';
  workbook.created = new Date();
  workbook.calcProperties.fullCalcOnLoad = true;

  const summary = workbook.addWorksheet('Сводка по заказам', { views: [{ state: 'frozen', ySplit: 1 }] });
  summary.columns = [
    { header: '№ заказа', key: 'number' },
    { header: 'Дата', key: 'date' },
    { header: 'Клиент', key: 'customer' },
    { header: 'Статус', key: 'status' },
    { header: 'Позиций', key: 'items' },
    { header: 'Итоговая сумма', key: 'amount' }
  ];

  const details = workbook.addWorksheet('Детализация позиций', { views: [{ state: 'frozen', ySplit: 1 }] });
  details.columns = [
    { header: '№ заказа', key: 'number' },
    { header: 'Позиция', key: 'title' },
    { header: 'Кол-во', key: 'qty' },
    { header: 'Цена', key: 'price' },
    { header: 'Сумма', key: 'total' }
  ];

  const detailRanges = new Map();
  for (const order of orders) {
    const firstRow = details.rowCount + 1;
    for (const item of order.items) {
      const rowIndex = details.rowCount + 1;
      const qty = Number(item.qty);
      const price = Number(item.price);
      details.addRow({
        number: order.number,
        title: item.title,
        qty,
        price,
        total: { formula: `C${rowIndex}*D${rowIndex}`, result: qty * price }
      });
    }
    detailRanges.set(order.id, { firstRow, lastRow: details.rowCount, total: orderTotal(order) });
  }

  for (const order of orders) {
    const rowIndex = summary.rowCount + 1;
    const range = detailRanges.get(order.id);
    summary.addRow({
      number: order.number,
      date: new Date(`${order.date}T00:00:00`),
      customer: `${order.customer.name} (${order.customer.email})`,
      status: order.status,
      items: order.items.length,
      amount: { formula: `SUM('Детализация позиций'!E${range.firstRow}:E${range.lastRow})`, result: range.total }
    });
    summary.getCell(rowIndex, 2).numFmt = 'dd.mm.yyyy';
  }

  const summaryTotalRow = summary.rowCount + 1;
  summary.mergeCells(summaryTotalRow, 1, summaryTotalRow, 4);
  summary.getCell(summaryTotalRow, 1).value = 'Итого';
  summary.getCell(summaryTotalRow, 5).value = { formula: `COUNTA(A2:A${summaryTotalRow - 1})`, result: orders.length };
  summary.getCell(summaryTotalRow, 6).value = { formula: `SUM(F2:F${summaryTotalRow - 1})`, result: orders.reduce((sum, order) => sum + orderTotal(order), 0) };
  summary.getRow(summaryTotalRow).font = { bold: true };

  const detailTotalRow = details.rowCount + 1;
  details.mergeCells(detailTotalRow, 1, detailTotalRow, 4);
  details.getCell(detailTotalRow, 1).value = 'Итого';
  details.getCell(detailTotalRow, 5).value = { formula: `SUM(E2:E${detailTotalRow - 1})`, result: orders.reduce((sum, order) => sum + orderTotal(order), 0) };
  details.getRow(detailTotalRow).font = { bold: true };

  for (const sheet of [summary, details]) {
    styleSheet(sheet, 1, sheet.rowCount);
    autoFitColumns(sheet);
  }

  for (const column of [summary.getColumn(6), details.getColumn(4), details.getColumn(5)]) {
    column.numFmt = '#,##0.00 "₽"';
  }
  summary.getColumn(5).numFmt = '0';
  details.getColumn(3).numFmt = '0';

  await workbook.xlsx.write(res);
  res.end();
}

module.exports = { streamOrdersExcel, autoFitColumns };
