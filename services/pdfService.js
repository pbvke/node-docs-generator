const fs = require('node:fs');
const path = require('node:path');
const PDFDocument = require('pdfkit');
const QRCode = require('qrcode');
const { pipeline } = require('node:stream/promises');

const projectFonts = path.join(__dirname, '..', 'fonts');
const windowsFonts = 'C:\\Windows\\Fonts';

function findFont(localName, windowsName) {
  const localPath = path.join(projectFonts, localName);
  const windowsPath = path.join(windowsFonts, windowsName);
  if (fs.existsSync(localPath)) return localPath;
  if (process.platform === 'win32' && fs.existsSync(windowsPath)) return windowsPath;
  throw new Error('Добавьте regular.ttf и bold.ttf в папку fonts');
}

function money(value) {
  return new Intl.NumberFormat('ru-RU', { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(value) + ' ₽';
}

function totalFor(order) {
  return order.items.reduce((sum, item) => sum + Number(item.qty) * Number(item.price), 0);
}

function drawTableHeader(doc, y, columns) {
  const x = 40;
  const height = 26;
  doc.rect(x, y, columns.reduce((sum, column) => sum + column.width, 0), height).fill('#e9edf2');
  doc.font('Bold').fontSize(9).fillColor('#17202a');

  let currentX = x;
  for (const column of columns) {
    doc.text(column.label, currentX + 4, y + 7, { width: column.width - 8, height: 14, align: column.align || 'left', lineBreak: false });
    currentX += column.width;
  }
  doc.moveTo(x, y + height).lineTo(x + columns.reduce((sum, column) => sum + column.width, 0), y + height).strokeColor('#8d99a6').stroke();
  return y + height;
}

async function streamOrderPdf(order, verifyUrl, res) {
  const regularFont = findFont('regular.ttf', 'arial.ttf');
  const boldFont = findFont('bold.ttf', 'arialbd.ttf');
  const qrBuffer = await QRCode.toBuffer(verifyUrl, { width: 128, margin: 1 });
  const doc = new PDFDocument({ size: 'A4', margin: 40, bufferPages: true });
  const output = pipeline(doc, res);
  const pageWidth = doc.page.width;
  const rightEdge = pageWidth - 40;
  const columns = [
    { label: '№', width: 28 },
    { label: 'Наименование', width: 245 },
    { label: 'Кол-во', width: 48, align: 'right' },
    { label: 'Цена', width: 82, align: 'right' },
    { label: 'Сумма', width: 112, align: 'right' }
  ];
  const bottomLimit = () => doc.page.height - doc.page.margins.bottom - 32;

  try {
    doc.registerFont('Regular', regularFont);
    doc.registerFont('Bold', boldFont);
    doc.font('Bold').fontSize(16).fillColor('#17202a').text(`Счёт ${order.number}`, 40, 40, { width: 330 });
    doc.font('Regular').fontSize(10).fillColor('#333333');
    doc.text(`Дата: ${new Date(`${order.date}T00:00:00`).toLocaleDateString('ru-RU')}`, 40, 70);
    doc.text(`Клиент: ${order.customer.name}`, 40, 88);
    doc.text(`Email: ${order.customer.email}`, 40, 104);
    doc.text(`Статус: ${order.status}`, 40, 120);
    doc.image(qrBuffer, rightEdge - 108, 40, { width: 88, height: 88 });
    doc.fontSize(8).text('Проверить заказ', rightEdge - 116, 132, { width: 104, align: 'center' });

    let y = drawTableHeader(doc, 164, columns);
    doc.font('Regular').fontSize(9).fillColor('#222222');

    for (let index = 0; index < order.items.length; index++) {
      const item = order.items[index];
      const titleHeight = doc.heightOfString(item.title, { width: columns[1].width - 8, font: 'Regular', fontSize: 9 });
      const rowHeight = Math.max(24, titleHeight + 10);

      if (y + rowHeight > bottomLimit()) {
        doc.addPage();
        y = drawTableHeader(doc, 40, columns);
        doc.font('Regular').fontSize(9).fillColor('#222222');
      }

      const total = Number(item.qty) * Number(item.price);
      if (index % 2 === 0) {
        doc.rect(40, y, columns.reduce((sum, column) => sum + column.width, 0), rowHeight).fill('#f7f8fa');
      }
      doc.moveTo(40, y + rowHeight).lineTo(40 + columns.reduce((sum, column) => sum + column.width, 0), y + rowHeight).strokeColor('#d5dbe1').stroke();

      const values = [String(index + 1), item.title, String(item.qty), money(Number(item.price)), money(total)];
      let currentX = 40;
      for (let columnIndex = 0; columnIndex < columns.length; columnIndex++) {
        const column = columns[columnIndex];
        doc.fillColor('#222222').text(values[columnIndex], currentX + 4, y + 5, {
          width: column.width - 8,
          height: rowHeight - 8,
          align: column.align || 'left',
          lineBreak: columnIndex === 1
        });
        currentX += column.width;
      }
      y += rowHeight;
    }

    if (y + 44 > bottomLimit()) {
      doc.addPage();
      y = 52;
    }
    doc.font('Bold').fontSize(13).fillColor('#17202a').text(`Итого: ${money(totalFor(order))}`, 40, y + 12, { width: pageWidth - 80, align: 'right' });

    const pages = doc.bufferedPageRange();
    for (let index = pages.start; index < pages.start + pages.count; index++) {
      doc.switchToPage(index);
      doc.font('Regular').fontSize(9).fillColor('#666666').text(
        `Страница ${index + 1} из ${pages.count}`,
        40,
        doc.page.height - 30,
        { align: 'center', width: pageWidth - 80, lineBreak: false }
      );
    }

    doc.end();
    await output;
  } catch (error) {
    doc.destroy(error);
    await output.catch(() => {});
    throw error;
  }
}

module.exports = { streamOrderPdf };
