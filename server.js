const path = require('node:path');
const express = require('express');
const orders = require('./data/orders');
const { streamOrderPdf } = require('./services/pdfService');
const { streamOrdersExcel } = require('./services/excelService');

const app = express();
const port = Number(process.env.PORT) || 3000;
const allowedStatuses = new Set(['new', 'paid', 'cancelled']);

app.use(express.static(path.join(__dirname, 'public')));

function filteredOrders(status) {
  if (!status) return orders;
  if (!allowedStatuses.has(status)) return null;
  return orders.filter((order) => order.status === status);
}

app.get('/api/orders/export/xlsx', async (req, res, next) => {
  const selected = filteredOrders(req.query.status);
  if (selected === null) {
    res.status(400).json({ error: 'Неизвестный статус' });
    return;
  }
  if (selected.length === 0) {
    res.status(404).json({ error: 'Заказы не найдены' });
    return;
  }

  res.type('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', 'attachment; filename="orders-report.xlsx"');
  try {
    await streamOrdersExcel(selected, res);
  } catch (error) {
    next(error);
  }
});

app.get('/api/orders', (req, res) => {
  const selected = filteredOrders(req.query.status);
  if (selected === null) {
    res.status(400).json({ error: 'Неизвестный статус' });
    return;
  }
  res.json(selected);
});

app.get('/api/orders/:id/pdf', async (req, res, next) => {
  const order = orders.find((item) => item.id === req.params.id);
  if (!order) {
    res.status(404).json({ error: 'Заказ не найден' });
    return;
  }

  const disposition = req.query.download === '1' ? 'attachment' : 'inline';
  res.type('application/pdf');
  res.setHeader('Content-Disposition', `${disposition}; filename="order-${order.number}.pdf"`);
  const verifyUrl = `http://localhost:${port}/api/orders/${order.id}`;

  try {
    await streamOrderPdf(order, verifyUrl, res);
  } catch (error) {
    next(error);
  }
});

app.get('/api/orders/:id', (req, res) => {
  const order = orders.find((item) => item.id === req.params.id);
  if (!order) {
    res.status(404).json({ error: 'Заказ не найден' });
    return;
  }
  res.json(order);
});

app.use((error, req, res, next) => {
  if (res.headersSent) {
    res.destroy(error);
    return;
  }
  res.status(500).json({ error: 'Ошибка генерации документа' });
});

app.listen(port, () => console.log(`http://localhost:${port}`));
