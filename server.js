"use strict";

const path = require("node:path");
const express = require("express");
const { orders, getOrderById } = require("./data/orders");
const { streamOrderPdf } = require("./services/pdfService");
const { streamOrdersExcel } = require("./services/excelService");

const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const PDF_MIME = "application/pdf";

function selectOrders(status) {
  if (status === undefined || status === "" || status === "all") return [...orders];
  return orders.filter((order) => order.status === String(status));
}

function createApp() {
  const app = express();
  app.disable("x-powered-by");

  app.get("/api/orders", (req, res) => {
    res.json(selectOrders(req.query.status));
  });

  // ВАЖНО: конкретный /export/xlsx объявлен ДО параметрического /:id.
  app.get("/api/orders/export/xlsx", async (req, res) => {
    const selected = selectOrders(req.query.status);
    if (selected.length === 0) {
      res.status(404).json({ error: "Нет заказов для выбранного статуса", code: "NO_ORDERS" });
      return;
    }
    res.status(200);
    res.set({
      "Content-Type": XLSX_MIME,
      "Content-Disposition": 'attachment; filename="orders-report.xlsx"',
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff",
    });
    await streamOrdersExcel(selected, res);
  });

  app.get("/api/orders/:id/pdf", async (req, res) => {
    const order = getOrderById(req.params.id);
    if (!order) {
      res.status(404).json({ error: "Заказ не найден", code: "ORDER_NOT_FOUND" });
      return;
    }
    const download = req.query.download === "1" || req.query.download === "true";
    const filename = `order-${order.number}.pdf`;
    const verifyUrl = `${req.protocol}://${req.get("host")}/api/orders/${order.id}`;
    res.status(200);
    res.set({
      "Content-Type": PDF_MIME,
      "Content-Disposition": `${download ? "attachment" : "inline"}; filename="${filename}"`,
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff",
    });
    await streamOrderPdf(order, verifyUrl, res);
  });

  app.get("/api/orders/:id", (req, res) => {
    const order = getOrderById(req.params.id);
    if (!order) {
      res.status(404).json({ error: "Заказ не найден", code: "ORDER_NOT_FOUND" });
      return;
    }
    res.json(order);
  });

  app.use("/api", (req, res) => {
    res.status(404).json({ error: "API-маршрут не найден", code: "API_NOT_FOUND" });
  });

  app.use(express.static(path.join(__dirname, "public"), { index: "index.html", extensions: ["html"] }));

  app.use((req, res) => {
    res.status(404).type("text/plain; charset=utf-8").send("404 — страница не найдена");
  });

  app.use((error, req, res, next) => {
    if (res.headersSent) {
      res.destroy(error);
      return;
    }
    console.error("[server error]", error);
    res.status(Number(error.status) || 500).json({
      error: error.status && Number(error.status) < 500 ? error.message : "Внутренняя ошибка сервера",
    });
  });

  return app;
}

if (require.main === module) {
  const port = Number(process.env.PORT) || 3000;
  const host = process.env.HOST || "127.0.0.1";
  const app = createApp();
  const server = app.listen(port, host, () => {
    console.log(`node-docs-generator: http://${host === "127.0.0.1" ? "localhost" : host}:${port}`);
    console.log("PDF: PDFKit + qrcode Buffer · XLSX: ExcelJS, 2 листа, формулы SUM / COUNTA / SUMIF");
  });
  const shutdown = () => server.close(() => process.exit(0));
  process.on("SIGINT", shutdown);
  process.on("SIGTERM", shutdown);
}

module.exports = { createApp, selectOrders, XLSX_MIME, PDF_MIME };
