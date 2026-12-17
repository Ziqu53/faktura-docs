"use strict";

const { test, before, after } = require("node:test");
const assert = require("node:assert/strict");
const { once } = require("node:events");
const ExcelJS = require("exceljs");
const jsQR = require("jsqr");
const { PNG } = require("pngjs");
const { createApp, XLSX_MIME, PDF_MIME } = require("../server");
const { orders, getOrderById, getOrderTotal } = require("../data/orders");
const { createVerificationQr, formatMoney } = require("../services/pdfService");
const { SUMMARY_SHEET, DETAILS_SHEET, CURRENCY_FORMAT } = require("../services/excelService");

const state = { server: null, base: "", pdfjs: null };
const BIG_TOTAL = 1648150;
const GRAND_TOTAL = 1848500;

before(async () => {
  const app = createApp();
  state.server = app.listen(0, "127.0.0.1");
  await once(state.server, "listening");
  state.base = `http://127.0.0.1:${state.server.address().port}`;
  state.pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
});

after(async () => {
  state.server?.closeAllConnections?.();
  if (state.server) await new Promise((resolve) => state.server.close(resolve));
});

async function get(route) {
  const response = await fetch(state.base + route);
  const body = Buffer.from(await response.arrayBuffer());
  return { response, body, status: response.status, headers: response.headers };
}

async function readPdf(buffer) {
  const pdf = await state.pdfjs.getDocument({ data: new Uint8Array(buffer), useSystemFonts: true }).promise;
  const pages = [];
  for (let number = 1; number <= pdf.numPages; number += 1) {
    const page = await pdf.getPage(number);
    const content = await page.getTextContent();
    const text = content.items.map((item) => item.str).join(" ").replace(/\s+/g, " ").trim();
    const operators = await page.getOperatorList();
    const images = operators.fnArray.filter((fn) => fn === state.pdfjs.OPS.paintImageXObject || fn === state.pdfjs.OPS.paintInlineImageXObject).length;
    pages.push({ text, images });
  }
  return pages;
}

async function readWorkbook(buffer) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  return workbook;
}

function requireFormula(cell, formulaPart, result) {
  assert.equal(typeof cell.value, "object", `ячейка ${cell.address} должна содержать формулу`);
  assert.ok("formula" in cell.value, `нет formula в ${cell.address}`);
  assert.ok(cell.value.formula.includes(formulaPart), `${cell.address}: ${cell.value.formula}`);
  assert.equal(cell.value.result, result, `${cell.address}: cached result`);
}

test("data/orders.js: 4 заказа, статусы new/paid/cancelled, крупный заказ 28 позиций и длинные названия", () => {
  assert.equal(orders.length, 4);
  assert.deepEqual([...new Set(orders.map((order) => order.status))].sort(), ["cancelled", "new", "paid"]);
  const big = getOrderById("1");
  assert.equal(big.number, "INV-2026-001");
  assert.equal(big.items.length, 28);
  assert.equal(getOrderTotal(big), BIG_TOTAL);
  for (const item of big.items) {
    assert.ok(item.title.length >= 60 && item.title.length <= 90, `${item.title.length}: ${item.title}`);
    assert.equal(typeof item.qty, "number");
    assert.equal(typeof item.price, "number");
    assert.ok(item.qty > 0 && item.price > 0);
  }
  assert.equal(orders.reduce((sum, order) => sum + getOrderTotal(order), 0), GRAND_TOTAL);
  assert.equal(orders.reduce((sum, order) => sum + order.items.length, 0), 40);
  for (const order of orders) {
    assert.match(order.customer.email, /@/);
    assert.ok(order.customer.name.split(" ").length >= 3);
  }
});

test("GET /api/orders: все и фильтры new / paid / cancelled / неизвестный", async () => {
  assert.equal((await get("/api/orders")).body.toString().match(/INV-2026-/g).length, 4);
  for (const [status, expected] of [["new", ["INV-2026-002"]], ["paid", ["INV-2026-001", "INV-2026-004"]], ["cancelled", ["INV-2026-003"]], ["unknown", []]]) {
    const { status: http, body } = await get(`/api/orders?status=${status}`);
    assert.equal(http, 200);
    assert.deepEqual(JSON.parse(body.toString()).map((order) => order.number), expected);
  }
});

test("GET /api/orders/:id: JSON заказа и 404 для отсутствующего", async () => {
  const { status, headers, body } = await get("/api/orders/1");
  assert.equal(status, 200);
  assert.match(headers.get("content-type"), /^application\/json/);
  const order = JSON.parse(body.toString());
  assert.equal(order.number, "INV-2026-001");
  assert.equal(order.items.length, 28);
  const missing = await get("/api/orders/999");
  assert.equal(missing.status, 404);
  assert.equal(JSON.parse(missing.body.toString()).code, "ORDER_NOT_FOUND");
});

test("QR: createVerificationQr возвращает PNG Buffer из памяти и декодируется в verifyUrl", async () => {
  const verifyUrl = "http://localhost:3000/api/orders/1";
  const qr = await createVerificationQr(verifyUrl);
  assert.ok(Buffer.isBuffer(qr));
  assert.deepEqual([...qr.subarray(0, 4)], [0x89, 0x50, 0x4e, 0x47]);
  const image = PNG.sync.read(qr);
  const decoded = jsQR(new Uint8ClampedArray(image.data), image.width, image.height);
  assert.ok(decoded, "QR должен декодироваться");
  assert.equal(decoded.data, verifyUrl);
});

test("GET /api/orders/1/pdf: inline PDF, кириллица, 2 страницы, QR, длинные строки, повтор шапки и нумерация", async () => {
  const { status, headers, body } = await get("/api/orders/1/pdf");
  assert.equal(status, 200);
  assert.equal(headers.get("content-type"), PDF_MIME);
  assert.equal(headers.get("content-disposition"), 'inline; filename="order-INV-2026-001.pdf"');
  assert.equal(headers.get("cache-control"), "no-store");
  assert.equal(headers.get("x-content-type-options"), "nosniff");
  assert.equal(body.subarray(0, 5).toString(), "%PDF-");
  assert.ok(body.length > 50000);

  const pages = await readPdf(body);
  const compact = pages.map((page) => page.text.replace(/\s+/g, ""));
  assert.equal(pages.length, 2, "должно быть ровно две страницы, без пустых листов");
  assert.ok(pages.every((page) => page.text.length > 1500), "обе страницы содержат таблицу");
  assert.equal(pages[0].images, 1, "на первой странице встроен QR");
  for (const page of pages) {
    assert.ok(page.text.includes("Наименование товара"));
    assert.ok(page.text.includes("Кол-во"));
    assert.ok(page.text.includes("Цена, ₽"));
    assert.ok(page.text.includes("Сумма, ₽"));
  }
  assert.ok(compact[0].includes("СЧЁТ-НАКЛАДНАЯ"));
  assert.ok(pages[0].text.includes("INV-2026-001"));
  assert.ok(pages[0].text.includes("08.12.2026"));
  assert.ok(pages[0].text.includes("Оплачен"));
  assert.ok(pages[0].text.includes("ООО «Северный ветер»"));
  assert.ok(pages[0].text.includes("a.petrova@severny-veter.ru"));
  assert.ok(pages[0].text.includes("Проверить заказ"));
  assert.ok(pages[0].text.includes("Ноутбук профессиональный 16-дюймовый с SSD 1 ТБ и 32 ГБ оперативной памяти"));
  assert.ok(pages[0].text.includes("Страница 1 из 2"));
  assert.ok(!pages[0].text.includes("Страница 2 из 2"));
  assert.ok(compact[1].includes("ПРОДОЛЖЕНИЕТАБЛИЦЫ"));
  assert.ok(pages[1].text.includes("Страница 2 из 2"));
  assert.ok(!pages[1].text.includes("Страница 1 из 2"));
  assert.ok(pages[1].text.includes("Чистящий набор для офисной техники: салфетки, груша, щётка и спрей"));
  assert.ok(compact[1].includes("ИТОГОКОПЛАТЕ"));
  assert.ok(pages[1].text.includes("1 648 150,00 ₽"));
  assert.ok(pages[1].text.includes("Всего позиций: 28"));
});

test("PDF: ?download=1 → attachment; малый заказ — 1 страница «Страница 1 из 1»; 404 JSON", async () => {
  const download = await get("/api/orders/2/pdf?download=1");
  assert.equal(download.status, 200);
  assert.equal(download.headers.get("content-type"), PDF_MIME);
  assert.equal(download.headers.get("content-disposition"), 'attachment; filename="order-INV-2026-002.pdf"');
  const pages = await readPdf(download.body);
  assert.equal(pages.length, 1);
  assert.ok(pages[0].text.includes("INV-2026-002"));
  assert.ok(pages[0].text.includes("Страница 1 из 1"));
  assert.ok(!pages[0].text.includes("Страница 2 из"));
  const missing = await get("/api/orders/999/pdf");
  assert.equal(missing.status, 404);
  assert.match(missing.headers.get("content-type"), /^application\/json/);
  assert.equal(missing.headers.get("content-disposition"), null);
  assert.equal(JSON.parse(missing.body.toString()).code, "ORDER_NOT_FOUND");
});

test("XLSX без фильтра: MIME, attachment, 2 листа, frozen, autoFilter, стили и ширины", async () => {
  const { status, headers, body } = await get("/api/orders/export/xlsx");
  assert.equal(status, 200);
  assert.equal(headers.get("content-type"), XLSX_MIME);
  assert.equal(headers.get("content-disposition"), 'attachment; filename="orders-report.xlsx"');
  assert.equal(headers.get("cache-control"), "no-store");
  assert.equal(body.subarray(0, 2).toString(), "PK");
  const workbook = await readWorkbook(body);
  assert.deepEqual(workbook.worksheets.map((sheet) => sheet.name), ["Сводка по заказам", "Детализация позиций"]);
  const summary = workbook.getWorksheet(SUMMARY_SHEET);
  const details = workbook.getWorksheet(DETAILS_SHEET);
  assert.equal(summary.rowCount, 6);
  assert.equal(summary.columnCount, 6);
  assert.equal(details.rowCount, 42);
  assert.equal(details.columnCount, 6);
  for (const sheet of [summary, details]) {
    const view = sheet.views[0];
    assert.equal(view.state, "frozen");
    assert.equal(view.ySplit, 1);
    const header = sheet.getRow(1);
    assert.equal(header.font.bold, true);
    assert.equal(header.font.color.argb, "FFFFFFFF");
    assert.equal(header.fill.fgColor.argb, "FF12342F");
    assert.equal(header.getCell(1).border.top.style, "thin");
    assert.ok(sheet.columns.every((column) => typeof column.width === "number" && column.width <= 50));
  }
  assert.equal(summary.autoFilter, "A1:F5");
  assert.equal(details.autoFilter, "A1:F41");
  assert.deepEqual(summary.getRow(1).values.slice(1), ["Номер", "Дата", "Клиент", "Статус", "Позиций", "Итоговая сумма"]);
  assert.deepEqual(details.getRow(1).values.slice(1), ["№", "Номер заказа", "Наименование позиции", "Кол-во", "Цена, ₽", "Сумма, ₽"]);
  assert.equal(summary.getColumn(6).width, 18);
  assert.equal(details.getColumn(3).width, 50, "длинные названия ограничены максимумом 50");
  assert.equal(details.getColumn(5).width, 16, "ширина учитывает формат валюты");
  assert.equal(summary.getCell("F2").numFmt, CURRENCY_FORMAT);
  assert.equal(summary.getCell("F6").numFmt, CURRENCY_FORMAT);
  assert.equal(details.getCell("E2").numFmt, CURRENCY_FORMAT);
  assert.equal(details.getCell("F2").numFmt, CURRENCY_FORMAT);
  assert.equal(details.getCell("F42").numFmt, CURRENCY_FORMAT);
});

test("XLSX Сводка: строки заказов, SUMIF, живой итог SUM и COUNTA, стили итоговой строки", async () => {
  const workbook = await readWorkbook((await get("/api/orders/export/xlsx")).body);
  const sheet = workbook.getWorksheet(SUMMARY_SHEET);
  for (let index = 0; index < orders.length; index += 1) {
    const order = orders[index];
    const rowNumber = index + 2;
    const row = sheet.getRow(rowNumber);
    assert.equal(row.getCell(1).value, order.number);
    assert.ok(row.getCell(2).value instanceof Date);
    assert.equal(row.getCell(2).value.toISOString().slice(0, 10), order.date);
    assert.equal(row.getCell(2).numFmt, "dd.mm.yyyy");
    assert.ok(row.getCell(3).value.includes(order.customer.company));
    assert.ok(row.getCell(3).value.includes(order.customer.name));
    assert.equal(row.getCell(5).value, order.items.length);
    assert.equal(typeof row.getCell(5).value, "number");
    requireFormula(row.getCell(6), `SUMIF('${DETAILS_SHEET}'!$B$2:$B$41,A${rowNumber}`, getOrderTotal(order));
    assert.equal(row.getCell(6).numFmt, CURRENCY_FORMAT);
    assert.equal(row.getCell(1).font.bold, true);
    assert.equal(row.getCell(1).border.left.style, "thin");
  }
  assert.equal(sheet.getCell("A6").value, "Итого");
  requireFormula(sheet.getCell("D6"), "COUNTA(A2:A5)", 4);
  requireFormula(sheet.getCell("E6"), "SUM(E2:E5)", 40);
  requireFormula(sheet.getCell("F6"), "SUM(F2:F5)", GRAND_TOTAL);
  assert.equal(sheet.getCell("F6").numFmt, CURRENCY_FORMAT);
  for (const address of ["A6", "C6", "D6", "E6", "F6"]) {
    const cell = sheet.getCell(address);
    assert.equal(cell.font.bold, true);
    assert.equal(cell.fill.fgColor.argb, "FFDDF1A5");
  }
  for (let row = 2; row <= 6; row += 1) {
    for (let col = 1; col <= 6; col += 1) {
      const border = sheet.getCell(row, col).border;
      assert.ok(border && border.left?.style === "thin" && border.top?.style);
    }
  }
});

test("XLSX Детализация: 40 позиций, числовые qty/price, формулы D*E, SUM/COUNTA в итоге", async () => {
  const workbook = await readWorkbook((await get("/api/orders/export/xlsx")).body);
  const sheet = workbook.getWorksheet(DETAILS_SHEET);
  let rowNumber = 2;
  for (const order of orders) {
    for (const item of order.items) {
      const row = sheet.getRow(rowNumber);
      assert.equal(row.getCell(1).value, rowNumber - 1);
      assert.equal(row.getCell(2).value, order.number);
      assert.equal(row.getCell(3).value, item.title);
      assert.equal(row.getCell(4).value, item.qty);
      assert.equal(row.getCell(5).value, item.price);
      assert.equal(typeof row.getCell(4).value, "number");
      assert.equal(typeof row.getCell(5).value, "number");
      requireFormula(row.getCell(6), `D${rowNumber}*E${rowNumber}`, item.qty * item.price);
      assert.equal(row.getCell(5).numFmt, CURRENCY_FORMAT);
      assert.equal(row.getCell(6).numFmt, CURRENCY_FORMAT);
      assert.equal(row.getCell(1).border.left.style, "thin");
      rowNumber += 1;
    }
  }
  assert.equal(rowNumber, 42);
  assert.equal(sheet.getCell("B42").value, "Итого");
  requireFormula(sheet.getCell("D42"), "COUNTA(B2:B41)", 40);
  assert.equal(sheet.getCell("E42").value, 130);
  assert.equal(typeof sheet.getCell("E42").value, "number");
  requireFormula(sheet.getCell("F42"), "SUM(F2:F41)", GRAND_TOTAL);
  assert.equal(sheet.getCell("F42").numFmt, CURRENCY_FORMAT);
  assert.equal(sheet.getCell("B42").font.bold, true);
  assert.equal(sheet.getCell("F42").fill.fgColor.argb, "FFDDF1A5");
});

test("XLSX фильтр paid: только 2 заказа и 33 позиции; пересчитанные итоги и адреса формул корректны", async () => {
  const paid = await get("/api/orders/export/xlsx?status=paid");
  assert.equal(paid.status, 200);
  const workbook = await readWorkbook(paid.body);
  const summary = workbook.getWorksheet(SUMMARY_SHEET);
  const details = workbook.getWorksheet(DETAILS_SHEET);
  assert.equal(summary.rowCount, 4);
  assert.equal(summary.autoFilter, "A1:F3");
  assert.deepEqual([summary.getCell("A2").value, summary.getCell("A3").value], ["INV-2026-001", "INV-2026-004"]);
  requireFormula(summary.getCell("D4"), "COUNTA(A2:A3)", 2);
  requireFormula(summary.getCell("E4"), "SUM(E2:E3)", 33);
  requireFormula(summary.getCell("F4"), "SUM(F2:F3)", 1744020);
  assert.equal(details.rowCount, 35);
  assert.equal(details.autoFilter, "A1:F34");
  requireFormula(details.getCell("D35"), "COUNTA(B2:B34)", 33);
  requireFormula(details.getCell("F35"), "SUM(F2:F34)", 1744020);
  const numbers = new Set();
  for (let row = 2; row <= 34; row += 1) numbers.add(details.getCell(row, 2).value);
  assert.deepEqual([...numbers].sort(), ["INV-2026-001", "INV-2026-004"]);
  const cancelled = await readWorkbook((await get("/api/orders/export/xlsx?status=cancelled")).body);
  assert.equal(cancelled.getWorksheet(SUMMARY_SHEET).rowCount, 3);
  requireFormula(cancelled.getWorksheet(SUMMARY_SHEET).getCell("F3"), "SUM(F2:F2)", 13330);
});

test("XLSX фильтр без заказов → 404 JSON до старта файла; формат денег и итог совпадают с JS", async () => {
  const empty = await get("/api/orders/export/xlsx?status=does-not-exist");
  assert.equal(empty.status, 404);
  assert.match(empty.headers.get("content-type"), /^application\/json/);
  assert.equal(empty.headers.get("content-disposition"), null);
  assert.notEqual(empty.body.subarray(0, 2).toString(), "PK");
  assert.equal(JSON.parse(empty.body.toString()).code, "NO_ORDERS");
  assert.equal(formatMoney(BIG_TOTAL), "1 648 150,00");
  const workbook = await readWorkbook((await get("/api/orders/export/xlsx")).body);
  const detail = workbook.getWorksheet(DETAILS_SHEET);
  const sum = [];
  for (let row = 2; row <= 41; row += 1) {
    sum.push(Number(detail.getCell(row, 4).value) * Number(detail.getCell(row, 5).value));
    assert.equal(detail.getCell(row, 6).value.result, sum.at(-1));
  }
  assert.equal(sum.reduce((a, b) => a + b, 0), GRAND_TOTAL);
});
