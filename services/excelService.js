"use strict";

const ExcelJS = require("exceljs");
const { STATUS_LABELS, getOrderTotal } = require("../data/orders");

const SUMMARY_SHEET = "Сводка по заказам";
const DETAILS_SHEET = "Детализация позиций";
const CURRENCY_FORMAT = '#,##0.00 "₽"';

const palette = {
  ink: "FF173D35",
  deep: "FF12342F",
  white: "FFFFFFFF",
  pale: "FFF1F7EC",
  stripe: "FFF7FAF4",
  total: "FFDDF1A5",
  border: "FFC8D8CD",
  muted: "FF63786F",
};

const thinBorder = {
  top: { style: "thin", color: { argb: palette.border } },
  left: { style: "thin", color: { argb: palette.border } },
  bottom: { style: "thin", color: { argb: palette.border } },
  right: { style: "thin", color: { argb: palette.border } },
};

function asDate(isoDate) {
  return new Date(`${isoDate}T00:00:00.000Z`);
}

function cellDisplayText(cell) {
  const value = cell.value;
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return "00.00.0000";
  const numeric = typeof value === "object" && "result" in value ? value.result : value;
  const format = String(cell.numFmt || "");
  if (typeof numeric === "number" && format.includes("₽") && format.includes("#,##0.00")) {
    // Учитываем реальную длину денежного отображения, а не только число в формуле.
    const formatted = new Intl.NumberFormat("ru-RU", { minimumFractionDigits: 2, maximumFractionDigits: 2 })
      .format(numeric).replace(/\u00a0/g, " ");
    return `${formatted} ₽`;
  }
  if (typeof value === "object") {
    if ("result" in value && value.result !== undefined && value.result !== null) return String(value.result);
    if ("formula" in value) return `=${value.formula}`;
    if (Array.isArray(value.richText)) return value.richText.map((part) => part.text).join("");
    if ("text" in value) return String(value.text);
    return "";
  }
  return String(value);
}

/**
 * Проходит по фактическим значениям (включая строки формул с cached result)
 * и выставляет ширину с небольшим запасом. Максимум ограничен 50 символами.
 */
function autoFitColumns(sheet, { minWidth = 10, maxWidth = 50, padding = 4 } = {}) {
  const widths = new Map();
  sheet.eachRow({ includeEmpty: false }, (row) => {
    row.eachCell({ includeEmpty: false }, (cell, columnNumber) => {
      const lines = cellDisplayText(cell).split("\n");
      const longest = lines.reduce((max, line) => Math.max(max, line.length), 0);
      widths.set(columnNumber, Math.max(widths.get(columnNumber) || 0, longest));
    });
  });
  for (const [columnNumber, longest] of widths) {
    sheet.getColumn(columnNumber).width = Math.min(maxWidth, Math.max(minWidth, longest + padding));
  }
}

function styleHeader(sheet, lastColumn) {
  const header = sheet.getRow(1);
  header.height = 29;
  header.font = { name: "Arial", size: 10, bold: true, color: { argb: palette.white } };
  header.fill = { type: "pattern", pattern: "solid", fgColor: { argb: palette.deep } };
  header.alignment = { vertical: "middle", horizontal: "left", wrapText: true, indent: 1 };
  for (let column = 1; column <= lastColumn; column += 1) {
    const cell = header.getCell(column);
    cell.border = thinBorder;
  }
}

function styleTotalRow(sheet, rowNumber, lastColumn) {
  const row = sheet.getRow(rowNumber);
  row.height = 25;
  row.font = { name: "Arial", size: 10.5, bold: true, color: { argb: palette.ink } };
  row.fill = { type: "pattern", pattern: "solid", fgColor: { argb: palette.total } };
  row.alignment = { vertical: "middle" };
  for (let column = 1; column <= lastColumn; column += 1) {
    const cell = row.getCell(column);
    cell.border = {
      ...thinBorder,
      top: { style: "medium", color: { argb: "FF7CA889" } },
    };
  }
}

/**
 * Создаёт книгу из двух листов. Числовые поля передаются как Number;
 * в ячейках формул записаны объекты {formula, result} с корректным кешем.
 */
function createWorkbook(orders) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "node-docs-generator";
  workbook.lastModifiedBy = "node-docs-generator";
  workbook.created = new Date();
  workbook.modified = new Date();
  workbook.title = "Отчёт по заказам";
  workbook.subject = "Сводка и детализация продаж";
  workbook.calcProperties.fullCalcOnLoad = true;

  const summary = workbook.addWorksheet(SUMMARY_SHEET, {
    views: [{ state: "frozen", ySplit: 1, activeCell: "A2", showGridLines: true }],
    properties: { tabColor: { argb: "FF0B7073" }, defaultRowHeight: 20 },
  });
  summary.columns = [
    { header: "Номер", key: "number", width: 17 },
    { header: "Дата", key: "date", width: 13 },
    { header: "Клиент", key: "customer", width: 34 },
    { header: "Статус", key: "status", width: 13 },
    { header: "Позиций", key: "positions", width: 11 },
    { header: "Итоговая сумма", key: "total", width: 19 },
  ];

  const details = workbook.addWorksheet(DETAILS_SHEET, {
    views: [{ state: "frozen", ySplit: 1, activeCell: "A2", showGridLines: true }],
    properties: { tabColor: { argb: "FFE2A55A" }, defaultRowHeight: 20 },
  });
  details.columns = [
    { header: "№", key: "index", width: 6 },
    { header: "Номер заказа", key: "orderNumber", width: 17 },
    { header: "Наименование позиции", key: "title", width: 50 },
    { header: "Кол-во", key: "qty", width: 10 },
    { header: "Цена, ₽", key: "price", width: 15 },
    { header: "Сумма, ₽", key: "total", width: 18 },
  ];

  const totalPositions = orders.reduce((sum, order) => sum + order.items.length, 0);
  const detailFirst = 2;
  const detailLast = detailFirst + totalPositions - 1;
  const grandTotal = orders.reduce((sum, order) => sum + getOrderTotal(order), 0);
  const totalUnits = orders.reduce((sum, order) => sum + order.items.reduce((units, item) => units + item.qty, 0), 0);

  // ── Лист 1: сводка ────────────────────────────────────────────────────────
  orders.forEach((order, index) => {
    const rowNumber = index + 2;
    const total = getOrderTotal(order);
    const row = summary.addRow({
      number: order.number,
      date: asDate(order.date),
      customer: `${order.customer.company ? `${order.customer.company}\n` : ""}${order.customer.name}`,
      status: STATUS_LABELS[order.status] || order.status,
      positions: Number(order.items.length),
      total: {
        formula: `SUMIF('${DETAILS_SHEET}'!$B$${detailFirst}:$B$${detailLast},A${rowNumber},'${DETAILS_SHEET}'!$F$${detailFirst}:$F$${detailLast})`,
        result: total,
      },
    });
    row.height = 31;
    row.font = { name: "Arial", size: 10, color: { argb: palette.ink } };
    row.alignment = { vertical: "middle", wrapText: true };
    row.getCell("number").font = { name: "Consolas", size: 9.5, bold: true, color: { argb: palette.ink } };
    row.getCell("date").numFmt = "dd.mm.yyyy";
    row.getCell("date").alignment = { vertical: "middle", horizontal: "center" };
    row.getCell("status").alignment = { vertical: "middle", horizontal: "center" };
    row.getCell("positions").numFmt = "0";
    row.getCell("positions").alignment = { vertical: "middle", horizontal: "center" };
    row.getCell("total").numFmt = CURRENCY_FORMAT;
    row.getCell("total").alignment = { vertical: "middle", horizontal: "right" };
    const statusColor = order.status === "paid" ? "FF1C7658" : order.status === "cancelled" ? "FFA14B3F" : "FF2C6285";
    row.getCell("status").font = { name: "Arial", size: 9.5, bold: true, color: { argb: statusColor } };
    if (index % 2 === 1) {
      row.fill = { type: "pattern", pattern: "solid", fgColor: { argb: palette.stripe } };
    }
    for (let column = 1; column <= 6; column += 1) row.getCell(column).border = thinBorder;
  });

  const summaryLastOrder = orders.length + 1;
  if (orders.length > 0) {
    summary.autoFilter = `A1:F${summaryLastOrder}`;
  }
  const summaryTotalRowNumber = summaryLastOrder + 1;
  summary.addRow([
    "Итого",
    null,
    "Заказов:",
    { formula: `COUNTA(A2:A${summaryLastOrder})`, result: orders.length },
    { formula: `SUM(E2:E${summaryLastOrder})`, result: totalPositions },
    { formula: `SUM(F2:F${summaryLastOrder})`, result: grandTotal },
  ]);
  summary.getCell(`D${summaryTotalRowNumber}`).numFmt = '0 "зак."';
  summary.getCell(`D${summaryTotalRowNumber}`).alignment = { vertical: "middle", horizontal: "left" };
  summary.getCell(`C${summaryTotalRowNumber}`).alignment = { horizontal: "right", vertical: "middle" };
  summary.getCell(`E${summaryTotalRowNumber}`).numFmt = "0";
  summary.getCell(`E${summaryTotalRowNumber}`).alignment = { vertical: "middle", horizontal: "center" };
  summary.getCell(`F${summaryTotalRowNumber}`).numFmt = CURRENCY_FORMAT;
  summary.getCell(`F${summaryTotalRowNumber}`).alignment = { vertical: "middle", horizontal: "right" };
  styleTotalRow(summary, summaryTotalRowNumber, 6);
  summary.getCell(`E${summaryTotalRowNumber}`).alignment = { vertical: "middle", horizontal: "center" };
  summary.getCell(`F${summaryTotalRowNumber}`).alignment = { vertical: "middle", horizontal: "right" };
  styleHeader(summary, 6);

  // ── Лист 2: детализация всех позиций ─────────────────────────────────────
  let detailRowNumber = detailFirst;
  for (const order of orders) {
    for (const item of order.items) {
      const qty = Number(item.qty);
      const price = Number(item.price);
      const amount = qty * price;
      const row = details.addRow({
        index: detailRowNumber - 1,
        orderNumber: order.number,
        title: item.title,
        qty,
        price,
        total: { formula: `D${detailRowNumber}*E${detailRowNumber}`, result: amount },
      });
      row.height = item.title.length > 55 ? 32 : 22;
      row.font = { name: "Arial", size: 10, color: { argb: palette.ink } };
      row.alignment = { vertical: "middle", wrapText: true };
      row.getCell("index").alignment = { horizontal: "center", vertical: "middle" };
      row.getCell("index").font = { name: "Arial", size: 9, color: { argb: palette.muted } };
      row.getCell("orderNumber").font = { name: "Consolas", size: 9.5, bold: true, color: { argb: palette.ink } };
      row.getCell("qty").numFmt = "0";
      row.getCell("qty").alignment = { horizontal: "center", vertical: "middle" };
      row.getCell("price").numFmt = CURRENCY_FORMAT;
      row.getCell("price").alignment = { horizontal: "right", vertical: "middle" };
      row.getCell("total").numFmt = CURRENCY_FORMAT;
      row.getCell("total").alignment = { horizontal: "right", vertical: "middle" };
      if ((detailRowNumber - detailFirst) % 2 === 1) {
        row.fill = { type: "pattern", pattern: "solid", fgColor: { argb: palette.stripe } };
      }
      for (let column = 1; column <= 6; column += 1) row.getCell(column).border = thinBorder;
      detailRowNumber += 1;
    }
  }

  if (totalPositions > 0) {
    details.autoFilter = `A1:F${detailLast}`;
  }
  const detailsTotalRowNumber = detailLast + 1;
  details.addRow([
    null,
    "Итого",
    null,
    { formula: `COUNTA(B${detailFirst}:B${detailLast})`, result: totalPositions },
    totalUnits,
    { formula: `SUM(F${detailFirst}:F${detailLast})`, result: grandTotal },
  ]);
  details.getCell(`D${detailsTotalRowNumber}`).numFmt = '0 "поз."';
  details.getCell(`D${detailsTotalRowNumber}`).alignment = { vertical: "middle", horizontal: "center" };
  details.getCell(`E${detailsTotalRowNumber}`).numFmt = '0 "ед."';
  details.getCell(`E${detailsTotalRowNumber}`).alignment = { vertical: "middle", horizontal: "center" };
  details.getCell(`F${detailsTotalRowNumber}`).numFmt = CURRENCY_FORMAT;
  details.getCell(`F${detailsTotalRowNumber}`).alignment = { vertical: "middle", horizontal: "right" };
  styleTotalRow(details, detailsTotalRowNumber, 6);
  styleHeader(details, 6);

  autoFitColumns(summary);
  autoFitColumns(details);
  return { workbook, summary, details, stats: { orders: orders.length, totalPositions, totalUnits, grandTotal } };
}

async function streamOrdersExcel(orders, res) {
  const { workbook } = createWorkbook(orders);
  await workbook.xlsx.write(res);
  res.end();
}

module.exports = {
  SUMMARY_SHEET,
  DETAILS_SHEET,
  CURRENCY_FORMAT,
  autoFitColumns,
  createWorkbook,
  streamOrdersExcel,
};
