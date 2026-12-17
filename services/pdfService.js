"use strict";

const path = require("node:path");
const PDFDocument = require("pdfkit");
const QRCode = require("qrcode");
const { finished } = require("node:stream/promises");
const { STATUS_LABELS, getOrderTotal } = require("../data/orders");

const FONTS = {
  Regular: path.join(__dirname, "..", "fonts", "regular.ttf"),
  Tabular: path.join(__dirname, "..", "fonts", "DejaVuSans.ttf"),
  Currency: path.join(__dirname, "..", "fonts", "DejaVuSans-Bold.ttf"),
  Bold: path.join(__dirname, "..", "fonts", "bold.ttf"),
};

const PAGE = {
  margin: 40,
  footerY: 808,
  bottomLimit: 782,
};
const TABLE = {
  x: 40,
  widths: [28, 242, 46, 93, 106],
  headerHeight: 29,
};
TABLE.width = TABLE.widths.reduce((sum, width) => sum + width, 0);
const COLS = TABLE.widths.reduce((positions, width, index) => {
  positions.push(index === 0 ? TABLE.x : positions[index - 1] + TABLE.widths[index - 1]);
  return positions;
}, []);

const COLORS = {
  ink: "#162542",
  muted: "#4e6080",
  blue: "#2754da",
  deep: "#162542",
  gold: "#ffbf61",
  rowAlt: "#f2f6fe",
  rule: "#d5dfef",
  white: "#ffffff",
};

const money = new Intl.NumberFormat("ru-RU", {
  minimumFractionDigits: 2,
  maximumFractionDigits: 2,
});

function formatMoney(value) {
  return money.format(Number(value)).replace(/\u00a0/g, " ");
}

function formatDate(isoDate) {
  const [year, month, day] = isoDate.split("-");
  return `${day}.${month}.${year}`;
}

function addText(doc, text, x, y, options = {}) {
  doc.text(String(text), x, y, { lineBreak: false, ...options });
}

function drawVerificationHeader(doc, order, verifyUrl, qrBuffer) {
  const x = PAGE.margin;
  const y = 32;
  const width = TABLE.width;
  const height = 124;

  doc.save();
  doc.roundedRect(x, y, width, height, 6).fill(COLORS.deep);
  // Декоративный акцент слева.
  doc.roundedRect(x, y, 5, height, 2.5).fill(COLORS.gold);

  doc.fillColor(COLORS.gold).font("Bold").fontSize(8.2)
    .text("СЧЁТ-НАКЛАДНАЯ", 62, y + 17, { characterSpacing: 1.2, lineBreak: false });
  doc.fillColor(COLORS.white).font("Currency").fontSize(21)
    .text(`№ ${order.number}`, 61, y + 31, { width: 345, lineBreak: false });
  doc.fillColor("#dce7ff").font("Tabular").fontSize(9.4)
    .text(`от ${formatDate(order.date)}  ·  Статус: ${STATUS_LABELS[order.status] || order.status}`, 62, y + 63, {
      width: 340,
      lineBreak: false,
    });
  doc.fillColor("#c3d4f5").font("Regular").fontSize(7.9)
    .text("Фактура   /   Реестр заказов", 62, y + 87, {
      width: 350,
      lineBreak: false,
    });
  doc.fillColor("#c3d4f5").font("Tabular").fontSize(7.8)
    .text("Откройте данные заказа по QR-коду", 62, y + 100, { width: 340, lineBreak: false });

  // QR-код создан qrcode.toBuffer() и передан в doc.image() прямо из памяти.
  doc.roundedRect(443, y + 10, 102, 96, 11).fill(COLORS.white);
  doc.image(qrBuffer, 450, y + 16, { width: 88, height: 88 });
  doc.fillColor("#e8efff").font("Regular").fontSize(7.2)
    .text("Проверить заказ", 449, y + 110, { width: 90, align: "center", lineBreak: false });
  doc.restore();
  return y + height;
}

function drawBuyerAndSummary(doc, order) {
  const y = 180;
  const total = getOrderTotal(order);
  doc.save();
  doc.fillColor(COLORS.blue).font("Bold").fontSize(8)
    .text("ПОКУПАТЕЛЬ", PAGE.margin, y, { characterSpacing: 1.05, lineBreak: false });
  const buyer = order.customer.company || order.customer.name;
  doc.fillColor(COLORS.ink).font("Bold").fontSize(13.2)
    .text(buyer, PAGE.margin, y + 16, { width: 300, lineBreak: false });
  doc.fillColor(COLORS.ink).font("Regular").fontSize(9.8)
    .text(order.customer.name, PAGE.margin, y + 36, { width: 300, lineBreak: false });
  doc.fillColor(COLORS.muted).font("Regular").fontSize(9.2)
    .text(order.customer.email, PAGE.margin, y + 51, { width: 300, lineBreak: false });

  doc.roundedRect(343, y - 4, 212, 69, 4).fill("#edf3ff");
  doc.fillColor(COLORS.blue).font("Bold").fontSize(7.6)
    .text("ИТОГО К ОПЛАТЕ", 359, y + 10, { characterSpacing: 0.9, lineBreak: false });
  doc.fillColor(COLORS.ink).font("Currency").fontSize(19)
    .text(`${formatMoney(total)} ₽`, 358, y + 27, { width: 186, align: "right", lineBreak: false });
  doc.restore();
}

function drawTableHeader(doc, y) {
  doc.save();
  doc.roundedRect(TABLE.x, y, TABLE.width, TABLE.headerHeight, 2).fill(COLORS.blue);
  doc.font("Bold").fontSize(8.3).fillColor(COLORS.white);
  const textY = y + 10;
  addText(doc, "№", COLS[0], textY, { width: TABLE.widths[0], align: "center" });
  addText(doc, "Наименование товара", COLS[1] + 9, textY, { width: TABLE.widths[1] - 16 });
  addText(doc, "Кол-во", COLS[2], textY, { width: TABLE.widths[2] - 8, align: "right" });
  doc.font("Currency").fontSize(8);
  addText(doc, "Цена, ₽", COLS[3], textY, { width: TABLE.widths[3] - 9, align: "right" });
  addText(doc, "Сумма, ₽", COLS[4], textY, { width: TABLE.widths[4] - 9, align: "right" });
  doc.restore();
  return y + TABLE.headerHeight;
}

function drawContinuationHeading(doc, order) {
  doc.save();
  doc.fillColor(COLORS.blue).font("Bold").fontSize(8)
    .text("ПРОДОЛЖЕНИЕ ТАБЛИЦЫ", PAGE.margin, 44, { characterSpacing: 1.05, lineBreak: false });
  doc.fillColor(COLORS.ink).font("Bold").fontSize(12)
    .text(`Счёт № ${order.number}`, PAGE.margin, 58, { lineBreak: false });
  doc.fillColor(COLORS.muted).font("Regular").fontSize(8.5)
    .text(`Клиент: ${order.customer.name}`, PAGE.margin, 58, { width: TABLE.width, align: "right", lineBreak: false });
  doc.restore();
}

function startContinuationPage(doc, order) {
  doc.addPage();
  drawContinuationHeading(doc, order);
  return drawTableHeader(doc, 82);
}

function drawDynamicTable(doc, order) {
  let y = drawTableHeader(doc, 256);
  for (let index = 0; index < order.items.length; index += 1) {
    const item = order.items[index];
    // Высоту считает сам PDFKit для той же ширины/шрифта/lineGap, что и при выводе.
    doc.font("Regular").fontSize(9.2);
    const titleHeight = doc.heightOfString(item.title, { width: TABLE.widths[1] - 16, lineGap: 1.2 });
    const rowHeight = Math.max(titleHeight + 12, 28);

    if (y + rowHeight > PAGE.bottomLimit) {
      y = startContinuationPage(doc, order);
      // Даже если очень длинная строка не поместилась бы на пустой странице,
      // она всё равно будет напечатана: ниже проверка только для следующих строк.
    }

    doc.save();
    if (index % 2 === 1) {
      doc.rect(TABLE.x, y, TABLE.width, rowHeight).fill(COLORS.rowAlt);
    }
    doc.moveTo(TABLE.x, y + rowHeight).lineTo(TABLE.x + TABLE.width, y + rowHeight)
      .lineWidth(0.45).strokeColor(COLORS.rule).stroke();
    const amount = item.qty * item.price;
    const textY = y + 7;
    doc.fillColor("#465a7e").font("Tabular").fontSize(8.8);
    addText(doc, index + 1, COLS[0], textY + 0.3, { width: TABLE.widths[0], align: "center" });
    doc.fillColor(COLORS.ink).font("Regular").fontSize(9.2);
    doc.text(item.title, COLS[1] + 8, textY, {
      width: TABLE.widths[1] - 16,
      height: rowHeight - 8,
      lineGap: 1.2,
      ellipsis: false,
    });
    doc.fillColor(COLORS.ink).font("Currency").fontSize(8.9);
    addText(doc, String(item.qty), COLS[2], textY + 0.2, { width: TABLE.widths[2] - 8, align: "right" });
    doc.font("Tabular").fontSize(8.9);
    addText(doc, formatMoney(item.price), COLS[3], textY + 0.2, { width: TABLE.widths[3] - 9, align: "right" });
    doc.fillColor("#183562").font("Currency").fontSize(8.9);
    addText(doc, formatMoney(amount), COLS[4], textY + 0.2, { width: TABLE.widths[4] - 9, align: "right" });
    doc.restore();
    y += rowHeight;
  }
  return y;
}

function drawTotals(doc, order, y) {
  const total = getOrderTotal(order);
  const blockHeight = 102;
  if (y + 13 + blockHeight > PAGE.bottomLimit) {
    y = startContinuationPage(doc, order);
  }
  y += 13;
  doc.save();
  doc.moveTo(PAGE.margin, y).lineTo(PAGE.margin + TABLE.width, y).lineWidth(0.65).strokeColor(COLORS.rule).stroke();
  doc.fillColor(COLORS.blue).font("Bold").fontSize(8.2)
    .text("СВОДКА ПО ДОКУМЕНТУ", PAGE.margin, y + 17, { characterSpacing: 0.8, lineBreak: false });
  doc.fillColor(COLORS.ink).font("Regular").fontSize(9.2)
    .text(`Всего позиций: ${order.items.length}`, PAGE.margin, y + 35, { lineBreak: false });
  const units = order.items.reduce((sum, item) => sum + item.qty, 0);
  doc.fillColor(COLORS.muted).font("Tabular").fontSize(8.8)
    .text(`Единиц товара: ${units}  ·  Валюта: RUB`, PAGE.margin, y + 51, { lineBreak: false });

  doc.roundedRect(293, y + 12, 262, 78, 4).fill(COLORS.deep);
  doc.fillColor(COLORS.gold).font("Bold").fontSize(7.8)
    .text("ИТОГО К ОПЛАТЕ", 313, y + 27, { characterSpacing: 0.9, lineBreak: false });
  doc.fillColor(COLORS.white).font("Currency").fontSize(21)
    .text(`${formatMoney(total)} ₽`, 307, y + 43, { width: 230, align: "right", lineBreak: false });
  doc.restore();
  return y + blockHeight;
}

function addPageFooters(doc) {
  const { start, count } = doc.bufferedPageRange();
  for (let index = start; index < start + count; index += 1) {
    doc.switchToPage(index);
    // PDFKit считает y ниже page.height - margins.bottom выходом за поле и
    // может добавить новый лист даже при lineBreak:false. Для колонтитула
    // временно обнуляем нижнее поле — после doc.end() лишних страниц не будет.
    doc.page.margins.bottom = 0;
    doc.save();
    doc.moveTo(PAGE.margin, PAGE.footerY - 11).lineTo(PAGE.margin + TABLE.width, PAGE.footerY - 11)
      .lineWidth(0.5).strokeColor(COLORS.rule).stroke();
    doc.fillColor(COLORS.muted).font("Tabular").fontSize(7.8);
    addText(doc, `${doc.info.Title || "Счёт-накладная"} · ${doc.info.Author || ""}`.replace(/ · $/, ""), PAGE.margin, PAGE.footerY, {
      width: 220,
      lineBreak: false,
    });
    // lineBreak: false критичен: иначе текст ниже нижнего поля создаст пустую страницу.
    doc.fillColor(COLORS.muted).font("Tabular").fontSize(8.2);
    addText(doc, `Страница ${index + 1} из ${count}`, PAGE.margin, PAGE.footerY, {
      width: TABLE.width,
      align: "center",
      lineBreak: false,
    });
    doc.fillColor(COLORS.muted).font("Tabular").fontSize(7.8);
    addText(doc, formatDate(new Date().toISOString().slice(0, 10)), PAGE.margin, PAGE.footerY, {
      width: TABLE.width,
      align: "right",
      lineBreak: false,
    });
    doc.restore();
  }
}

async function createVerificationQr(verifyUrl) {
  return QRCode.toBuffer(verifyUrl, {
    type: "png",
    width: 180,
    margin: 1,
    errorCorrectionLevel: "M",
    colors: { dark: "#162542ff", light: "#ffffffff" },
  });
}

/**
 * Рисует многостраничный PDF и отдаёт его потоком в res.
 * Возвращает промис, который завершается после окончания HTTP-ответа.
 */
async function streamOrderPdf(order, verifyUrl, res) {
  const qrBuffer = await createVerificationQr(verifyUrl);
  const doc = new PDFDocument({
    size: "A4",
    margin: PAGE.margin,
    bufferPages: true,

    info: {
      Title: `Счёт-накладная ${order.number}`,
      Author: "Фактура",
      Subject: `Заказ ${order.number} · ${order.customer.name}`,
      Creator: "PDFKit + node-qrcode",
    },
  });
  doc.registerFont("Regular", FONTS.Regular);
  doc.registerFont("Bold", FONTS.Bold);
  doc.registerFont("Tabular", FONTS.Tabular);
  doc.registerFont("Currency", FONTS.Currency);
  doc.pipe(res);
  try {
    drawVerificationHeader(doc, order, verifyUrl, qrBuffer);
    drawBuyerAndSummary(doc, order);
    let y = drawDynamicTable(doc, order);
    y = drawTotals(doc, order, y);
    addPageFooters(doc);
    doc.end();
    await finished(res);
  } catch (error) {
    if (!doc.destroyed) doc.destroy();
    throw error;
  }
}

module.exports = {
  FONTS,
  PAGE,
  TABLE,
  COLORS,
  formatMoney,
  formatDate,
  createVerificationQr,
  streamOrderPdf,
};



