# Фактура · Реестр заказов

Практическая работа №4.3: **генерация PDF с QR-кодом и Excel-отчётов с формулами в Node.js**.

Express-сервис «Фактура» формирует многостраничный PDF-счёт через PDFKit + qrcode (QR как PNG Buffer в памяти), а также книгу `.xlsx` из двух листов через ExcelJS. Документы отдаются потоком прямо в HTTP-ответ в режимах `inline` и `attachment`.

![Реестр заказов](docs/screenshots/05-dashboard.png)

## Работа с реестром

Выберите статус, чтобы обновить таблицу, суммы и состав выгрузки Excel. Заголовки столбцов сортируют строки на экране. На телефоне порядок меняется в отдельном списке. Нажмите на число позиций для просмотра товаров, количества, цен и итогов. Номер заказа открывает его JSON.

[Отчёт](docs/REPORT.pdf) · [Пример счёта](docs/samples/invoice-updated.pdf) · [Состав заказа](docs/screenshots/06-details.png) · [Мобильный вид](docs/screenshots/07-mobile.png)

QR-код в примере счёта ведёт на `http://localhost:3000/api/orders/1`. Для проверки запустите приложение и откройте ссылку на том же устройстве. В новых счетах используется адрес сервера, на котором создан документ.

## Запуск

Для приложения и тестов используйте Node.js 24 и npm 11.

```bash
npm install
npm start          # http://localhost:3000
npm run dev        # nodemon
npm test           # 11 интеграционных тестов PDF / QR / Excel / API
```

Порт: `$env:PORT=4000; npm start`.

## Структура

```text
node-docs-generator/
├── fonts/regular.ttf, bold.ttf   # Liberation Sans, дополнительно DejaVu Sans для чисел и ₽
├── data/orders.js                # 4 заказа: 2 paid, new, cancelled; 40 позиций
├── services/pdfService.js        # streamOrderPdf(): PDFKit, QR, динамическая таблица, bufferPages
├── services/excelService.js      # streamOrdersExcel(): 2 листа, стили, формулы, autoFitColumns
├── public/index.html, styles.css, app.js, favicon.ico  # панель «Фактура»
├── tests/api.test.js             # 11 тестов node:test + pdfjs-dist + jsQR + ExcelJS
├── docs/
│   ├── REPORT.md / REPORT.pdf
│   ├── screenshots/              # 01-pdf-multipage, 02-excel-formulas, 03-web-network-headers (+04 web UI)
│   ├── samples/                  # реальные PDF/XLSX: полный, filtered paid, recalculated LibreOffice
│   └── logs/                     # test.txt, browser-check.txt, http-headers.txt, workbook-check.txt
├── tmp/                          # игнорируется Git
├── server.js                     # только маршруты Express и HTTP-заголовки
├── package.json / package-lock.json
└── .gitignore                    # node_modules/, tmp/, *.log, .env
```

`data/orders.js` — `orders` (id, number, date, customer {name,email,company}, status, items [{title,qty,price}]). `INV-2026-001` (paid) содержит **28 позиций**, все с длинными названиями **65–82 символа**; итог **1 648 150,00 ₽**. Остальные: `INV-2026-002` new (4 позиции, 91 150 ₽), `INV-2026-003` cancelled (3, 13 330 ₽), `INV-2026-004` paid (5, 95 870 ₽). Всего 40 позиций, 130 единиц, **1 848 500,00 ₽**.

## API

| Маршрут | Результат |
|---|---|
| `GET /api/orders` | JSON всех заказов; `?status=new|paid|cancelled` — фильтр; неизвестный статус → `[]`. |
| `GET /api/orders/:id` | JSON одного заказа; неизвестный → `404 {error,code:"ORDER_NOT_FOUND"}`. На этот URL ведёт QR. |
| `GET /api/orders/:id/pdf` | `200 application/pdf`, `Content-Disposition: inline; filename="order-INV-2026-001.pdf"`; `?download=1` → `attachment`. Потоковый PDF. 404→JSON. |
| `GET /api/orders/export/xlsx` | `200 application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`, `Content-Disposition: attachment; filename="orders-report.xlsx"`, потоковая книга. Поддерживает `?status=paid|new|cancelled`. Нет заказов → **404 JSON до старта**. |

Статический маршрут `/api/orders/export/xlsx` объявлен **раньше** параметрического `/api/orders/:id`. `Cache-Control: no-store`, `X-Content-Type-Options: nosniff`. Файлы на диск для PDF/XLSX не сохраняются — `doc.pipe(res)` / `workbook.xlsx.write(res)`.

## PDF — `services/pdfService.js`

- `PDFDocument({size:"A4",margin:40,bufferPages:true})`, шрифты `Regular`/`Bold` — локальные TTF с кириллицей.
- `createVerificationQr(verifyUrl)` → `await QRCode.toBuffer(verifyUrl,{type:"png",width:180,margin:1})` → **Buffer сразу в `doc.image(qrBuffer,…)`**. QR содержит `${protocol}://${host}/api/orders/${id}`; тест декодирует PNG через jsQR и сверяет строку.
- Шапка: сине-графитовый блок, номер счёта крупно/жирно, дата, статус, покупатель (компания, ФИО, email), QR в правом верхнем углу с подписью «Проверить заказ», сумма к оплате.
- Таблица 5 колонок: № (28 pt), Наименование (242), Кол-во (46), Цена (93), Сумма (106). Заголовок синий с белым жирным; строки с лёгкой зеброй и тонкими разделителями; числа справа, номера по центру. Цена/Сумма форматируются с двумя знаками.
- Для каждой строки `doc.heightOfString(item.title,{width:226,lineGap:1.2})`; `rowHeight=Math.max(height+12,28)`. Перед строкой `if (y+rowHeight>782) {doc.addPage(); …}` — на новой странице рисуется «ПРОДОЛЖЕНИЕ ТАБЛИЦЫ», номер счёта/клиент и **повторяется шапка таблицы**.
- После строк — блок «СВОДКА ПО ДОКУМЕНТУ» (28 позиций, 105 единиц, RUB) и крупная тёмная карточка **«ИТОГО К ОПЛАТЕ 1 648 150,00 ₽»**; при нехватке места блок переносится на следующую страницу.
- В конце `bufferedPageRange()` + `switchToPage(i)`: колонтитул с номером слева, **«Страница X из Y»** по центру, датой справа. Для записи ниже нижнего поля `page.margins.bottom` временно обнуляется + `lineBreak:false` — иначе PDFKit создаёт по пустой странице на каждый колонтитул. Проверено ровно **2 страницы**, без пустых.

## Excel — `services/excelService.js`

Два листа: **«Сводка по заказам»** (6 строк × 6 колонок) и **«Детализация позиций»** (42 × 6). Оба: `views:[{state:"frozen",ySplit:1}]`, `autoFilter` (A1:F5 / A1:F41), тёмная шапка `FF12342F` с белым жирным Arial, тонкие границы вокруг всех заполненных ячеек, чередование светлых строк, итоговая строка заливкой `FFDDF1A5` жирным шрифтом. Денежный `numFmt` — `#,##0.00 "₽"` для цен/сумм. В book установлен `calcProperties.fullCalcOnLoad=true`.

| Лист | Строки/формулы |
|---|---|
| Сводка | A Номер, B Дата (Date + `dd.mm.yyyy`), C Клиент (компания + ФИО), D Статус, E Позиций, F Итоговая сумма. F2:F5 — живые **SUMIF** по листу детализации (`=SUMIF('Детализация позиций'!$B$2:$B$41,A2,'Детализация позиций'!$F$2:$F$41)`), результат 1 648 150 / 91 150 / 13 330 / 95 870. Строка 6 «Итого»: **D6 `=COUNTA(A2:A5)`→4**, **E6 `=SUM(E2:E5)`→40**, **F6 `=SUM(F2:F5)`→1 848 500**. |
| Детализация | A №, B Номер заказа, C Наименование, D Кол-во, E Цена, F Сумма. D/E — настоящие `number`. F2:F41 — формулы **`=D{r}*E{r}`**; например F2 `=D2*E2`→379 980. Строка 42: B42 «Итого», **D42 `=COUNTA(B2:B41)`→40**, E42 130 единиц, **F42 `=SUM(F2:F41)`→1 848 500**. |

- Каждая формула записана как `{formula:'…', result:correctNumber}` — Excel/LibreOffice пересчитают её при открытии, а корректный cached result виден сразу. `workbook.xml` содержит `fullCalcOnLoad="1"`.
- `autoFitColumns(sheet)` проходит по каждому значению, учитывает даты, переносы строк и денежный `numFmt` (длинные цены/итоги), ставит ширину = max длина + 4, ограничивает 50. Итог: сводка A16 B14 C29 D11 E11 F18; детализация A10 B16 **C50** D10 E16 F18.
- Числовые поля количества/цены/позиций и `Number()` в формулах — только числа, не строки. `workbook.creator`, `created`, `modified`, `title`, `subject`, цветные ярлычки листов.

## Проверка

- `npm test`: **11 tests, 11 pass, 0 fail**. PDF читается pdfjs-dist: ровно 2 страницы, текст кириллицей, заголовки колонок на обеих, длинное название строки 1 целиком, итог на второй, «Страница 1 из 2» / «Страница 2 из 2», на первой странице встроенное изображение QR. QR PNG декодирован jsQR → `http://localhost:3000/api/orders/1`. Excel читается обратно ExcelJS: имена листов, строки/колонки, frozen, autoFilter, шрифты, заливки, границы, numFmt, cached results, все 40 формул D×E, SUM/COUNTA/SUMIF, фильтр paid (2 заказа, 33 позиции, 1 744 020 ₽), 404 для пустой выборки.
- `document_recalculate` (LibreOffice) пересчитал книгу: значения SUM/COUNTA/SUMIF и все формулы сохранились; результат сохранён в `docs/samples/orders-report-libreoffice-recalculated.xlsx`, лог `docs/logs/workbook-check.txt`. `docs/logs/http-headers.txt` — реальные типы/Disposition/chunked.
- Chrome (Playwright): UI показывает 4 заказа/40 позиций/1 848 500 ₽; фильтры paid→2/33/1 744 020 ₽, cancelled→1, new→1; export href меняется на `?status=paid`; скачанный через кнопку `orders-report.xlsx` (12 105 байт для paid, 12 815 для всех) — настоящий ZIP/XLSX; «Открыть PDF» создаёт новую вкладку `/api/orders/1/pdf`; ошибок браузера нет. Лог `docs/logs/browser-check.txt`.
- `npm audit --omit=dev` может показывать moderate-предупреждения транзитивных зависимостей ExcelJS (`archiver`, `glob`, `minimatch`, `uuid`), не связанные с генерацией доверенной книги; работоспособность и формулы проверены фактически.

## Материалы исходного запуска

1. **`docs/screenshots/01-pdf-multipage.png`** (1906×1405) — две реально отрендеренные страницы `docs/samples/order-INV-2026-001.pdf` рядом (рендер `document_render`, LibreOffice, 150 DPI): кириллица, QR, переносы длинных названий, повторная шапка на стр. 2, нумерация 1/2 и 2/2, итоговый блок.
2. **`docs/screenshots/02-excel-formulas.png`** (1376×892) — вид книги: выделена **F6** с числом `1 848 500,00 ₽`, в строке формул **`=SUM(F2:F5)`**, внизу вкладки «Сводка по заказам» и «Детализация позиций». Значения, стили и формула взяты из реальной пересчитанной книги. **Примечание:** в среде нет установленного настольного Excel/LibreOffice (попытка установки LibreOffice была остановлена из-за скорости загрузки), поэтому этот снимок — аккуратная визуализация содержимого/формул реального XLSX в табличном окне, а не снимок окна Microsoft Excel. Логический и формульный результат подтверждён LibreOffice-рендером ячеек и open-source пересчётом.
3. **`docs/screenshots/03-web-network-headers.png`** (1600×1000) — реальное окно headed Chrome: сайт «Фактура», DevTools Network, выбран запрос `xlsx` (`/api/orders/export/xlsx`), Status Code **200 OK**, видны **Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet** и **Content-Disposition: attachment; filename="orders-report.xlsx"**, а также Cache-Control no-store и Transfer-Encoding chunked.
4. Дополнительно `04-web-ui-all.png` — вся страница с четырьмя заказами; `docs/samples/` — настоящие PDF и XLSX (в том числе `orders-report-paid-ui.xlsx`, `orders-report-ui.xlsx`, `orders-report-libreoffice-recalculated.xlsx`).

## Источник и шрифты

Исходный проект — [oen23/2323](https://github.com/oen23/2323), коммит `e4021cf`. В каталоге `docs` сохранены исходные примеры, скриншоты 01–04 и журналы. Скриншоты 05–07 и образец `invoice-updated.pdf` относятся к обновлённому проекту.

Версии, авторство и лицензии файлов шрифтов указаны в [Liberation Sans](fonts/ATTRIBUTION.txt), [SIL OFL](fonts/LICENSE_LIBERATION), [DejaVu Sans](fonts/ATTRIBUTION_DEJAVU.txt) и [лицензии DejaVu](fonts/LICENSE_DEJAVU).
