# Практическая работа №4.3. Генерация PDF, QR-кодов и Excel в Node.js

**Проект:** `node-docs-generator` («Фактура»). **Среда:** Node.js 24.22.3, npm 11.19.1, Windows. **Стек:** Express 5.3.0, PDFKit 0.21.0, qrcode 1.5.4, ExcelJS 4.4.0. **Тесты исходного запуска:** pdfjs-dist, jsQR, ExcelJS/`node:test`; **11/11 pass**.  
**Итог исходного запуска:** PDF-счёт на 28 позиций занимает 2 страницы с QR, кириллицей, повтором шапки, итогом и нумерацией; XLSX из двух листов содержит стили, frozen, autoFilter, numFmt, автоширину и живые формулы; HTTP-заголовки inline/attachment и MIME проверены в Chrome DevTools.

## 1. Структура и данные

```text
node-docs-generator/
├── fonts/regular.ttf, bold.ttf     # Liberation Sans Regular/Bold, кириллица
├── data/orders.js                  # массив заказов + STATUS_LABELS, getOrderById, getOrderTotal
├── services/pdfService.js          # createVerificationQr, streamOrderPdf
├── services/excelService.js        # autoFitColumns, createWorkbook, streamOrdersExcel
├── public/index.html, styles.css, app.js, favicon.ico
├── server.js                       # Express-маршруты, MIME и Content-Disposition
├── tests/api.test.js               # 11 тестов
├── docs/screenshots/, samples/, logs/, REPORT.md/.pdf
├── tmp/ игнорируется Git
├── package.json, package-lock.json, .gitignore (node_modules/, tmp/, *.log, .env)
```

В `data/orders.js` четыре заказа разных статусов. Каждый: `id`, `number`, `date`, `customer {name,email,company}`, `status`, `items [{title,qty,price}]`. `qty` и `price` — числовые типы.

| Заказ | Статус | Позиций | Сумма, ₽ |
|---|---|---:|---:|
| INV-2026-001 · Петрова Анна Сергеевна · ООО «Северный ветер» | paid | **28** | **1 648 150,00** |
| INV-2026-002 · Иванов Дмитрий Алексеевич · ИП Иванов Д. А. | new | 4 | 91 150,00 |
| INV-2026-003 · Соколова Мария Викторовна · ООО «Мастерская уюта» | cancelled | 3 | 13 330,00 |
| INV-2026-004 · Кузнецов Алексей Петрович · АНО «Цифровой центр» | paid | 5 | 95 870,00 |
| **Итого** | | **40 позиций / 130 единиц** | **1 848 500,00** |

У всех 28 позиций крупного заказа названия длиной **65–82 символа** (требовалось несколько 60–90): «Ноутбук профессиональный 16-дюймовый с SSD 1 ТБ и 32 ГБ оперативной памяти», «Источник бесперебойного питания на 1500 ВА с линейно-интерактивной стабилизацией» и др. Именно они дают переносы в PDF и высокие строки в Excel.

## 2. PDF — `services/pdfService.js`

`async function streamOrderPdf(order, verifyUrl, res)`.

1. `const qrBuffer = await QRCode.toBuffer(verifyUrl,{type:"png",width:180,margin:1,errorCorrectionLevel:"M"})`. Это Buffer PNG в памяти, без записи файла. `doc.image(qrBuffer,450,y+16,{width:88,height:88})` в светлой карточке правого верхнего угла. Подпись «Проверить заказ». URL формируется в `server.js`: `${req.protocol}://${req.get("host")}/api/orders/${order.id}`. Тест jsQR декодирует Buffer и получает ровно `http://localhost:3000/api/orders/1`.
2. `new PDFDocument({size:"A4",margin:40,bufferPages:true,info:{Title,Author,Subject,Creator}})`.`registerFont("Regular",fonts/regular.ttf)`, `registerFont("Bold",fonts/bold.ttf)` до любого текста. `doc.pipe(res)` — потоково в HTTP-ответ.
3. Тёмная шапка высотой 124 pt содержит подпись «СЧЁТ-НАКЛАДНАЯ», крупно жирно **№ INV-2026-001**, дата `от 08.12.2026`, статус «Оплачен», подпись; QR-карточка. Ниже покупатель (компания Bold, ФИО, email) и светлая плашка «ИТОГО К ОПЛАТЕ».
4. Таблица: 5 колонок с ширинами `[28,242,46,93,106]` = 515 pt. Шапка тёмная скруглённая с белым Bold: «№», «Наименование товара», «Кол-во», «Цена, ₽», «Сумма, ₽». Строки чередуются по цвету фона, тонкие линии снизу; числа выровнены `width` + `align:"right"`, номера по центру, наименование слева.
5. **Динамическая высота:** `doc.font("Regular").fontSize(9.2); const titleHeight=doc.heightOfString(item.title,{width:226,lineGap:1.2}); const rowHeight=Math.max(titleHeight+12,28)`. Перед строкой: `if (y+rowHeight>782){ doc.addPage(); drawContinuationHeading(); y=drawTableHeader(doc,82); }`. `drawTableHeader` возвращает y+29. На второй странице сверху «ПРОДОЛЖЕНИЕ ТАБЛИЦЫ», `Счёт № INV-2026-001`, клиент и **повторная шапка всех пяти колонок**.
6. После последней строки `drawTotals`: линия, «СВОДКА ПО ДОКУМЕНТУ», «Всего позиций: 28», «Единиц товара: 105 · Валюта: RUB» и тёмная карточка с крупным белым **1 648 150,00 ₽**. Если `y+13+102>782`, блок переносится на новую страницу.
7. **Нумерация:** `const {start,count}=doc.bufferedPageRange(); for(...){doc.switchToPage(i); doc.page.margins.bottom=0; …; doc.text(...,{lineBreak:false})}`. Внизу каждой страницы слева `Счёт-накладная INV-2026-001 · node-docs-generator`, по центру **«Страница 1 из 2» / «Страница 2 из 2»**, справа дата. `margins.bottom=0` на время колонтитула обязателен: PDFKit при y ниже поля создаёт пустой лист даже с `lineBreak:false`. После исправления ровно **2 страницы** (до него тест pdfjs обнаружил бы 8 — по три пустых на колонтитул).
8. После `addPageFooters(doc)` вызываются `doc.end()` и `await finished(res)`.

**Обновлённый счёт.** В `docs/samples/invoice-updated.pdf` использованы сине-графитовая палитра и шрифт Liberation Sans в обычном и полужирном начертаниях. Для заголовков и денежных сумм со знаком ₽ используется дополнительный шрифт.

**PDF исходного запуска** `docs/samples/order-INV-2026-001.pdf` — 69 453 байт. `pdfjs-dist`: 2 страницы; стр.1 — позиции 1–13, QR (1 image XObject), «Страница 1 из 2»; стр.2 — позиции 14–28, повтор шапки, итог, «Страница 2 из 2»; каждая >1500 символов. Длинное название первой позиции извлекается целиком. `GET /api/orders/2/pdf?download=1`: 1 страница для 4 позиций, «Страница 1 из 1», `attachment`. `docs/screenshots/01-pdf-multipage.png` — рядом две настоящие страницы, отрендеренные `document_render` (LibreOffice, 150 DPI).

## 3. Excel — `services/excelService.js`

`createWorkbook(orders)` возвращает `ExcelJS.Workbook`; `async streamOrdersExcel(orders,res)` делает `await workbook.xlsx.write(res); res.end()`. `workbook.creator="node-docs-generator"`, `created`, `modified`, `title`, `calcProperties.fullCalcOnLoad=true`.

### Лист 1 «Сводка по заказам»

Колонки A–F: Номер (16), Дата (14), Клиент (29), Статус (11), Позиций (11), Итоговая сумма (18). Строки 2–5 — по заказу: `number`, `Date` (формат `dd.mm.yyyy`), компания+ФИО, статус по-русски, `Number(items.length)`, сумма. F2:F5 — не константы, а формулы **SUMIF** по второму листу, например `=SUMIF('Детализация позиций'!$B$2:$B$41,A2,'Детализация позиций'!$F$2:$F$41)` → 1 648 150 / 91 150 / 13 330 / 95 870. Строка **6** «Итого» с заливкой `FFDDF1A5`, жирная: **D6 `=COUNTA(A2:A5)` → 4** (формат `0 "зак."`), **E6 `=SUM(E2:E5)` → 40**, **F6 `=SUM(F2:F5)` → 1 848 500**. Каждая формула хранится как `{formula:"…", result:число}` — живая формула + корректный cached result. `views:[{state:"frozen",ySplit:1}]`, `autoFilter:"A1:F5"`.

### Лист 2 «Детализация позиций»

A–F: №, Номер заказа, Наименование позиции, Кол-во, Цена ₽, Сумма ₽. Закреплена шапка, `autoFilter:"A1:F41"`. Строки 2–41 — все 40 позиций: `orderNumber` привязывает к заказу; `qty`, `price` — **number**; F{r} = `{formula:"D{r}*E{r}",result:qty*price}`. Например F2 `=D2*E2` → 379 980. Строка **42**: B42 «Итого», **D42 `=COUNTA(B2:B41)` → 40** (`0 "поз."`), E42 = 130 единиц (`0 "ед."`), **F42 `=SUM(F2:F41)` → 1 848 500**. `numFmt` цен/сумм `#,##0.00 "₽"` у каждой ячейки. `F2:F41` и `F42` итог — формат валюты.

### Оформление и автоширина

Оба листа: тёмная шапка `FF12342F`, Arial 10 Bold белый, высота 29; тонкие границы `FFC8D8CD` вокруг всех заполненных ячеек; зебра светлая; итоговая строка жирная на лаймовой заливке с medium-верхней границей. Статусы окрашены (paid зелёный, new синий, cancelled красно-коричневый); цветные ярлычки листов. `autoFitColumns(sheet,{minWidth=10,maxWidth=50,padding=4})` идёт `eachRow/eachCell`, берёт `cell.value`, даты → `00.00.0000`, формулы → cached `result`, для денежного `numFmt` форматирует число `1 648 150,00 ₽`, чтобы ширина учитывала валюту; по максимальной длине строки ставит `min(50, max(10, longest+4))`. Итог: сводка **[16,14,29,11,11,18]**, детализация **[10,16,50,10,16,18]** (колонка названий ограничена 50).

### Проверка книги при исходном запуске

- ExcelJS readback: 2 листа, 6/42 строки, 6 колонок; frozen ySplit=1; фильтры; стили; 40 формул `D*E`; SUM/COUNTA/SUMIF; фильтр `paid` даёт 2 заказа/33 позиции, формулы `A2:A3`,`F2:F3`,`D35=COUNTA(B2:B34)`, итог **1 744 020**.
- `document_recalculate` (LibreOffice) → `docs/samples/orders-report-libreoffice-recalculated.xlsx`; все формулы и итоги пересчитаны (D6→4,E6→40,F6→1848500,D42→40,F42→1848500), стили и ширины на месте. Лог `docs/logs/workbook-check.txt`. `document_render` отрисовал «Сводка по заказам» A1:F6.
- В `workbook.xml` реально присутствует `<calcPr calcId="171027" fullCalcOnLoad="1"/>`.

## 4. Express — `server.js`

`GET /api/orders` → `selectOrders(req.query.status)`: нет/all → все 4; new →1; paid →2; cancelled →1; неизвестно → `[]`. `GET /api/orders/:id` → JSON/404 `ORDER_NOT_FOUND`. `GET /api/orders/:id/pdf`: `Content-Type: application/pdf`, `Content-Disposition: inline; filename="order-INV-2026-001.pdf"` или `attachment` при `download=1`, `Cache-Control:no-store`, `X-Content-Type-Options:nosniff`; вызывает `await streamOrderPdf`. `GET /api/orders/export/xlsx`: сначала проверяет фильтр; пусто → **404 JSON до установки заголовков файла**; иначе `Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`, `Content-Disposition: attachment; filename="orders-report.xlsx"`, chunked-stream через `await streamOrdersExcel`. **Маршрут `/api/orders/export/xlsx` объявлен выше `/api/orders/:id`**, поэтому `export` не воспринимается как id. Заголовки и размеры файлов при исходном запуске: `docs/logs/http-headers.txt`; PDF 69 453 Б, XLSX 12 816 Б (все) / 12 106 Б (paid).

## 5. Веб-интерфейс «Фактура»

Панель заказов (`public/index.html`, `styles.css`, `app.js`) показывает реестр, число заказов и позиций, а также общую сумму. Фильтр по статусу выводит все, новые, оплаченные или отменённые заказы. Запрос `GET /api/orders?status=…` обновляет данные без перезагрузки страницы.

В таблице можно сортировать строки по столбцам и открывать состав заказа. Для каждой строки доступны просмотр счёта в PDF (`inline`) и скачивание (`?download=1`, `attachment`). В Excel выгружаются заказы с выбранным статусом. Например, для оплаченных заказов используется `/api/orders/export/xlsx?status=paid`.

**Исходный запуск в Chrome/Playwright.** 4 заказа, 40 позиций, итог 1 848 500 ₽; фильтр paid→2/33/1 744 020 ₽, cancelled→1, new→1; скачанный через UI `orders-report.xlsx` (12 105 Б для paid) — настоящий XLSX; «Открыть PDF» создал новую вкладку `/api/orders/1/pdf`; ошибок страницы нет. Лог `docs/logs/browser-check.txt`. Скриншот всей страницы: `docs/screenshots/04-web-ui-all.png`.

## 6. Интерфейс и образцы документов

### Обновлённая панель «Фактура»

- `docs/screenshots/05-dashboard.png` — реестр заказов, фильтр и сортировка.
- `docs/screenshots/06-details.png` — состав выбранного заказа.
- `docs/screenshots/07-mobile.png` — панель на узком экране.
- `docs/samples/invoice-updated.pdf` — новый образец счёта.

### Материалы исходного запуска (01–04)

Снимок всей страницы сохранён в `docs/screenshots/04-web-ui-all.png`. Ниже перечислены три обязательные иллюстрации.

1. **`docs/screenshots/01-pdf-multipage.png`** (1906×1405) — две страницы реально сгенерированного `order-INV-2026-001.pdf`, рядом, на тёмном фоне. Видны кириллица, QR в шапке, длинные названия в несколько строк без наложений, «ПРОДОЛЖЕНИЕ ТАБЛИЦЫ» и повторная тёмная шапка на стр.2, итоговый блок 1 648 150,00 ₽, колонтитулы «Страница 1 из 2» и «Страница 2 из 2». Страницы получены `document_render` (LibreOffice, 150 DPI), скомпонованы без изменения содержимого.
2. **`docs/screenshots/02-excel-formulas.png`** (1376×892) — табличный вид книги: строки и стили из пересчитанного XLSX, выделена ячейка **F6** с заливкой и синей рамкой, значение `1 848 500,00 ₽`; в строке формул видно **`=SUM(F2:F5)`**, имя поля `F6`; внизу две вкладки **«Сводка по заказам»** (активна) и **«Детализация позиций»**. В исходной среде не было графического интерфейса Excel или LibreOffice. Изображение показывает визуализацию данных и формул пересчитанной книги. LibreOffice `document_recalculate` пересчитал её, `document_render` отрисовал ячейки, ExcelJS readback подтвердил стили/формулы.
3. **`docs/screenshots/03-web-network-headers.png`** (1600×1000) — настоящий снимок окна headed Chrome (снят средствами ОС): интерфейс «Фактура», открытая вкладка DevTools **Network**, выбран запрос `xlsx /api/orders/export/xlsx`, Status Code **200 OK**, Response headers: **Content-Disposition: attachment; filename="orders-report.xlsx"**, **Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet**, Cache-Control no-store, Transfer-Encoding chunked. Кнопка экспорта на странице была реально нажата, файл `docs/samples/orders-report-ui.xlsx` (12 815 Б) сохранён браузером.

## 7. Ответы на вопросы самопроверки

1. **`bufferPages:true`** удерживает объекты уже созданных страниц в памяти, позволяет после `doc.end()` (до фактического end) вызвать `bufferedPageRange()` и `switchToPage(i)` и дорисовать колонтитулы «Страница X из Y» на каждой. Цена — весь документ (страницы, шрифты, содержимое) остаётся в RAM до конца; для сотен страниц это заметно больше памяти и задержка начала отдачи; тогда отказываются от сквозного «из Y» или делают двухпроходную генерацию/потоки без хранения всех страниц.
2. **Узнать высоту заранее:** `doc.font("Regular").fontSize(9.2); const h = doc.heightOfString(text,{width:colWidth,lineGap:1.2});` — тот же шрифт/размер/ширина/lineGap, что при реальном выводе. `rowHeight=Math.max(h+12,28)`. Перед каждой строкой сравниваем `y+rowHeight` с нижней границей 782 и при необходимости `doc.addPage()` + повтор шапки; текст рисуем с `width`, чтобы он переносился так же.
3. **XLSX vs CSV для пользователей.** XLSX хранит типы (числа/даты), стили, несколько листов, закреплённые шапки, автофильтры, числовые форматы с ₽, переносы, ширину колонок и **живые формулы**. CSV — только плоский текст, зависимый от разделителя/локали/кодировки, без формул и оформления; ломается при запятых/переносах. XLSX предпочтителен для бухгалтерских отчётов, где нужны вычисления и читаемый вид.
4. **JS-сумма vs `{formula:'SUM(...)'}`.** Константа, посчитанная в Node, навсегда застынет: при правке количества/цены в Excel она не изменится. Формула сохраняет логику в книге: Excel/LibreOffice пересчитает её после изменения данных; аудитор видит, откуда итог, можно проверить. В проекте `{formula,result}`: formula живая, result — корректный кэш для просмотрщиков. Формулы SUM, COUNTA, SUMIF, D*E реально присутствуют в XML/readback и пересчитаны LibreOffice.
5. **Почему `workbook.xlsx.write(res)` эффективнее `writeFile`+`res.download()`.** ExcelJS пишет ZIP/XML-поток прямо в сокет: нет временного файла на диске, нет лишнего прохода запись→чтение, меньше задержка и расход диска, некуда утекать временным файлам при ошибках/одновременных запросах; `res.download` дополнительно требует путь и сам читает файл. Потоковый ответ поддерживает backpressure и обрыв. В нашем сервисе временные PDF/XLSX не создаются; артефакты в `docs/samples` — только сохранённые результаты для отчёта/скриншотов.
6. **Заголовки для скачивания XLSX:** `Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet` и `Content-Disposition: attachment; filename="orders-report.xlsx"` (ASCII-имя; для кириллицы — RFC 5987 `filename*=UTF-8''…`). `attachment` заставляет браузер сохранить файл под именем, а не открывать как текст/HTML. Дополнительно `Cache-Control:no-store`, `X-Content-Type-Options:nosniff`.

## 8. Типичные ошибки и как они исключены

Результаты тестов и пересчёта книги в этом разделе относятся к исходному запуску.

- **Кириллица в PDF.** PDFKit встраивает зарегистрированные шрифты. Сейчас это Liberation Sans Regular и Bold. В исходном запуске с Arial библиотека pdfjs успешно извлекла русский текст.
- **Лишние пустые страницы** — в проекте реально проявились при колонтитулах; исправлено `doc.page.margins.bottom=0` на цикл футера + `lineBreak:false`. Тест проверяет ровно 2 страницы и отсутствие пустых; малый заказ — ровно 1.
- **`switchToPage` out of bounds** — `bufferPages:true`; диапазон берём из `bufferedPageRange()`, индексация с `start`, нумерация `index+1`.
- **Формула возвращает 0** — количества/цены записаны числами (`Number`), формулы в нотации Excel `D2*E2`, `SUM(F2:F41)` и диапазоны корректны для отфильтрованных книг. Пересчёт LibreOffice подтвердил 379 980 и итог 1 848 500.
- **Порядок маршрутов** — `/api/orders/export/xlsx` раньше `/:id`; иначе `export` стал бы id. `/api/orders/:id/pdf` имеет дополнительный сегмент и не конфликтует.
- **Неверный Content-Disposition** — имена только ASCII (`order-INV-2026-001.pdf`, `orders-report.xlsx`), тип MIME точный, режимы inline/attachment проверены fetch и Chrome DevTools.
- **Ошибка до заголовков** — для пустого XLSX-фильтра и отсутствующего заказа возвращается JSON 404 до `workbook.write`/`doc.pipe`, без битого файла.

## 9. Ограничения и выводы

- Исходный счёт создан с Arial из Windows. В обновлённом проекте файлы `fonts/regular.ttf` и `fonts/bold.ttf` содержат Liberation Sans. Цвета заголовков и итоговых строк Excel сохранены.
- `docs/screenshots/02-excel-formulas.png` — визуализация, не нативный GUI Excel; прозрачно описано выше. Остальные два снимка — реальные рендеры сгенерированного PDF и реальное окно Chrome. К отчёту приложены сами файлы `docs/samples/*.xlsx`, `*.pdf`, логи пересчёта/HTTP/тестов для независимой проверки.
- При исходном запуске `npm audit --omit=dev` показал moderate-предупреждения транзитивных зависимостей ExcelJS (archiver/glob/minimatch/uuid), не связанных с доверенным формированием книги; приложение не принимает пользовательские архивы. Исходные тесты охватывали формирование документов и обработку ошибок.
- Итог: получены воспроизводимые PDF с кириллицей и QR без временных файлов, Excel с двумя листами и рабочими формулами, корректные HTTP-заголовки и веб-панель для выбора заказов/фильтра.
