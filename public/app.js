"use strict";

(() => {
  const statusFilter = document.getElementById("statusFilter");
  const exportButton = document.getElementById("exportButton");
  const ordersBody = document.getElementById("ordersBody");
  const pageError = document.getElementById("pageError");
  const resultSummary = document.getElementById("resultSummary");
  const statOrders = document.getElementById("statOrders");
  const statPositions = document.getElementById("statPositions");
  const statTotal = document.getElementById("statTotal");

  const STATUS_LABELS = { new: "Новый", paid: "Оплачен", cancelled: "Отменён" };
  const STATUS_FILTER_LABELS = { "": "Все", new: "Новые", paid: "Оплаченные", cancelled: "Отменённые" };
  const money = new Intl.NumberFormat("ru-RU", { maximumFractionDigits: 0 });
  let activeRequest = null;
  let sortKey = "number";
  let direction = 1;
  let currentOrders = [];
  const orderDialog = document.getElementById("orderDialog");
  const sortValues = {
    number: (o) => o.number,
    customer: (o) => o.customer.name,
    status: (o) => STATUS_LABELS[o.status],
    positions: (o) => o.items.length,
    total: orderTotal,
  };
  document.getElementById("info").addEventListener("click", () => document.getElementById("infoDialog").showModal());

  function showDetails(order) {
    document.getElementById("orderTitle").textContent = order.number;
    document.getElementById("buyer").textContent = [order.customer.company, order.customer.name, formatDate(order.date)].filter(Boolean).join(" · ");
    document.getElementById("items").replaceChildren(...order.items.map((item, index) => {
      const row = el("li");
      const desc = el("div");
      desc.append(el("span", "", item.title), el("small", "", `${item.qty} × ${money.format(item.price)} ₽`));
      row.append(el("b", "", String(index + 1)), desc, el("strong", "", money.format(item.qty * item.price) + " ₽"));
      return row;
    }));
    document.getElementById("detailSum").textContent = "Итого " + money.format(orderTotal(order)) + " ₽";
    document.getElementById("detailPdf").href = "/api/orders/" + encodeURIComponent(order.id) + "/pdf";
    orderDialog.showModal();
    orderDialog.scrollTop = 0;
  }

  function sortRows() {
    const value = sortValues[sortKey];
    const sorted = [...currentOrders].sort((a, b) => {
      const x = value(a), y = value(b);
      return direction * (typeof x === "number" ? x - y : x.localeCompare(y, "ru", { numeric: true }));
    });
    ordersBody.replaceChildren(...sorted.map(buildRow));
  }

  document.querySelectorAll("[data-sort]").forEach((button) => {
    button.addEventListener("click", () => {
      direction = sortKey === button.dataset.sort ? -direction : 1;
      sortKey = button.dataset.sort;
      document.querySelectorAll("th[aria-sort]").forEach((th) => th.removeAttribute("aria-sort"));
      button.parentElement.setAttribute("aria-sort", direction === 1 ? "ascending" : "descending");
      if (currentOrders.length) sortRows();
    });
  });

  document.getElementById("mobileSort").addEventListener("change", (event) => {
    const key = event.target.value;
    sortKey = key === "highest" ? "total" : key;
    direction = key === "highest" ? -1 : 1;
    document.querySelectorAll("th[aria-sort]").forEach((th) => th.removeAttribute("aria-sort"));
    document.querySelector("[data-sort=" + sortKey + "]").parentElement.setAttribute("aria-sort", direction === 1 ? "ascending" : "descending");
    if (currentOrders.length) sortRows();
  });

  function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined) node.textContent = text;
    return node;
  }

  function formatDate(isoDate) {
    const [year, month, day] = isoDate.split("-");
    return `${day}.${month}.${year}`;
  }

  function orderTotal(order) {
    return order.items.reduce((sum, item) => sum + Number(item.qty) * Number(item.price), 0);
  }

  function buildRow(order) {
    const row = el("tr");
    row.dataset.orderId = order.id;

    const numberCell = el("td");
    const verifyLink = el("a", "order-number", order.number);
    verifyLink.href = `/api/orders/${encodeURIComponent(order.id)}`;
    verifyLink.target = "_blank";
    verifyLink.rel = "noopener";
    verifyLink.title = "Проверить заказ по ссылке из QR-кода";
    numberCell.append(verifyLink, el("span", "order-date", formatDate(order.date)));

    const customerCell = el("td");
    customerCell.append(
      el("span", "customer-name", order.customer.name),
      el("span", "customer-company", order.customer.company || "—"),
      el("span", "customer-email", order.customer.email),
    );

    const statusCell = el("td");
    statusCell.append(el("span", `status-badge status-${order.status}`, STATUS_LABELS[order.status] || order.status));

    const positionsCell = el("td", "numeric");
    const details = el("button", "positions-count", String(order.items.length));
    details.type = "button";
    details.title = "Открыть состав заказа";
    details.setAttribute("aria-label", `Состав заказа ${order.number}, позиций: ${order.items.length}`);
    details.setAttribute("aria-haspopup", "dialog");
    details.addEventListener("click", () => showDetails(order));
    positionsCell.append(details);
    positionsCell.dataset.label = "Позиций";


    const totalCell = el("td", "numeric");
    totalCell.dataset.label = "Сумма";
    totalCell.append(el("span", "order-total", `${money.format(orderTotal(order))} ₽`));

    const docsCell = el("td");
    const actions = el("div", "doc-actions");
    const openPdf = el("a", "pdf-action pdf-open", "Открыть PDF");
    openPdf.href = `/api/orders/${encodeURIComponent(order.id)}/pdf`;
    openPdf.target = "_blank";
    openPdf.rel = "noopener";
    openPdf.title = "Открыть PDF в новой вкладке (Content-Disposition: inline)";
    const downloadPdf = el("a", "pdf-action pdf-download", "Скачать PDF");
    downloadPdf.href = `/api/orders/${encodeURIComponent(order.id)}/pdf?download=1`;
    downloadPdf.title = "Скачать PDF (Content-Disposition: attachment)";
    actions.append(openPdf, downloadPdf);
    docsCell.append(actions);

    row.append(numberCell, customerCell, statusCell, positionsCell, totalCell, docsCell);
    return row;
  }

  function render(orders, status) {
    currentOrders = orders;
    sortRows();
    const counts = document.getElementById("distribution");
    counts.replaceChildren();
    for (const key of ["paid", "new", "cancelled"]) {
      const n = orders.filter((o) => o.status === key).length;
      if (n) counts.append(el("span", "status-" + key, STATUS_FILTER_LABELS[key] + " " + n));
    }
    const units = orders.reduce((all, order) => all + order.items.reduce((acc, item) => acc + item.qty, 0), 0);
    document.getElementById("units").textContent = String(units);
    document.getElementById("selection").textContent = status ? STATUS_FILTER_LABELS[status] : "Все статусы";
    if (orders.length === 0) {
      const row = el("tr", "empty-row");
      const cell = el("td", "", "Заказов с таким статусом нет. Выберите другой фильтр — экспорт вернёт 404.");
      cell.colSpan = 6;
      row.append(cell);
      ordersBody.append(row);
    }
    const positions = orders.reduce((sum, order) => sum + order.items.length, 0);
    const total = orders.reduce((sum, order) => sum + orderTotal(order), 0);
    statOrders.textContent = String(orders.length);
    statPositions.textContent = String(positions);
    statTotal.textContent = `${money.format(total)} ₽`;
    resultSummary.textContent = `Показано заказов: ${orders.length} · позиций: ${positions} · сумма: ${money.format(total)} ₽ · фильтр: ${STATUS_FILTER_LABELS[status] || status || "Все"}`;

    const query = status ? `?status=${encodeURIComponent(status)}` : "";
    if (orders.length) exportButton.href = `/api/orders/export/xlsx${query}`;
    exportButton.classList.toggle("disabled", orders.length === 0);
    exportButton.setAttribute("aria-disabled", String(orders.length === 0));
    exportButton.tabIndex = orders.length === 0 ? -1 : 0;
  }

  async function loadOrders() {
    const status = statusFilter.value;
    if (activeRequest) activeRequest.abort();
    activeRequest = new AbortController();
    pageError.hidden = true;
    currentOrders = [];
    exportButton.classList.add("disabled");
    exportButton.setAttribute("aria-disabled", "true");
    exportButton.removeAttribute("href");
    exportButton.tabIndex = -1;
    for (const node of [statOrders, statTotal, statPositions, resultSummary, document.getElementById("units"), document.getElementById("selection")]) {
      node.textContent = "—";
    }
    document.getElementById("distribution").replaceChildren();
    ordersBody.replaceChildren();
    const loadingRow = el("tr", "loading-row");
    const loadingCell = el("td");
    loadingCell.colSpan = 6;
    loadingCell.append(el("span", "spinner"), " Загружаем заказы…");
    loadingRow.append(loadingCell);
    ordersBody.append(loadingRow);
    try {
      const query = status ? `?status=${encodeURIComponent(status)}` : "";
      const response = await fetch(`/api/orders${query}`, {
        headers: { Accept: "application/json" },
        signal: activeRequest.signal,
        cache: "no-store",
      });
      if (!response.ok) throw new Error(`Сервер вернул HTTP ${response.status}`);
      const orders = await response.json();
      render(orders, status);
    } catch (error) {
      if (error.name === "AbortError") return;
      console.error("Не удалось загрузить список заказов:", error);
      ordersBody.replaceChildren();
      const row = el("tr", "empty-row");
      const cell = el("td", "", "Не удалось получить данные. Проверьте соединение с сервером и обновите страницу.");
      cell.colSpan = 6;
      row.append(cell);
      ordersBody.append(row);
      pageError.textContent = `Ошибка загрузки: ${error.message}`;
      pageError.hidden = false;
    }
  }

  statusFilter.addEventListener("change", loadOrders);
  exportButton.addEventListener("click", (event) => {
    if (exportButton.classList.contains("disabled")) event.preventDefault();
  });
  loadOrders();
})();

