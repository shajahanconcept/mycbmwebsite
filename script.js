// Product database: Excel workbook in this GitHub repository.
const EXCEL_URL = "./data/report.xlsx";
const CONTAINER_LIMITS = {
  "20": { pallets: 10, cbm: 29 },
  "40": { pallets: 24, cbm: 56 }
};

const $ = (id) => document.getElementById(id);
const state = { products: [], items: [], mode: "CBM", container: "20" };

const number = (value) => {
  if (typeof value === "number") return value;
  const parsed = Number(String(value ?? "").replace(/,/g, "").trim());
  return Number.isFinite(parsed) ? parsed : 0;
};
const fmt = (value, digits = 2) => new Intl.NumberFormat(undefined, {
  minimumFractionDigits: 0, maximumFractionDigits: digits
}).format(Number.isFinite(value) ? value : 0);
const norm = (value) => String(value ?? "").trim().toLowerCase().replace(/[\s_-]+/g, "");

function setStatus(message, type) {
  const el = $("dbStatus");
  el.textContent = message;
  el.className = `status ${type}`;
}

function getCell(row, name) {
  const wanted = norm(name);
  const key = Object.keys(row).find(k => norm(k) === wanted);
  return key === undefined ? undefined : row[key];
}

async function loadProducts() {
  try {
    if (!window.XLSX) throw new Error("Excel reader library did not load. Check your internet connection and reload.");
    const response = await fetch(`${EXCEL_URL}?v=${Date.now()}`, { cache: "no-store" });
    if (!response.ok) throw new Error(`Could not load ${EXCEL_URL} (HTTP ${response.status}). Check that data/report.xlsx exists in GitHub.`);
    const buffer = await response.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });
    const required = ["Product", "Packaging", "Net Weight", "Gross Weight", "CBM", "Num_of_pallets"];
    if (!rows.length) throw new Error("The first worksheet is empty or has no data rows.");
    const headers = Object.keys(rows[0]);
    const missing = required.filter(name => !headers.some(h => norm(h) === norm(name)));
    if (missing.length) throw new Error(`Missing Excel column(s): ${missing.join(", ")}. Please check the first worksheet headings.`);
    state.products = rows.map((row, index) => ({
      id: index,
      product: String(getCell(row, "Product") ?? "").trim(),
      packaging: String(getCell(row, "Packaging") ?? "").trim(),
      netWeight: number(getCell(row, "Net Weight")),
      grossWeight: number(getCell(row, "Gross Weight")),
      cbm: number(getCell(row, "CBM")),
      unitsPerPallet: number(getCell(row, "Num_of_pallets"))
    })).filter(p => p.product);
    if (!state.products.length) throw new Error("No product names were found in the Product column.");
    const select = $("productSelect");
    select.innerHTML = '<option value="">Choose a product…</option>';
    state.products.forEach(p => {
      const option = document.createElement("option");
      option.value = String(p.id);
      option.textContent = p.product;
      select.appendChild(option);
    });
    select.disabled = false;
    setStatus(`${state.products.length} products loaded`, "ready");
  } catch (error) {
    setStatus("Database unavailable", "error");
    $("productSelect").innerHTML = '<option value="">Could not load products</option>';
    $("inputMessage").textContent = error.message;
    console.error(error);
  }
}

function currentProduct() {
  const id = $("productSelect").value;
  return id === "" ? null : state.products.find(p => p.id === Number(id)) || null;
}
function calculate(product, qty) {
  return {
    netWeight: qty * product.netWeight,
    grossWeight: qty * product.grossWeight,
    pallets: product.unitsPerPallet > 0 ? qty / product.unitsPerPallet : 0,
    cbm: qty * product.cbm
  };
}
function updatePreview() {
  const product = currentProduct();
  const qty = number($("quantityInput").value);
  const valid = product && qty > 0;
  $("addButton").disabled = !valid;
  $("inputMessage").textContent = product && product.unitsPerPallet <= 0
    ? "This product has an invalid Num_of_pallets value (must be greater than zero)." : "";
  const values = valid ? calculate(product, qty) : null;
  $("packagingValue").textContent = product?.packaging || "—";
  $("netValue").textContent = values ? fmt(values.netWeight) : "—";
  $("grossValue").textContent = values ? fmt(values.grossWeight) : "—";
  $("palletValue").textContent = values ? fmt(values.pallets, 3) : "—";
  $("cbmValue").textContent = values ? fmt(values.cbm, 3) : "—";
}

function totals() {
  return state.items.reduce((sum, item) => {
    sum.netWeight += item.netWeight;
    sum.grossWeight += item.grossWeight;
    sum.pallets += item.pallets;
    sum.cbm += item.cbm;
    return sum;
  }, { netWeight: 0, grossWeight: 0, pallets: 0, cbm: 0 });
}
function renderList() {
  const body = $("listBody");
  body.innerHTML = "";
  $("itemCount").textContent = `${state.items.length} ${state.items.length === 1 ? "item" : "items"}`;
  $("exportButton").disabled = state.items.length === 0;
  $("totalsFooter").hidden = state.items.length === 0;
  if (!state.items.length) {
    const tr = document.createElement("tr");
    tr.className = "empty-row";
    const td = document.createElement("td");
    td.colSpan = 8;
    td.textContent = "Your added products will appear here.";
    tr.appendChild(td); body.appendChild(tr);
  } else {
    state.items.forEach((item, index) => {
      const tr = document.createElement("tr");
      const values = [item.product, item.packaging, fmt(item.quantity, 3), fmt(item.netWeight), fmt(item.grossWeight), fmt(item.cbm, 3), fmt(item.pallets, 3)];
      values.forEach((value, i) => {
        const td = document.createElement("td");
        td.textContent = value;
        if (i === 0 || i === 1) td.style.textAlign = "left";
        tr.appendChild(td);
      });
      const action = document.createElement("td");
      const del = document.createElement("button");
      del.type = "button"; del.className = "delete-button"; del.textContent = "Delete";
      del.setAttribute("aria-label", `Delete ${item.product}`);
      del.addEventListener("click", () => { state.items.splice(index, 1); renderList(); });
      action.appendChild(del); tr.appendChild(action); body.appendChild(tr);
    });
  }
  const t = totals();
  $("totalNet").textContent = fmt(t.netWeight);
  $("totalGross").textContent = fmt(t.grossWeight);
  $("totalCbm").textContent = fmt(t.cbm, 3);
  $("totalPallets").textContent = fmt(t.pallets, 3);
  updateCapacity(t);
}
function updateCapacity(t) {
  const limit = CONTAINER_LIMITS[state.container];
  const palletOver = t.pallets >= limit.pallets;
  const cbmOver = t.cbm >= limit.cbm;
  const pCard = $("palletCapacityCard"), cCard = $("cbmCapacityCard");
  pCard.classList.toggle("over", palletOver);
  cCard.classList.toggle("over", cbmOver);
  $("totalPallets").classList.toggle("over", palletOver);
  $("totalCbm").classList.toggle("over", cbmOver);
  $("totalPallets").style.color = palletOver ? "#d3313d" : "";
  $("totalCbm").style.color = cbmOver ? "#d3313d" : "";
  $("palletCapacityText").textContent = `${fmt(t.pallets, 3)} / ${limit.pallets}`;
  $("cbmCapacityText").textContent = `${fmt(t.cbm, 3)} / ${limit.cbm}`;
  $("palletCapacityNote").textContent = `${fmt(Math.max(0, limit.pallets - t.pallets), 3)} pallets remaining`;
  $("cbmCapacityNote").textContent = `${fmt(Math.max(0, limit.cbm - t.cbm), 3)} CBM remaining`;
  $("palletProgress").style.width = `${Math.min(100, t.pallets / limit.pallets * 100)}%`;
  $("cbmProgress").style.width = `${Math.min(100, t.cbm / limit.cbm * 100)}%`;
  const warnings = [];
  if (palletOver) warnings.push(`Pallet capacity reached/exceeded (${fmt(t.pallets, 3)} / ${limit.pallets}).`);
  if (cbmOver) warnings.push(`CBM capacity reached/exceeded (${fmt(t.cbm, 3)} / ${limit.cbm}).`);
  $("capacityWarning").hidden = warnings.length === 0;
  $("capacityWarning").textContent = warnings.join(" ");
}
function addItem() {
  const product = currentProduct(), qty = number($("quantityInput").value);
  if (!product || qty <= 0 || product.unitsPerPallet <= 0) return;
  const result = calculate(product, qty);
  state.items.push({ product: product.product, packaging: product.packaging, quantity: qty, ...result });
  $("quantityInput").value = "";
  updatePreview(); renderList();
  $("inputMessage").textContent = `${product.product} added to your list.`;
}
function exportCsv() {
  if (!state.items.length) return;
  const t = totals();
  const rows = [
    ["Product", "Packaging", "Quantity", "Net Weight", "Gross Weight", "CBM", "Num_of_pallets"],
    ...state.items.map(i => [i.product, i.packaging, i.quantity, i.netWeight, i.grossWeight, i.cbm, i.pallets]),
    ["TOTAL", "", "", t.netWeight, t.grossWeight, t.cbm, t.pallets]
  ];
  const csv = rows.map(row => row.map(value => `"${String(value ?? "").replace(/"/g, '""')}"`).join(",")).join("\r\n");
  const blob = new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = "my-cbm-list.csv"; a.click();
  URL.revokeObjectURL(url);
}
function setMode(mode) {
  state.mode = mode;
  document.querySelectorAll("[data-mode]").forEach(b => b.classList.toggle("active", b.dataset.mode === mode));
  // Mode is a planning selector; the supplied product formulas and totals remain visible in both modes.
}
function setContainer(container) {
  state.container = container;
  document.querySelectorAll("[data-container]").forEach(b => b.classList.toggle("active", b.dataset.container === container));
  renderList();
}

document.addEventListener("DOMContentLoaded", () => {
  document.querySelectorAll("[data-mode]").forEach(b => b.addEventListener("click", () => setMode(b.dataset.mode)));
  document.querySelectorAll("[data-container]").forEach(b => b.addEventListener("click", () => setContainer(b.dataset.container)));
  $("productSelect").addEventListener("change", updatePreview);
  $("quantityInput").addEventListener("input", updatePreview);
  $("addButton").addEventListener("click", addItem);
  $("exportButton").addEventListener("click", exportCsv);
  renderList();
  loadProducts();
});
