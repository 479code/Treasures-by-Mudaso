/*
 * Treasures by Mudaso — business module (v70)
 * Cost prices, profit, profit progress, best categories, expenses and stock value.
 * Loads after app.js and extends it.
 */
const expensesStorageKey = 'treasures-expenses';
const stockBaseStorageKey = 'treasures-stock-base';
const profitTargetKey = 'treasures-profit-target';
const biPeriodKey = 'treasures-bi-period';
const expenseCategories = ['Transport', 'Packaging', 'Rent', 'Salaries', 'Utilities', 'Marketing', 'Bank charges', 'Other'];
const biPeriods = [['week', 'This week'], ['month', 'This month'], ['30d', '30 days'], ['year', 'This year'], ['all', 'All time']];
let expenses = readJson(expensesStorageKey, []);
let stockBases = readJson(stockBaseStorageKey, {});
let biPeriod = localStorage.getItem(biPeriodKey) || 'month';
let ownerSyncedThisSession = false;

function readJson(key, fallback) { try { return JSON.parse(localStorage.getItem(key) || 'null') ?? fallback; } catch (e) { return fallback; } }
function parseJson(value, fallback) { try { return JSON.parse(value || 'null') ?? fallback; } catch (e) { return fallback; } }
function esc(value) { return String(value ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function saveExpenses() { localStorage.setItem(expensesStorageKey, JSON.stringify(expenses)); }
function saveStockBases() { localStorage.setItem(stockBaseStorageKey, JSON.stringify(stockBases)); }
function dayKey(value) { const d = new Date(value); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function isoOrEmpty(value) { if (!value) return ''; const d = new Date(value); return isNaN(d) ? '' : d.toISOString(); }
function pct(part, whole) { return whole ? Math.round(part / whole * 100) : 0; }
function shortMoney(value) { const n = Number(value) || 0; const a = Math.abs(n); const s = n < 0 ? '−' : ''; if (a >= 1e6) return `${s}₦${(a / 1e6).toFixed(a >= 1e7 ? 0 : 1)}m`; if (a >= 1e3) return `${s}₦${Math.round(a / 1e3)}k`; return `${s}₦${a}`; }

/* ---------- Cost prices on products and packages (owner only, never shown to customers) ---------- */

const productRecordBase = productRecord;
productRecord = function (item) {
  const record = productRecordBase(item);
  record['Cost price (₦)'] = Number(item.costPrice || 0);
  if (stockBases[item.id] !== undefined) record.__stockBase = stockBases[item.id];
  stockBases[item.id] = Number(item.stock || 0);
  saveStockBases();
  return record;
};

const packageRecordBase = packageRecord;
packageRecord = function (item) { return { ...packageRecordBase(item), 'Cost price (₦)': Number(item.costPrice || 0) }; };

const addProductBase = addProductV2;
addProductV2 = function (index) {
  const item = Number.isInteger(index) ? products[index] : null;
  return addProductBase(index).replace('<label class="toggle"><input name="onSale"', `<label>Cost price (₦) <span>(what you pay per unit — customers never see this)</span><input name="costPrice" type="number" min="0" value="${Number(item?.costPrice) || ''}" placeholder="0"/></label><label class="toggle"><input name="onSale"`);
};

const createPackageBase = createPackage;
createPackage = function (index) {
  const item = Number.isInteger(index) ? featuredPackages[index] : null;
  return createPackageBase(index).replace('<label>Short label', `<label>Cost price (₦) <span>(your total cost to put one package together)</span><input name="costPrice" type="number" min="0" value="${Number(item?.costPrice) || ''}" placeholder="0"/></label><label>Short label`);
};

/* ---------- Owner data from the Sheet ---------- */

function onOwnerData(data) {
  const byId = (rows, key) => new Map((rows || []).map(row => [String(row[key]), row]));
  const productRows = byId(data.products, 'Product ID');
  products.forEach(item => {
    const row = productRows.get(String(item.id));
    if (!row) return;
    item.costPrice = Number(row['Cost price (₦)'] || 0);
    item.stock = Number(row.Stock || 0);
    stockBases[item.id] = item.stock;
  });
  saveProducts(); saveStockBases();
  const packageRows = byId(data.packages, 'Package ID');
  featuredPackages.forEach(item => {
    const row = packageRows.get(String(item.id));
    if (!row) return;
    item.costPrice = Number(row['Cost price (₦)'] || 0);
    item.available = String(row.Available).toLowerCase() !== 'false';
    item.installments = Number(row['Pay small small payments'] || 0);
  });
  savePackages();
  const orderRows = byId(data.orders, 'Order ID');
  const ownerList = ownerOrderList();
  ownerList.forEach(item => {
    const row = orderRows.get(String(item.id));
    if (!row) return;
    item.subtotal = Number(row['Subtotal (₦)'] || 0);
    item.cost = row['Cost (₦)'] === '' || row['Cost (₦)'] == null ? null : Number(row['Cost (₦)']);
    item.lines = parseJson(row.Lines, []);
    item.createdAt = isoOrEmpty(row['Created at']) || item.createdAt;
    item.paidAt = isoOrEmpty(row['Paid at']) || (item.status !== 'Awaiting payment' ? item.createdAt : '');
  });
  setOwnerOrders(ownerList);
  if (Array.isArray(data.expenses)) {
    expenses = data.expenses.filter(row => row['Expense ID'] && String(row.Deleted).toLowerCase() !== 'true').map(row => ({ id: String(row['Expense ID']), date: row.Date ? dayKey(row.Date) : dayKey(Date.now()), category: row.Category || 'Other', description: String(row.Description || ''), amount: Number(row['Amount (₦)'] || 0) }));
    saveExpenses();
  }
}

/* ---------- Money maths ---------- */

const isPaidOrder = order => order.status !== 'Awaiting payment';
const orderDate = order => new Date(order.paidAt || order.createdAt || 0);
const expenseDate = expense => new Date(`${expense.date}T12:00:00`);
const inRange = (date, start, end) => (!start || date >= start) && date <= end;

function catalogueCost(item) {
  if (!item) return 0;
  if (Number(item.costPrice)) return Number(item.costPrice);
  return (item.components || []).reduce((sum, c) => sum + Number(c.quantity || 0) * Number(products.find(p => p.id === c.productId)?.costPrice || 0), 0);
}

function orderLines(order) {
  if (Array.isArray(order.lines) && order.lines.length) return order.lines.map(line => ({ ...line, qty: Number(line.qty || 0), price: Number(line.price || 0), cost: Number(line.cost || 0) }));
  return String(order.items || '').split(', ').filter(Boolean).map(part => {
    const match = part.match(/^(\d+)\s*×\s*(.+)$/);
    const qty = match ? Number(match[1]) : 1;
    const name = (match ? match[2] : part).trim();
    const product = products.find(p => p.name === name);
    const pack = featuredPackages.find(p => p.name === name);
    const price = product ? salePrice(product) : pack ? Number(String(pack.price).replace(/[^0-9]/g, '')) : 0;
    return { name, qty, price, cost: catalogueCost(product || pack), category: product ? product.category : pack ? 'Packages' : 'Other' };
  });
}

function orderMoney(order) {
  const lines = orderLines(order);
  const lineRevenue = lines.reduce((sum, line) => sum + line.qty * line.price, 0);
  const revenue = Number(order.subtotal) || lineRevenue || Math.max(0, Number(order.total || 0) - Number(order.dispatchFee || 0));
  const lineCost = lines.reduce((sum, line) => sum + line.qty * line.cost, 0);
  const cost = order.cost != null && Number(order.cost) > 0 ? Number(order.cost) : lineCost;
  return { lines, revenue, cost, profit: revenue - cost, fee: Number(order.dispatchFee || 0), missingCost: lines.some(line => !line.cost) };
}

function periodBounds(key, now = new Date()) {
  const today = new Date(now); today.setHours(0, 0, 0, 0);
  let start = null;
  if (key === 'week') { start = new Date(today); start.setDate(today.getDate() - (today.getDay() + 6) % 7); }
  if (key === 'month') start = new Date(today.getFullYear(), today.getMonth(), 1);
  if (key === '30d') { start = new Date(today); start.setDate(today.getDate() - 29); }
  if (key === 'year') start = new Date(today.getFullYear(), 0, 1);
  const end = new Date(now);
  if (!start) return { start, end, prevStart: null, prevEnd: null };
  const span = end - start;
  return { start, end, prevStart: new Date(start.getTime() - span - 1), prevEnd: new Date(start.getTime() - 1) };
}

function summarise(start, end) {
  const paid = orders.filter(isPaidOrder).filter(order => inRange(orderDate(order), start, end));
  const categories = {}, items = {}, customers = {}, days = {};
  let revenue = 0, cost = 0, fees = 0, missingCost = 0;
  paid.forEach(order => {
    const m = orderMoney(order);
    revenue += m.revenue; cost += m.cost; fees += m.fee; if (m.missingCost) missingCost++;
    m.lines.forEach(line => {
      const c = categories[line.category] || (categories[line.category] = { revenue: 0, profit: 0, units: 0 });
      c.revenue += line.qty * line.price; c.profit += line.qty * (line.price - line.cost); c.units += line.qty;
      const i = items[line.name] || (items[line.name] = { revenue: 0, profit: 0, units: 0, category: line.category });
      i.revenue += line.qty * line.price; i.profit += line.qty * (line.price - line.cost); i.units += line.qty;
    });
    const key = String(order.phone || '').replace(/\D/g, '') || order.name;
    const c = customers[key] || (customers[key] = { name: order.name, revenue: 0, orders: 0 });
    c.revenue += m.revenue; c.orders += 1;
    const d = order.deliveryDay || 'Wednesday';
    days[d] = (days[d] || 0) + m.revenue;
  });
  const spent = expenses.filter(e => inRange(expenseDate(e), start, end)).reduce((sum, e) => sum + Number(e.amount || 0), 0);
  const gross = revenue - cost;
  return { paid, revenue, cost, gross, fees, expenses: spent, net: gross - spent, margin: pct(gross, revenue), aov: paid.length ? Math.round(revenue / paid.length) : 0, missingCost, categories, items, customers, days };
}

function progressSeries(start, end) {
  let from = start;
  if (!from) {
    const dates = orders.filter(isPaidOrder).map(orderDate).concat(expenses.map(expenseDate)).filter(d => !isNaN(d));
    from = dates.length ? new Date(Math.min(...dates)) : new Date(end);
  }
  const monthly = (end - from) > 62 * 864e5;
  const buckets = [];
  const cursor = monthly ? new Date(from.getFullYear(), from.getMonth(), 1) : new Date(from.getFullYear(), from.getMonth(), from.getDate());
  while (cursor <= end && buckets.length < 400) {
    const next = monthly ? new Date(cursor.getFullYear(), cursor.getMonth() + 1, 1) : new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate() + 1);
    buckets.push({ start: new Date(cursor), end: new Date(next - 1), label: cursor.toLocaleDateString('en-GB', monthly ? { month: 'short', year: '2-digit' } : { day: 'numeric', month: 'short' }), value: 0 });
    cursor.setTime(next.getTime());
  }
  const place = (date, amount) => { const b = buckets.find(x => date >= x.start && date <= x.end); if (b) b.value += amount; };
  orders.filter(isPaidOrder).forEach(order => place(orderDate(order), orderMoney(order).profit));
  expenses.forEach(e => place(expenseDate(e), -Number(e.amount || 0)));
  return { buckets, monthly };
}

/* ---------- Views ---------- */

function progressChart(series) {
  const points = series.buckets;
  if (!points.length) return '';
  const W = 640, H = 220, L = 10, R = 10, T = 22, B = 30;
  let running = 0;
  const cumulative = points.map(p => (running += p.value));
  const values = [...points.map(p => p.value), ...cumulative, 0];
  const max = Math.max(...values), min = Math.min(...values), span = (max - min) || 1;
  const y = v => T + (max - v) / span * (H - T - B);
  const step = (W - L - R) / points.length;
  const cx = i => L + i * step + step / 2;
  const barWidth = Math.max(2, Math.min(24, step * 0.62));
  const bars = points.map((p, i) => { const y0 = y(0), y1 = y(p.value); return `<rect x="${(cx(i) - barWidth / 2).toFixed(1)}" y="${Math.min(y0, y1).toFixed(1)}" width="${barWidth.toFixed(1)}" height="${Math.max(1, Math.abs(y1 - y0)).toFixed(1)}" rx="2" class="${p.value < 0 ? 'bi-bar-neg' : 'bi-bar'}"><title>${esc(p.label)}: ${money(Math.round(p.value))}</title></rect>`; }).join('');
  const line = cumulative.map((v, i) => `${cx(i).toFixed(1)},${y(v).toFixed(1)}`).join(' ');
  const area = `M${cx(0).toFixed(1)},${y(0).toFixed(1)} L${line.replace(/ /g, ' L')} L${cx(points.length - 1).toFixed(1)},${y(0).toFixed(1)} Z`;
  const last = points.length - 1;
  const labelIdx = [...new Set([0, Math.floor(last / 2), last])];
  const labels = labelIdx.map(i => `<text x="${cx(i).toFixed(1)}" y="${H - 9}" text-anchor="${i === 0 ? 'start' : i === last ? 'end' : 'middle'}">${esc(points[i].label)}</text>`).join('');
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Profit per ${series.monthly ? 'month' : 'day'} and running total"><line x1="${L}" x2="${W - R}" y1="${y(0).toFixed(1)}" y2="${y(0).toFixed(1)}" class="bi-zero"/>${bars}<path d="${area}" class="bi-area"/><polyline points="${line}" class="bi-line"/><circle cx="${cx(last).toFixed(1)}" cy="${y(cumulative[last]).toFixed(1)}" r="4.5" class="bi-dot"/><text x="${W - R}" y="14" text-anchor="end" class="bi-chart-total">${esc(shortMoney(cumulative[last]))} running total</text>${labels}</svg>`;
}

function delta(current, previous) {
  if (previous === null || previous === undefined) return '';
  if (!previous) return current ? '<small class="bi-delta up">New this period</small>' : '';
  const change = Math.round((current - previous) / Math.abs(previous) * 100);
  return `<small class="bi-delta ${change >= 0 ? 'up' : 'down'}">${change >= 0 ? '▲' : '▼'} ${Math.abs(change)}% vs previous</small>`;
}

function rankRows(entries, valueKey, total, formatter, sub) {
  if (!entries.length) return '<div class="empty-catalogue"><b>Nothing to rank yet.</b><span>This fills in as paid orders come in.</span></div>';
  const top = Math.max(...entries.map(([, v]) => Math.abs(v[valueKey]))) || 1;
  return entries.map(([name, v], index) => `<article class="bi-rank"><div class="bi-rank-head"><b>${index + 1}. ${esc(name)}</b><strong class="${v[valueKey] < 0 ? 'neg' : ''}">${formatter(v[valueKey])}</strong></div><div class="bi-track"><i style="width:${Math.max(3, Math.abs(v[valueKey]) / top * 100)}%"></i></div><small>${sub(v, total)}</small></article>`).join('');
}

function targetCard() {
  const target = Number(localStorage.getItem(profitTargetKey) || 0);
  const now = new Date();
  const b = periodBounds('month', now);
  const s = summarise(b.start, b.end);
  const daysInMonth = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
  const projected = Math.round(s.net / Math.max(1, now.getDate()) * daysInMonth);
  const form = `<form id="profit-target-form" class="bi-target-form"><input name="target" type="number" min="0" step="1000" value="${target || ''}" placeholder="Monthly profit goal (₦)" aria-label="Monthly profit goal"/><button class="button secondary" type="submit">${target ? 'Update goal' : 'Set goal'}</button></form>`;
  if (!target) return `<section class="bi-card"><div class="bi-card-head"><b>Monthly profit goal</b><span>${now.toLocaleDateString('en-GB', { month: 'long' })}</span></div><p class="bi-note">Set a goal to track progress and see if this month is on pace.</p>${form}</section>`;
  const done = Math.max(0, Math.min(100, pct(s.net, target)));
  const onPace = projected >= target;
  return `<section class="bi-card"><div class="bi-card-head"><b>Monthly profit goal</b><span>${now.toLocaleDateString('en-GB', { month: 'long' })}</span></div><div class="bi-goal"><strong class="${s.net < 0 ? 'neg' : ''}">${money(s.net)}</strong><span>of ${money(target)}</span></div><div class="bi-track big"><i style="width:${done}%"></i></div><p class="bi-note ${onPace ? 'good' : 'warn'}">${done}% reached · on pace for ${money(projected)} by month end${onPace ? ' — ahead of goal.' : ` — ${money(target - projected)} short at this pace.`}</p>${form}</section>`;
}

function businessReports() {
  const b = periodBounds(biPeriod);
  const s = summarise(b.start, b.end);
  const prev = b.start ? summarise(b.prevStart, b.prevEnd) : null;
  const periodLabel = biPeriods.find(([k]) => k === biPeriod)?.[1] || 'This month';
  const chips = `<div class="bi-periods" role="tablist">${biPeriods.map(([k, label]) => `<button data-bi-period="${k}" class="${k === biPeriod ? 'active' : ''}" role="tab" aria-selected="${k === biPeriod}">${label}</button>`).join('')}</div>`;
  const hero = `<section class="bi-hero"><span>Net profit · ${periodLabel.toLowerCase()}</span><b class="${s.net < 0 ? 'neg-light' : ''}">${money(s.net)}</b>${delta(s.net, prev?.net)}<div class="bi-hero-split"><div><small>Sales</small><strong>${money(s.revenue)}</strong></div><div><small>Gross profit</small><strong>${money(s.gross)}</strong></div><div><small>Margin</small><strong>${s.margin}%</strong></div></div></section>`;
  const kpis = `<div class="bi-kpis">
    <article class="bi-kpi"><span>Paid orders</span><b>${s.paid.length}</b>${delta(s.paid.length, prev?.paid.length)}</article>
    <article class="bi-kpi"><span>Average order</span><b>${money(s.aov)}</b>${delta(s.aov, prev?.aov)}</article>
    <article class="bi-kpi"><span>Cost of goods</span><b>${money(s.cost)}</b><small>${pct(s.cost, s.revenue)}% of sales</small></article>
    <article class="bi-kpi"><span>Expenses</span><b>${money(s.expenses)}</b><small>${pct(s.expenses, s.revenue)}% of sales</small></article>
  </div>`;
  const costWarning = s.missingCost ? `<div class="report-callout attention"><b>${s.missingCost} paid order${s.missingCost === 1 ? ' has' : 's have'} items without a cost price</b><span>Profit is overstated until you add cost prices in Catalogue › Edit.</span></div>` : '';
  const series = progressSeries(b.start, b.end);
  const chart = `<section class="bi-card"><div class="bi-card-head"><b>Profit progress</b><span>per ${series.monthly ? 'month' : 'day'} · after expenses</span></div><div class="bi-chart">${progressChart(series)}</div><div class="bi-legend"><span><i class="bar"></i>Profit that ${series.monthly ? 'month' : 'day'}</span><span><i class="line"></i>Running total</span></div></section>`;
  const categories = Object.entries(s.categories).sort((a, b2) => b2[1].profit - a[1].profit);
  const bestCategory = categories[0];
  const categoryCard = `<section class="bi-card"><div class="bi-card-head"><b>Best categories</b><span>by profit</span></div>${bestCategory ? `<p class="bi-note good">${esc(bestCategory[0])} leads with ${money(Math.round(bestCategory[1].profit))} profit — ${pct(bestCategory[1].revenue, s.revenue)}% of sales.</p>` : ''}${rankRows(categories, 'profit', s.revenue, v => money(Math.round(v)), v => `${money(Math.round(v.revenue))} sales · ${pct(v.profit, v.revenue)}% margin · ${v.units} unit${v.units === 1 ? '' : 's'}`)}</section>`;
  const byProfit = Object.entries(s.items).sort((a, b2) => b2[1].profit - a[1].profit).slice(0, 5);
  const byUnits = Object.entries(s.items).sort((a, b2) => b2[1].units - a[1].units).slice(0, 5);
  const productsCard = `<section class="bi-card"><div class="bi-card-head"><b>Most profitable products</b><span>top 5</span></div>${rankRows(byProfit, 'profit', s.revenue, v => money(Math.round(v)), v => `${esc(v.category)} · ${v.units} sold · ${pct(v.profit, v.revenue)}% margin`)}</section><section class="bi-card"><div class="bi-card-head"><b>Best sellers</b><span>by units</span></div>${rankRows(byUnits, 'units', 0, v => `${v} sold`, v => `${money(Math.round(v.revenue))} sales · ${money(Math.round(v.profit))} profit`)}</section>`;
  const topCustomers = Object.values(s.customers).sort((a, b2) => b2.revenue - a.revenue).slice(0, 3);
  const allCustomerOrders = {};
  orders.filter(isPaidOrder).forEach(o => { const k = String(o.phone || '').replace(/\D/g, '') || o.name; allCustomerOrders[k] = (allCustomerOrders[k] || 0) + 1; });
  const buyers = Object.keys(allCustomerOrders).length;
  const repeat = Object.values(allCustomerOrders).filter(n => n > 1).length;
  const customersCard = `<section class="bi-card"><div class="bi-card-head"><b>Customers</b><span>${Object.keys(s.customers).length} bought this period</span></div><div class="bi-mini-grid"><div><small>Repeat rate</small><strong>${pct(repeat, buyers)}%</strong></div><div><small>Repeat buyers</small><strong>${repeat} of ${buyers}</strong></div></div>${topCustomers.length ? topCustomers.map((c, i) => `<div class="bi-line-item"><span>${i + 1}. ${esc(c.name)}</span><b>${money(Math.round(c.revenue))}</b><small>${c.orders} order${c.orders === 1 ? '' : 's'}</small></div>`).join('') : '<p class="bi-note">Top customers appear once orders are paid.</p>'}</section>`;
  const active = products.filter(p => p.available !== false);
  const retail = active.reduce((sum, p) => sum + Number(p.stock || 0) * salePrice(p), 0);
  const costValue = active.reduce((sum, p) => sum + Number(p.stock || 0) * Number(p.costPrice || 0), 0);
  const noCost = active.filter(p => !Number(p.costPrice));
  const lowMargin = active.filter(p => Number(p.costPrice)).map(p => ({ p, m: pct(salePrice(p) - Number(p.costPrice), salePrice(p)) })).sort((a, b2) => a.m - b2.m).slice(0, 3);
  const stockCard = `<section class="bi-card"><div class="bi-card-head"><b>Stock & pricing health</b><span>${active.length} active product${active.length === 1 ? '' : 's'}</span></div><div class="bi-mini-grid three"><div><small>Stock at cost</small><strong>${shortMoney(costValue)}</strong></div><div><small>Stock at price</small><strong>${shortMoney(retail)}</strong></div><div><small>Profit in stock</small><strong>${shortMoney(retail - costValue)}</strong></div></div>${noCost.length ? `<p class="bi-note warn">${noCost.length} product${noCost.length === 1 ? ' has' : 's have'} no cost price: ${noCost.slice(0, 4).map(p => esc(p.name)).join(', ')}${noCost.length > 4 ? '…' : ''}</p>` : '<p class="bi-note good">Every active product has a cost price.</p>'}${lowMargin.map(({ p, m }) => `<div class="bi-line-item"><span>${esc(p.name)}</span><b class="${m < 15 ? 'neg' : ''}">${m}% margin</b><small>${money(salePrice(p))} price · ${money(Number(p.costPrice))} cost</small></div>`).join('')}</section>`;
  const awaiting = orders.filter(o => o.status === 'Awaiting payment');
  const toCollect = awaiting.reduce((sum, o) => sum + Number(o.balance ?? o.total ?? 0), 0);
  const plans = awaiting.filter(o => Number(o.installments || 0) > 1);
  const cashCard = `<section class="bi-card"><div class="bi-card-head"><b>Money to collect</b><span>right now</span></div><div class="bi-mini-grid three"><div><small>Unpaid orders</small><strong>${awaiting.length}</strong></div><div><small>To collect</small><strong>${shortMoney(toCollect)}</strong></div><div><small>Pay small small</small><strong>${plans.length} plan${plans.length === 1 ? '' : 's'}</strong></div></div><div class="bi-line-item"><span>Dispatch fees collected (${periodLabel.toLowerCase()})</span><b>${money(s.fees)}</b><small>Passed to dispatch — not counted as profit</small></div>${['Monday', 'Wednesday', 'Friday'].map(d => `<div class="bi-line-item"><span>${d} deliveries</span><b>${money(Math.round(s.days[d] || 0))}</b><small>${pct(s.days[d] || 0, s.revenue)}% of sales</small></div>`).join('')}</section>`;
  const periodExpenses = expenses.filter(e => inRange(expenseDate(e), b.start, b.end)).sort((a, b2) => b2.date.localeCompare(a.date));
  const byType = {};
  periodExpenses.forEach(e => { byType[e.category] = (byType[e.category] || 0) + Number(e.amount || 0); });
  const expenseCard = `<section class="bi-card" id="bi-expenses"><div class="bi-card-head"><b>Expenses</b><span>${money(s.expenses)} · ${periodLabel.toLowerCase()}</span></div>${Object.keys(byType).length ? `<div class="bi-chips">${Object.entries(byType).sort((a, b2) => b2[1] - a[1]).map(([k, v]) => `<span>${esc(k)} <b>${shortMoney(v)}</b></span>`).join('')}</div>` : ''}<form id="expense-form" class="form-card bi-expense-form"><div class="form-row"><label>Amount (₦)<input required name="amount" type="number" min="1" placeholder="0"/></label><label>Date<input required name="date" type="date" value="${dayKey(Date.now())}"/></label></div><label>Type<select required name="category">${expenseCategories.map(c => `<option>${c}</option>`).join('')}</select></label><label>Note <span>(optional)</span><input name="description" maxlength="120" placeholder="e.g. Fuel for Friday deliveries"/></label><button class="button" type="submit">Add expense</button></form><p class="bi-note">Record running costs here. Don't add stock purchases — those are already counted through cost prices.</p><div class="bi-expense-list">${periodExpenses.length ? periodExpenses.slice(0, 12).map(e => `<article><div><b>${esc(e.category)}${e.description ? ` · ${esc(e.description)}` : ''}</b><span>${new Date(`${e.date}T12:00:00`).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' })}</span></div><strong>${money(e.amount)}</strong><button class="text-action archive" data-delete-expense="${esc(e.id)}" aria-label="Delete expense">Delete</button></article>`).join('') : '<div class="empty-catalogue"><b>No expenses recorded for this period.</b><span>Add transport, packaging, rent and other running costs.</span></div>'}</div></section>`;
  return `<section class="screen owner-screen reports-screen bi-screen">${ownerHeader('Business reports', 'Profit, progress and what is selling.')}${chips}${hero}${costWarning}${kpis}${targetCard()}${chart}${categoryCard}${productsCard}${customersCard}${stockCard}${cashCard}${expenseCard}</section>${ownerNav('reports')}`;
}
reportsV2 = businessReports;

/* ---------- Owner navigation, overview and More ---------- */

ownerNav = function (active) {
  const current = { 'owner-customers': 'owner-more', staff: 'owner-more', 'business-settings': 'owner-more' }[active] || active;
  return `<nav class="owner-nav" aria-label="Owner navigation">${[['owner-overview', 'Overview', 'home'], ['owner-orders', 'Orders', 'receipt'], ['owner-catalogue', 'Catalogue', 'box'], ['reports', 'Reports', 'chart'], ['owner-more', 'More', 'more']].map(([id, label, image]) => `<button class="${current === id ? 'active' : ''}" data-page="${id}">${icon(image)}<span>${label}</span></button>`).join('')}</nav>`;
};

const ownerOverviewBase = ownerOverview;
ownerOverview = function () {
  const b = periodBounds('month');
  const s = summarise(b.start, b.end);
  const today = summarise(new Date(new Date().setHours(0, 0, 0, 0)), new Date());
  const card = `<button class="bi-overview" data-page="reports"><div><span>Profit this month</span><b class="${s.net < 0 ? 'neg' : ''}">${money(s.net)}</b><small>${money(s.revenue)} sales · ${s.margin}% margin · today ${money(today.gross)} gross</small></div><i>›</i></button>`;
  return ownerOverviewBase().replace('<div class="section-head"><h2>Needs attention</h2>', `${card}<div class="section-head"><h2>Needs attention</h2>`);
};

const ownerMoreBusinessBase = ownerMoreV2;
ownerMoreV2 = function () {
  const extra = `<button data-page="owner-customers"><span>${icon('users')}</span><div><b>Customers</b><small>Everyone who has ordered</small></div><i>›</i></button><button data-bi-expenses><span>${icon('receipt')}</span><div><b>Expenses</b><small>Transport, packaging, rent and more</small></div><i>›</i></button>`;
  const setup = `<details class="sheet-setup"><summary>How to connect</summary><ol><li>In your Google Sheet open <b>Treasures › Show owner key</b>.</li><li>Paste the key above and tap <b>Save owner key</b>.</li><li>Tap <b>Load latest from Sheet</b>.</li></ol><p>The web-app link is set once in <b>config.js</b> by whoever manages the website.</p></details>`;
  return ownerMoreBusinessBase().replace('<div class="settings-list">', `<div class="settings-list">${extra}`).replace(/<details class="sheet-setup">[\s\S]*?<\/details>/, setup);
};

/* ---------- Events ---------- */

document.addEventListener('click', event => {
  const period = event.target.closest('[data-bi-period]');
  if (period) { event.preventDefault(); event.stopImmediatePropagation(); biPeriod = period.dataset.biPeriod; localStorage.setItem(biPeriodKey, biPeriod); render('reports'); return; }
  if (event.target.closest('[data-bi-expenses]')) { event.preventDefault(); event.stopImmediatePropagation(); render('reports'); requestAnimationFrame(() => document.getElementById('bi-expenses')?.scrollIntoView({ behavior: 'smooth', block: 'start' })); return; }
  const remove = event.target.closest('[data-delete-expense]');
  if (remove) {
    event.preventDefault(); event.stopImmediatePropagation();
    const expense = expenses.find(e => e.id === remove.dataset.deleteExpense);
    if (!expense || !window.confirm(`Delete this ${expense.category.toLowerCase()} expense of ${money(expense.amount)}?`)) return;
    expenses = expenses.filter(e => e.id !== expense.id); saveExpenses();
    syncToSheet('Expenses', { ...expenseRecord(expense), 'Deleted': true });
    showToast('Expense deleted.'); render('reports');
  }
}, true);

function expenseRecord(e) { return { 'Expense ID': e.id, 'Date': e.date, 'Category': e.category, 'Description': e.description || '', 'Amount (₦)': Number(e.amount || 0), 'Deleted': false, 'Updated at': new Date().toISOString() }; }

document.addEventListener('submit', event => {
  if (event.target.id === 'expense-form') {
    event.preventDefault(); event.stopImmediatePropagation();
    const f = event.target.elements;
    const expense = { id: `EXP-${Date.now()}`, date: f.date.value || dayKey(Date.now()), category: f.category.value, description: clean(f.description.value), amount: Math.max(0, Number(f.amount.value || 0)) };
    if (!expense.amount) { showToast('Enter the amount spent.'); return; }
    expenses.unshift(expense); saveExpenses(); syncToSheet('Expenses', expenseRecord(expense));
    showToast(`${expense.category} expense of ${money(expense.amount)} added.`);
    render('reports'); requestAnimationFrame(() => document.getElementById('bi-expenses')?.scrollIntoView({ block: 'start' }));
    return;
  }
  if (event.target.id === 'profit-target-form') {
    event.preventDefault(); event.stopImmediatePropagation();
    const target = Math.max(0, Number(event.target.elements.target.value || 0));
    if (target) localStorage.setItem(profitTargetKey, String(target)); else localStorage.removeItem(profitTargetKey);
    showToast(target ? `Monthly goal set to ${money(target)}.` : 'Monthly goal removed.');
    render('reports');
  }
}, true);

/* ---------- Keep the owner device in step with the Sheet ---------- */

const renderWithOwnerSync = render;
render = function (page) {
  const output = renderWithOwnerSync(page);
  if (ownerUnlocked && !ownerSyncedThisSession && sheetsEndpoint && sheetOwnerKey && location.hash === '#owner') {
    ownerSyncedThisSession = true;
    setTimeout(() => loadFromSheetSecure(), 0);
  }
  return output;
};
if (location.hash === '#owner' && ownerUnlocked) render('owner-overview');

/* ---------- Connection safety & device reset ---------- */

// Catch the most common mistake: pasting the Sheet link instead of the Apps Script /exec link.
window.addEventListener('submit', event => {
  if (event.target.id !== 'sheet-connection-form') return;
  const value = String(event.target.elements.endpoint?.value || '').trim();
  if (/^https:\/\/script\.google\.com\/.+\/exec$/.test(value)) return;
  event.preventDefault(); event.stopImmediatePropagation();
  showToast(value.includes('docs.google.com') ? 'That is the Sheet link. Paste the Apps Script Web app link that ends in /exec.' : 'Paste the Apps Script Web app link that ends in /exec.');
}, true);

// Only offer demo items on a device with no live Sheet.
ownerCatalogueV3 = function () {
  const testCount = products.filter(item => item.testItem || String(item.id || '').startsWith('TEST-')).length;
  if (!testCount) return ownerCatalogueV2();
  return ownerCatalogueV2().replace('<div class="quick-actions">', `<div class="test-catalogue-note"><b>Demo items on this device</b><span>${testCount} test products are still stored here.</span><button data-clear-test-catalogue>Remove test items</button></div><div class="quick-actions">`);
};

const ownerMoreWithReset = ownerMoreV2;
ownerMoreV2 = function () {
  const reset = `<button class="owner-lock bi-reset" data-reset-device>Clear data on this device</button>`;
  return ownerMoreWithReset().replace('<button class="owner-lock" data-owner-lock>', `${reset}<button class="owner-lock" data-owner-lock>`);
};

document.addEventListener('click', event => {
  if (!event.target.closest('[data-reset-device]')) return;
  event.preventDefault(); event.stopImmediatePropagation();
  if (!window.confirm('Clear all orders, products and settings stored on this device? Your Google Sheet is not touched. Your PIN and owner key are kept.')) return;
  const keep = ['treasures-owner-pin', 'treasures-sheets-owner-key', 'treasures-data-source'];
  Object.keys(localStorage).filter(key => key.startsWith('treasures-') && !keep.includes(key)).forEach(key => localStorage.removeItem(key));
  location.reload();
}, true);

/* ---------- Product & package photos → Cloudinary ---------- */

const cloudinaryConfig = (window.TREASURES_CONFIG || {}).cloudinary || {};
const cloudinaryReady = Boolean(cloudinaryConfig.cloudName && cloudinaryConfig.uploadPreset);

function deliveryUrl(url) {
  // Serve a resized, auto-format (WebP/AVIF) copy to customers.
  return String(url || '').replace('/image/upload/', '/image/upload/f_auto,q_auto,c_limit,w_1200/');
}

async function photoBlob(file) {
  const photo = await optimisePhoto(file);
  const bytes = Uint8Array.from(atob(photo.base64), c => c.charCodeAt(0));
  return new Blob([bytes], { type: photo.mimeType || 'image/jpeg' });
}

async function uploadToCloudinary(file, subfolder) {
  if (!cloudinaryReady) throw new Error('Photo storage is not set up in config.js.');
  if (!String(file.type || '').startsWith('image/')) throw new Error('Please choose an image file.');
  const body = new FormData();
  body.append('file', await photoBlob(file), (file.name || 'photo').replace(/\.[^.]+$/, '') + '.jpg');
  body.append('upload_preset', cloudinaryConfig.uploadPreset);
  body.append('folder', `${cloudinaryConfig.folder || 'treasures'}/${subfolder}`);
  const response = await fetch(`https://api.cloudinary.com/v1_1/${encodeURIComponent(cloudinaryConfig.cloudName)}/image/upload`, { method: 'POST', body });
  const data = await response.json().catch(() => ({}));
  if (!response.ok || !data.secure_url) {
    const reason = data?.error?.message || `upload failed (${response.status})`;
    throw new Error(/preset/i.test(reason) ? `Cloudinary upload preset "${cloudinaryConfig.uploadPreset}" is missing or not unsigned.` : reason);
  }
  return deliveryUrl(data.secure_url);
}

// Products: the existing save flow calls uploadProductImage(file).
uploadProductImage = file => uploadToCloudinary(file, 'products');

// Packages: upload the chosen photo first, then let the normal save run with the new link.
window.addEventListener('submit', async event => {
  const form = event.target;
  if (form.id !== 'package-form') return;
  const input = form.querySelector('input[name="photoUpload"]');
  const file = input?.files?.[0];
  if (!file || form.dataset.photoUploaded === 'true') return;
  event.preventDefault(); event.stopImmediatePropagation();
  const button = form.querySelector('[type="submit"]');
  if (button) button.disabled = true;
  showToast('Uploading package photo…');
  try {
    form.dataset.existingImage = await uploadToCloudinary(file, 'packages');
    form.dataset.photoUploaded = 'true';
    input.replaceWith(Object.assign(input.cloneNode(), { value: '' })); // fresh, empty file field
    if (button) button.disabled = false;
    form.requestSubmit();
  } catch (error) {
    if (button) button.disabled = false;
    showToast(`Photo upload failed: ${error.message || 'please try again'}`);
  }
}, true);

/* ---------- Custom product categories ---------- */

const defaultCategories = ['Pantry', 'Rice & grains', 'Fresh essentials', 'Home & décor', 'Fragrances', 'Bags & accessories', 'Gift items'];
const NEW_CATEGORY = '__new__';

function allCategories() {
  const seen = new Map();
  [...defaultCategories, ...products.map(p => p.category)].forEach(name => {
    const label = String(name || '').trim();
    if (label && !seen.has(label.toLowerCase())) seen.set(label.toLowerCase(), label);
  });
  return [...seen.values()];
}

const addProductWithCategories = addProductV2;
addProductV2 = function (index) {
  const item = Number.isInteger(index) ? products[index] : null;
  const options = allCategories().map(name => `<option ${item?.category === name ? 'selected' : ''}>${esc(name)}</option>`).join('');
  return addProductWithCategories(index).replace(
    /<select required name="category">[\s\S]*?<\/select><\/label>/,
    `<select required name="category" data-category-select><option value="">Choose a category</option>${options}<option value="${NEW_CATEGORY}">＋ Add new category…</option></select></label><label class="new-category-field" hidden>New category name<input name="newCategory" maxlength="40" placeholder="e.g. Kitchen utensils" autocomplete="off"/></label>`
  );
};

document.addEventListener('change', event => {
  const select = event.target.closest('[data-category-select]');
  if (!select) return;
  const field = select.form.querySelector('.new-category-field');
  const input = field.querySelector('input');
  const adding = select.value === NEW_CATEGORY;
  field.hidden = !adding;
  input.required = adding;
  if (adding) input.focus();
});

// Runs before the product save: turns "Add new category" into the typed name.
window.addEventListener('submit', event => {
  const form = event.target;
  if (form.id !== 'product-form') return;
  const select = form.querySelector('[data-category-select]');
  if (!select || select.value !== NEW_CATEGORY) return;
  const typed = clean(form.querySelector('input[name="newCategory"]').value).replace(/\s+/g, ' ').slice(0, 40);
  if (!typed) { event.preventDefault(); event.stopImmediatePropagation(); showToast('Type a name for the new category.'); return; }
  const existing = allCategories().find(name => name.toLowerCase() === typed.toLowerCase());
  const name = existing || typed.charAt(0).toUpperCase() + typed.slice(1);
  select.add(new Option(name, name, true, true));
  select.value = name;
  if (!existing) showToast(`New category "${name}" added.`);
}, true);

/* ---------- Protected Google Sheets connection panel ---------- */
// The link, owner key and "Clear data" stay hidden until the owner re-enters the PIN.

let connectionUnlocked = false;
let connectionRelockTimer = null;
const configEndpoint = String((window.TREASURES_CONFIG || {}).endpoint || '').trim();

function lockConnection() {
  connectionUnlocked = false;
  clearTimeout(connectionRelockTimer);
}

function connectionPanel() {
  const connected = Boolean(sheetsEndpoint);
  const keySaved = Boolean(sheetOwnerKey);
  const status = connected && keySaved
    ? '<div class="conn-status ok"><b>✓ Connected to your Google Sheet</b><span>Products, orders and settings sync automatically.</span></div>'
    : `<div class="conn-status warn"><b>${connected ? 'Owner key needed' : 'Not connected'}</b><span>${connected ? 'Unlock the settings below and paste your owner key (Sheet: Treasures › Show owner key).' : 'Unlock the settings below to connect.'}</span></div>`;
  const actions = `<div class="conn-actions">${operationsSheetUrl ? `<a class="button secondary" href="${esc(operationsSheetUrl)}" target="_blank" rel="noreferrer">Open your sheet</a>` : ''}${connected ? '<button class="button secondary" data-sync-sheet>Load latest from Sheet</button>' : ''}</div>`;
  if (!connectionUnlocked) {
    return `<div class="sheet-connection conn-locked">${status}${actions}<form id="connection-pin-form" class="conn-unlock"><span>🔒 Connection settings are locked</span><div><input name="pin" type="password" inputmode="numeric" autocomplete="off" placeholder="Enter PIN to change" aria-label="Owner PIN"/><button class="button secondary" type="submit">Unlock</button></div></form></div>`;
  }
  const link = configEndpoint
    ? `<div class="conn-field"><small>Web-app link (set in config.js — change it in the website code)</small><code>${esc(configEndpoint.replace(/(\/s\/.{10}).+(.{6}\/exec)$/, '$1…$2'))}</code></div>`
    : `<form id="sheet-connection-form" class="conn-field"><small>Web-app link (ends in /exec)</small><div><input name="endpoint" type="url" value="${esc(sheetsEndpoint)}" placeholder="https://script.google.com/macros/s/.../exec"/><button class="button" type="submit">Save link</button></div></form>`;
  const key = `<form id="owner-sheet-key-form" class="conn-field"><small>Owner key ${keySaved ? '(saved on this device — paste a new one only to replace it)' : '(Sheet: Treasures › Show owner key)'}</small><div><input name="ownerKey" type="password" value="" placeholder="${keySaved ? '•••••••• saved' : 'Paste owner key'}" autocomplete="off"/><button class="button" type="submit">${keySaved ? 'Replace key' : 'Save key'}</button></div></form>`;
  return `<div class="sheet-connection conn-open">${status}${actions}<div class="conn-settings"><div class="conn-settings-head"><b>🔓 Connection settings</b><button class="link" data-lock-connection>Lock</button></div>${link}${key}<button class="owner-lock bi-reset" data-reset-device>Clear data on this device</button><p class="bi-note">Locks again automatically after 3 minutes.</p></div></div>`;
}

const ownerMoreProtectedBase = ownerMoreV2;
ownerMoreV2 = function () {
  return ownerMoreProtectedBase().replace(/<div class="sheet-connection">[\s\S]*?(?=<button class="owner-lock" data-owner-lock>)/, connectionPanel());
};

// PIN check (same PIN as the owner workspace).
window.addEventListener('submit', async event => {
  if (event.target.id !== 'connection-pin-form') return;
  event.preventDefault(); event.stopImmediatePropagation();
  const pin = String(event.target.elements.pin.value || '').trim();
  const stored = localStorage.getItem(ownerPinKey);
  const ok = stored && (stored === await hashPin(pin) || stored === pin);
  if (!ok) { showToast('That PIN is not correct.'); event.target.elements.pin.value = ''; return; }
  connectionUnlocked = true;
  clearTimeout(connectionRelockTimer);
  connectionRelockTimer = setTimeout(() => { lockConnection(); if (document.querySelector('.conn-open')) render('owner-more'); }, 3 * 60 * 1000);
  render('owner-more');
}, true);

// Never save an empty owner key by accident; re-lock after a change.
window.addEventListener('submit', event => {
  if (event.target.id !== 'owner-sheet-key-form') return;
  const value = String(event.target.elements.ownerKey.value || '').trim();
  if (!connectionUnlocked) { event.preventDefault(); event.stopImmediatePropagation(); showToast('Unlock connection settings first.'); return; }
  if (!value) { event.preventDefault(); event.stopImmediatePropagation(); showToast('Paste the owner key first. The saved key was not changed.'); return; }
  if (!/^tbm-[a-z0-9]{8,}$/i.test(value) && !window.confirm('This does not look like a Treasures owner key (they start with "tbm-"). Save it anyway?')) { event.preventDefault(); event.stopImmediatePropagation(); return; }
  event.preventDefault(); event.stopImmediatePropagation();
  sheetOwnerKey = value;
  localStorage.setItem(sheetOwnerKeyStorageKey, sheetOwnerKey);
  showToast('Owner key saved on this device.');
  lockConnection();
  render('owner-more');
  if (sheetsEndpoint) loadFromSheetSecure();
}, true);

// Link and "Clear data" only work while unlocked.
window.addEventListener('submit', event => {
  if (event.target.id === 'sheet-connection-form' && !connectionUnlocked) { event.preventDefault(); event.stopImmediatePropagation(); showToast('Unlock connection settings first.'); }
}, true);
window.addEventListener('click', event => {
  if (event.target.closest('[data-lock-connection]')) { event.preventDefault(); event.stopImmediatePropagation(); lockConnection(); render('owner-more'); return; }
  if (event.target.closest('[data-reset-device]') && !connectionUnlocked) { event.preventDefault(); event.stopImmediatePropagation(); showToast('Unlock connection settings first.'); }
}, true);

// Leaving the More page, or locking the workspace, locks the settings again.
const renderWithConnectionLock = render;
render = function (page) {
  const target = page || (location.hash === '#owner' ? 'owner-overview' : 'home');
  if (connectionUnlocked && target !== 'owner-more') lockConnection();
  return renderWithConnectionLock(page);
};

/* ---------- Customer accounts (phone + password) ----------
 * Optional: guests can still check out. Logged-in customers get their details
 * filled in and see every order on their account from any phone.
 */
const accountStorageKey = 'treasures-account';
let accountSession = readJson(accountStorageKey, null);
let accountMode = 'login';
let accountBusy = false;
let resetState = { phone: '', email: '', sentAt: 0 };

function saveAccountSession() {
  try { accountSession ? localStorage.setItem(accountStorageKey, JSON.stringify(accountSession)) : localStorage.removeItem(accountStorageKey); } catch (e) {}
}
const ownerContext = () => ownerUnlocked || location.hash === '#owner';
const accountFirstName = () => String(accountSession?.account?.name || '').split(' ')[0];
const deviceOrderIds = () => customerOrderList().map(o => o.id).filter(id => /^TBM-/.test(String(id)));

function mapAccountOrder(o) {
  return { ...o, name: accountSession?.account?.name || '', phone: accountSession?.account?.phone || '', address: '', type: { 'Awaiting payment': 'payment', 'Packing': 'packing', 'Out for delivery': 'delivery' }[o.status] || '' };
}

function applyAccount(res) {
  accountSession = { token: res.token, account: res.account };
  saveAccountSession();
  customerProfile = { ...customerProfile, name: res.account.name, phone: res.account.phone, address: res.account.address || customerProfile.address || '', day: res.account.deliveryDay || customerProfile.day || 'Wednesday' };
  saveCustomerProfile();
  setCustomerOrders((res.orders || []).map(mapAccountOrder));
}

function clearAccount() {
  accountSession = null;
  saveAccountSession();
  setCustomerOrders([]);
  customerProfile = { name: '', phone: '', address: '', day: 'Wednesday' };
  saveCustomerProfile();
}

async function accountCall(body) {
  try {
    const res = await postPublic(body);
    if (res && res.loggedOut) { clearAccount(); showToast('Please log in again.'); render('account'); }
    return res || { ok: false, error: 'No response from the shop.' };
  } catch (e) {
    return { ok: false, error: 'Could not reach the shop. Check your connection and try again.' };
  }
}

// Orders placed while logged in are saved to the account.
const postPublicWithAccount = postPublic;
postPublic = function (body) {
  return postPublicWithAccount(body && body.action === 'createOrder' && accountSession ? { ...body, token: accountSession.token } : body);
};

function accountIcon() {
  return '<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="8" r="3.6"/><path d="M4.5 20a7.5 7.5 0 0 1 15 0"/></svg>';
}

const customerHeaderWithAccount = customerHeader;
customerHeader = function (back) {
  const view = customerHeaderWithAccount(back);
  if (back) return view;
  const label = accountSession ? `Your account (${esc(accountFirstName())})` : 'Log in or create an account';
  return view.replace('<button class="bag-button"', `<button class="round-button account-button ${accountSession ? 'signed-in' : ''}" data-page="account" aria-label="${label}">${accountIcon()}</button><button class="bag-button"`);
};

function supportLink(text) {
  return businessRules.whatsApp ? `<a class="support-link" target="_blank" rel="noreferrer" href="https://wa.me/${String(businessRules.whatsApp).replace(/\D/g, '')}?text=${encodeURIComponent(text)}">` : '';
}

function forgotWhatsApp(phone) {
  return supportLink(`Hello Treasures by Mudaso, I forgot my account password. My account phone number is ${phone || '(please add)'}.`);
}

function accountRecovery() {
  const phone = esc(resetState.phone || customerProfile.phone || '');
  const back = '<p class="account-guest"><button class="link" data-account-mode="login">‹ Back to log in</button></p>';
  if (accountMode === 'forgot') {
    return `<section class="screen account-screen">${customerHeader('home')}<div class="eyebrow">My account</div><h1>Forgot your password?</h1><p class="muted">Enter the phone number you signed up with. We'll email a 6-digit code to the email saved on your account.</p>
    <form id="account-forgot-form" class="form-card"><label>Phone number<input required name="phone" value="${phone}" inputmode="tel" autocomplete="tel" placeholder="The number you signed up with"/></label><button class="button" type="submit">Email me a code</button></form>${back}</section>${customerNav('account')}`;
  }
  if (accountMode === 'no-email') {
    const wa = forgotWhatsApp(resetState.phone);
    return `<section class="screen account-screen">${customerHeader('home')}<div class="eyebrow">My account</div><h1>No email on this account</h1><p class="muted">This account doesn't have an email address yet, so we can't send a code. Message us and we'll reset it for you.</p>
    ${wa ? `${wa.replace('class="support-link"', 'class="button reset-wa"')}Message us on WhatsApp</a>` : '<p class="muted">Please contact the shop to reset your password.</p>'}
    <p class="account-guest">After you log in, add your email under <b>My details</b> so you can reset it yourself next time.</p>${back}</section>${customerNav('account')}`;
  }
  // accountMode === 'reset'
  const wait = Math.max(0, 60 - Math.floor((Date.now() - resetState.sentAt) / 1000));
  return `<section class="screen account-screen">${customerHeader('home')}<div class="eyebrow">My account</div><h1>Check your email</h1><p class="muted">We sent a 6-digit code to <b>${esc(resetState.email)}</b>. It works for 15 minutes. Check your spam folder if you can't see it.</p>
  <form id="account-reset-form" class="form-card"><label>6-digit code<input required name="code" class="reset-code" inputmode="numeric" autocomplete="one-time-code" maxlength="6" pattern="[0-9]{6}" placeholder="••••••"/></label><label>New password<input required name="newPassword" type="password" minlength="6" autocomplete="new-password" placeholder="At least 6 characters"/></label><label>Confirm new password<input required name="confirm" type="password" minlength="6" autocomplete="new-password"/></label><button class="button" type="submit">Set new password</button><small class="delivery-help">You'll be logged in here and logged out on other devices.</small></form>
  <p class="account-guest">Didn't get it? <button class="link" data-reset-resend ${wait ? `disabled data-wait="${wait}"` : ''}>${wait ? `Send again in ${wait}s` : 'Send a new code'}</button>${businessRules.whatsApp ? ` · ${forgotWhatsApp(resetState.phone)}Message us</a>` : ''}</p>${back}</section>${customerNav('account')}`;
}

function accountLoggedOut() {
  if (['forgot', 'reset', 'no-email'].includes(accountMode)) return accountRecovery();
  const register = accountMode === 'register';
  const phone = esc(customerProfile.phone || '');
  const name = esc(customerProfile.name || '');
  const forgot = '<button type="button" class="link forgot-link" data-account-mode="forgot">Forgot your password?</button>';
  const form = register
    ? `<form id="account-register-form" class="form-card"><label>Full name<input required name="name" value="${name}" autocomplete="name" placeholder="Your name"/></label><label>Phone number<input required name="phone" value="${phone}" inputmode="tel" autocomplete="tel" placeholder="e.g. 0803 123 4567"/></label><label>Email <span>(optional)</span><input name="email" type="email" autocomplete="email" placeholder="you@example.com"/><small class="delivery-help">Lets you reset your password yourself if you forget it.</small></label><label>Password<input required name="password" type="password" minlength="6" autocomplete="new-password" placeholder="At least 6 characters"/></label><label>Confirm password<input required name="confirm" type="password" minlength="6" autocomplete="new-password"/></label><label>Delivery address <span>(optional)</span><textarea name="address" placeholder="House number, street, area and city">${esc(customerProfile.address || '')}</textarea></label><button class="button" type="submit">Create account</button></form>`
    : `<form id="account-login-form" class="form-card"><label>Phone number<input required name="phone" value="${phone}" inputmode="tel" autocomplete="tel" placeholder="The number you signed up with"/></label><label>Password<input required name="password" type="password" autocomplete="current-password"/></label><button class="button" type="submit">Log in</button>${forgot}</form>`;
  return `<section class="screen account-screen">${customerHeader('home')}<div class="eyebrow">My account</div><h1>${register ? 'Create your account' : 'Welcome back'}</h1><p class="muted">Save your delivery details and see all your orders on any phone.</p><div class="account-tabs" role="tablist"><button role="tab" aria-selected="${!register}" class="${register ? '' : 'active'}" data-account-mode="login">Log in</button><button role="tab" aria-selected="${register}" class="${register ? 'active' : ''}" data-account-mode="register">Create account</button></div>${form}<p class="account-guest">No account? You can still <button class="link" data-page="shop">shop as a guest</button>.</p></section>${customerNav('account')}`;
}

function accountLoggedIn() {
  const a = accountSession.account;
  const list = orders.length
    ? orders.map(o => `<button class="account-order" data-track-order="${esc(o.id)}"><div><b>${esc(o.id)}</b><span>${esc(o.items)}</span><small>${o.createdAt ? new Date(o.createdAt).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' }) + ' · ' : ''}${esc(o.deliveryDay || 'Wednesday')} delivery</small></div><div><em class="status ${o.type || ''}">${esc(o.status)}</em><strong>${money(o.total || 0)}</strong></div></button>`).join('')
    : '<div class="empty-catalogue"><b>No orders on your account yet.</b><span>Orders you place while logged in appear here.</span></div>';
  const days = ['Monday', 'Wednesday', 'Friday'].map(d => `<option ${a.deliveryDay === d ? 'selected' : ''}>${d}</option>`).join('');
  return `<section class="screen account-screen">${customerHeader('home')}<div class="eyebrow">My account</div><h1>Hi ${esc(accountFirstName() || 'there')}.</h1><p class="muted">Signed in with ${esc(a.phone)}.</p>${a.email ? '' : '<button class="account-nudge email-nudge" data-focus-email><b>Add your email</b><span>So you can reset your password yourself if you ever forget it.</span></button>'}
  <div class="section-head"><h2>My orders</h2><span class="queue-count">${orders.length} order${orders.length === 1 ? '' : 's'}</span></div><div class="account-orders">${list}</div>
  <form id="account-claim-form" class="account-claim"><small>Ordered before you had an account? Add it with its order number.</small><div><input name="orderId" required placeholder="e.g. TBM-12345678ABC" autocapitalize="characters"/><button class="button secondary" type="submit">Add order</button></div></form>
  <div class="section-head"><h2>My details</h2></div><form id="account-profile-form" class="form-card"><label>Full name<input required name="name" value="${esc(a.name)}" autocomplete="name"/></label><label>Phone number<input value="${esc(a.phone)}" readonly aria-readonly="true"/><small class="delivery-help">Your phone number is your login, so it can't be changed here.</small></label><label>Email <span>(for password resets)</span><input name="email" type="email" autocomplete="email" value="${esc(a.email || '')}" placeholder="you@example.com"/></label><label>Delivery address<textarea name="address" placeholder="House number, street, area and city">${esc(a.address)}</textarea></label><label>Usual delivery day<select name="deliveryDay"><option value="">No preference</option>${days}</select></label><button class="button" type="submit">Save details</button></form>
  <details class="account-password"><summary>Change password</summary><form id="account-password-form" class="form-card"><label>Current password<input required name="currentPassword" type="password" autocomplete="current-password"/></label><label>New password<input required name="newPassword" type="password" minlength="6" autocomplete="new-password" placeholder="At least 6 characters"/></label><button class="button secondary" type="submit">Change password</button><small class="delivery-help">You'll stay logged in here and be logged out everywhere else.</small></form></details>
  <button class="owner-lock" data-account-logout>Log out</button></section>${customerNav('account')}`;
}

function accountPage() { return accountSession ? accountLoggedIn() : accountLoggedOut(); }

const renderWithAccounts = render;
render = function (page) {
  if (page === 'account') {
    renderedAppPage = 'account';
    document.querySelector('#app').innerHTML = accountPage();
    if (location.hash) history.replaceState(null, '', location.pathname + location.search);
    return;
  }
  return renderWithAccounts(page);
};

// Checkout: logged-in customers order under their account phone.
const checkoutWithAccount = checkout;
checkout = function () {
  const view = checkoutWithAccount();
  if (accountSession) {
    return view.replace('<label>Phone number<input required name="phone"', '<label>Phone number<input required readonly name="phone"')
      .replace('<form id="checkout-form"', `<p class="account-nudge signed"><span>Ordering as <b>${esc(accountSession.account.name)}</b> — saved to your account.</span></p><form id="checkout-form"`);
  }
  return view.replace('<form id="checkout-form"', '<p class="account-nudge"><span>Have an account?</span> <button class="link" type="button" data-page="account">Log in</button> <span>or continue as a guest.</span></p><form id="checkout-form"');
};

// After a guest order: offer an account so the order can be seen anywhere.
const confirmationWithAccount = confirmation;
confirmation = function () {
  const view = confirmationWithAccount();
  if (accountSession) return view;
  return view.replace('<button class="button" data-page="orders">Track my order</button>', '<div class="account-nudge confirm"><b>Create a free account</b><span>See this order and future orders on any phone, and skip typing your details next time.</span><button class="button secondary" data-account-signup>Create account</button></div><button class="button" data-page="orders">Track my order</button>');
};

const customerOrdersWithAccount = customerOrders;
customerOrders = function () {
  const view = customerOrdersWithAccount();
  if (!accountSession) return view.replace('</section>', '<p class="account-guest">Have an account? <button class="link" data-page="account">Log in</button> to see all your orders.</p></section>');
  return view.replace('No orders on this device yet.', 'No orders on your account yet.').replace('Your placed orders will appear here.', 'Orders you place while logged in appear here.');
};

function setBusy(form, busy) {
  accountBusy = busy;
  const button = form?.querySelector('[type="submit"]');
  if (button) { button.disabled = busy; if (busy) button.dataset.label = button.textContent, button.textContent = 'Please wait…'; else if (button.dataset.label) button.textContent = button.dataset.label; }
}

document.addEventListener('click', event => {
  const mode = event.target.closest('[data-account-mode]');
  if (mode) {
    const typed = document.querySelector('#account-login-form [name="phone"]')?.value.trim();
    if (mode.dataset.accountMode === 'forgot' && typed) resetState.phone = typed;
    accountMode = mode.dataset.accountMode; render('account'); return;
  }
  if (event.target.closest('[data-account-signup]')) {
    const order = orders.find(o => o.id === selectedOrderId);
    if (order) customerProfile = { ...customerProfile, name: order.name || customerProfile.name, phone: order.phone || customerProfile.phone, address: order.address || customerProfile.address };
    accountMode = 'register'; render('account'); return;
  }
  if (event.target.closest('[data-account-logout]')) {
    const token = accountSession?.token;
    clearAccount();
    if (token) postPublic({ action: 'logout', token }).catch(() => {});
    accountMode = 'login';
    showToast('You are logged out.');
    render('account');
  }
});

async function requestResetCode(phone) {
  const res = await accountCall({ action: 'requestPasswordReset', phone });
  resetState.phone = phone;
  if (!res.ok) {
    showToast(res.error || 'Something went wrong. Please try again.');
    if (res.emailFailed) { accountMode = 'no-email'; render('account'); }
    return false;
  }
  if (res.noEmail) { accountMode = 'no-email'; render('account'); return false; }
  resetState = { phone, email: res.email, sentAt: Date.now() };
  accountMode = 'reset';
  render('account');
  showToast('Code sent. Check your email.');
  return true;
}

// Count down the "send again" link on the reset screen.
setInterval(() => {
  const link = document.querySelector('[data-reset-resend][data-wait]');
  if (!link) return;
  const wait = Number(link.dataset.wait) - 1;
  if (wait <= 0) { link.disabled = false; link.removeAttribute('data-wait'); link.textContent = 'Send a new code'; }
  else { link.dataset.wait = wait; link.textContent = `Send again in ${wait}s`; }
}, 1000);

document.addEventListener('click', async event => {
  const resend = event.target.closest('[data-reset-resend]');
  if (resend && !resend.disabled && !accountBusy) {
    accountBusy = true; resend.disabled = true;
    await requestResetCode(resetState.phone);
    accountBusy = false;
    return;
  }
  if (event.target.closest('[data-focus-email]')) {
    const input = document.querySelector('#account-profile-form [name="email"]');
    if (input) { input.scrollIntoView({ behavior: 'smooth', block: 'center' }); input.focus(); }
  }
});

document.addEventListener('submit', async event => {
  const form = event.target;
  const id = form.id;
  if (!['account-login-form', 'account-register-form', 'account-profile-form', 'account-password-form', 'account-claim-form', 'account-forgot-form', 'account-reset-form'].includes(id)) return;
  event.preventDefault(); event.stopImmediatePropagation();
  if (accountBusy) return;
  const f = form.elements;
  const phoneDigits = value => String(value || '').replace(/\D/g, '');
  const emailOk = value => !value.trim() || /^[^\s@<>]+@[^\s@<>]+\.[a-z]{2,}$/i.test(value.trim());
  if (id === 'account-forgot-form') {
    if (phoneDigits(f.phone.value).length < 10) { showToast('Enter the phone number you signed up with.'); return; }
    setBusy(form, true);
    await requestResetCode(f.phone.value.trim());
    setBusy(form, false);
    return;
  }
  let body;
  if (id === 'account-reset-form') {
    if (f.code.value.replace(/\D/g, '').length !== 6) { showToast('Enter the 6-digit code from your email.'); return; }
    if (f.newPassword.value.length < 6) { showToast('Use a new password of at least 6 characters.'); return; }
    if (f.newPassword.value !== f.confirm.value) { showToast('The passwords do not match.'); return; }
    body = { action: 'resetPassword', phone: resetState.phone, code: f.code.value, newPassword: f.newPassword.value, claimOrders: deviceOrderIds() };
  } else if (id === 'account-login-form') {
    if (phoneDigits(f.phone.value).length < 10) { showToast('Enter the phone number you signed up with.'); return; }
    body = { action: 'login', phone: f.phone.value.trim(), password: f.password.value, claimOrders: deviceOrderIds() };
  } else if (id === 'account-register-form') {
    if (phoneDigits(f.phone.value).length < 10) { showToast('Enter a valid phone number.'); return; }
    if (f.password.value.length < 6) { showToast('Use a password of at least 6 characters.'); return; }
    if (f.password.value !== f.confirm.value) { showToast('The passwords do not match.'); return; }
    if (!emailOk(f.email.value)) { showToast('Enter a valid email address, or leave it empty.'); return; }
    body = { action: 'register', name: f.name.value.trim(), phone: f.phone.value.trim(), email: f.email.value.trim(), password: f.password.value, address: f.address.value.trim(), claimOrders: deviceOrderIds() };
  } else if (id === 'account-profile-form') {
    if (!emailOk(f.email.value)) { showToast('Enter a valid email address, or leave it empty.'); return; }
    body = { action: 'updateAccount', token: accountSession?.token, name: f.name.value.trim(), email: f.email.value.trim(), address: f.address.value.trim(), deliveryDay: f.deliveryDay.value };
  } else if (id === 'account-password-form') {
    if (f.newPassword.value.length < 6) { showToast('Use a new password of at least 6 characters.'); return; }
    body = { action: 'changePassword', token: accountSession?.token, currentPassword: f.currentPassword.value, newPassword: f.newPassword.value };
  } else {
    body = { action: 'claimOrder', token: accountSession?.token, orderId: f.orderId.value.trim().toUpperCase() };
  }
  setBusy(form, true);
  const res = await accountCall(body);
  setBusy(form, false);
  if (!res.ok) {
    if (res.exists) { accountMode = 'login'; render('account'); }
    if (res.expired && id === 'account-reset-form') { accountMode = 'forgot'; render('account'); }
    if (!res.loggedOut) showToast(res.error || 'Something went wrong. Please try again.');
    return;
  }
  applyAccount(res);
  if (id === 'account-reset-form') { accountMode = 'login'; resetState = { phone: '', email: '', sentAt: 0 }; }
  showToast({ 'account-reset-form': `Password reset. Welcome back, ${accountFirstName()}.`, 'account-login-form': `Welcome back, ${accountFirstName()}.`, 'account-register-form': 'Your account is ready.', 'account-profile-form': 'Your details are saved.', 'account-password-form': 'Password changed.', 'account-claim-form': 'Order added to your account.' }[id]);
  render('account');
}, true);

// Keep the account and its orders fresh when the app opens.
if (accountSession) {
  accountCall({ action: 'account', token: accountSession.token }).then(res => {
    if (!res.ok) return;
    applyAccount(res);
    if (['account', 'orders'].includes(renderedAppPage)) render(renderedAppPage);
    else if (renderedAppPage === 'home') render('home');
  });
}

/* ---------- Separate owner and customer order lists ----------
 * The owner app downloads every order; customers must only ever see their own.
 * Each device keeps two lists: the owner list (treasures-orders) and the
 * customer's own list (treasures-my-orders: orders placed or tracked here, or
 * the logged-in account's orders). `orders` points at whichever list belongs
 * to the screen being shown, so customer screens can never read owner data.
 */
const myOrdersStorageKey = 'treasures-my-orders';
const CUSTOMER_PAGES = ['home', 'shop', 'packages', 'package-detail', 'orders', 'bag', 'checkout', 'confirmation', 'account'];
let orderContext = 'owner';            // `orders` currently holds the owner list (as loaded by app.js)
let myOrders = (() => {
  try {
    const saved = localStorage.getItem(myOrdersStorageKey);
    if (saved) return JSON.parse(saved);
    // First run of this version: a customer-only phone's existing list is its own orders.
    const ownerDevice = localStorage.getItem(ownerPinKey) || localStorage.getItem(sheetOwnerKeyStorageKey);
    return ownerDevice ? [] : JSON.parse(localStorage.getItem(ordersStorageKey) || '[]');
  } catch (e) { return []; }
})();

function writeMyOrders() { try { localStorage.setItem(myOrdersStorageKey, JSON.stringify(myOrders)); } catch (e) {} }
writeMyOrders();

const saveOrdersShared = saveOrders;
saveOrders = function () {
  if (orderContext === 'customer') { myOrders = orders; writeMyOrders(); }
  else saveOrdersShared();
};

function customerOrderList() { return orderContext === 'customer' ? orders : myOrders; }
function ownerOrderList() { return orderContext === 'owner' ? orders : readJson(ordersStorageKey, []); }

function setCustomerOrders(list) {
  myOrders = list;
  writeMyOrders();
  if (orderContext === 'customer') orders = myOrders;
  selectedOrderId = myOrders[0]?.id || '';
}

function setOwnerOrders(list) {
  if (orderContext === 'owner') { orders = list; saveOrdersShared(); }
  else { try { localStorage.setItem(ordersStorageKey, JSON.stringify(list)); } catch (e) {} }
}

function useOrderContext(context) {
  if (context === orderContext) return;
  if (context === 'customer') {
    saveOrdersShared();                       // keep the owner list safe
    orders = myOrders;
    if (!orders.some(o => o.id === selectedOrderId)) selectedOrderId = orders[0]?.id || '';
  } else {
    myOrders = orders; writeMyOrders();
    orders = readJson(ordersStorageKey, []);
  }
  orderContext = context;
}

const renderWithOrderContext = render;
render = function (page) {
  const target = page || (location.hash === '#owner' ? 'owner-overview' : 'home');
  useOrderContext(CUSTOMER_PAGES.includes(target) ? 'customer' : 'owner');
  return renderWithOrderContext(page);
};

// Switch now: app.js drew the first screen before this file loaded.
useOrderContext(location.hash === '#owner' ? 'owner' : 'customer');
if (orderContext === 'customer' && ['orders', 'confirmation', 'account'].includes(renderedAppPage)) render(renderedAppPage);

/* ---------- Cancelled & expired orders ----------
 * Closed orders (cancelled by the owner, or expired unpaid) are kept out of the
 * owner's working lists and reports, and shown in their own section instead.
 */
const CLOSED_STATUSES = ['Cancelled', 'Expired'];
const closedOrdersStorageKey = 'treasures-closed-orders';
let closedOrders = readJson(closedOrdersStorageKey, []);
const isClosed = order => CLOSED_STATUSES.includes(order?.status);

const setOwnerOrdersAll = setOwnerOrders;
setOwnerOrders = function (list) {
  closedOrders = list.filter(isClosed);
  try { localStorage.setItem(closedOrdersStorageKey, JSON.stringify(closedOrders)); } catch (e) {}
  setOwnerOrdersAll(list.filter(o => !isClosed(o)));
};

function ownerPost(body) {
  return fetch(sheetsEndpoint, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ ...body, key: sheetOwnerKey }) }).then(r => r.json());
}

const ownerOrderDetailWithCancel = ownerOrderDetailV5;
ownerOrderDetailV5 = function () {
  const view = ownerOrderDetailWithCancel();
  const o = orders.find(item => item.id === selectedOwnerOrderId) || orders[0];
  if (!o || o.status === 'Completed') return view;
  const label = o.status === 'Awaiting payment' ? 'Cancel order & return stock' : 'Cancel order (payment already confirmed)';
  return view.replace(/<\/section>(<nav class="owner-nav")/, `<button class="owner-lock bi-reset cancel-order" data-cancel-order="${esc(o.id)}">${label}</button></section>$1`);
};

const ownerOrdersWithClosed = ownerOrdersV3;
ownerOrdersV3 = function () {
  const view = ownerOrdersWithClosed();
  if (!closedOrders.length) return view;
  const rows = closedOrders.slice().sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt))).slice(0, 30).map(o =>
    `<div class="closed-order"><div><b>${esc(o.id)}</b><span>${esc(o.name)} · ${esc(o.items)}</span></div><em class="status closed">${esc(o.status)}</em></div>`).join('');
  return view.replace(/<\/section>(<nav class="owner-nav")/, `<details class="closed-orders"><summary>Cancelled & expired · ${closedOrders.length}</summary>${rows}</details></section>$1`);
};

document.addEventListener('click', async event => {
  const button = event.target.closest('[data-cancel-order]');
  if (!button) return;
  event.preventDefault(); event.stopImmediatePropagation();
  const order = orders.find(o => o.id === button.dataset.cancelOrder);
  if (!order) return;
  if (!sheetsEndpoint || !sheetOwnerKey) { showToast('Connect your Sheet first (More › Google Sheets).'); return; }
  const paid = order.status !== 'Awaiting payment';
  if (!window.confirm(`Cancel order ${order.id} for ${order.name}?\n\nIts items go back into stock.${paid ? '\n\nPayment was already confirmed — remember to refund the customer.' : ''}`)) return;
  button.disabled = true;
  try {
    const res = await ownerPost({ action: 'cancelOrder', orderId: order.id, reason: 'Cancelled by owner' });
    if (!res.ok) { showToast(res.error || 'Could not cancel the order.'); button.disabled = false; return; }
    closedOrders.unshift({ ...order, status: 'Cancelled' });
    try { localStorage.setItem(closedOrdersStorageKey, JSON.stringify(closedOrders)); } catch (e) {}
    orders = orders.filter(o => o.id !== order.id); saveOrders();
    Object.entries(res.returned || {}).forEach(([pid, qty]) => { const p = products.find(item => item.id === pid); if (p) { p.stock = Number(p.stock || 0) + Number(qty); stockBases[pid] = p.stock; } });
    saveProducts(); saveStockBases();
    showToast(`Order ${order.id} cancelled. Stock returned.`);
    render('owner-orders');
  } catch (e) { showToast('No connection. The order was not cancelled.'); button.disabled = false; }
}, true);

// Customer side: clear wording for closed orders.
const statusNoteBase = statusNote;
statusNote = function (status) {
  if (status === 'Expired') return ['Order expired', 'Payment was not received in time, so this order was released. You are welcome to place it again.'];
  if (status === 'Cancelled') return ['Order cancelled', 'This order was cancelled. Contact us on WhatsApp if you have questions.'];
  return statusNoteBase(status);
};
const statusStepBase = statusStep;
statusStep = function (status) { return CLOSED_STATUSES.includes(status) ? 0 : statusStepBase(status); };

const customerOrdersWithClosedBadge = customerOrders;
customerOrders = function () {
  const view = customerOrdersWithClosedBadge();
  const order = orders.find(item => item.id === selectedOrderId) || orders[0];
  return isClosed(order) ? view.replace('<b>In progress</b>', `<b class="closed">${esc(order.status)}</b>`) : view;
};

const mapAccountOrderBase = mapAccountOrder;
mapAccountOrder = function (o) { const mapped = mapAccountOrderBase(o); return CLOSED_STATUSES.includes(o.status) ? { ...mapped, type: 'closed' } : mapped; };

/* ---------- Settings: urgent fee, unpaid expiry, alert email ---------- */
const businessSettingsWithExtras = businessSettingsV2;
businessSettingsV2 = function () {
  const r = businessRules;
  const extras = `<label>Urgent delivery fee (₦)<input name="urgentFee" type="number" min="0" value="${Number(r.urgentFee) || ''}" placeholder="0 = free"/><small class="delivery-help">Added to the order when a customer ticks “Urgent delivery”.</small></label>
<label>Cancel unpaid orders after (days)<input name="unpaidExpiryDays" type="number" min="0" max="60" value="${r.unpaidExpiryDays ?? 3}"/><small class="delivery-help">Unpaid orders release their stock after this many days. Orders the customer marked as paid are never cancelled automatically. 0 = never.</small></label>
<label>Order alert email<input name="alertEmail" type="email" value="${esc(r.alertEmail || '')}" placeholder="Where new-order emails go"/><small class="delivery-help">You get an email for every new order and every “I’ve paid”.</small></label>`;
  return businessSettingsWithExtras().replace('<label>Payment instructions', `${extras}<label>Payment instructions`);
};

const onOwnerDataWithSettings = onOwnerData;
onOwnerData = function (data) {
  onOwnerDataWithSettings(data);
  if (data && data.settings) { businessRules = { ...businessRules, ...data.settings }; saveRules(); }
};

/* ---------- Checkout: urgent fee shown and added live ---------- */
function urgentFeeAmount() { return Number(businessRules.urgentFee || 0); }
const checkoutWithUrgentFee = checkout;
checkout = function () {
  const fee = urgentFeeAmount();
  if (!fee) return checkoutWithUrgentFee();
  return checkoutWithUrgentFee().replace('<span>Urgent delivery request</span>', `<span>Urgent delivery request (+${money(fee)})</span>`);
};
document.addEventListener('change', event => {
  if (!event.target.matches('#checkout-form input[name="urgent"]')) return;
  const total = cartTotal() + Number(businessRules.deliveryFee || 0) + (event.target.checked ? urgentFeeAmount() : 0);
  const form = event.target.form;
  const summary = form.querySelector('.checkout-summary b');
  const button = form.querySelector('[type="submit"]');
  if (summary) summary.textContent = money(total);
  if (button) button.textContent = `Place order · ${money(total)}`;
});

/* ---------- Signed photo uploads ----------
 * When CLOUDINARY_API_KEY and CLOUDINARY_API_SECRET are set in the Apps Script
 * properties, the Sheet signs each owner upload, so the preset can be switched
 * to "Signed" and nobody else can upload to the account.
 */
const uploadToCloudinaryUnsigned = uploadToCloudinary;
uploadToCloudinary = async function (file, subfolder) {
  if (!sheetsEndpoint || !sheetOwnerKey) return uploadToCloudinaryUnsigned(file, subfolder);
  const folder = `${cloudinaryConfig.folder || 'treasures'}/${subfolder}`;
  let signed = null;
  try { signed = await ownerPost({ action: 'signUpload', folder, uploadPreset: cloudinaryConfig.uploadPreset }); } catch (e) {}
  if (!signed || !signed.ok) return uploadToCloudinaryUnsigned(file, subfolder);
  if (!String(file.type || '').startsWith('image/')) throw new Error('Please choose an image file.');
  const body = new FormData();
  body.append('file', await photoBlob(file), (file.name || 'photo').replace(/\.[^.]+$/, '') + '.jpg');
  ['folder', 'timestamp', 'upload_preset', 'signature'].forEach(key => body.append(key, signed[key]));
  body.append('api_key', signed.apiKey);
  const response = await fetch(`https://api.cloudinary.com/v1_1/${encodeURIComponent(cloudinaryConfig.cloudName)}/image/upload`, { method: 'POST', body });
  const data = await response.json().catch(() => ({}));
  if (!response.ok || !data.secure_url) throw new Error(data?.error?.message || `upload failed (${response.status})`);
  return deliveryUrl(data.secure_url);
};
uploadProductImage = file => uploadToCloudinary(file, 'products');
