/**
 * Treasures by Mudaso — Google Sheets backend (v70)
 *
 * SETUP (new Google Sheet)
 *  1. In the Sheet: Extensions > Apps Script. Delete the starter code, paste this whole file, save.
 *  2. Reload the Sheet. A "Treasures" menu appears. Run Treasures > Set up sheets and approve access.
 *     This creates every tab, the three official packages and your private owner key.
 *  3. In Apps Script: Deploy > New deployment > type Web app.
 *     Execute as: Me. Who has access: Anyone. Deploy, then copy the Web app URL (ends in /exec).
 *  4. Paste that URL and this Sheet's URL into config.js in the website repo and push.
 *  5. In the app, open #owner > More, paste the owner key (Treasures > Show owner key) and save.
 *
 * After any later change to this file: Deploy > Manage deployments > Edit > Version: New version.
 * The /exec URL stays the same.
 */
const PROPS = PropertiesService.getScriptProperties();
const SHEET_HEADERS = {
  Products: ['Product ID', 'Name', 'Category', 'Price (₦)', 'Sale price (₦)', 'On sale', 'Cost price (₦)', 'Stock', 'Available', 'Image URL', 'Updated at'],
  Packages: ['Package ID', 'Name', 'Price (₦)', 'Cost price (₦)', 'Label', 'Image URL', 'Contents', 'Components', 'Pay small small payments', 'Available', 'Updated at'],
  Orders: ['Order ID', 'Customer name', 'Phone', 'Address', 'Delivery day', 'Urgent', 'Items', 'Subtotal (₦)', 'Cost (₦)', 'Dispatch fee (₦)', 'Total (₦)', 'Payment status', 'Order status', 'Pay small small payments', 'Payments confirmed', 'Balance (₦)', 'Internal note', 'Substitution note', 'Packing checked', 'Picked items', 'Lines', 'Created at', 'Paid at', 'Updated at', 'Account', 'Urgent fee (₦)'],
  Customers: ['Customer ID', 'Name', 'Phone', 'Address', 'Orders', 'Total ordered (₦)', 'First order at', 'Last order at', 'Delivery day', 'Account created at', 'Last login at', 'Password hash', 'Password salt', 'Sessions', 'Claimed orders', 'Email', 'Reset code'],
  Savings: ['Plan ID', 'Customer ID', 'Customer name', 'Phone', 'Goal type', 'Package ID', 'Goal name', 'Target (₦)', 'Frequency', 'Planned amount (₦)', 'Status', 'Order ID', 'Note', 'Created at', 'Updated at'],
  Contributions: ['Contribution ID', 'Plan ID', 'Customer ID', 'Amount (₦)', 'Status', 'Reference', 'Source', 'Note', 'Submitted at', 'Reviewed at'],
  Expenses: ['Expense ID', 'Date', 'Category', 'Description', 'Amount (₦)', 'Deleted', 'Updated at'],
  Staff: ['Staff ID', 'Name', 'Role', 'Phone', 'Active', 'Updated at'],
  Images: ['Image ID', 'Image URL', 'File ID', 'Name', 'Uploaded at', 'Upload status']
};
const PRIVATE_COLUMNS = ['Cost price (₦)', 'Components'];
const OFFICIAL_PACKAGES = [
  { 'Package ID': 'PKG-PREMIUM', 'Name': 'Premium grocery package', 'Price (₦)': 285000, 'Label': 'Most loved', 'Image URL': 'assets/premium-package.jpeg', 'Contents': '3 × Laziza spices (assorted), 1 × Soy sauce (1 litre), 6 × Laila basmati rice (1kg), 1 × Oats (1kg), 1 × Tetley tea (400 bags), 6 × assorted biscuits, 12 × pasta, 12 × spaghetti, 4 × John West tuna, 2 × 3-in-1 coffee.' },
  { 'Package ID': 'PKG-HEALTHY', 'Name': 'Healthy grocery package', 'Price (₦)': 787500, 'Label': 'Healthy choice', 'Image URL': 'assets/healthy-package.jpeg', 'Contents': '12 × cauliflower rice, 6 × brown rice, 2 × olive oil, 1 × demerara sugar (3kg), 1 × matcha and green tea, 1 × couscous, 2 × quinoa, 6 × gluten-free pasta, 1 × no-sugar muesli, 2 × oats (60 pack), 1 × Nando’s sauce, 1 × almond milk (pack of 8), 1 × organic honey, 1 × aloe vera (pack of 8), 1 × chia seeds, 2 × olives, 1 × pink salt, 2 × apple cider vinegar.' },
  { 'Package ID': 'PKG-ALL-INCLUSIVE', 'Name': 'All inclusive package', 'Price (₦)': 565000, 'Label': 'Delivery included', 'Image URL': 'assets/all-inclusive-package.jpeg', 'Contents': '2 cartons spaghetti (48 pieces), 18 × pasta, 6 × mayonnaise, 6 × ketchup, 6 × Laziza spices, 2 × soy sauce (500ml), 1 × basmati rice (10kg), 2 × oats (1kg), 1 × Tetley tea (400 bags), 2 × salad dressing, 4 × pasta sauces, 12 × biscuits.' }
];

/* ---------- Sheet menu & one-time setup ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Treasures')
    .addItem('Set up sheets', 'setup')
    .addItem('Show owner key', 'showOwnerKey')
    .addItem('Create a new owner key', 'rotateOwnerKey')
    .addSeparator()
    .addItem('Sync price list to app', 'syncPriceList')
    .addSeparator()
    .addItem("Reset a customer's password", 'resetCustomerPassword')
    .addItem('Expire old unpaid orders now', 'expireUnpaidOrdersNow')
    .addItem('Turn on order emails (sends a test)', 'turnOnOrderEmails')
    .addToUi();
}

function setup() {
  const book = spreadsheet();
  Object.keys(SHEET_HEADERS).forEach(name => styleHeader(ensureSheet(book, name)));
  const orders = book.getSheetByName('Orders');
  const phoneCol = headerRow(orders).indexOf('Phone') + 1;
  orders.getRange(1, phoneCol, orders.getMaxRows(), 1).setNumberFormat('@');
  book.getSheetByName('Customers').getRange(1, 1, book.getSheetByName('Customers').getMaxRows(), 3).setNumberFormat('@');
  const packages = book.getSheetByName('Packages');
  OFFICIAL_PACKAGES.forEach(pack => {
    if (!findRow(packages, pack['Package ID'])) writeRecord(packages, { ...pack, 'Cost price (₦)': '', 'Components': '[]', 'Pay small small payments': 0, 'Available': true, 'Updated at': new Date().toISOString() });
  });
  const starter = book.getSheetByName('Sheet1');
  if (starter && starter.getLastRow() === 0 && book.getSheets().length > 1) book.deleteSheet(starter);
  return notify(`Treasures is set up.\n\nYour private owner key:\n${ownerKey()}\n\nNext: Deploy > New deployment > Web app (Execute as: Me, Access: Anyone), then copy the /exec URL into config.js.`);
}

function showOwnerKey() { return notify(`Your private owner key:\n${ownerKey()}\n\nPaste it in the app: Owner > More > Private owner key.`); }

function rotateOwnerKey() {
  PROPS.deleteProperty('OWNER_API_KEY');
  return notify(`New owner key:\n${ownerKey()}\n\nThe old key stops working now. Update it on every owner device.`);
}

/* ---------- Price list → Products sync ----------
 * Reads the price-list tab (any tab whose name contains "price list" with a "Product" header)
 * and keeps the Products tab (what the app reads) in step with it.
 * - New items are added with a stable ID from their S/N (PL-001, PL-002 …) and a first-guess category.
 * - Name, selling price and cost price follow the price list whenever those cells are filled.
 * - Category, photo, sale settings and availability are managed in the app and never overwritten.
 * - Quantity only sets the starting stock (or restocks an item at 0), so customer sales are not undone.
 * Runs from Treasures > Sync price list to app, and automatically when a price-list row is edited.
 */
function priceListSheet(book) {
  return book.getSheets().find(sheet => /price\s*list/i.test(sheet.getName())) || null;
}

function priceListColumns(values) {
  for (let r = 0; r < Math.min(values.length, 10); r++) {
    const row = values[r].map(cell => String(cell).trim().toLowerCase());
    const product = row.findIndex(cell => cell === 'product' || cell === 'product name' || cell === 'item');
    if (product === -1) continue;
    const find = test => row.findIndex(test);
    return {
      headerRow: r,
      serial: find(cell => /^s\/?n$|^no\.?$|^#$/.test(cell)),
      product,
      cost: find(cell => cell.startsWith('cost')),
      quantity: find(cell => cell.startsWith('qty') || cell.startsWith('quantity') || cell === 'stock'),
      price: find(cell => cell.includes('selling') || cell === 'price' || cell.startsWith('price'))
    };
  }
  return null;
}

function toNaira(value) {
  if (typeof value === 'number') return value;
  const digits = String(value || '').replace(/[^0-9.]/g, '');
  return digits ? Number(digits) : 0;
}

const CATEGORY_RULES_V1 = [
  ['Health', /paracetamol|pain relief|allergy|hay fever|vitamin/],
  ['Personal care', /shampoo|conditioner|shower gel|nivea|mitchum|deodorant|colgate|mou?n?th ?wash|radox|soap|hand ?wash|body butter|body wipes|kotex|oral hygiene/],
  ['Household & cleaning', /bleach|washing up|laundry|stain|starch|easy iron|demostos|domestos/],
  ['Fragrances', /candle|diffuser|febreze|neutradol|fragrance/],
  ['Bags & accessories', /\bbag\b|tote|bucket|suede|leather|reversible|medium (white|brown)|large white/],
  ['Home & décor', /vase|ceramic|console|cosy home|flower|cookware|procook|judge/],
  ['Tea & coffee', /\btea\b|teabags|coffee|cap+[au]c+ino|mocha|nescafe|kenco|costa|tetley|twinings|twinnings|barr?[ia]s[mt]|maxwell|coffee mate/],
  ['Snacks & biscuits', /biscuit|digestive|cracker|shortbread|oaties|custard cream|rich tea|malted|galaxy|chocolate|chewing gum/],
  ['Rice & grains', /rice|basmati|couscous|quinoa|\boats?\b|oatso|porridge|spaghetti|pasta/],
  ['Kids', /child|kids|baby|vest/]
];

// Improved rules (Nov 2026). V1 above is kept only to recognise categories the
// first sync guessed, so they can be corrected without touching owner choices.
const CATEGORY_RULES = [
  ['Health', /paracetamol|pain relief|allergy|hay fever|vitamin|magnesium|supplement/],
  ['Personal care', /shampoo|conditioner|shower gel|nivea|mitchum|deodorant|lynx|soft ?(and|&)? ?gentle|colgate|mou?n?th ?wash|radox|soap|hand ?wash|body butter|body wipes|aveeno|kotex|always|carefree|\btena\b|liners|sanitary|oral hygiene/],
  ['Household & cleaning', /bleach|washing up|laundry|stain|starch|easy iron|demostos|domestos|window|glass cleaner|\bbloo\b|toilet/],
  ['Fragrances', /candle|diffuser|febreze|neutradol|fragrance|air ?wick|happy place/],
  ['Snacks & biscuits', /rich tea|custard cream|bourbon|abernethy|abernathy/],
  ['Tea & coffee', /\btea\b|\bteas\b|teabags|coffee|cap+[au]c+ino|mocha|nescaf[eé]|kenco|costa|tetley|twinings?|twinnings|barr?[ia]s[mt]|maxwell|gold roast|decaf/],
  ['Snacks & biscuits', /biscuit|digestive|cracker|shortbread|oaties|malted|galaxy|chocolate|cookie|biscoff|chewing gum|kitkat/],
  ['Bags & accessories', /\bbag\b|tote|bucket|suede|leather|reversible|medium (white|brown)|large white/],
  ['Home & décor', /vase|ceramic|console|cosy home|flower|cookware|procook|judge/],
  ['Rice & grains', /rice|basmati|couscous|quinoa|\boats?\b|oatso|porridge|spaghetti|pasta/],
  ['Kids', /child|kids|baby|vest/]
];

function guessCategory(name, rules) {
  const text = String(name || '').toLowerCase();
  const match = (rules || CATEGORY_RULES).find(([, pattern]) => pattern.test(text));
  return match ? match[0] : 'Pantry';
}

function syncPriceList(options) {
  const book = spreadsheet();
  const source = priceListSheet(book);
  if (!source) return notify('No price-list tab found. Name a tab with "price list" in it and give it a "Product" header.');
  const values = source.getDataRange().getValues();
  const cols = priceListColumns(values);
  if (!cols) return notify('The price-list tab needs a header row with a "Product" column.');
  const onlyRow = options && options.row ? options.row - 1 : null;
  const products = ensureSheet(book, 'Products');
  const now = new Date().toISOString();
  let added = 0, updated = 0, skipped = 0;
  return withLock(() => {
    for (let r = cols.headerRow + 1; r < values.length; r++) {
      if (onlyRow !== null && r !== onlyRow) continue;
      const row = values[r];
      const name = clean(row[cols.product]);
      if (!name) { skipped++; continue; }
      const serial = cols.serial >= 0 ? String(row[cols.serial]).trim() : '';
      const id = serial ? `PL-${serial.padStart(3, '0')}` : `PL-${Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, name)).slice(0, 10)}`;
      const price = cols.price >= 0 ? toNaira(row[cols.price]) : 0;
      const cost = cols.cost >= 0 ? toNaira(row[cols.cost]) : 0;
      const quantity = cols.quantity >= 0 ? toNaira(row[cols.quantity]) : 0;
      const existingRow = findRow(products, id);
      if (!existingRow) {
        writeRecord(products, {
          'Product ID': id, 'Name': name, 'Category': guessCategory(name), 'Price (₦)': price, 'Sale price (₦)': 0, 'On sale': false,
          'Cost price (₦)': cost || '', 'Stock': quantity, 'Available': price > 0 && quantity > 0, 'Image URL': '', 'Updated at': now
        });
        added++;
        continue;
      }
      const current = readRow(products, existingRow);
      const change = { 'Product ID': id, 'Name': name };
      if (price) change['Price (₦)'] = price;
      if (cost) change['Cost price (₦)'] = cost;
      // Correct first-sync category guesses, never a category the owner chose.
      const firstGuess = guessCategory(current.Name, CATEGORY_RULES_V1);
      if ((!current.Category || current.Category === firstGuess) && guessCategory(name) !== current.Category) change.Category = guessCategory(name);
      if (quantity && !Number(current.Stock)) {
        change.Stock = quantity;
        if (String(current.Available).toLowerCase() === 'false' && (price || Number(current['Price (₦)']))) change.Available = true;
      }
      const changed = Object.keys(change).some(key => String(change[key]) !== String(current[key]));
      if (changed) { change['Updated at'] = now; writeRecord(products, change); updated++; }
    }
    const message = `Price list synced: ${added} added, ${updated} updated.` + (added ? ' New items are hidden from customers until they have a price and a quantity.' : '');
    return onlyRow === null ? notify(message) : message;
  });
}

// Simple trigger: keeps Products in step as you edit the price list.
function onEdit(event) {
  try {
    const sheet = event && event.range && event.range.getSheet();
    if (!sheet || !/price\s*list/i.test(sheet.getName())) return;
    const first = event.range.getRow(), last = event.range.getLastRow();
    if (last - first > 20) { syncPriceList(); return; }
    for (let row = first; row <= last; row++) syncPriceList({ row });
  } catch (error) {
    console.error(error);
  }
}

/* ---------- Web app: reads ---------- */

function doGet(event) {
  const parameters = event && event.parameter || {};
  const book = spreadsheet();
  const respond = data => parameters.callback ? jsonp(parameters.callback, data) : json(data);
  if (parameters.action === 'catalog') {
    maybeExpireUnpaid(book);
    const live = item => String(item.Available).toLowerCase() !== 'false';
    const publicRow = item => Object.fromEntries(Object.entries(item).filter(([key]) => !PRIVATE_COLUMNS.includes(key)));
    const packages = readRows(book.getSheetByName('Packages')).filter(live).map(item => ({ ...publicRow(item), Components: item.Components || '[]' }));
    return respond({ products: readRows(book.getSheetByName('Products')).filter(live).map(publicRow), packages, settings: publicSettings() });
  }
  if (parameters.action === 'image') {
    const image = readRows(book.getSheetByName('Images')).find(item => String(item['Image ID']) === String(parameters.id));
    return respond({ url: image ? image['Image URL'] : '', error: image && image['Upload status'] !== 'ready' ? image['Upload status'] : '' });
  }
  if (parameters.action === 'track') {
    const requestedId = String(parameters.order || '').trim();
    const requestedPhone = normalisePhone(parameters.phone);
    const match = readRows(book.getSheetByName('Orders')).find(item =>
      String(item['Order ID'] || '') === requestedId && requestedPhone && normalisePhone(item.Phone) === requestedPhone);
    return respond(match ? { found: true, order: { id: match['Order ID'], items: match.Items || '', status: match['Order status'] || 'Awaiting payment', deliveryDay: match['Delivery day'] || '', urgent: String(match.Urgent).toLowerCase() === 'true' } } : { found: false });
  }
  return respond({ ok: true, service: 'Treasures by Mudaso', version: 70 });
}

/* ---------- Web app: writes ---------- */

// Every web request goes through here, so a crash still returns JSON (never an error page)
// and the reason is written to Executions › Cloud logs.
function doPost(event) {
  let action = '';
  try {
    const payload = JSON.parse(event.postData && event.postData.contents || '{}');
    action = payload.action || '';
    return handlePost(payload);
  } catch (error) {
    console.error(`doPost ${action} failed: ${error && error.stack || error}`);
    const busy = /lock|timed out|too many/i.test(String(error));
    return json({ ok: false, serverError: true, error: busy ? 'The shop is busy right now. Please try again in a moment.' : 'Something went wrong on our side. Please try again.', detail: String(error && error.message || error).slice(0, 200) });
  }
}

function handlePost(payload) {
  const book = spreadsheet();
  if (payload.action === 'createOrder') { maybeExpireUnpaid(book); return withLock(() => createOrder(book, payload)); }
  if (payload.action === 'markPaid') return withLock(() => markPaid(book, payload));
  if (ACCOUNT_ACTIONS[payload.action]) return ACCOUNT_ACTIONS[payload.action](book, payload);
  if (!ownerRequest(payload)) return json({ ok: false, error: 'Owner access required.' });
  if (payload.action === 'dump') {
    const rows = name => readRows(book.getSheetByName(name));
    return json({ ok: true, products: rows('Products'), packages: rows('Packages'), orders: rows('Orders'), customers: rows('Customers').map(publicCustomerRow), staff: rows('Staff'), expenses: rows('Expenses'), savings: savingsOwnerView(book), settings: ownerSettings() });
  }
  if (payload.action === 'saveSettings') {
    const update = {
      DISPATCH_FEE: String(Math.max(0, Number(payload.deliveryFee) || 0)),
      PAYMENT_INSTRUCTIONS: String(payload.paymentInstructions || '').replace(/[<>"`]/g, '').slice(0, 1000),
      WHATSAPP: String(payload.whatsApp || '').replace(/\D/g, '')
    };
    if (payload.savingsMin !== undefined) update.SAVINGS_MIN = String(Math.max(100, Math.floor(Number(payload.savingsMin) || 1000)));
    if (payload.urgentFee !== undefined) update.URGENT_FEE = String(Math.max(0, Number(payload.urgentFee) || 0));
    if (payload.unpaidExpiryDays !== undefined) update.UNPAID_EXPIRY_DAYS = String(Math.max(0, Math.min(60, Math.floor(Number(payload.unpaidExpiryDays) || 0))));
    if (payload.alertEmail !== undefined) {
      const email = String(payload.alertEmail || '').trim();
      if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return json({ ok: false, error: 'Enter a valid alert email.' });
      update.ALERT_EMAIL = email;
    }
    PROPS.setProperties(update);
    return json({ ok: true, settings: ownerSettings() });
  }
  if (payload.action === 'uploadImage') return json({ ok: false, error: 'Photos now upload to Cloudinary. Refresh the app.' });
  if (payload.action === 'cancelOrder') return withLock(() => json(closeOrder(book, clean(payload.orderId), 'Cancelled', clean(payload.reason) || 'Cancelled by owner')));
  if (payload.action === 'signUpload') return json(signCloudinaryUpload(payload));
  if (payload.action === 'savingsReview') return withLock(() => json(reviewContribution(book, payload)));
  if (payload.action === 'savingsRecord') return withLock(() => json(recordContribution(book, payload)));
  if (payload.action === 'savingsCancel') return withLock(() => json(cancelSavingsPlan(book, payload)));
  if (payload.action !== 'upsert') return json({ ok: false, error: 'Unknown action.' });
  const sheet = ensureSheet(book, payload.sheet);
  if (!sheet || !payload.record) return json({ ok: false, error: 'Invalid sheet or record.' });
  return withLock(() => {
    let record = { ...payload.record };
    if (payload.sheet === 'Orders') record = guardPaymentFlag(sheet, record);
    if (payload.sheet === 'Products') record = applyStockDelta(sheet, record);
    delete record.__stockBase;
    return json(writeRecord(sheet, record));
  });
}

// Public. Prices, costs and stock come from the Sheet, never from the browser.
function createOrder(book, payload) {
  const r = payload.record || {};
  const lines = Array.isArray(payload.lines) ? payload.lines.slice(0, 60) : [];
  const id = clean(r['Order ID']);
  if (!/^TBM-[A-Z0-9]{6,20}$/.test(id) || !clean(r['Customer name']) || !normalisePhone(r.Phone) || !lines.length) return json({ ok: false, error: 'Please complete your name, phone number and bag.' });
  const orders = ensureSheet(book, 'Orders');
  if (findRow(orders, id)) return json({ ok: false, error: 'Order already exists.' });
  const account = payload.token ? accountFromToken(book, payload.token) : null;
  if (payload.token && !account) return json({ ok: false, error: 'Your login has expired. Log in again to place this order.', loggedOut: true });
  if (account) r.Phone = account.Phone;
  const priced = priceLines(book, lines);
  if (priced.error) return json({ ok: false, error: priced.error });
  const settings = publicSettings();
  const urgent = String(r.Urgent) === 'true';
  const urgentFee = urgent ? settings.urgentFee : 0;
  const fee = settings.deliveryFee + urgentFee;
  const total = priced.subtotal + fee;
  const now = new Date().toISOString();
  const order = {
    'Order ID': id, 'Customer name': clean(r['Customer name']), 'Phone': clean(r.Phone), 'Address': clean(r.Address),
    'Items': priced.lines.map(line => `${line.qty} × ${line.name}`).join(', '),
    'Delivery day': ['Monday', 'Wednesday', 'Friday'].includes(r['Delivery day']) ? r['Delivery day'] : 'Wednesday',
    'Urgent': urgent, 'Urgent fee (₦)': urgentFee, 'Subtotal (₦)': priced.subtotal, 'Cost (₦)': priced.cost, 'Dispatch fee (₦)': fee,
    'Total (₦)': total, 'Balance (₦)': total, 'Payment status': 'Awaiting payment', 'Order status': 'Awaiting payment',
    'Pay small small payments': Math.min(4, Math.max(0, Number(r['Pay small small payments']) || 0)), 'Payments confirmed': 0,
    'Internal note': '', 'Substitution note': '', 'Packing checked': false, 'Picked items': '[]',
    'Lines': JSON.stringify(priced.lines), 'Created at': now, 'Paid at': '', 'Updated at': now,
    'Account': account ? String(account['Customer ID']) : ''
  };
  writeRecord(orders, order);
  decrementStock(ensureSheet(book, 'Products'), priced.need);
  recordCustomer(ensureSheet(book, 'Customers'), order);
  sendOwnerAlert(`New order ${id} · ${naira(total)}`, [
    `${order['Customer name']} (${order.Phone}) placed an order${urgent ? ' — URGENT delivery requested' : ''}.`,
    `Items: ${order.Items}`, `Total: ${naira(total)}${fee ? ` (includes ${naira(fee)} delivery)` : ''}`,
    `Delivery: ${order['Delivery day']} to ${order.Address || 'no address given'}`,
    'Open the owner app to confirm payment when it arrives.'
  ]);
  return json({ ok: true, orderId: id, total, dispatchFee: fee });
}

function priceLines(book, lines) {
  const products = readRows(book.getSheetByName('Products'));
  const packages = readRows(book.getSheetByName('Packages'));
  const live = row => String(row.Available).toLowerCase() !== 'false';
  const productCost = pid => Number((products.find(row => String(row['Product ID']) === String(pid)) || {})['Cost price (₦)'] || 0);
  const need = {};
  const priced = [];
  let subtotal = 0;
  let cost = 0;
  for (const line of lines) {
    const qty = Math.max(1, Math.min(999, Math.floor(Number(line.quantity) || 0)));
    if (line.kind === 'product') {
      const p = products.find(row => String(row['Product ID']) === String(line.id));
      if (!p || !live(p)) return { error: 'An item in your bag is no longer available.' };
      const sale = String(p['On sale']).toLowerCase() === 'true' && Number(p['Sale price (₦)']) > 0;
      const price = Number(sale ? p['Sale price (₦)'] : p['Price (₦)']);
      const unitCost = Number(p['Cost price (₦)'] || 0);
      subtotal += qty * price; cost += qty * unitCost;
      need[p['Product ID']] = (need[p['Product ID']] || 0) + qty;
      priced.push({ kind: 'product', id: p['Product ID'], name: p.Name, category: p.Category || 'Other', qty, price, cost: unitCost });
    } else {
      const k = packages.find(row => String(row['Package ID']) === String(line.id));
      if (!k || !live(k)) return { error: 'A package in your bag is no longer available.' };
      let components = [];
      try { components = JSON.parse(k.Components || '[]'); } catch (e) {}
      const price = Number(k['Price (₦)']);
      const unitCost = Number(k['Cost price (₦)'] || 0) || components.reduce((sum, c) => sum + Number(c.quantity || 0) * productCost(c.productId), 0);
      subtotal += qty * price; cost += qty * unitCost;
      if (!Number(line.installments)) components.forEach(c => { need[c.productId] = (need[c.productId] || 0) + qty * Number(c.quantity || 0); });
      priced.push({ kind: 'package', id: k['Package ID'], name: k.Name, category: 'Packages', qty, price, cost: unitCost, plan: Number(line.installments) || 0 });
    }
  }
  for (const [pid, q] of Object.entries(need)) {
    const p = products.find(row => String(row['Product ID']) === pid);
    if (!p || Number(p.Stock) < q) return { error: `Not enough stock: ${p ? p.Name : pid}` };
  }
  return { subtotal, cost, need, lines: priced };
}

function decrementStock(sheet, need) {
  const col = headerRow(sheet).indexOf('Stock') + 1;
  if (!col) return;
  Object.entries(need).forEach(([pid, q]) => {
    const row = findRow(sheet, pid);
    if (row) { const cell = sheet.getRange(row, col); cell.setValue(Math.max(0, Number(cell.getValue()) - q)); }
  });
}

function recordCustomer(sheet, order) {
  const phone = normalisePhone(order.Phone);
  const row = findRow(sheet, phone);
  const current = row ? readRow(sheet, row) : {};
  writeRecord(sheet, {
    'Customer ID': phone, 'Name': order['Customer name'], 'Phone': order.Phone, 'Address': order.Address,
    'Orders': Number(current.Orders || 0) + 1, 'Total ordered (₦)': Number(current['Total ordered (₦)'] || 0) + Number(order['Total (₦)'] || 0),
    'First order at': current['First order at'] || order['Created at'], 'Last order at': order['Created at']
  });
}

// Public. Only the customer who placed the order (matched by phone) can flag payment as sent.
function markPaid(book, payload) {
  const sheet = ensureSheet(book, 'Orders');
  const row = findRow(sheet, clean(payload.order));
  const phone = normalisePhone(payload.phone);
  if (!row || !phone) return json({ ok: false, error: 'Order not found.' });
  const order = readRow(sheet, row);
  if (normalisePhone(order.Phone) !== phone) return json({ ok: false, error: 'Order not found.' });
  if (CLOSED_STATUSES.includes(order['Order status'])) return json({ ok: false, error: `This order ${order['Order status'] === 'Expired' ? 'has expired because it was not paid in time' : 'was cancelled'}. Please place a new order or contact us.` });
  if (order['Order status'] !== 'Awaiting payment') return json({ ok: false, error: 'This order is already confirmed.' });
  writeRecord(sheet, { 'Order ID': order['Order ID'], 'Payment status': 'Customer marked paid', 'Updated at': new Date().toISOString() });
  sendOwnerAlert(`Payment to check: ${order['Order ID']} · ${naira(order['Total (₦)'])}`, [
    `${order['Customer name']} (${order.Phone}) says they have paid ${naira(order['Balance (₦)'] || order['Total (₦)'])} for order ${order['Order ID']}.`,
    'Check your bank, then confirm the payment in the owner app.'
  ]);
  return json({ ok: true });
}

// Stops an owner save from a stale device wiping the customer's "marked paid" flag.
function guardPaymentFlag(sheet, record) {
  const row = findRow(sheet, String(record['Order ID'] || ''));
  if (!row) return record;
  const current = readRow(sheet, row);
  const stillAwaiting = record['Order status'] === 'Awaiting payment' && current['Order status'] === 'Awaiting payment';
  const noNewConfirmation = Number(record['Payments confirmed'] || 0) <= Number(current['Payments confirmed'] || 0);
  return stillAwaiting && noNewConfirmation && current['Payment status'] === 'Customer marked paid' ? { ...record, 'Payment status': 'Customer marked paid' } : record;
}

// Owner edits send the stock they last saw; apply only the change, so customer sales in between aren't lost.
function applyStockDelta(sheet, record) {
  const row = findRow(sheet, String(record['Product ID'] || ''));
  if (!row || record.__stockBase === undefined || record.__stockBase === null || record.__stockBase === '') return record;
  const current = Number(readRow(sheet, row).Stock || 0);
  return { ...record, Stock: Math.max(0, current + Number(record.Stock || 0) - Number(record.__stockBase || 0)) };
}

/* ---------- Cancelling and expiring orders (stock goes back) ---------- */
const CLOSED_STATUSES = ['Cancelled', 'Expired'];

function naira(value) { return '₦' + Number(value || 0).toLocaleString('en-NG'); }

function restockOrder(book, order) {
  let lines = [];
  try { lines = JSON.parse(order.Lines || '[]'); } catch (e) {}
  const packages = readRows(book.getSheetByName('Packages'));
  const add = {};
  lines.forEach(line => {
    const qty = Number(line.qty || 0);
    if (line.kind === 'product') { add[line.id] = (add[line.id] || 0) + qty; return; }
    if (Number(line.plan)) return; // pay-small-small packages never took stock
    const pack = packages.find(row => String(row['Package ID']) === String(line.id));
    let components = [];
    try { components = JSON.parse(pack && pack.Components || '[]'); } catch (e) {}
    components.forEach(c => { add[c.productId] = (add[c.productId] || 0) + qty * Number(c.quantity || 0); });
  });
  const products = ensureSheet(book, 'Products');
  const col = headerRow(products).indexOf('Stock') + 1;
  Object.entries(add).forEach(([pid, qty]) => {
    const row = findRow(products, pid);
    if (row && qty) { const cell = products.getRange(row, col); cell.setValue(Number(cell.getValue() || 0) + qty); }
  });
  return add;
}

function closeOrder(book, id, status, reason) {
  const sheet = ensureSheet(book, 'Orders');
  const row = findRow(sheet, id);
  if (!row) return { ok: false, error: 'Order not found.' };
  const order = readRow(sheet, row);
  if (CLOSED_STATUSES.includes(order['Order status'])) return { ok: false, error: `This order is already ${String(order['Order status']).toLowerCase()}.` };
  if (order['Order status'] === 'Completed') return { ok: false, error: 'Completed orders cannot be cancelled.' };
  const returned = restockOrder(book, order);
  writeRecord(sheet, {
    'Order ID': id, 'Order status': status,
    'Payment status': order['Payment status'] === 'Confirmed' ? 'Confirmed — refund due' : 'Not paid',
    'Internal note': [order['Internal note'], reason].filter(Boolean).join(' · '),
    'Updated at': new Date().toISOString()
  });
  return { ok: true, status, returned };
}

function expiryDays() {
  const saved = PROPS.getProperty('UNPAID_EXPIRY_DAYS');
  return saved === null ? 3 : Number(saved);
}

function expireUnpaidOrders(book) {
  const days = expiryDays();
  if (!days) return 0;
  const cutoff = Date.now() - days * 864e5;
  const stale = readRows(book.getSheetByName('Orders')).filter(o =>
    o['Order status'] === 'Awaiting payment' && o['Payment status'] !== 'Customer marked paid' &&
    !Number(o['Payments confirmed'] || 0) && o['Created at'] && new Date(o['Created at']).getTime() < cutoff);
  stale.forEach(o => closeOrder(book, String(o['Order ID']), 'Expired', `Expired: unpaid after ${days} day${days === 1 ? '' : 's'}`));
  return stale.length;
}

// Runs at most once an hour, piggy-backing on normal shop traffic (no trigger needed).
function maybeExpireUnpaid(book) {
  try {
    const cache = CacheService.getScriptCache();
    if (cache.get('expiry-run')) return;
    cache.put('expiry-run', '1', 3600);
    withLock(() => expireUnpaidOrders(book));
  } catch (e) { console.error(e); }
}

function expireUnpaidOrdersNow() {
  const count = withLock(() => expireUnpaidOrders(spreadsheet()));
  return notify(count ? `${count} unpaid order${count === 1 ? '' : 's'} expired and the stock was returned.` : `No unpaid orders are older than ${expiryDays()} days.`);
}

/* ---------- Owner email alerts ---------- */
function alertAddress() {
  let email = PROPS.getProperty('ALERT_EMAIL');
  if (email === null) {
    try { email = Session.getEffectiveUser().getEmail(); } catch (e) { email = ''; }
    if (email) PROPS.setProperty('ALERT_EMAIL', email);
  }
  return email || '';
}

function sendOwnerAlert(subject, lines) {
  try {
    const to = alertAddress();
    if (!to) return;
    MailApp.sendEmail({ to, subject: `Treasures · ${subject}`, body: lines.join('\n\n') + '\n\n— Treasures by Mudaso' });
  } catch (e) { console.error('Alert email failed: ' + e); }
}

// Sheet menu: approves email sending and sends a test.
function turnOnOrderEmails() {
  const to = alertAddress();
  if (!to) return notify('Could not find your email address. Set "Order alert email" in the owner app (More › Dispatch & payment).');
  MailApp.sendEmail({ to, subject: 'Treasures · Order emails are on', body: 'You will get an email for every new order and every "I have paid" message.\n\n— Treasures by Mudaso' });
  return notify(`Order emails are on. A test email was sent to ${to}.`);
}

/* ---------- Signed Cloudinary uploads (only the owner can upload photos) ---------- */
function signCloudinaryUpload(payload) {
  const apiKey = PROPS.getProperty('CLOUDINARY_API_KEY');
  const secret = PROPS.getProperty('CLOUDINARY_API_SECRET');
  if (!apiKey || !secret) return { ok: false, unsigned: true };
  const params = { folder: String(payload.folder || 'treasures').replace(/[^\w\/-]/g, ''), timestamp: Math.floor(Date.now() / 1000), upload_preset: String(payload.uploadPreset || '').replace(/[^\w-]/g, '') };
  const toSign = Object.keys(params).sort().map(key => `${key}=${params[key]}`).join('&');
  const signature = hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_1, toSign + secret, Utilities.Charset.UTF_8));
  return { ok: true, apiKey, signature, ...params };
}

/* ---------- Customer accounts (phone + password) ----------
 * Stored in the Customers tab, keyed by phone. Passwords are salted and hashed;
 * sessions are random tokens whose hashes are kept per customer (max 5 devices).
 * An account only shows orders placed while logged in, or older orders the
 * customer claims with the order number (so a phone number alone reveals nothing).
 */
const ACCOUNT_SECRET_COLUMNS = ['Password hash', 'Password salt', 'Sessions', 'Claimed orders', 'Reset code'];
const SESSION_DAYS = 60;

function publicCustomerRow(row) {
  const copy = { ...row, 'Has account': Boolean(row['Password hash']) };
  ACCOUNT_SECRET_COLUMNS.forEach(key => delete copy[key]);
  return copy;
}

function hex(bytes) {
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function sha256(text) {
  return hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8));
}

function accountPepper() {
  let pepper = PROPS.getProperty('ACCOUNT_PEPPER');
  if (!pepper) { pepper = Utilities.getUuid() + Utilities.getUuid(); PROPS.setProperty('ACCOUNT_PEPPER', pepper); }
  return pepper;
}

function hashPassword(password, salt) {
  let hash = `${salt}:${accountPepper()}:${password}`;
  for (let i = 0; i < 400; i++) hash = sha256(hash + ':' + i);
  return hash;
}

function randomToken() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

function attemptsCache() { return CacheService.getScriptCache(); }

function tooManyAttempts(phone) {
  return Number(attemptsCache().get('fail:' + phone) || 0) >= 5;
}

function recordFailure(phone) {
  const cache = attemptsCache();
  cache.put('fail:' + phone, String(Number(cache.get('fail:' + phone) || 0) + 1), 15 * 60);
}

function customersSheet(book) {
  const sheet = ensureSheet(book, 'Customers');
  return sheet;
}

function parseSessions(row) {
  try { return JSON.parse(row.Sessions || '[]').filter(s => s && s.h && Number(s.e) > Date.now()); } catch (e) { return []; }
}

function parseClaims(row) {
  try { return JSON.parse(row['Claimed orders'] || '[]'); } catch (e) { return []; }
}

function startSession(sheet, row) {
  const secret = randomToken();
  const sessions = parseSessions(row).slice(-4);
  sessions.push({ h: sha256(secret), e: Date.now() + SESSION_DAYS * 864e5 });
  writeRecord(sheet, { 'Customer ID': row['Customer ID'], 'Sessions': JSON.stringify(sessions), 'Last login at': new Date().toISOString() });
  return `${row['Customer ID']}.${secret}`;
}

function accountFromToken(book, token) {
  const [phone, secret] = String(token || '').split('.');
  if (!phone || !secret) return null;
  const sheet = customersSheet(book);
  const rowNumber = findRow(sheet, phone);
  if (!rowNumber) return null;
  const row = readRow(sheet, rowNumber);
  if (!row['Password hash']) return null;
  const hash = sha256(secret);
  return parseSessions(row).some(s => s.h === hash) ? row : null;
}

function accountView(row) {
  return { name: row.Name || '', phone: row.Phone || '', email: row.Email || '', address: row.Address || '', deliveryDay: row['Delivery day'] || '', createdAt: row['Account created at'] || '' };
}

function accountOrders(book, row) {
  const id = String(row['Customer ID']);
  const claims = new Set(parseClaims(row));
  return readRows(book.getSheetByName('Orders'))
    .filter(o => String(o.Account) === id || (claims.has(String(o['Order ID'])) && normalisePhone(o.Phone) === id))
    .map(o => ({
      id: o['Order ID'], items: o.Items || '', total: Number(o['Total (₦)'] || 0), dispatchFee: Number(o['Dispatch fee (₦)'] || 0),
      status: o['Order status'] || 'Awaiting payment', paymentSubmitted: o['Payment status'] === 'Customer marked paid',
      deliveryDay: o['Delivery day'] || '', urgent: String(o.Urgent).toLowerCase() === 'true',
      installments: Number(o['Pay small small payments'] || 0), installmentsPaid: Number(o['Payments confirmed'] || 0),
      balance: Number(o['Balance (₦)'] ?? o['Total (₦)'] ?? 0), createdAt: o['Created at'] ? new Date(o['Created at']).toISOString() : ''
    }))
    .sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)));
}

// Adds guest orders to the account when the customer can name them (order number + same phone).
function claimOrders(book, sheet, row, ids) {
  const wanted = (Array.isArray(ids) ? ids : []).map(id => clean(id).toUpperCase()).filter(Boolean).slice(0, 50);
  if (!wanted.length) return row;
  const phone = String(row['Customer ID']);
  const valid = readRows(book.getSheetByName('Orders')).filter(o => wanted.includes(String(o['Order ID'])) && normalisePhone(o.Phone) === phone).map(o => String(o['Order ID']));
  if (!valid.length) return row;
  const claims = [...new Set([...parseClaims(row), ...valid])].slice(-500);
  writeRecord(sheet, { 'Customer ID': phone, 'Claimed orders': JSON.stringify(claims) });
  return { ...row, 'Claimed orders': JSON.stringify(claims) };
}

function accountResponse(book, row, token) {
  return json({ ok: true, token, account: accountView(row), orders: accountOrders(book, row) });
}

/* ---------- Password reset by email ----------
 * The customer asks for a code with their phone number; a 6-digit code goes to the
 * email saved on that account. Only a hash of the code is stored. A code works for
 * 15 minutes and for 5 tries; at most 3 codes an hour, one a minute.
 */
const RESET_MINUTES = 15;
const SHOP_NAME = 'Treasures by Mudaso';

function cleanEmail(value) {
  const email = String(value || '').trim().toLowerCase();
  if (!email) return '';
  return email.length <= 120 && /^[^\s@<>]+@[^\s@<>]+\.[a-z]{2,}$/.test(email) ? email : null;
}

function maskEmail(email) {
  const [user, domain] = String(email).split('@');
  if (!domain) return '';
  return `${user.slice(0, Math.min(2, user.length))}${'•'.repeat(Math.max(3, user.length - 2))}@${domain}`;
}

function resetCodeHash(phone, code) {
  return sha256(`reset:${phone}:${code}:${accountPepper()}`);
}

function sixDigitCode() {
  return String(parseInt(sha256(randomToken()).slice(0, 12), 16) % 1000000).padStart(6, '0');
}

function customerEmail(to, subject, text, html) {
  try {
    if (MailApp.getRemainingDailyQuota() < 1) return false;
    MailApp.sendEmail({ to, subject, body: text, htmlBody: html, name: SHOP_NAME });
    return true;
  } catch (e) { console.error('Customer email failed: ' + e); return false; }
}

function emailShell(inner) {
  return `<div style="font-family:Georgia,serif;color:#3b2a1a;max-width:480px;margin:0 auto;padding:24px"><p style="color:#8a6a45;font:700 12px Arial,sans-serif;letter-spacing:.12em">TREASURES BY MUDASO</p>${inner}<p style="color:#8a7560;font:13px Arial,sans-serif;margin-top:28px">If you did not ask for this, you can ignore this email. Your password stays the same.</p></div>`;
}

function sendResetCode(row, code) {
  const first = String(row.Name || '').split(' ')[0] || 'there';
  return customerEmail(row.Email, `${code} is your ${SHOP_NAME} reset code`,
    `Hi ${first},\n\nYour code to reset your ${SHOP_NAME} password is ${code}.\nIt works for ${RESET_MINUTES} minutes.\n\nIf you did not ask for this, ignore this email.`,
    emailShell(`<h1 style="font-size:24px;margin:0 0 12px">Reset your password</h1><p style="font:15px Arial,sans-serif">Hi ${clean(first)}, use this code to set a new password:</p><p style="font:700 34px/1 'Courier New',monospace;letter-spacing:8px;background:#f6efe5;border-radius:12px;padding:18px;text-align:center;margin:18px 0">${code}</p><p style="font:14px Arial,sans-serif;color:#6b5844">It works for ${RESET_MINUTES} minutes. Never share it with anyone — we will never ask you for it.</p>`));
}

function sendPasswordChangedEmail(row) {
  if (!row.Email) return;
  let when;
  try { when = Utilities.formatDate(new Date(), 'Africa/Lagos', "d MMM yyyy 'at' h:mm a"); } catch (e) { when = new Date().toUTCString(); }
  customerEmail(row.Email, `Your ${SHOP_NAME} password was changed`,
    `Your ${SHOP_NAME} password was changed on ${when}. You were logged out on other devices.\n\nIf this was not you, message us on WhatsApp straight away.`,
    emailShell(`<h1 style="font-size:24px;margin:0 0 12px">Password changed</h1><p style="font:15px Arial,sans-serif">Your password was changed on ${when}. You were logged out on your other devices.</p><p style="font:15px Arial,sans-serif"><b>Not you?</b> Message us on WhatsApp straight away.</p>`));
}

function validPassword(password) {
  return typeof password === 'string' && password.length >= 6 && password.length <= 100;
}

const ACCOUNT_ACTIONS = {
  register(book, p) {
    const phone = normalisePhone(p.phone);
    const name = clean(p.name);
    if (!name) return json({ ok: false, error: 'Enter your name.' });
    if (phone.length < 10 || phone.length > 15) return json({ ok: false, error: 'Enter a valid phone number.' });
    if (!validPassword(p.password)) return json({ ok: false, error: 'Use a password of at least 6 characters.' });
    const email = cleanEmail(p.email);
    if (email === null) return json({ ok: false, error: 'Enter a valid email address, or leave it empty.' });
    return withLock(() => {
      const sheet = customersSheet(book);
      const existing = findRow(sheet, phone);
      if (existing && readRow(sheet, existing)['Password hash']) return json({ ok: false, error: 'An account with this phone number already exists. Log in instead.', exists: true });
      const salt = randomToken().slice(0, 16);
      const now = new Date().toISOString();
      writeRecord(sheet, {
        'Customer ID': phone, 'Name': name, 'Phone': clean(p.phone), 'Address': clean(p.address),
        'Delivery day': ['Monday', 'Wednesday', 'Friday'].includes(p.deliveryDay) ? p.deliveryDay : '',
        'Account created at': now, 'Email': email, 'Password salt': salt, 'Password hash': hashPassword(p.password, salt), 'Sessions': '[]'
      });
      let row = readRow(sheet, findRow(sheet, phone));
      row = claimOrders(book, sheet, row, p.claimOrders);
      const token = startSession(sheet, row);
      return accountResponse(book, readRow(sheet, findRow(sheet, phone)), token);
    });
  },
  login(book, p) {
    const phone = normalisePhone(p.phone);
    if (!phone || typeof p.password !== 'string') return json({ ok: false, error: 'Enter your phone number and password.' });
    if (tooManyAttempts(phone)) return json({ ok: false, error: 'Too many wrong attempts. Try again in 15 minutes.' });
    return withLock(() => {
      const sheet = customersSheet(book);
      const rowNumber = findRow(sheet, phone);
      const row = rowNumber ? readRow(sheet, rowNumber) : null;
      if (!row || !row['Password hash'] || hashPassword(p.password, row['Password salt']) !== row['Password hash']) {
        recordFailure(phone);
        return json({ ok: false, error: 'Phone number or password is not correct.' });
      }
      attemptsCache().remove('fail:' + phone);
      const claimed = claimOrders(book, sheet, row, p.claimOrders);
      const token = startSession(sheet, claimed);
      return accountResponse(book, readRow(sheet, rowNumber), token);
    });
  },
  account(book, p) {
    const row = accountFromToken(book, p.token);
    if (!row) return json({ ok: false, error: 'Please log in again.', loggedOut: true });
    return accountResponse(book, row, p.token);
  },
  updateAccount(book, p) {
    return withLock(() => {
      const row = accountFromToken(book, p.token);
      if (!row) return json({ ok: false, error: 'Please log in again.', loggedOut: true });
      const name = clean(p.name);
      if (!name) return json({ ok: false, error: 'Enter your name.' });
      const email = p.email === undefined ? (row.Email || '') : cleanEmail(p.email);
      if (email === null) return json({ ok: false, error: 'Enter a valid email address, or leave it empty.' });
      const sheet = customersSheet(book);
      writeRecord(sheet, { 'Customer ID': row['Customer ID'], 'Name': name, 'Email': email, 'Address': clean(p.address), 'Delivery day': ['Monday', 'Wednesday', 'Friday'].includes(p.deliveryDay) ? p.deliveryDay : '' });
      return accountResponse(book, readRow(sheet, findRow(sheet, row['Customer ID'])), p.token);
    });
  },
  changePassword(book, p) {
    return withLock(() => {
      const row = accountFromToken(book, p.token);
      if (!row) return json({ ok: false, error: 'Please log in again.', loggedOut: true });
      if (hashPassword(String(p.currentPassword || ''), row['Password salt']) !== row['Password hash']) return json({ ok: false, error: 'Your current password is not correct.' });
      if (!validPassword(p.newPassword)) return json({ ok: false, error: 'Use a new password of at least 6 characters.' });
      const sheet = customersSheet(book);
      const salt = randomToken().slice(0, 16);
      writeRecord(sheet, { 'Customer ID': row['Customer ID'], 'Password salt': salt, 'Password hash': hashPassword(p.newPassword, salt), 'Sessions': '[]', 'Reset code': '' });
      sendPasswordChangedEmail(row);
      const token = startSession(sheet, readRow(sheet, findRow(sheet, row['Customer ID'])));
      return accountResponse(book, readRow(sheet, findRow(sheet, row['Customer ID'])), token);
    });
  },
  claimOrder(book, p) {
    return withLock(() => {
      const row = accountFromToken(book, p.token);
      if (!row) return json({ ok: false, error: 'Please log in again.', loggedOut: true });
      const sheet = customersSheet(book);
      const before = parseClaims(row).length;
      const updated = claimOrders(book, sheet, row, [p.orderId]);
      if (parseClaims(updated).length === before) return json({ ok: false, error: 'No order with that number was placed with your phone number.' });
      return accountResponse(book, updated, p.token);
    });
  },
  requestPasswordReset(book, p) {
    const phone = normalisePhone(p.phone);
    if (phone.length < 10) return json({ ok: false, error: 'Enter the phone number you signed up with.' });
    const cache = attemptsCache();
    if (cache.get('resetwait:' + phone)) return json({ ok: false, error: 'Please wait a minute before asking for another code.' });
    const sent = Number(cache.get('resetsent:' + phone) || 0);
    if (sent >= 3) return json({ ok: false, error: 'Too many codes requested. Try again in an hour, or message us on WhatsApp.' });
    return withLock(() => {
      const sheet = customersSheet(book);
      const rowNumber = findRow(sheet, phone);
      const row = rowNumber ? readRow(sheet, rowNumber) : null;
      if (!row || !row['Password hash']) return json({ ok: false, error: 'No account uses this phone number. Check it, or create an account.', noAccount: true });
      if (!row.Email) return json({ ok: true, noEmail: true });
      const code = sixDigitCode();
      writeRecord(sheet, { 'Customer ID': phone, 'Reset code': JSON.stringify({ h: resetCodeHash(phone, code), e: Date.now() + RESET_MINUTES * 60000, a: 0 }) });
      if (!sendResetCode(row, code)) {
        writeRecord(sheet, { 'Customer ID': phone, 'Reset code': '' });
        return json({ ok: false, error: 'We could not send the email right now. Message us on WhatsApp instead.', emailFailed: true });
      }
      cache.put('resetwait:' + phone, '1', 60);
      cache.put('resetsent:' + phone, String(sent + 1), 3600);
      return json({ ok: true, sent: true, email: maskEmail(row.Email), minutes: RESET_MINUTES });
    });
  },
  resetPassword(book, p) {
    const phone = normalisePhone(p.phone);
    const code = String(p.code || '').replace(/\D/g, '');
    if (code.length !== 6) return json({ ok: false, error: 'Enter the 6-digit code from your email.' });
    if (!validPassword(p.newPassword)) return json({ ok: false, error: 'Use a new password of at least 6 characters.' });
    return withLock(() => {
      const sheet = customersSheet(book);
      const rowNumber = findRow(sheet, phone);
      const row = rowNumber ? readRow(sheet, rowNumber) : null;
      let saved = null;
      try { saved = JSON.parse((row && row['Reset code']) || 'null'); } catch (e) {}
      if (!row || !saved || !saved.h) return json({ ok: false, error: 'Request a new code to reset your password.', expired: true });
      if (Number(saved.e) < Date.now()) { writeRecord(sheet, { 'Customer ID': phone, 'Reset code': '' }); return json({ ok: false, error: 'This code has expired. Request a new one.', expired: true }); }
      if (saved.h !== resetCodeHash(phone, code)) {
        saved.a = Number(saved.a || 0) + 1;
        if (saved.a >= 5) { writeRecord(sheet, { 'Customer ID': phone, 'Reset code': '' }); return json({ ok: false, error: 'Too many wrong codes. Request a new one.', expired: true }); }
        writeRecord(sheet, { 'Customer ID': phone, 'Reset code': JSON.stringify(saved) });
        return json({ ok: false, error: `That code is not correct. ${5 - saved.a} ${5 - saved.a === 1 ? 'try' : 'tries'} left.` });
      }
      const salt = randomToken().slice(0, 16);
      writeRecord(sheet, { 'Customer ID': phone, 'Password salt': salt, 'Password hash': hashPassword(p.newPassword, salt), 'Sessions': '[]', 'Reset code': '' });
      attemptsCache().remove('fail:' + phone);
      sendPasswordChangedEmail(row);
      const fresh = claimOrders(book, sheet, readRow(sheet, rowNumber), p.claimOrders);
      const token = startSession(sheet, fresh);
      return accountResponse(book, readRow(sheet, rowNumber), token);
    });
  },
  logout(book, p) {
    return withLock(() => {
      const row = accountFromToken(book, p.token);
      if (row) {
        const hash = sha256(String(p.token).split('.')[1]);
        writeRecord(customersSheet(book), { 'Customer ID': row['Customer ID'], 'Sessions': JSON.stringify(parseSessions(row).filter(s => s.h !== hash)) });
      }
      return json({ ok: true });
    });
  }
};

/* ---------- Savings goals (contribute towards a package) ----------
 * A customer (logged in) sets a goal: a package, or a custom amount. They add
 * money any time; each contribution waits for the owner to confirm the
 * transfer, like order payments. Only confirmed money counts as saved.
 * A package goal's target is the package's current price plus delivery, so a
 * reached goal can be turned into a fully paid order in one step. Money held
 * in savings is not a sale until it is redeemed.
 */
const SAVINGS_ACTIVE = ['Active'];
const FREQUENCY_DAYS = { Weekly: 7, Fortnightly: 14, Monthly: 30.4 };

function savingsMinimum() { return Number(PROPS.getProperty('SAVINGS_MIN') || 1000); }

function newId(prefix) {
  return `${prefix}-${Date.now().toString(36).toUpperCase()}${Math.random().toString(36).slice(2, 5).toUpperCase()}`;
}

function packageForGoal(book, packageId) {
  return readRows(book.getSheetByName('Packages')).find(row => String(row['Package ID']) === String(packageId)) || null;
}

function goalTarget(book, plan, settings) {
  if (plan['Goal type'] === 'package') {
    const pack = packageForGoal(book, plan['Package ID']);
    const price = pack ? Number(pack['Price (₦)'] || 0) : Number(plan['Target (₦)'] || 0);
    return { target: price + settings.deliveryFee, price, delivery: settings.deliveryFee, available: Boolean(pack) && String(pack.Available).toLowerCase() !== 'false', name: pack ? pack.Name : plan['Goal name'], image: pack ? pack['Image URL'] : '' };
  }
  return { target: Number(plan['Target (₦)'] || 0), price: Number(plan['Target (₦)'] || 0), delivery: 0, available: true, name: plan['Goal name'] || 'My savings', image: '' };
}

function planView(book, plan, contributions, settings) {
  const mine = contributions.filter(c => String(c['Plan ID']) === String(plan['Plan ID']));
  const confirmed = mine.filter(c => c.Status === 'Confirmed').reduce((sum, c) => sum + Number(c['Amount (₦)'] || 0), 0);
  const pending = mine.filter(c => c.Status === 'Pending').reduce((sum, c) => sum + Number(c['Amount (₦)'] || 0), 0);
  const goal = goalTarget(book, plan, settings);
  const remaining = Math.max(0, goal.target - confirmed);
  const status = plan.Status === 'Active' && goal.target > 0 && confirmed >= goal.target ? 'Goal reached' : plan.Status;
  // Projection: from the plan if there is one, otherwise from the saver's pace so far.
  const planned = Number(plan['Planned amount (₦)'] || 0);
  const every = FREQUENCY_DAYS[plan.Frequency] || 0;
  const confirmedDates = mine.filter(c => c.Status === 'Confirmed').map(c => new Date(c['Reviewed at'] || c['Submitted at']).getTime()).filter(Boolean).sort();
  let projectedAt = '';
  if (remaining > 0 && planned > 0 && every) projectedAt = new Date(Date.now() + Math.ceil(remaining / planned) * every * 864e5).toISOString();
  else if (remaining > 0 && confirmedDates.length >= 2) {
    const days = Math.max(1, (Date.now() - confirmedDates[0]) / 864e5);
    const perDay = confirmed / days;
    if (perDay > 0) projectedAt = new Date(Date.now() + remaining / perDay * 864e5).toISOString();
  }
  return {
    id: plan['Plan ID'], goalType: plan['Goal type'], packageId: plan['Package ID'] || '', name: goal.name, image: goal.image,
    target: goal.target, price: goal.price, delivery: goal.delivery, packageAvailable: goal.available,
    confirmed, pending, remaining, percent: goal.target ? Math.min(100, Math.floor(confirmed / goal.target * 1000) / 10) : 0,
    status, frequency: plan.Frequency || 'Flexible', planned, projectedAt, orderId: plan['Order ID'] || '', note: plan.Note || '',
    createdAt: plan['Created at'] ? new Date(plan['Created at']).toISOString() : '',
    contributions: mine.map(c => ({ id: c['Contribution ID'], amount: Number(c['Amount (₦)'] || 0), status: c.Status, reference: c.Reference || '', source: c.Source || '', note: c.Note || '', submittedAt: c['Submitted at'] ? new Date(c['Submitted at']).toISOString() : '', reviewedAt: c['Reviewed at'] ? new Date(c['Reviewed at']).toISOString() : '' }))
      .sort((a, b) => String(b.submittedAt).localeCompare(String(a.submittedAt)))
  };
}

function savingsForAccount(book, account) {
  const id = String(account['Customer ID']);
  const settings = publicSettings();
  const contributions = readRows(book.getSheetByName('Contributions')).filter(c => String(c['Customer ID']) === id);
  const plans = readRows(book.getSheetByName('Savings')).filter(p => String(p['Customer ID']) === id).map(p => planView(book, p, contributions, settings));
  plans.sort((a, b) => (['Goal reached', 'Active'].includes(b.status) - ['Goal reached', 'Active'].includes(a.status)) || String(b.createdAt).localeCompare(String(a.createdAt)));
  return { ok: true, plans, minimum: savingsMinimum(), paymentInstructions: settings.paymentInstructions, deliveryFee: settings.deliveryFee };
}

function savingsOwnerView(book) {
  const settings = publicSettings();
  const contributions = readRows(book.getSheetByName('Contributions'));
  return readRows(book.getSheetByName('Savings')).map(p => ({ ...planView(book, p, contributions, settings), customerName: p['Customer name'] || '', phone: p.Phone || '' }));
}

function ownPlan(book, account, planId) {
  const sheet = ensureSheet(book, 'Savings');
  const row = findRow(sheet, String(planId || ''));
  if (!row) return null;
  const plan = readRow(sheet, row);
  return String(plan['Customer ID']) === String(account['Customer ID']) ? plan : null;
}

function withAccount(book, payload, fn) {
  return withLock(() => {
    const account = accountFromToken(book, payload.token);
    if (!account) return json({ ok: false, error: 'Please log in again.', loggedOut: true });
    const result = fn(account);
    return result && result.ok === false ? json(result) : json(savingsForAccount(book, account));
  });
}

Object.assign(ACCOUNT_ACTIONS, {
  savingsList(book, p) {
    const account = accountFromToken(book, p.token);
    if (!account) return json({ ok: false, error: 'Please log in again.', loggedOut: true });
    return json(savingsForAccount(book, account));
  },
  savingsCreate(book, p) {
    return withAccount(book, p, account => {
      const sheet = ensureSheet(book, 'Savings');
      const active = readRows(sheet).filter(r => String(r['Customer ID']) === String(account['Customer ID']) && r.Status === 'Active');
      if (active.length >= 3) return { ok: false, error: 'You can have up to 3 savings goals at a time.' };
      const isPackage = Boolean(p.packageId);
      const pack = isPackage ? packageForGoal(book, p.packageId) : null;
      if (isPackage && !pack) return { ok: false, error: 'That package is no longer available.' };
      if (isPackage && active.some(r => String(r['Package ID']) === String(p.packageId))) return { ok: false, error: 'You already have a goal for this package.' };
      const target = isPackage ? Number(pack['Price (₦)'] || 0) : Math.floor(Number(p.targetAmount) || 0);
      if (!isPackage && target < savingsMinimum()) return { ok: false, error: `Set a goal of at least ${naira(savingsMinimum())}.` };
      const frequency = ['Weekly', 'Fortnightly', 'Monthly'].includes(p.frequency) ? p.frequency : 'Flexible';
      const now = new Date().toISOString();
      writeRecord(sheet, {
        'Plan ID': newId('SAV'), 'Customer ID': account['Customer ID'], 'Customer name': account.Name, 'Phone': account.Phone,
        'Goal type': isPackage ? 'package' : 'custom', 'Package ID': isPackage ? pack['Package ID'] : '',
        'Goal name': isPackage ? pack.Name : (clean(p.goalName) || 'My savings').slice(0, 60), 'Target (₦)': target,
        'Frequency': frequency, 'Planned amount (₦)': frequency === 'Flexible' ? 0 : Math.max(0, Math.floor(Number(p.plannedAmount) || 0)),
        'Status': 'Active', 'Created at': now, 'Updated at': now
      });
      return { ok: true };
    });
  },
  savingsContribute(book, p) {
    return withAccount(book, p, account => {
      const plan = ownPlan(book, account, p.planId);
      if (!plan) return { ok: false, error: 'Savings goal not found.' };
      if (plan.Status !== 'Active') return { ok: false, error: 'This goal is closed. Start a new goal to keep saving.' };
      const amount = Math.floor(Number(p.amount) || 0);
      if (amount < savingsMinimum()) return { ok: false, error: `The smallest contribution is ${naira(savingsMinimum())}.` };
      if (amount > 50000000) return { ok: false, error: 'That amount is too large for one contribution.' };
      const pendingCount = readRows(book.getSheetByName('Contributions')).filter(c => String(c['Plan ID']) === String(plan['Plan ID']) && c.Status === 'Pending').length;
      if (pendingCount >= 5) return { ok: false, error: 'You have 5 contributions waiting for confirmation. Please wait for them to be confirmed.' };
      const id = newId('CON');
      writeRecord(ensureSheet(book, 'Contributions'), {
        'Contribution ID': id, 'Plan ID': plan['Plan ID'], 'Customer ID': account['Customer ID'], 'Amount (₦)': amount, 'Status': 'Pending',
        'Reference': clean(p.reference).slice(0, 80), 'Source': 'Customer transfer', 'Submitted at': new Date().toISOString()
      });
      sendOwnerAlert(`Savings payment to check: ${naira(amount)} from ${account.Name}`, [
        `${account.Name} (${account.Phone}) says they sent ${naira(amount)} towards "${plan['Goal name']}".`,
        p.reference ? `Transfer reference: ${clean(p.reference)}` : 'No transfer reference given.',
        'Check your bank, then confirm it in the owner app (More › Savings).'
      ]);
      return { ok: true };
    });
  },
  savingsChangeGoal(book, p) {
    return withAccount(book, p, account => {
      const plan = ownPlan(book, account, p.planId);
      if (!plan || plan.Status !== 'Active') return { ok: false, error: 'Savings goal not found.' };
      const pack = packageForGoal(book, p.packageId);
      if (!pack) return { ok: false, error: 'That package is no longer available.' };
      writeRecord(ensureSheet(book, 'Savings'), { 'Plan ID': plan['Plan ID'], 'Goal type': 'package', 'Package ID': pack['Package ID'], 'Goal name': pack.Name, 'Target (₦)': Number(pack['Price (₦)'] || 0), 'Updated at': new Date().toISOString() });
      return { ok: true };
    });
  },
  savingsUpdatePlan(book, p) {
    return withAccount(book, p, account => {
      const plan = ownPlan(book, account, p.planId);
      if (!plan || plan.Status !== 'Active') return { ok: false, error: 'Savings goal not found.' };
      const frequency = ['Weekly', 'Fortnightly', 'Monthly'].includes(p.frequency) ? p.frequency : 'Flexible';
      writeRecord(ensureSheet(book, 'Savings'), { 'Plan ID': plan['Plan ID'], 'Frequency': frequency, 'Planned amount (₦)': frequency === 'Flexible' ? 0 : Math.max(0, Math.floor(Number(p.plannedAmount) || 0)), 'Updated at': new Date().toISOString() });
      return { ok: true };
    });
  },
  savingsRedeem(book, p) {
    return withAccount(book, p, account => {
      const plan = ownPlan(book, account, p.planId);
      if (!plan || plan.Status !== 'Active') return { ok: false, error: 'Savings goal not found.' };
      if (plan['Goal type'] !== 'package') return { ok: false, error: 'Choose a package for this goal first.' };
      const settings = publicSettings();
      const contributions = readRows(book.getSheetByName('Contributions'));
      const view = planView(book, plan, contributions, settings);
      if (view.confirmed < view.target) return { ok: false, error: `You need ${naira(view.target - view.confirmed)} more of confirmed savings.` };
      if (!view.packageAvailable) return { ok: false, error: 'This package is currently unavailable. Contact us or choose another package.' };
      const priced = priceLines(book, [{ kind: 'package', id: plan['Package ID'], quantity: 1, installments: 0 }]);
      if (priced.error) return { ok: false, error: priced.error };
      const orders = ensureSheet(book, 'Orders');
      const id = newId('TBM');
      const now = new Date().toISOString();
      const total = priced.subtotal + settings.deliveryFee;
      const order = {
        'Order ID': id, 'Customer name': account.Name, 'Phone': account.Phone, 'Address': clean(p.address) || account.Address || '',
        'Items': priced.lines.map(line => `${line.qty} × ${line.name}`).join(', '),
        'Delivery day': ['Monday', 'Wednesday', 'Friday'].includes(p.deliveryDay) ? p.deliveryDay : (account['Delivery day'] || 'Wednesday'),
        'Urgent': false, 'Urgent fee (₦)': 0, 'Subtotal (₦)': priced.subtotal, 'Cost (₦)': priced.cost, 'Dispatch fee (₦)': settings.deliveryFee,
        'Total (₦)': total, 'Balance (₦)': 0, 'Payment status': 'Paid from savings', 'Order status': 'Payment confirmed',
        'Pay small small payments': 0, 'Payments confirmed': 1, 'Internal note': `Paid from savings goal ${plan['Plan ID']}`, 'Substitution note': '',
        'Packing checked': false, 'Picked items': '[]', 'Lines': JSON.stringify(priced.lines), 'Created at': now, 'Paid at': now, 'Updated at': now,
        'Account': String(account['Customer ID'])
      };
      if (!order.Address) return { ok: false, error: 'Add your delivery address first.' };
      writeRecord(orders, order);
      decrementStock(ensureSheet(book, 'Products'), priced.need);
      const savings = ensureSheet(book, 'Savings');
      writeRecord(savings, { 'Plan ID': plan['Plan ID'], 'Status': 'Redeemed', 'Order ID': id, 'Updated at': now });
      const leftover = view.confirmed - total;
      if (leftover > 0) {
        const carryId = newId('SAV');
        writeRecord(savings, { 'Plan ID': carryId, 'Customer ID': account['Customer ID'], 'Customer name': account.Name, 'Phone': account.Phone, 'Goal type': 'custom', 'Goal name': 'Savings carried over', 'Target (₦)': 0, 'Frequency': 'Flexible', 'Planned amount (₦)': 0, 'Status': 'Active', 'Note': `Left over from ${plan['Plan ID']}`, 'Created at': now, 'Updated at': now });
        writeRecord(ensureSheet(book, 'Contributions'), { 'Contribution ID': newId('CON'), 'Plan ID': carryId, 'Customer ID': account['Customer ID'], 'Amount (₦)': leftover, 'Status': 'Confirmed', 'Source': 'Carried over', 'Note': `From goal ${plan['Plan ID']}`, 'Submitted at': now, 'Reviewed at': now });
      }
      sendOwnerAlert(`Savings redeemed: ${id} · ${naira(total)}`, [`${account.Name} (${account.Phone}) used their savings for ${order.Items}.`, `Order ${id} is paid and ready to pick for ${order['Delivery day']}.`]);
      return { ok: true };
    });
  }
});

function reviewContribution(book, p) {
  const sheet = ensureSheet(book, 'Contributions');
  const row = findRow(sheet, String(p.contributionId || ''));
  if (!row) return { ok: false, error: 'Contribution not found.' };
  const c = readRow(sheet, row);
  if (c.Status !== 'Pending') return { ok: false, error: `This contribution is already ${String(c.Status).toLowerCase()}.` };
  const confirm = p.decision === 'confirm';
  writeRecord(sheet, { 'Contribution ID': c['Contribution ID'], 'Status': confirm ? 'Confirmed' : 'Rejected', 'Note': clean(p.note) || (confirm ? '' : 'Payment not found'), 'Reviewed at': new Date().toISOString() });
  return { ok: true, savings: savingsOwnerView(book) };
}

function recordContribution(book, p) {
  const planRow = findRow(ensureSheet(book, 'Savings'), String(p.planId || ''));
  if (!planRow) return { ok: false, error: 'Savings goal not found.' };
  const plan = readRow(ensureSheet(book, 'Savings'), planRow);
  if (plan.Status !== 'Active') return { ok: false, error: 'This goal is closed.' };
  const amount = Math.floor(Number(p.amount) || 0);
  if (amount <= 0) return { ok: false, error: 'Enter the amount received.' };
  const now = new Date().toISOString();
  writeRecord(ensureSheet(book, 'Contributions'), { 'Contribution ID': newId('CON'), 'Plan ID': plan['Plan ID'], 'Customer ID': plan['Customer ID'], 'Amount (₦)': amount, 'Status': 'Confirmed', 'Reference': clean(p.reference).slice(0, 80), 'Source': 'Recorded by owner', 'Note': clean(p.note), 'Submitted at': now, 'Reviewed at': now });
  return { ok: true, savings: savingsOwnerView(book) };
}

function cancelSavingsPlan(book, p) {
  const sheet = ensureSheet(book, 'Savings');
  const row = findRow(sheet, String(p.planId || ''));
  if (!row) return { ok: false, error: 'Savings goal not found.' };
  const plan = readRow(sheet, row);
  if (plan.Status !== 'Active') return { ok: false, error: 'This goal is already closed.' };
  writeRecord(sheet, { 'Plan ID': plan['Plan ID'], 'Status': 'Cancelled', 'Note': clean(p.note) || 'Cancelled by owner — refund due', 'Updated at': new Date().toISOString() });
  return { ok: true, savings: savingsOwnerView(book) };
}

// Sheet menu: give a customer a temporary password (e.g. sent on WhatsApp).
function resetCustomerPassword() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.prompt("Reset a customer's password", 'Customer phone number:', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  const phone = normalisePhone(answer.getResponseText());
  const sheet = customersSheet(spreadsheet());
  const rowNumber = findRow(sheet, phone);
  if (!rowNumber || !readRow(sheet, rowNumber)['Password hash']) { ui.alert('No customer account uses that phone number.'); return; }
  const temporary = String(Math.floor(100000 + Math.random() * 900000)) + 'tb';
  const salt = randomToken().slice(0, 16);
  writeRecord(sheet, { 'Customer ID': phone, 'Password salt': salt, 'Password hash': hashPassword(temporary, salt), 'Sessions': '[]' });
  attemptsCache().remove('fail:' + phone);
  ui.alert(`Temporary password for ${phone}:\n\n${temporary}\n\nSend it to the customer. They should change it in Account › Change password.`);
}

/* ---------- Helpers ---------- */

function spreadsheet() {
  const id = PROPS.getProperty('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function publicSettings() {
  return { deliveryFee: Number(PROPS.getProperty('DISPATCH_FEE') || 0), urgentFee: Number(PROPS.getProperty('URGENT_FEE') || 0), paymentInstructions: PROPS.getProperty('PAYMENT_INSTRUCTIONS') || '', whatsApp: PROPS.getProperty('WHATSAPP') || '' };
}

function ownerSettings() {
  return { ...publicSettings(), savingsMin: savingsMinimum(), unpaidExpiryDays: expiryDays(), alertEmail: PROPS.getProperty('ALERT_EMAIL') || '', photoSigning: Boolean(PROPS.getProperty('CLOUDINARY_API_KEY') && PROPS.getProperty('CLOUDINARY_API_SECRET')) };
}

function ownerKey() {
  let key = PROPS.getProperty('OWNER_API_KEY');
  if (!key) { key = `tbm-${Utilities.getUuid().replace(/-/g, '')}`; PROPS.setProperty('OWNER_API_KEY', key); }
  return key;
}

function ownerRequest(values) {
  const expected = PROPS.getProperty('OWNER_API_KEY');
  return Boolean(expected && values && values.key && values.key === expected);
}

function clean(value) {
  // Removes characters that could form HTML tags; '&' is kept so names like "M&S" read correctly.
  return String(value ?? '').replace(/[<>"`]/g, '').replace(/'/g, '’').trim().slice(0, 500);
}

function normalisePhone(value) {
  // Nigeria +234 and UK +44 numbers are stored in local form (0…) so every format matches.
  const digits = String(value || '').replace(/\D/g, '').replace(/^00/, '');
  if (/^234\d{10}$/.test(digits)) return '0' + digits.slice(3);
  if (/^44\d{10}$/.test(digits)) return '0' + digits.slice(2);
  return digits.replace(/^([1-9])/, '0$1');
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function upsertRecord(sheet, record) { return withLock(() => json(writeRecord(sheet, record))); }

// Updates only the columns present in the record; everything else in the row is kept.
function writeRecord(sheet, record) {
  const headers = headerRow(sheet);
  const row = findRow(sheet, String(record[headers[0]] || ''));
  const current = row ? sheet.getRange(row, 1, 1, headers.length).getValues()[0] : [];
  const values = headers.map((header, index) => header in record ? (record[header] ?? '') : (current[index] ?? ''));
  if (row) sheet.getRange(row, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);
  return { ok: true, row: row || sheet.getLastRow() };
}

function headerRow(sheet) { return sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0]; }

function readRow(sheet, row) {
  const headers = headerRow(sheet);
  const values = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
  return Object.fromEntries(headers.map((header, index) => [header, values[index]]));
}

function findRow(sheet, id) {
  if (!id || sheet.getLastRow() < 2) return null;
  const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat();
  const offset = ids.findIndex(value => String(value) === String(id));
  return offset === -1 ? null : offset + 2;
}

function readRows(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const [headers, ...rows] = sheet.getDataRange().getValues();
  return rows.filter(row => row[0] !== '' && row[0] !== null).map(row => Object.fromEntries(headers.map((header, index) => [header, row[index]])));
}

function ensureSheet(book, name) {
  if (!name || !SHEET_HEADERS[name]) return null;
  let sheet = book.getSheetByName(name);
  if (sheet) {
    const current = sheet.getLastColumn() ? headerRow(sheet) : [];
    const missing = SHEET_HEADERS[name].filter(header => !current.includes(header));
    if (missing.length) {
      // New headers go after the last named column. If empty columns were deleted,
      // add room first so writing past the edge of the tab can't fail.
      let last = current.length;
      while (last > 0 && !String(current[last - 1]).trim()) last--;
      const needed = last + missing.length - sheet.getMaxColumns();
      if (needed > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), needed);
      sheet.getRange(1, last + 1, 1, missing.length).setValues([missing]);
    }
    return sheet;
  }
  sheet = book.insertSheet(name);
  sheet.getRange(1, 1, 1, SHEET_HEADERS[name].length).setValues([SHEET_HEADERS[name]]);
  sheet.setFrozenRows(1);
  return sheet;
}

function styleHeader(sheet) {
  const width = sheet.getLastColumn();
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, width).setFontWeight('bold').setFontColor('#ffffff').setBackground('#805d37');
  sheet.autoResizeColumns(1, width);
}

function notify(message) {
  Logger.log(message);
  try { SpreadsheetApp.getUi().alert(message); } catch (e) {}
  return message;
}

function json(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function jsonp(callback, data) {
  const safe = String(callback).replace(/[^\w$.]/g, '');
  return ContentService.createTextOutput(`${safe}(${JSON.stringify(data)})`).setMimeType(ContentService.MimeType.JAVASCRIPT);
}
