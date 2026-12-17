/*
 * Treasures by Mudaso — savings goals (v79)
 * Customers save towards a package (or a custom amount) with as many
 * contributions as they like. Each contribution waits for the owner to confirm
 * the transfer; only confirmed money counts. Progress is shown on the goal, while
 * paying (before → after preview), and on every package. A reached package goal
 * turns into a fully paid order in one tap.
 * Loads after business.js and extends it.
 */
const savingsStorageKey = 'treasures-savings';
const ownerSavingsStorageKey = 'treasures-owner-savings';
const SAVINGS_PAGES = ['savings', 'savings-new', 'savings-goal', 'savings-add', 'savings-redeem'];
const FREQUENCIES = [['Flexible', 'Any time'], ['Weekly', 'Weekly'], ['Fortnightly', 'Every 2 weeks'], ['Monthly', 'Monthly']];
const PERIOD_DAYS = { Weekly: 7, Fortnightly: 14, Monthly: 30.4 };
SAVINGS_PAGES.forEach(page => { if (!CUSTOMER_PAGES.includes(page)) CUSTOMER_PAGES.push(page); });

let savings = readJson(savingsStorageKey, null);           // { plans, minimum, paymentInstructions, deliveryFee }
let savingsLoading = false;
let savingsFocus = { planId: '', packageId: '', lastAmount: 0 };
let ownerSavings = readJson(ownerSavingsStorageKey, []);
let ownerSavingsFilter = 'open';

function saveSavingsCache() { try { savings ? localStorage.setItem(savingsStorageKey, JSON.stringify(savings)) : localStorage.removeItem(savingsStorageKey); } catch (e) {} }
const svDate = value => value ? new Date(value).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' }) : '';
const svPct = value => `${Math.round(Number(value) || 0)}%`;
const minimumContribution = () => Number(savings?.minimum || businessRules.savingsMin || 1000);
const activePlans = () => (savings?.plans || []).filter(p => ['Active', 'Goal reached'].includes(p.status));
const planById = id => (savings?.plans || []).find(p => p.id === id);
const planForPackage = id => activePlans().find(p => p.packageId === id);
const totalSaved = () => activePlans().reduce((sum, p) => sum + p.confirmed, 0);
const totalPending = () => activePlans().reduce((sum, p) => sum + p.pending, 0);
const packagePrice = item => Number(String(item?.price || 0).replace(/[^0-9]/g, ''));
const deliveryFeeNow = () => Number(savings?.deliveryFee ?? businessRules.deliveryFee ?? 0);

async function loadSavings(rerender) {
  if (!accountSession || savingsLoading) return;
  savingsLoading = true;
  const res = await accountCall({ action: 'savingsList', token: accountSession.token });
  savingsLoading = false;
  if (!res.ok) return;
  savings = res; saveSavingsCache();
  if (rerender && (SAVINGS_PAGES.includes(renderedAppPage) || ['packages', 'package-detail', 'account'].includes(renderedAppPage))) render(renderedAppPage);
}

async function savingsCall(body, form) {
  const button = form?.querySelector('[type="submit"]');
  if (button) { button.disabled = true; button.dataset.label = button.textContent; button.textContent = 'Please wait…'; }
  const res = await accountCall({ ...body, token: accountSession?.token });
  if (button) { button.disabled = false; button.textContent = button.dataset.label; }
  if (res.ok) { savings = res; saveSavingsCache(); }
  else if (!res.loggedOut) showToast(res.error || 'Something went wrong. Please try again.');
  return res;
}

/* ---------- Visual building blocks ---------- */

function progressRing(percent, size = 76, stroke = 8, label = true) {
  const r = (size - stroke) / 2, c = 2 * Math.PI * r, value = Math.max(0, Math.min(100, Number(percent) || 0));
  return `<svg class="sv-ring" width="${size}" height="${size}" viewBox="0 0 ${size} ${size}" role="img" aria-label="${svPct(value)} saved"><circle cx="${size / 2}" cy="${size / 2}" r="${r}" class="sv-ring-track" stroke-width="${stroke}"/><circle cx="${size / 2}" cy="${size / 2}" r="${r}" class="sv-ring-value ${value >= 100 ? 'done' : ''}" stroke-width="${stroke}" stroke-dasharray="${c}" stroke-dashoffset="${c * (1 - value / 100)}" transform="rotate(-90 ${size / 2} ${size / 2})"/>${label ? `<text x="50%" y="50%" dominant-baseline="central" text-anchor="middle" class="sv-ring-label" style="font-size:${Math.round(size / 4.4)}px">${svPct(value)}</text>` : ''}</svg>`;
}

// Saved (solid) + waiting confirmation (striped) + this payment (highlight).
function progressBar(plan, extra = 0) {
  const target = plan.target || 1;
  const part = v => Math.max(0, Math.min(100, v / target * 100));
  const saved = part(plan.confirmed), pending = Math.min(100 - saved, part(plan.pending)), adding = Math.min(100 - saved - pending, part(extra));
  return `<div class="sv-bar" role="img" aria-label="${svPct(saved)} saved"><i class="saved" style="width:${saved}%"></i><i class="pending" style="width:${pending}%"></i><i class="adding" style="width:${adding}%"></i>${[25, 50, 75].map(m => `<b style="left:${m}%"></b>`).join('')}</div>`;
}

function statusChip(status) {
  const cls = { 'Goal reached': 'reached', Redeemed: 'done', Cancelled: 'closed', Pending: 'pending', Confirmed: 'done', Rejected: 'closed' }[status] || 'active';
  const text = { Pending: 'Awaiting confirmation' }[status] || status;
  return `<em class="sv-chip ${cls}">${esc(text)}</em>`;
}

function projectionText(plan) {
  if (!plan.target) return 'Choose a package or amount to aim for.';
  if (plan.status === 'Goal reached') return 'Goal reached — ready to use.';
  if (plan.projectedAt) return `On track to finish around ${svDate(plan.projectedAt)}.`;
  return plan.planned ? '' : 'Save at your own pace.';
}

function savingsIcon() {
  return '<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 11a7 6 0 0 1 13.2-2.6L20 8v4l-2 .8A7 6 0 0 1 14 17v3h-3v-2.2a7.6 7.6 0 0 1-2 0V20H6v-3.2A6 6 0 0 1 4 11Z"/><path d="M9.5 8.5h4"/><circle cx="15.5" cy="11" r=".6" fill="currentColor"/></svg>';
}

/* ---------- Customer pages ---------- */

function savingsShell(body, back = 'home') {
  return `<section class="screen savings-screen">${customerHeader(back)}${body}</section>${customerNav('savings')}`;
}

function savingsLoggedOut() {
  return savingsShell(`<div class="eyebrow">Save small, get your package</div><h1>Savings goals</h1>
  <p class="muted">Set a goal for any package, add money whenever you can, and watch your progress grow. When you reach it, your package is ready — fully paid.</p>
  <div class="sv-how"><div><b>1</b><span>Pick a package or an amount</span></div><div><b>2</b><span>Add money any time — big or small</span></div><div><b>3</b><span>Reach 100% and order in one tap</span></div></div>
  <button class="button" data-sv-login>Log in or create an account to start</button>
  <p class="account-guest">Savings are kept safely on your account so you can follow them on any phone.</p>`);
}

function goalCard(plan) {
  const open = !plan.target;
  return `<article class="sv-goal ${plan.status === 'Goal reached' ? 'reached' : ''}">
    <button class="sv-goal-main" data-sv-goal="${esc(plan.id)}">${progressRing(plan.percent, 68, 7)}<div><b>${esc(plan.name)}</b><span>${open ? `${money(plan.confirmed)} saved` : `${money(plan.confirmed)} of ${money(plan.target)}`}</span><small>${esc(projectionText(plan))}</small></div>${statusChip(plan.status)}</button>
    ${open ? '' : progressBar(plan)}
    ${plan.pending ? `<p class="sv-pending-note">${money(plan.pending)} awaiting confirmation</p>` : ''}
    <div class="sv-goal-actions">${plan.status === 'Goal reached' && plan.goalType === 'package' ? `<button class="button" data-sv-redeem="${esc(plan.id)}">Use my savings</button>` : `<button class="button" data-sv-add="${esc(plan.id)}">Add money</button>`}<button class="button secondary" data-sv-goal="${esc(plan.id)}">Details</button></div>
  </article>`;
}

function savingsHome() {
  if (!accountSession) return savingsLoggedOut();
  if (!savings) { loadSavings(true); return savingsShell('<div class="eyebrow">My savings</div><h1>Loading your goals…</h1>'); }
  const plans = activePlans();
  const closed = (savings.plans || []).filter(p => !['Active', 'Goal reached'].includes(p.status));
  const hero = `<section class="sv-hero"><span>Total saved</span><b>${money(totalSaved())}</b>${totalPending() ? `<small>+ ${money(totalPending())} awaiting confirmation</small>` : '<small>Across all your goals</small>'}</section>`;
  const list = plans.length ? plans.map(goalCard).join('') : `<div class="empty-catalogue"><b>No savings goal yet.</b><span>Pick a package and save towards it at your own pace.</span></div>`;
  const history = closed.length ? `<details class="sv-closed"><summary>Completed goals · ${closed.length}</summary>${closed.map(p => `<div class="sv-closed-row"><span>${esc(p.name)}</span>${statusChip(p.status)}${p.orderId ? `<small>Order ${esc(p.orderId)}</small>` : ''}</div>`).join('')}</details>` : '';
  return savingsShell(`<div class="eyebrow">My savings</div><h1>Savings goals</h1>${hero}<div class="section-head"><h2>Your goals</h2>${plans.length < 3 ? '<button class="link" data-sv-new>New goal</button>' : ''}</div><div class="sv-goals">${list}</div>${plans.length < 3 ? '<button class="button secondary sv-new-btn" data-sv-new>＋ Start a new goal</button>' : ''}${history}`);
}

function suggestedAmounts(target, frequency) {
  const days = PERIOD_DAYS[frequency];
  if (!days || !target) return [];
  return [3, 6, 12].map(months => {
    const periods = Math.max(1, Math.round(months * 30.4 / days));
    return { months, amount: Math.ceil(target / periods / 500) * 500 };
  });
}

function savingsNew() {
  if (!accountSession) return savingsLoggedOut();
  const options = featuredPackages.filter(p => p.id && packageAvailable(p) && !planForPackage(p.id));
  const chosen = savingsFocus.packageId && options.find(p => p.id === savingsFocus.packageId) ? savingsFocus.packageId : (options[0]?.id || 'custom');
  const fee = deliveryFeeNow();
  const packageOptions = options.map(p => `<label class="sv-option"><input type="radio" name="goal" value="${esc(p.id)}" ${chosen === p.id ? 'checked' : ''}/><img src="${esc(p.image)}" alt=""/><div><b>${esc(p.name)}</b><span>${money(packagePrice(p) + fee)}${fee ? ' incl. delivery' : ''}</span></div></label>`).join('');
  return savingsShell(`<div class="eyebrow">New savings goal</div><h1>What are you saving for?</h1>
  <form id="sv-new-form" class="form-card">
    <div class="sv-options">${packageOptions}<label class="sv-option"><input type="radio" name="goal" value="custom" ${chosen === 'custom' ? 'checked' : ''}/><span class="sv-custom-icon">₦</span><div><b>My own amount</b><span>Choose a package later</span></div></label></div>
    <div class="sv-custom-fields" ${chosen === 'custom' ? '' : 'hidden'}><label>Goal name<input name="goalName" maxlength="60" placeholder="e.g. Christmas groceries"/></label><label>Target amount (₦)<input name="targetAmount" type="number" min="${minimumContribution()}" step="500" placeholder="e.g. 200000"/></label></div>
    <label>How will you save?<div class="sv-freq">${FREQUENCIES.map(([v, l], i) => `<label><input type="radio" name="frequency" value="${v}" ${i === 1 ? 'checked' : ''}/><span>${l}</span></label>`).join('')}</div></label>
    <div class="sv-plan-fields"><label>Amount each time (₦)<input name="plannedAmount" type="number" min="${minimumContribution()}" step="500" placeholder="e.g. 20000"/></label><div class="sv-suggest"></div></div>
    <p class="sv-projection" aria-live="polite"></p>
    <button class="button" type="submit">Start saving</button>
  </form>`, 'savings');
}

function updateNewGoalForm(form) {
  if (!form) return;
  const goal = form.querySelector('input[name="goal"]:checked')?.value;
  const custom = goal === 'custom';
  form.querySelector('.sv-custom-fields').hidden = !custom;
  const frequency = form.querySelector('input[name="frequency"]:checked')?.value || 'Flexible';
  form.querySelector('.sv-plan-fields').hidden = frequency === 'Flexible';
  const pack = featuredPackages.find(p => p.id === goal);
  const target = custom ? Number(form.elements.targetAmount.value || 0) : packagePrice(pack) + deliveryFeeNow();
  const suggestions = suggestedAmounts(target, frequency);
  form.querySelector('.sv-suggest').innerHTML = suggestions.map(s => `<button type="button" class="sv-pill" data-sv-amount="${s.amount}">${money(s.amount)} · ${s.months} months</button>`).join('');
  const amount = Number(form.elements.plannedAmount.value || 0);
  const days = PERIOD_DAYS[frequency];
  const projection = form.querySelector('.sv-projection');
  if (target && days && amount) {
    const periods = Math.ceil(target / amount);
    projection.innerHTML = `Saving <b>${money(amount)}</b> ${frequency.toLowerCase()} reaches <b>${money(target)}</b> in ${periods} payment${periods === 1 ? '' : 's'} — around <b>${svDate(Date.now() + periods * days * 864e5)}</b>.`;
  } else projection.innerHTML = target ? `Target: <b>${money(target)}</b>${!custom && deliveryFeeNow() ? ' (includes delivery)' : ''}.` : '';
}

function milestones(plan) {
  return `<ol class="sv-milestones">${[25, 50, 75, 100].map(m => `<li class="${plan.percent >= m ? 'hit' : ''}"><span>${m === 100 ? '🎁' : `${m}%`}</span><small>${m === 100 ? 'Goal' : money(Math.ceil(plan.target * m / 100))}</small></li>`).join('')}</ol>`;
}

function savingsGoal() {
  if (!accountSession) return savingsLoggedOut();
  const plan = planById(savingsFocus.planId);
  if (!plan) { return savingsHome(); }
  const open = !plan.target, active = ['Active', 'Goal reached'].includes(plan.status);
  const packs = featuredPackages.filter(p => p.id && packageAvailable(p) && p.id !== plan.packageId && !planForPackage(p.id));
  const rows = plan.contributions.length ? plan.contributions.map(c => `<div class="sv-history-row"><div><b>${money(c.amount)}</b><span>${svDate(c.submittedAt)} · ${esc(c.source === 'Customer transfer' ? (c.reference ? `Ref ${c.reference}` : 'Transfer') : c.source)}</span>${c.note && c.status === 'Rejected' ? `<small>${esc(c.note)}</small>` : ''}</div><div>${statusChip(c.status)}${c.status === 'Confirmed' ? `<button class="link" data-sv-receipt="${esc(c.id)}">Receipt</button>` : ''}</div></div>`).join('') : '<p class="muted">No contributions yet.</p>';
  const redeem = plan.status === 'Goal reached' && plan.goalType === 'package' ? `<section class="sv-reached"><b>🎉 You did it!</b><span>Your savings cover ${esc(plan.name)}${plan.delivery ? ' and delivery' : ''}.</span><button class="button" data-sv-redeem="${esc(plan.id)}">Use my savings to order</button></section>` : '';
  const planForm = active ? `<details class="sv-edit"><summary>Saving plan: ${plan.frequency === 'Flexible' ? 'any time' : `${money(plan.planned)} ${plan.frequency.toLowerCase()}`}</summary><form id="sv-plan-form" class="form-card" data-plan="${esc(plan.id)}"><div class="sv-freq">${FREQUENCIES.map(([v, l]) => `<label><input type="radio" name="frequency" value="${v}" ${plan.frequency === v ? 'checked' : ''}/><span>${l}</span></label>`).join('')}</div><label>Amount each time (₦)<input name="plannedAmount" type="number" min="0" step="500" value="${plan.planned || ''}"/></label><button class="button secondary" type="submit">Update plan</button></form></details>` : '';
  const changeGoal = active && packs.length ? `<details class="sv-edit"><summary>${open ? 'Choose a package for this money' : 'Switch to another package'}</summary><form id="sv-switch-form" class="form-card" data-plan="${esc(plan.id)}"><select name="packageId">${packs.map(p => `<option value="${esc(p.id)}">${esc(p.name)} — ${money(packagePrice(p) + deliveryFeeNow())}</option>`).join('')}</select><button class="button secondary" type="submit">Save towards this package</button><small class="delivery-help">Everything you have saved moves with you.</small></form></details>` : '';
  return savingsShell(`<div class="eyebrow">Savings goal</div>
  <section class="sv-detail-hero">${progressRing(plan.percent, 132, 12)}<div><h1>${esc(plan.name)}</h1><p>${open ? `${money(plan.confirmed)} saved` : `<b>${money(plan.confirmed)}</b> of ${money(plan.target)}`}</p>${statusChip(plan.status)}</div></section>
  ${open ? '' : progressBar(plan)}
  <div class="sv-legend"><span><i class="saved"></i>Saved</span>${plan.pending ? '<span><i class="pending"></i>Awaiting confirmation</span>' : ''}</div>
  ${redeem}
  <div class="sv-stats"><div><small>Saved</small><b>${money(plan.confirmed)}</b></div><div><small>${open ? 'Goal' : 'Still to go'}</small><b>${open ? 'Not set' : money(plan.remaining)}</b></div><div><small>Awaiting confirmation</small><b>${money(plan.pending)}</b></div><div><small>Estimated finish</small><b>${plan.status === 'Goal reached' ? 'Reached' : plan.projectedAt ? svDate(plan.projectedAt) : '—'}</b></div></div>
  ${open ? '' : milestones(plan)}
  ${plan.goalType === 'package' && plan.delivery ? `<p class="delivery-help">Target is the package price ${money(plan.price)} plus ${money(plan.delivery)} delivery, and follows the package's current price.</p>` : ''}
  ${active && plan.status !== 'Goal reached' ? `<button class="button sv-add-btn" data-sv-add="${esc(plan.id)}">Add money</button>` : ''}
  ${planForm}${changeGoal}
  <div class="section-head"><h2>Contributions</h2><span class="queue-count">${plan.contributions.length}</span></div><div class="sv-history">${rows}</div>
  ${plan.orderId ? `<p class="account-guest">Used for order <b>${esc(plan.orderId)}</b>.</p>` : ''}`, 'savings');
}

function savingsAdd() {
  if (!accountSession) return savingsLoggedOut();
  const plan = planById(savingsFocus.planId);
  if (!plan || !['Active', 'Goal reached'].includes(plan.status)) return savingsHome();
  const min = minimumContribution();
  const chips = [...new Set([plan.planned, plan.remaining && plan.remaining > min ? Math.ceil(plan.remaining / 2 / 500) * 500 : 0, plan.remaining].filter(v => v && v >= min))].slice(0, 3);
  const instructions = savings?.paymentInstructions || businessRules.paymentInstructions || 'Ask us on WhatsApp for our bank details.';
  return savingsShell(`<div class="eyebrow">Add money</div><h1>${esc(plan.name)}</h1>
  <form id="sv-add-form" class="form-card" data-plan="${esc(plan.id)}">
    <label>Amount (₦)<input name="amount" type="number" inputmode="numeric" min="${min}" step="100" required value="${savingsFocus.lastAmount || plan.planned || ''}" placeholder="Minimum ${money(min)}"/></label>
    ${chips.length ? `<div class="sv-suggest">${chips.map(v => `<button type="button" class="sv-pill" data-sv-amount="${v}">${money(v)}${v === plan.remaining ? ' · finish goal' : v === plan.planned ? ' · your plan' : ''}</button>`).join('')}</div>` : ''}
    <section class="sv-preview" aria-live="polite"></section>
    <section class="sv-pay"><b>1. Send the money by bank transfer</b><p>${esc(instructions)}</p><button type="button" class="button secondary" data-sv-copy>Copy payment details</button></section>
    <label>2. Transfer reference or sender name <span>(helps us find it)</span><input name="reference" maxlength="80" placeholder="e.g. GTB transfer from Halima Sani"/></label>
    <button class="button" type="submit">I've sent the money</button>
    <small class="delivery-help">Your progress updates as soon as we confirm the transfer — usually the same day.</small>
  </form>`, 'savings');
}

function updateAddPreview(form) {
  const plan = planById(form?.dataset.plan);
  if (!plan) return;
  const amount = Math.max(0, Number(form.elements.amount.value || 0));
  const preview = form.querySelector('.sv-preview');
  const button = form.querySelector('[type="submit"]');
  if (button) button.textContent = amount ? `I've sent ${money(amount)}` : "I've sent the money";
  if (!plan.target) { preview.innerHTML = `<p>After this payment you'll have <b>${money(plan.confirmed + plan.pending + amount)}</b> saved.</p>`; return; }
  const before = plan.confirmed / plan.target * 100;
  const after = Math.min(100, (plan.confirmed + plan.pending + amount) / plan.target * 100);
  const left = Math.max(0, plan.target - plan.confirmed - plan.pending - amount);
  preview.innerHTML = `${progressBar(plan, amount)}<div class="sv-before-after"><div><small>Now</small><b>${svPct(before)}</b></div><span>→</span><div><small>After this payment</small><b>${svPct(after)}</b></div></div><p>${left ? `${money(left)} left to reach your goal.` : '<b>This completes your goal! 🎉</b>'}${plan.pending ? ` Includes ${money(plan.pending)} awaiting confirmation.` : ''}</p>`;
}

function savingsRedeem() {
  if (!accountSession) return savingsLoggedOut();
  const plan = planById(savingsFocus.planId);
  if (!plan || plan.status !== 'Goal reached') return savingsGoal();
  const a = accountSession.account || {};
  const days = ['Monday', 'Wednesday', 'Friday'].map(d => `<option ${(a.deliveryDay || customerProfile.day) === d ? 'selected' : ''}>${d}</option>`).join('');
  const leftover = plan.confirmed - plan.target;
  return savingsShell(`<div class="eyebrow">Use my savings</div><h1>${esc(plan.name)}</h1>
  <section class="sv-receipt-summary"><div><span>Package</span><b>${money(plan.price)}</b></div>${plan.delivery ? `<div><span>Delivery</span><b>${money(plan.delivery)}</b></div>` : ''}<div class="total"><span>Paid from savings</span><b>${money(plan.target)}</b></div>${leftover > 0 ? `<div><span>Left over (kept as savings)</span><b>${money(leftover)}</b></div>` : ''}</section>
  <form id="sv-redeem-form" class="form-card" data-plan="${esc(plan.id)}"><label>Delivery address<textarea name="address" required placeholder="House number, street, area and city">${esc(a.address || customerProfile.address || '')}</textarea></label><label>Delivery day<select name="deliveryDay">${days}</select></label><button class="button" type="submit">Place my order — fully paid</button></form>`, 'savings');
}

const SAVINGS_VIEWS = { savings: savingsHome, 'savings-new': savingsNew, 'savings-goal': savingsGoal, 'savings-add': savingsAdd, 'savings-redeem': savingsRedeem };

const renderWithSavings = render;
render = function (page) {
  if (SAVINGS_PAGES.includes(page)) {
    useOrderContext('customer');
    renderedAppPage = page;
    document.querySelector('#app').innerHTML = SAVINGS_VIEWS[page]();
    if (location.hash) history.replaceState(null, '', location.pathname + location.search);
    if (page === 'savings-new') updateNewGoalForm(document.querySelector('#sv-new-form'));
    if (page === 'savings-add') updateAddPreview(document.querySelector('#sv-add-form'));
    if (typeof window.scrollTo === 'function') window.scrollTo(0, 0);
    return;
  }
  return renderWithSavings(page);
};

/* ---------- Savings in the rest of the customer app ---------- */

const customerNavWithSavings = customerNav;
customerNav = function (active) {
  const current = SAVINGS_PAGES.includes(active) ? 'savings' : active;
  return customerNavWithSavings(current).replace(/(<button class="[^"]*" data-page="orders">)/, `<button class="${current === 'savings' ? 'active' : ''}" data-page="savings">${savingsIcon()}<span>Savings</span></button>$1`);
};

function packageSavingsStrip(item, index) {
  if (!item?.id) return '';
  const plan = accountSession ? planForPackage(item.id) : null;
  if (plan) return `<div class="sv-strip"><div class="sv-strip-head"><span>Your savings</span><b>${svPct(plan.percent)}</b></div>${progressBar(plan)}<div class="sv-strip-foot"><small>${money(plan.confirmed)} of ${money(plan.target)}</small>${plan.status === 'Goal reached' ? `<button class="link" data-sv-redeem="${esc(plan.id)}">Use savings</button>` : `<button class="link" data-sv-add="${esc(plan.id)}">Add money</button>`}</div></div>`;
  if (!packageAvailable(item)) return '';
  return `<div class="sv-strip invite"><span>Can't pay all at once?</span><button class="link" data-sv-save-for="${esc(item.id)}">Save towards it</button></div>`;
}

const packagesPageWithSavings = packagesPageV2;
packagesPageV2 = function () {
  let index = 0;
  return packagesPageWithSavings().replace(/<\/article>/g, () => `${packageSavingsStrip(featuredPackages[index], index++)}</article>`);
};

const packageDetailWithSavings = packageDetailV2;
packageDetailV2 = function () {
  const item = featuredPackages[selectedPackageIndex];
  const strip = packageSavingsStrip(item, selectedPackageIndex);
  return strip ? packageDetailWithSavings().replace(/<\/section>(<nav class="nav")/, `<div class="sv-detail-strip">${strip}</div></section>$1`) : packageDetailWithSavings();
};

const accountLoggedInWithSavings = accountLoggedIn;
accountLoggedIn = function () {
  const plans = activePlans();
  const card = `<button class="sv-account-card" data-page="savings"><div>${progressRing(plans[0]?.percent || 0, 52, 6, false)}</div><div><b>My savings</b><span>${plans.length ? `${money(totalSaved())} saved across ${plans.length} goal${plans.length === 1 ? '' : 's'}` : 'Save towards a package at your own pace'}</span></div><i>›</i></button>`;
  return accountLoggedInWithSavings().replace('<div class="section-head"><h2>My orders</h2>', `${card}<div class="section-head"><h2>My orders</h2>`);
};

// Logging out or in resets the savings view for this device.
const clearAccountWithSavings = clearAccount;
clearAccount = function () { savings = null; saveSavingsCache(); clearAccountWithSavings(); };
const applyAccountWithSavings = applyAccount;
applyAccount = function (res) {
  const changed = accountSession?.account?.phone !== res?.account?.phone;
  applyAccountWithSavings(res);
  if (changed) { savings = null; saveSavingsCache(); }
  loadSavings(true);
};

/* ---------- Customer events ---------- */

document.addEventListener('click', event => {
  const t = event.target;
  const go = (page, patch = {}) => { event.preventDefault(); event.stopImmediatePropagation(); Object.assign(savingsFocus, patch); render(page); };
  if (t.closest('[data-sv-login]')) { accountMode = 'login'; return go('account'); }
  if (t.closest('[data-sv-new]')) return accountSession ? go('savings-new', { packageId: '' }) : go('savings');
  const saveFor = t.closest('[data-sv-save-for]');
  if (saveFor) return accountSession ? go('savings-new', { packageId: saveFor.dataset.svSaveFor }) : go('savings');
  const goal = t.closest('[data-sv-goal]');
  if (goal) return go('savings-goal', { planId: goal.dataset.svGoal });
  const add = t.closest('[data-sv-add]');
  if (add) return go('savings-add', { planId: add.dataset.svAdd, lastAmount: 0 });
  const redeem = t.closest('[data-sv-redeem]');
  if (redeem) return go('savings-redeem', { planId: redeem.dataset.svRedeem });
  const amount = t.closest('[data-sv-amount]');
  if (amount) {
    const form = amount.closest('form');
    const input = form.elements.amount || form.elements.plannedAmount;
    input.value = amount.dataset.svAmount;
    form.id === 'sv-add-form' ? updateAddPreview(form) : updateNewGoalForm(form);
    return;
  }
  if (t.closest('[data-sv-copy]')) {
    const text = savings?.paymentInstructions || businessRules.paymentInstructions || '';
    (navigator.clipboard?.writeText(text) || Promise.reject()).then(() => showToast('Payment details copied.'), () => showToast(text));
    return;
  }
  const receipt = t.closest('[data-sv-receipt]');
  if (receipt) { event.preventDefault(); printReceipt(receipt.dataset.svReceipt); }
}, true);

document.addEventListener('input', event => {
  const form = event.target.closest('#sv-new-form, #sv-add-form');
  if (!form) return;
  form.id === 'sv-add-form' ? updateAddPreview(form) : updateNewGoalForm(form);
});
document.addEventListener('change', event => {
  const form = event.target.closest('#sv-new-form');
  if (form) updateNewGoalForm(form);
});

document.addEventListener('submit', async event => {
  const form = event.target;
  if (!['sv-new-form', 'sv-add-form', 'sv-plan-form', 'sv-switch-form', 'sv-redeem-form'].includes(form.id)) return;
  event.preventDefault(); event.stopImmediatePropagation();
  if (!accountSession) { render('savings'); return; }
  const f = form.elements;
  const plan = form.dataset.plan;
  if (form.id === 'sv-new-form') {
    const goal = form.querySelector('input[name="goal"]:checked')?.value;
    const frequency = form.querySelector('input[name="frequency"]:checked')?.value || 'Flexible';
    if (goal === 'custom' && Number(f.targetAmount.value || 0) < minimumContribution()) { showToast(`Set a target of at least ${money(minimumContribution())}.`); return; }
    if (frequency !== 'Flexible' && Number(f.plannedAmount.value || 0) < minimumContribution()) { showToast(`Plan at least ${money(minimumContribution())} each time, or choose "Any time".`); return; }
    const before = new Set((savings?.plans || []).map(p => p.id));
    const res = await savingsCall({ action: 'savingsCreate', packageId: goal === 'custom' ? '' : goal, goalName: f.goalName.value, targetAmount: f.targetAmount.value, frequency, plannedAmount: f.plannedAmount.value }, form);
    if (!res.ok) return;
    const created = res.plans.find(p => !before.has(p.id));
    showToast('Your savings goal is ready. Add your first contribution!');
    savingsFocus.planId = created?.id || ''; render(created ? 'savings-add' : 'savings');
  } else if (form.id === 'sv-add-form') {
    const amount = Math.floor(Number(f.amount.value || 0));
    if (amount < minimumContribution()) { showToast(`The smallest contribution is ${money(minimumContribution())}.`); return; }
    const res = await savingsCall({ action: 'savingsContribute', planId: plan, amount, reference: f.reference.value }, form);
    if (!res.ok) return;
    showToast(`Thank you! ${money(amount)} is awaiting confirmation.`);
    savingsFocus.planId = plan; render('savings-goal');
  } else if (form.id === 'sv-plan-form') {
    const frequency = form.querySelector('input[name="frequency"]:checked')?.value || 'Flexible';
    const res = await savingsCall({ action: 'savingsUpdatePlan', planId: plan, frequency, plannedAmount: f.plannedAmount.value }, form);
    if (res.ok) { showToast('Saving plan updated.'); render('savings-goal'); }
  } else if (form.id === 'sv-switch-form') {
    const res = await savingsCall({ action: 'savingsChangeGoal', planId: plan, packageId: f.packageId.value }, form);
    if (res.ok) { showToast('Goal updated. Your savings moved with you.'); render('savings-goal'); }
  } else if (form.id === 'sv-redeem-form') {
    const res = await savingsCall({ action: 'savingsRedeem', planId: plan, address: f.address.value, deliveryDay: f.deliveryDay.value }, form);
    if (!res.ok) return;
    const used = res.plans.find(p => p.id === plan);
    const account = await accountCall({ action: 'account', token: accountSession.token });
    if (account.ok) applyAccount(account);
    selectedOrderId = used?.orderId || selectedOrderId;
    showToast('Order placed and fully paid from your savings! 🎉');
    render('orders');
  }
}, true);

function printReceipt(contributionId) {
  const plan = (savings?.plans || []).find(p => p.contributions.some(c => c.id === contributionId));
  const c = plan?.contributions.find(x => x.id === contributionId);
  if (!c) return;
  const a = accountSession?.account || {};
  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Receipt ${esc(c.id)}</title><style>body{font:15px/1.5 Georgia,serif;color:#3b2a1a;max-width:520px;margin:40px auto;padding:0 20px}h1{font-size:26px;margin:0}.muted{color:#8a7560}.row{display:flex;justify-content:space-between;padding:10px 0;border-bottom:1px solid #eadfce}.amount{font-size:34px;margin:18px 0}button{margin-top:24px;padding:10px 18px}@media print{button{display:none}}</style></head><body><p class="muted">TREASURES BY MUDASO</p><h1>Savings receipt</h1><div class="amount">${money(c.amount)}</div><div class="row"><span>Receipt no.</span><b>${esc(c.id)}</b></div><div class="row"><span>Saved by</span><b>${esc(a.name || '')} · ${esc(a.phone || '')}</b></div><div class="row"><span>Goal</span><b>${esc(plan.name)}</b></div><div class="row"><span>Paid</span><b>${svDate(c.submittedAt)}</b></div><div class="row"><span>Confirmed</span><b>${svDate(c.reviewedAt)}</b></div><div class="row"><span>Goal progress</span><b>${money(plan.confirmed)}${plan.target ? ` of ${money(plan.target)} (${svPct(plan.percent)})` : ''}</b></div><p class="muted">This money is held towards your goal and can be used for your package once the goal is reached.</p><button onclick="print()">Print or save as PDF</button></body></html>`;
  const win = window.open('', '_blank');
  if (!win) { showToast('Allow pop-ups to view your receipt.'); return; }
  win.document.write(html); win.document.close();
}

/* ---------- Owner: savings desk ---------- */

const onOwnerDataWithSavings = onOwnerData;
onOwnerData = function (data) {
  onOwnerDataWithSavings(data);
  if (data && Array.isArray(data.savings)) { ownerSavings = data.savings; try { localStorage.setItem(ownerSavingsStorageKey, JSON.stringify(ownerSavings)); } catch (e) {} }
};

const ownerPendingContributions = () => ownerSavings.flatMap(p => p.contributions.filter(c => c.status === 'Pending').map(c => ({ ...c, plan: p })));
const ownerHeld = () => ownerSavings.filter(p => ['Active', 'Goal reached'].includes(p.status)).reduce((sum, p) => sum + p.confirmed, 0);

function ownerSavingsPage() {
  const pending = ownerPendingContributions();
  const openPlans = ownerSavings.filter(p => ['Active', 'Goal reached'].includes(p.status));
  const shown = ownerSavings.filter(p => ownerSavingsFilter === 'all' ? true : ownerSavingsFilter === 'reached' ? p.status === 'Goal reached' : ['Active', 'Goal reached'].includes(p.status))
    .sort((a, b) => b.percent - a.percent);
  const queue = pending.length ? pending.map(c => `<article class="sv-review"><div><b>${money(c.amount)} · ${esc(c.plan.customerName)}</b><span>${esc(c.plan.name)} · ${esc(c.plan.phone)}</span><small>${svDate(c.submittedAt)}${c.reference ? ` · Ref: ${esc(c.reference)}` : ''}</small></div><div class="sv-review-actions"><button class="button" data-sv-review="${esc(c.id)}|confirm">Confirm</button><button class="button secondary" data-sv-review="${esc(c.id)}|reject">Not received</button></div></article>`).join('')
    : '<div class="empty-catalogue"><b>Nothing to confirm.</b><span>Customer savings payments appear here.</span></div>';
  const goals = shown.length ? shown.map(p => `<article class="sv-owner-goal"><div class="sv-owner-goal-head"><div><b>${esc(p.customerName)}</b><span>${esc(p.name)} · ${esc(p.phone)}</span></div>${statusChip(p.status)}</div>${p.target ? progressBar(p) : ''}<div class="sv-owner-goal-foot"><small>${money(p.confirmed)}${p.target ? ` of ${money(p.target)} · ${svPct(p.percent)}` : ' saved'}${p.pending ? ` · ${money(p.pending)} waiting` : ''}</small>${['Active', 'Goal reached'].includes(p.status) ? `<details><summary>Manage</summary><form class="sv-record-form" data-plan="${esc(p.id)}"><input name="amount" type="number" min="1" placeholder="Amount received (₦)" required/><input name="note" maxlength="80" placeholder="Note, e.g. cash at shop"/><button class="button secondary" type="submit">Record payment</button></form><button class="link danger" data-sv-cancel="${esc(p.id)}">Close goal (refund due)</button></details>` : ''}</div></article>`).join('')
    : '<div class="empty-catalogue"><b>No savings goals here.</b><span>Customers start goals from the Savings tab.</span></div>';
  return `<section class="screen owner-screen sv-owner">${ownerHeader('Savings', 'Customer contributions towards packages.')}
  <div class="bi-kpis"><article class="bi-kpi"><span>Money held</span><b>${money(ownerHeld())}</b><small>Owed to customers until used</small></article><article class="bi-kpi"><span>Active savers</span><b>${new Set(openPlans.map(p => p.phone)).size}</b><small>${openPlans.length} goal${openPlans.length === 1 ? '' : 's'}</small></article><article class="bi-kpi"><span>Goals reached</span><b>${openPlans.filter(p => p.status === 'Goal reached').length}</b><small>Ready to order</small></article><article class="bi-kpi"><span>To confirm</span><b>${pending.length}</b><small>${money(pending.reduce((s, c) => s + c.amount, 0))}</small></article></div>
  <div class="section-head"><h2>Payments to confirm</h2></div><div class="sv-queue">${queue}</div>
  <div class="section-head"><h2>Goals</h2></div><div class="bi-periods">${[['open', 'Open'], ['reached', 'Goal reached'], ['all', 'All']].map(([k, l]) => `<button data-sv-filter="${k}" class="${ownerSavingsFilter === k ? 'active' : ''}">${l}</button>`).join('')}</div><div class="sv-owner-goals">${goals}</div>
  <p class="bi-note">Savings are not sales. They count as sales when a customer uses them to order a package.</p></section>${ownerNav('owner-savings')}`;
}

const renderWithOwnerSavings = render;
render = function (page) {
  if (page === 'owner-savings') {
    if (!ownerUnlocked) return renderWithOwnerSavings('owner-overview');
    useOrderContext('owner');
    renderedAppPage = page;
    document.querySelector('#app').innerHTML = ownerSavingsPage();
    return;
  }
  return renderWithOwnerSavings(page);
};

const ownerNavWithSavings = ownerNav;
ownerNav = function (active) { return ownerNavWithSavings(active === 'owner-savings' ? 'owner-more' : active); };

const ownerMoreWithSavings = ownerMoreV2;
ownerMoreV2 = function () {
  const pending = ownerPendingContributions().length;
  return ownerMoreWithSavings().replace('<div class="settings-list">', `<div class="settings-list"><button data-page="owner-savings"><span>${savingsIcon()}</span><div><b>Savings${pending ? ` · ${pending} to confirm` : ''}</b><small>Customer savings goals and contributions</small></div><i>›</i></button>`);
};

const ownerOverviewWithSavings = ownerOverview;
ownerOverview = function () {
  const pending = ownerPendingContributions();
  const view = ownerOverviewWithSavings();
  if (!pending.length) return view;
  return view.replace('<div class="section-head"><h2>Needs attention</h2>', `<button class="sv-owner-alert" data-page="owner-savings"><b>${pending.length} savings payment${pending.length === 1 ? '' : 's'} to confirm</b><span>${money(pending.reduce((s, c) => s + c.amount, 0))} · tap to review</span></button><div class="section-head"><h2>Needs attention</h2>`);
};

const reportsWithSavings = reportsV2;
reportsV2 = function () {
  const held = ownerHeld();
  if (!ownerSavings.length) return reportsWithSavings();
  return reportsWithSavings().replace('<section class="bi-card" id="bi-expenses">', `<section class="bi-card"><div class="bi-card-head"><b>Customer savings</b><span>not yet sales</span></div><div class="bi-mini-grid three"><div><small>Money held</small><strong>${money(held)}</strong></div><div><small>Goals open</small><strong>${ownerSavings.filter(p => ['Active', 'Goal reached'].includes(p.status)).length}</strong></div><div><small>Used for orders</small><strong>${ownerSavings.filter(p => p.status === 'Redeemed').length}</strong></div></div><p class="bi-note">Money held is owed to customers until they use it for a package.</p></section><section class="bi-card" id="bi-expenses">`);
};

document.addEventListener('click', async event => {
  const filter = event.target.closest('[data-sv-filter]');
  if (filter) { ownerSavingsFilter = filter.dataset.svFilter; render('owner-savings'); return; }
  const review = event.target.closest('[data-sv-review]');
  const cancel = event.target.closest('[data-sv-cancel]');
  if (!review && !cancel) return;
  event.preventDefault(); event.stopImmediatePropagation();
  if (!sheetsEndpoint || !sheetOwnerKey) { showToast('Connect your Sheet first (More › Google Sheets).'); return; }
  let body;
  if (review) {
    const [id, decision] = review.dataset.svReview.split('|');
    if (decision === 'reject' && !window.confirm('Mark this payment as not received? The customer will see it was not confirmed.')) return;
    body = { action: 'savingsReview', contributionId: id, decision };
  } else {
    if (!window.confirm('Close this savings goal? Remember to refund the customer the money they saved.')) return;
    body = { action: 'savingsCancel', planId: cancel.dataset.svCancel };
  }
  (review || cancel).disabled = true;
  try {
    const res = await ownerPost(body);
    if (!res.ok) { showToast(res.error || 'That did not work. Please try again.'); (review || cancel).disabled = false; return; }
    ownerSavings = res.savings; try { localStorage.setItem(ownerSavingsStorageKey, JSON.stringify(ownerSavings)); } catch (e) {}
    showToast(review ? (body.decision === 'confirm' ? 'Payment confirmed. The customer’s progress is updated.' : 'Marked as not received.') : 'Goal closed. Refund due.');
    render('owner-savings');
  } catch (e) { showToast('No connection. Nothing was changed.'); (review || cancel).disabled = false; }
}, true);

document.addEventListener('submit', async event => {
  const form = event.target;
  if (!form.classList.contains('sv-record-form')) return;
  event.preventDefault(); event.stopImmediatePropagation();
  const amount = Math.floor(Number(form.elements.amount.value || 0));
  if (amount <= 0) { showToast('Enter the amount received.'); return; }
  try {
    const res = await ownerPost({ action: 'savingsRecord', planId: form.dataset.plan, amount, note: form.elements.note.value });
    if (!res.ok) { showToast(res.error || 'Could not record the payment.'); return; }
    ownerSavings = res.savings; try { localStorage.setItem(ownerSavingsStorageKey, JSON.stringify(ownerSavings)); } catch (e) {}
    showToast(`${money(amount)} recorded and confirmed.`);
    render('owner-savings');
  } catch (e) { showToast('No connection. Nothing was recorded.'); }
}, true);

/* ---------- Start-up ---------- */
if (accountSession) loadSavings(true);
if (SAVINGS_PAGES.includes(renderedAppPage)) render(renderedAppPage);
