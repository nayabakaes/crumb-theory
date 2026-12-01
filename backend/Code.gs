/**
 * Crumb Theory · order back end (Google Apps Script, bound to the "Crumb Theory Orders" sheet).
 *
 * What it does
 *  - Receives orders from greekcrumbtheory.com, prices them HERE (never trusts the browser's total),
 *    creates a Stripe PaymentIntent, and adds a row to the "Orders" tab as "Awaiting payment".
 *  - After the customer pays in the on-site Stripe form, the site calls "confirm"; this script asks
 *    Stripe directly whether the payment succeeded and only then marks the row "Paid" and emails you.
 *  - A 15-minute safety check (reconcile) catches paid orders whose confirm call never arrived.
 *
 * Settings (Apps Script → Project Settings → Script properties). Never put these in the website code:
 *  STRIPE_SECRET_KEY  sk_test_... while testing, sk_live_... when you go live
 *  NOTIFY_EMAIL       where "new paid order" emails go (defaults to indulge@greekcrumbtheory.com)
 *
 * One-time: run setup() from the editor, approve the permissions, then Deploy → New deployment →
 * Web app (Execute as: Me, Who has access: Anyone) and copy the Web app URL into the website.
 */

// Prices in cents. Keep these in sync with the menu on the website.
const PRICES = { small: 600, large: 1000, box: 2500 };
const PIECES = { small: 4, large: 8, box: 24 };
const SIZE_NAMES = { small: 'Small', large: 'Large', box: 'Box' };
const FLAVORS = { classic: 'Classic', vanilla: 'Vanilla Drizzle', chocolate: 'Chocolate Drizzle' };
const ADDONS = { 'Mini Baklava Tray': 1500, 'Kourabiedes (6)': 1200 };

const SHEET_NAME = 'Orders';
const HEADERS = [
  'Order #', 'Submitted', 'Status', 'Total', 'Name', 'Phone', 'Email',
  'Delivery or pickup', 'Delivery address', 'Pickup ZIP',
  'Small bags', 'Large bags', 'Boxes of 24', 'Classic pcs', 'Vanilla pcs', 'Chocolate pcs',
  'Bag details', 'Add-ons', 'Note', 'Paid with', 'Paid at', 'Stripe payment',
];

/* ---------------- Web endpoints ---------------- */

function doGet() {
  return json({ ok: true, service: 'Crumb Theory orders' });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'create') return json(createOrder(req.order || {}));
    if (req.action === 'confirm') return json(confirmOrder(String(req.orderId || ''), String(req.paymentIntent || '')));
    return json({ error: 'Unknown request.' });
  } catch (err) {
    console.error(err);
    return json({ error: String((err && err.message) || err) });
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- Orders ---------------- */

function createOrder(o) {
  const priced = priceOrder(o);
  const name = clean(o.name, 100);
  const phone = clean(o.phone, 40);
  const email = clean(o.email, 120);
  const method = o.method === 'Pickup' ? 'Pickup' : o.method === 'Local delivery' ? 'Local delivery' : '';
  if (!name) throw new Error('Please add your name.');
  if (!phone && !email) throw new Error('Please add a phone number or email.');
  if (!method) throw new Error('Please choose delivery or pickup.');

  const orderId = 'CT-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd') + '-' +
    Math.random().toString(36).slice(2, 6).toUpperCase();

  const params = {
    amount: String(priced.total),
    currency: 'usd',
    'automatic_payment_methods[enabled]': 'true',
    'automatic_payment_methods[allow_redirects]': 'never', // keeps every payment on our page
    description: 'Crumb Theory order ' + orderId,
    'metadata[order_id]': orderId,
  };
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) params.receipt_email = email;
  const pi = stripe('post', 'payment_intents', params);

  const row = {
    'Order #': orderId,
    'Submitted': new Date(),
    'Status': 'Awaiting payment',
    'Total': priced.total / 100,
    'Name': name,
    'Phone': phone,
    'Email': email,
    'Delivery or pickup': method,
    'Delivery address': method === 'Local delivery' ? clean(o.address, 250) : '',
    'Pickup ZIP': method === 'Pickup' ? clean(o.pickupZip, 12) : '',
    'Small bags': priced.counts.small,
    'Large bags': priced.counts.large,
    'Boxes of 24': priced.counts.box,
    'Classic pcs': priced.pieces.classic,
    'Vanilla pcs': priced.pieces.vanilla,
    'Chocolate pcs': priced.pieces.chocolate,
    'Bag details': priced.details.join('\n'),
    'Add-ons': priced.addOns.join(', '),
    'Note': clean(o.note, 1000),
    'Paid with': '',
    'Paid at': '',
    'Stripe payment': pi.id,
  };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet();
    sh.appendRow(HEADERS.map(h => row[h]));
    sh.getRange(sh.getLastRow(), HEADERS.indexOf('Total') + 1).setNumberFormat('$#,##0.00');
  } finally {
    lock.releaseLock();
  }
  return { orderId, clientSecret: pi.client_secret, amount: priced.total };
}

function confirmOrder(orderId, piId) {
  if (!/^pi_[A-Za-z0-9]+$/.test(piId)) throw new Error('Unknown payment.');
  const pi = stripe('get', 'payment_intents/' + piId + '?expand[]=latest_charge');
  if (!pi.metadata || pi.metadata.order_id !== orderId) throw new Error('Payment does not match this order.');
  if (pi.status === 'succeeded') markPaid(orderId, pi);
  return { status: pi.status };
}

/** Runs every 15 minutes: marks paid orders whose confirm call never arrived, and closes stale ones. */
function reconcile() {
  const sh = sheet();
  const data = sh.getDataRange().getValues();
  const col = name => HEADERS.indexOf(name);
  for (let r = 1; r < data.length; r++) {
    const status = data[r][col('Status')];
    const piId = data[r][col('Stripe payment')];
    if (status !== 'Awaiting payment' || !piId) continue;
    try {
      const pi = stripe('get', 'payment_intents/' + piId + '?expand[]=latest_charge');
      if (pi.status === 'succeeded') markPaid(data[r][col('Order #')], pi);
      else if (Date.now() - new Date(data[r][col('Submitted')]).getTime() > 24 * 3600 * 1000) {
        sh.getRange(r + 1, col('Status') + 1).setValue('Not paid');
      }
    } catch (err) {
      console.error('reconcile row ' + (r + 1) + ': ' + err);
    }
  }
}

function markPaid(orderId, pi) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet();
    const cell = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1)
      .createTextFinder(orderId).matchEntireCell(true).findNext();
    if (!cell) throw new Error('Order not found: ' + orderId);
    const r = cell.getRow();
    const statusCell = sh.getRange(r, HEADERS.indexOf('Status') + 1);
    if (statusCell.getValue() === 'Paid') return; // already done, don't email twice
    statusCell.setValue('Paid');
    sh.getRange(r, HEADERS.indexOf('Paid with') + 1).setValue(paidWith(pi));
    sh.getRange(r, HEADERS.indexOf('Paid at') + 1).setValue(new Date());
    sh.getRange(r, 1, 1, HEADERS.length).setBackground('#e8f3ec');
    notify(sh.getRange(r, 1, 1, HEADERS.length).getValues()[0]);
  } finally {
    lock.releaseLock();
  }
}

function paidWith(pi) {
  const d = pi.latest_charge && pi.latest_charge.payment_method_details;
  if (!d) return 'Stripe';
  if (d.type === 'card' && d.card) {
    const wallet = d.card.wallet && d.card.wallet.type;
    if (wallet === 'apple_pay') return 'Apple Pay';
    if (wallet === 'google_pay') return 'Google Pay';
    return (d.card.brand || 'Card').replace(/^\w/, c => c.toUpperCase()) + ' •••• ' + (d.card.last4 || '');
  }
  return d.type.replace(/_/g, ' ');
}

function notify(values) {
  const to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL') || 'indulge@greekcrumbtheory.com';
  const lines = HEADERS.map((h, i) => {
    let v = values[i];
    if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), 'MMM d, h:mm a');
    if (h === 'Total') v = '$' + Number(v).toFixed(2);
    return v === '' || v === 0 ? null : h + ': ' + v;
  }).filter(Boolean);
  MailApp.sendEmail({
    to,
    subject: 'New paid order ' + values[0] + ' · $' + Number(values[HEADERS.indexOf('Total')]).toFixed(2),
    body: lines.join('\n') + '\n\nOpen the sheet: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl(),
  });
}

/* ---------------- Pricing (server-side, the source of truth) ---------------- */

function priceOrder(o) {
  const bags = Array.isArray(o.bags) ? o.bags.slice(0, 40) : [];
  const counts = { small: 0, large: 0, box: 0 };
  const pieces = { classic: 0, vanilla: 0, chocolate: 0 };
  const details = [];
  let total = 0;
  bags.forEach(b => {
    const size = b && b.size;
    if (!PRICES[size]) throw new Error('Unknown bag size.');
    let n = 0;
    const parts = [];
    Object.keys(FLAVORS).forEach(k => {
      const c = Math.max(0, Math.floor(Number(b.mix && b.mix[k]) || 0));
      n += c;
      pieces[k] += c;
      if (c) parts.push(c + ' ' + FLAVORS[k]);
    });
    if (n !== PIECES[size]) throw new Error('One of the bags is not filled correctly.');
    counts[size]++;
    total += PRICES[size];
    details.push(SIZE_NAMES[size] + ' ' + counts[size] + ': ' + parts.join(', '));
  });
  const addOns = (Array.isArray(o.addOns) ? o.addOns : []).filter((a, i, arr) => ADDONS[a] && arr.indexOf(a) === i);
  addOns.forEach(a => { total += ADDONS[a]; });
  if (!total) throw new Error('Your order is empty.');
  return { total, counts, pieces, details, addOns };
}

/* ---------------- Helpers ---------------- */

function stripe(method, path, params) {
  const key = PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY');
  if (!key) throw new Error('Online payment is not set up yet.');
  const opts = { method, headers: { Authorization: 'Bearer ' + key }, muteHttpExceptions: true };
  if (params) opts.payload = params;
  const res = UrlFetchApp.fetch('https://api.stripe.com/v1/' + path, opts);
  const body = JSON.parse(res.getContentText());
  if (res.getResponseCode() >= 400) throw new Error((body.error && body.error.message) || 'Payment error.');
  return body;
}

/** Plain text only; a leading = + - @ is neutralised so nothing a customer types can run as a formula. */
function clean(s, max) {
  s = String(s == null ? '' : s).trim().slice(0, max || 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME, 0);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#1d2f55').setFontColor('#ffffff');
    sh.setColumnWidth(HEADERS.indexOf('Bag details') + 1, 320);
    sh.getRange('B:B').setNumberFormat('MMM d, h:mm am/pm');
    sh.getRange('U:U').setNumberFormat('MMM d, h:mm am/pm');
    sh.getRange('F:F').setNumberFormat('@'); // phone as text
    sh.getRange('J:J').setNumberFormat('@'); // ZIP as text (keeps leading zeros)
  }
  return sh;
}

/** Run once from the editor: builds the Orders tab and turns on the 15-minute safety check. */
function setup() {
  sheet();
  const has = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'reconcile');
  if (!has) ScriptApp.newTrigger('reconcile').timeBased().everyMinutes(15).create();
  const key = PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY');
  console.log(key ? 'Stripe key found (' + key.slice(0, 8) + '…). Setup complete.' : 'Setup complete. Now add STRIPE_SECRET_KEY in Script properties.');
}
