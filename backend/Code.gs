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
 *  NTFY_TOKEN         optional ntfy account access token, so pushes use our own daily limit
 *  NTFY_TOPIC         secret ntfy channel name for phone pushes (ntfy app → subscribe to the same name)
 *
 * One-time: run setup() from the editor, approve the permissions, then Deploy → New deployment →
 * Web app (Execute as: Me, Who has access: Anyone) and copy the Web app URL into the website.
 */

// Prices in cents. Keep these in sync with the menu on the website.
const PRICES = { small: 600, large: 1000, box: 2500 };
const PIECES = { small: 4, large: 8, box: 24 };
const SIZE_NAMES = { small: 'Small', large: 'Large', box: 'Box' };
const FLAVORS = { classic: 'Original', vanilla: 'Dipped', chocolate: 'Drizzled' };
const ADDONS = { 'Mini Baklava Tray': 1500, 'Kourabiedes (6)': 1200 };

const SHEET_NAME = 'Orders';
const HEADERS = [
  'Order #', 'Submitted', 'Status', 'Flag', 'Delivery day', 'Confirmation sent', 'Customer confirmed', 'Receipt emailed',
  'Total', 'Name', 'Phone', 'Email',
  'Delivery or pickup', 'Delivery address', 'Pickup ZIP',
  'Small bags', 'Large bags', 'Boxes of 24', 'Original pcs', 'Dipped pcs', 'Drizzled pcs',
  'Bag details', 'Add-ons', 'Note', 'Paid with', 'Paid at', 'Stripe payment', 'Source',
];
const TRACKING = ['Flag', 'Delivery day', 'Confirmation sent', 'Customer confirmed', 'Receipt emailed'];
const CHECKBOXES = ['Confirmation sent', 'Customer confirmed'];

// Status dropdown, in the order an order moves through.
const STATUSES = ['Paid', 'Confirmed', 'Baking', 'Out for delivery', 'Ready for pickup', 'Delivered', 'Picked up',
  'Canceled', 'Refunded', 'Awaiting payment', 'Not paid', 'Payment failed to start'];
const ACTIVE = ['Paid', 'Confirmed', 'Baking', 'Out for delivery', 'Ready for pickup'];
const DONE = ['Delivered', 'Picked up'];

/* ---------------- Web endpoints ---------------- */

function doGet() {
  return json({ ok: true, service: 'Crumb Theory orders' });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'create') return json(createOrder(req.order || {}));
    if (req.action === 'scan') return json(logScan(req));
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
  // No Stripe receipt_email: customers get our own branded receipt from indulge@ instead (see sendReceipt).
  // If Stripe can't start the payment, still save the order so the customer's details are never lost.
  let pi;
  try {
    pi = stripe('post', 'payment_intents', params);
  } catch (err) {
    pi = { id: 'Stripe error: ' + String((err && err.message) || err).slice(0, 200) };
    const row = orderRow(orderId, priced, o, name, phone, email, method, pi, 'Payment failed to start');
    saveRow(row);
    try { notify(HEADERS.map(h => row[h]), 'Order needs follow-up (payment did not start) '); } catch (e) { console.error(e); }
    try { pushOrder(HEADERS.map(h => row[h]), true); } catch (e) { console.error(e); }
    throw err;
  }
  saveRow(orderRow(orderId, priced, o, name, phone, email, method, pi, 'Awaiting payment'));
  return { orderId, clientSecret: pi.client_secret, amount: priced.total };
}

function orderRow(orderId, priced, o, name, phone, email, method, pi, status) {
  return {
    'Order #': orderId,
    'Submitted': new Date(),
    'Status': status,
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
    'Original pcs': priced.pieces.classic,
    'Dipped pcs': priced.pieces.vanilla,
    'Drizzled pcs': priced.pieces.chocolate,
    'Bag details': priced.details.join('\n'),
    'Add-ons': priced.addOns.join(', '),
    'Note': clean(o.note, 1000),
    'Paid with': '',
    'Paid at': '',
    'Stripe payment': pi.id,
    'Source': o.source === 'QR scan' ? 'QR scan' : '',
  };
}

function saveRow(row) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet();
    sh.appendRow(HEADERS.map(h => row[h] == null ? '' : row[h]));
    const r = sh.getLastRow();
    sh.getRange(r, HEADERS.indexOf('Total') + 1).setNumberFormat('$#,##0.00');
    CHECKBOXES.forEach(h => sh.getRange(r, HEADERS.indexOf(h) + 1).insertCheckboxes());
  } finally {
    lock.releaseLock();
  }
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
  refreshFlags();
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
    if (!['Awaiting payment', 'Not paid', 'Payment failed to start'].includes(statusCell.getValue())) return; // already paid: don't email twice
    statusCell.setValue('Paid');
    sh.getRange(r, HEADERS.indexOf('Paid with') + 1).setValue(paidWith(pi));
    sh.getRange(r, HEADERS.indexOf('Paid at') + 1).setValue(new Date());
    sh.getRange(r, 1, 1, HEADERS.length).setBackground('#e8f3ec');
    const values = sh.getRange(r, 1, 1, HEADERS.length).getValues()[0];
    try { pushOrder(values, false); } catch (err) { console.error('push ' + orderId + ': ' + err); }
    notify(values);
    let receipt;
    try {
      receipt = sendReceipt(values) ? 'Sent ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, h:mm a') : 'No email given (text them)';
    } catch (err) {
      console.error('receipt ' + orderId + ': ' + err);
      receipt = 'Failed: ' + String((err && err.message) || err).slice(0, 120);
    }
    sh.getRange(r, HEADERS.indexOf('Receipt emailed') + 1).setValue(receipt);
    updateFlag(sh, r, new Date());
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

function notify(values, subjectPrefix) {
  const to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL') || 'indulge@greekcrumbtheory.com';
  const lines = HEADERS.map((h, i) => {
    let v = values[i];
    if (v instanceof Date) v = Utilities.formatDate(v, Session.getScriptTimeZone(), 'MMM d, h:mm a');
    if (h === 'Total') v = '$' + Number(v).toFixed(2);
    return v === '' || v === 0 || v === false || v == null ? null : h + ': ' + v;
  }).filter(Boolean);
  MailApp.sendEmail({
    to,
    subject: (subjectPrefix || 'New paid order ') + values[0] + ' · $' + Number(values[HEADERS.indexOf('Total')]).toFixed(2),
    body: lines.join('\n') + '\n\nOpen the sheet: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl(),
  });
}


/* ---------------- Branded customer receipt (sent from this account, e.g. indulge@) ---------------- */

const SITE = 'https://greekcrumbtheory.com';
const SUPPORT_EMAIL = 'indulge@greekcrumbtheory.com';

function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function sendReceipt(values) {
  const get = h => values[HEADERS.indexOf(h)];
  const email = String(get('Email') || '').replace(/^'/, '');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return; // phone-only orders: the website confirmation is their receipt
  const first = String(get('Name') || '').replace(/^'/, '').trim().split(/\s+/)[0] || 'friend';
  const orderId = get('Order #');
  const total = '$' + Number(get('Total')).toFixed(2);
  const pickup = get('Delivery or pickup') === 'Pickup';
  const items = String(get('Bag details') || '').split('\n').filter(Boolean)
    .concat(String(get('Add-ons') || '').split(', ').filter(Boolean));
  const where = pickup ? 'Pickup · we’ll send you the spot when we confirm' : 'Delivery to ' + String(get('Delivery address') || '').replace(/^'/, '');

  const row = (label, value) =>
    '<tr><td style="padding:10px 0;border-bottom:1px solid #e6dfcf;font:500 11px/1.4 Helvetica,Arial,sans-serif;letter-spacing:.12em;text-transform:uppercase;color:#7a8196;vertical-align:top;">' + label +
    '</td><td style="padding:10px 0;border-bottom:1px solid #e6dfcf;font:15px/1.5 Helvetica,Arial,sans-serif;color:#22304d;text-align:right;">' + value + '</td></tr>';

  const html =
'<div style="margin:0;padding:0;background:#f6f1e6;">' +
'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f6f1e6;"><tr><td align="center" style="padding:32px 16px;">' +
'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:520px;background:#fbf8f1;border:1px solid #e6dfcf;border-radius:14px;">' +
'<tr><td align="center" style="padding:32px 28px 8px;">' +
  '<img src="' + SITE + '/emblem.jpg" width="72" height="72" alt="" style="display:block;border:0;">' +
  '<div style="margin-top:14px;font:500 26px/1.1 Georgia,serif;letter-spacing:.18em;color:#1d2f55;">CRUMB THEORY</div>' +
  '<div style="margin-top:6px;font:12px/1.4 Georgia,serif;letter-spacing:.3em;color:#5b7dab;">GREEK BAKE HOUSE</div>' +
'</td></tr>' +
'<tr><td align="center" style="padding:20px 28px 4px;">' +
  '<table role="presentation" align="center" cellpadding="0" cellspacing="0" style="margin:4px auto 0;background:#ffffff;border:1px solid #e6dfcf;border-radius:18px;box-shadow:0 12px 30px rgba(10,16,30,.12);">' +
  '<tr><td align="center" style="padding:22px 26px 20px;">' +
    '<div style="font:600 26px/1.15 Georgia,serif;color:#1d2f55;">Your order is crumbing soon!</div>' +
    '<div style="margin-top:6px;font:15px/1.5 Helvetica,Arial,sans-serif;color:#7a8196;">Efxaristo, ' + esc(first) + '!</div>' +
  '</td></tr></table>' +
'</td></tr>' +
'<tr><td style="padding:18px 28px 6px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-top:1px solid #e6dfcf;">' +
  row('Order', esc(orderId)) +
  row('Your order', items.map(esc).join('<br>')) +
  row('Total', '<strong>' + esc(total) + '</strong>') +
  row('Paid with', esc(get('Paid with') || 'Card')) +
  row(pickup ? 'Pickup' : 'Delivery', esc(where)) +
'</table></td></tr>' +
'<tr><td style="padding:18px 28px 8px;">' +
  '<div style="font:600 18px/1.3 Georgia,serif;color:#1d2f55;">What happens next</div>' +
  '<p style="margin:8px 0 0;font:15px/1.7 Helvetica,Arial,sans-serif;color:#22304d;">' +
    '1. We reach out within 24 hours to confirm.<br>' +
    '2. We bake it fresh, twice, the slow way.<br>' +
    '3. ' + (pickup ? 'Ready for pickup' : 'Delivered to your door') + ' in 3–4 days, or on your schedule.' +
  '</p>' +
'</td></tr>' +
'<tr><td align="center" style="padding:22px 28px 30px;">' +
  '<div style="font:italic 17px/1.4 Georgia,serif;color:#1d2f55;">Kalí órexi</div>' +
  '<p style="margin:10px 0 0;font:13px/1.6 Helvetica,Arial,sans-serif;color:#7a8196;">Questions? Just reply to this email or write to <a href="mailto:' + SUPPORT_EMAIL + '" style="color:#1d2f55;">' + SUPPORT_EMAIL + '</a><br>' +
  '<a href="' + SITE + '" style="color:#1d2f55;">greekcrumbtheory.com</a></p>' +
'</td></tr>' +
'</table></td></tr></table></div>';

  const text = 'Your order is crumbing soon!\n\nEfxaristo, ' + first + '. Your order is in and paid.\n\n' +
    'Order: ' + orderId + '\n' + items.join('\n') + '\nTotal: ' + total + '\nPaid with: ' + (get('Paid with') || 'Card') + '\n' + where +
    '\n\nWhat happens next:\n1. We reach out within 24 hours to confirm.\n2. We bake it fresh.\n3. ' +
    (pickup ? 'Ready for pickup' : 'Delivered') + ' in 3–4 days, or on your schedule.\n\nQuestions? Reply to this email.\n' + SITE;

  GmailApp.sendEmail(email, 'Your order is crumbing soon! · Order ' + orderId, text, {
    htmlBody: html, name: 'Crumb Theory', replyTo: SUPPORT_EMAIL,
  });
  return true;
}

/** Run from the editor to preview the receipt in your own inbox. */
function previewReceipt() {
  const me = Session.getActiveUser().getEmail();
  const v = HEADERS.map(h => ({
    'Order #': 'CT-PREVIEW', 'Total': 16, 'Name': 'Eleni Example', 'Email': me, 'Delivery or pickup': 'Pickup',
    'Bag details': 'Small 1: 2 Original, 2 Drizzled\nLarge 1: 8 Dipped', 'Add-ons': '', 'Paid with': 'Apple Pay',
  }[h] ?? ''));
  sendReceipt(v);
  console.log('Preview receipt sent to ' + me);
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
  } else {
    // One-time move to the tracking layout: open up the tracking columns right after Status, keeping every order.
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    if (head[2] === 'Status' && head.indexOf('Flag') < 0) sh.insertColumnsAfter(3, TRACKING.length);
    // Keep the header row in step with HEADERS (e.g. after a flavor rename).
    const top = sh.getRange(1, 1, 1, HEADERS.length);
    if (top.getValues()[0].join('|') !== HEADERS.join('|')) top.setValues([HEADERS]);
  }
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SHEET_LAYOUT') !== '2') { formatSheet(sh); props.setProperty('SHEET_LAYOUT', '2'); }
  return sh;
}

/** Header colors, number formats, the Status dropdown, checkboxes and the red "needs attention" highlight. */
function formatSheet(sh) {
  const col = h => HEADERS.indexOf(h) + 1;
  const rows = Math.max(sh.getMaxRows() - 1, 1);
  const whole = h => sh.getRange(2, col(h), rows, 1);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#1d2f55').setFontColor('#ffffff');
  sh.setColumnWidth(col('Flag'), 260);
  sh.setColumnWidth(col('Bag details'), 320);
  ['Submitted', 'Paid at'].forEach(h => whole(h).setNumberFormat('MMM d, h:mm am/pm'));
  whole('Delivery day').setNumberFormat('ddd, MMM d');
  whole('Delivery day').setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false)
    .setHelpText('Pick the delivery or pickup day.').build());
  ['Phone', 'Pickup ZIP'].forEach(h => whole(h).setNumberFormat('@'));
  whole('Status').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(true).build());
  const last = Math.max(sh.getLastRow(), 2);
  CHECKBOXES.forEach(h => sh.getRange(2, col(h), last - 1, 1).insertCheckboxes());
  ['Flag', 'Receipt emailed'].forEach(h => whole(h).clearDataValidations());
  whole('Flag').setFontColor('#a3332b').setFontWeight('bold').setWrap(true);
  const all = sh.getRange(2, 1, rows, HEADERS.length);
  const L = String.fromCharCode(64 + col('Flag'));
  const rules = sh.getConditionalFormatRules().filter(r => !String(r.getBooleanCondition() && r.getBooleanCondition().getCriteriaValues()).includes('$' + L + '2<>""'));
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$' + L + '2<>""').setBackground('#fde2e1').setRanges([all]).build());
  sh.setConditionalFormatRules(rules);
}

/* ---------------- Follow-up tracking: flags for orders that need attention ---------------- */

/** What (if anything) needs attention on one order. Empty string = all good. */
function flagFor(v, sentNote, now) {
  const get = h => v[HEADERS.indexOf(h)];
  const status = get('Status');
  if (!ACTIVE.includes(status)) return '';
  const H = 3600 * 1000, flags = [];
  const paidAt = get('Paid at') instanceof Date ? get('Paid at') : null;
  const sent = get('Confirmation sent') === true, confirmed = get('Customer confirmed') === true;
  const day = get('Delivery day') instanceof Date ? get('Delivery day') : null;
  if (/^Failed/.test(String(get('Receipt emailed')))) flags.push('Receipt email failed: reach out another way');
  if (!sent && paidAt) {
    const hrs = (now - paidAt) / H;
    if (hrs >= 24) flags.push('OVERDUE: not contacted within 24 hours');
    else if (hrs >= 20) flags.push('Contact customer: 24-hour promise is almost up');
  }
  if (sent && !confirmed) {
    const m = /Sent (\S+)/.exec(sentNote || '');
    if (m && now - new Date(m[1]) >= 24 * H) flags.push('Customer hasn’t confirmed the date: follow up');
  }
  if ((confirmed || status !== 'Paid') && !day) flags.push('Add the delivery day');
  if (day && !DONE.includes(status)) {
    const end = new Date(day); end.setHours(23, 59, 59);
    if (now > end) flags.push('Delivery day passed: mark Delivered or Picked up?');
  }
  return flags.join(' · ');
}

function updateFlag(sh, r, now) {
  const v = sh.getRange(r, 1, 1, HEADERS.length).getValues()[0];
  const note = sh.getRange(r, HEADERS.indexOf('Confirmation sent') + 1).getNote();
  const flag = flagFor(v, note, now);
  const cell = sh.getRange(r, HEADERS.indexOf('Flag') + 1);
  const before = cell.getValue();
  if (before !== flag) cell.setValue(flag);
  return { before, flag, v };
}

/** Recomputes every flag (every 15 min) and emails you once when an order newly needs attention. */
function refreshFlags() {
  const sh = sheet(), now = new Date(), fresh = [];
  for (let r = 2; r <= sh.getLastRow(); r++) {
    const { before, flag, v } = updateFlag(sh, r, now);
    if (flag && flag !== before) fresh.push(v[0] + ' · ' + v[HEADERS.indexOf('Name')] + ' · ' + (v[HEADERS.indexOf('Phone')] || v[HEADERS.indexOf('Email')]) + '\n   → ' + flag);
  }
  if (!fresh.length) return;
  const to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL') || 'indulge@greekcrumbtheory.com';
  MailApp.sendEmail({
    to,
    subject: '🚩 ' + fresh.length + ' order' + (fresh.length > 1 ? 's need' : ' needs') + ' attention',
    body: fresh.join('\n\n') + '\n\nOpen the sheet: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl(),
  });
}

/** Runs when someone edits the sheet: stamps when the confirmation went out, moves Status along, re-flags the row. */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== SHEET_NAME || e.range.getLastRow() < 2) return;
  const col = h => HEADERS.indexOf(h) + 1, now = new Date();
  for (let r = Math.max(e.range.getRow(), 2); r <= e.range.getLastRow(); r++) {
    const inRange = h => col(h) >= e.range.getColumn() && col(h) <= e.range.getLastColumn();
    if (inRange('Confirmation sent')) {
      const box = sh.getRange(r, col('Confirmation sent'));
      box.setNote(box.getValue() === true ? 'Sent ' + now.toISOString() : '');
    }
    if (inRange('Customer confirmed') && sh.getRange(r, col('Customer confirmed')).getValue() === true) {
      const st = sh.getRange(r, col('Status'));
      if (st.getValue() === 'Paid') st.setValue('Confirmed');
    }
    updateFlag(sh, r, now);
  }
}

/* ---------------- Phone pushes (ntfy app) ---------------- */
// ntfy.sh is a public relay: anyone who knows the channel name can read it, so the name lives only in
// Script properties (NTFY_TOPIC) and pushes leave out phone numbers, emails, addresses and notes.

function push(title, message, opts) {
  const props = PropertiesService.getScriptProperties();
  const topic = props.getProperty('NTFY_TOPIC');
  if (!topic) return;
  const token = props.getProperty('NTFY_TOKEN');
  const req = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(Object.assign({ topic, title, message, click: SpreadsheetApp.getActiveSpreadsheet().getUrl() }, opts || {})),
    muteHttpExceptions: true,
  };
  // With an ntfy account token the daily limit is ours alone; without one, ntfy counts every Apps Script
  // sharing Google's servers, which can run out.
  if (token) req.headers = { Authorization: 'Bearer ' + token };
  let err = '';
  for (let i = 0; i < 2; i++) {
    try {
      const res = UrlFetchApp.fetch('https://ntfy.sh/', req);
      if (res.getResponseCode() < 300) return;
      err = 'ntfy ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200);
    } catch (e) { err = String(e); }
    Utilities.sleep(3000);
  }
  // The phone push didn't go through: send the same alert by email so it's never lost.
  console.error(err);
  try {
    MailApp.sendEmail(props.getProperty('NOTIFY_EMAIL') || 'indulge@greekcrumbtheory.com', title,
      message + '\n\n(Sent by email because the phone push failed: ' + err + ')');
  } catch (e) { console.error('fallback email ' + e); }
}

/** One push per order, with what's left to bake across all open orders. */
function pushOrder(values, failed) {
  const get = h => values[HEADERS.indexOf(h)];
  const first = String(get('Name') || '').trim().split(/\s+/)[0] || 'Someone';
  const lines = [first + ' · ' + get('Delivery or pickup')];
  if (get('Bag details')) lines.push(String(get('Bag details')));
  if (get('Add-ons')) lines.push('+ ' + get('Add-ons'));
  if (get('Note')) lines.push('📝 Has a note (see sheet)');
  lines.push('', 'To bake, all open orders:', bakeLines(bakeTotals()).join('\n'));
  if (failed) lines.unshift('⚠️ Payment did not go through. Contact them (details in sheet).');
  push((failed ? '⚠️ Order needs follow-up' : '🧺 New order') + ' · $' + Number(get('Total')).toFixed(2),
    lines.join('\n'), { tags: [failed ? 'warning' : 'bread'], priority: failed ? 5 : 4 });
}

/** Adds up every open (paid, not yet delivered/picked up) order. */
function bakeTotals() {
  const sh = sheet(), n = sh.getLastRow() - 1;
  const t = { orders: 0, original: 0, dipped: 0, drizzled: 0, small: 0, large: 0, box: 0, addOns: {}, days: {} };
  if (n < 1) return t;
  const col = h => HEADERS.indexOf(h);
  sh.getRange(2, 1, n, HEADERS.length).getValues().forEach(v => {
    if (!ACTIVE.includes(v[col('Status')])) return;
    const num = h => Number(v[col(h)]) || 0;
    t.orders++;
    t.original += num('Original pcs'); t.dipped += num('Dipped pcs'); t.drizzled += num('Drizzled pcs');
    t.small += num('Small bags'); t.large += num('Large bags'); t.box += num('Boxes of 24');
    String(v[col('Add-ons')] || '').split(', ').filter(Boolean).forEach(a => { t.addOns[a] = (t.addOns[a] || 0) + 1; });
    const d = v[col('Delivery day')];
    const day = d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'EEE MMM d') : 'No day set';
    const dd = t.days[day] = t.days[day] || { orders: 0, pcs: 0, sort: d instanceof Date ? d.getTime() : Infinity };
    dd.orders++; dd.pcs += num('Original pcs') + num('Dipped pcs') + num('Drizzled pcs');
  });
  return t;
}

function bakeLines(t) {
  if (!t.orders) return ['Nothing open right now.'];
  const pcs = t.original + t.dipped + t.drizzled;
  const lines = ['Original ' + t.original + ' · Dipped ' + t.dipped + ' · Drizzled ' + t.drizzled + ' = ' + pcs + ' pcs'];
  const bags = [['Small', t.small], ['Large', t.large], ['Box', t.box]].filter(b => b[1]).map(b => b[1] + ' ' + b[0]);
  if (bags.length) lines.push('Bags: ' + bags.join(' · '));
  Object.keys(t.addOns).forEach(a => lines.push(a + ': ' + t.addOns[a]));
  lines.push(t.orders + ' open order' + (t.orders > 1 ? 's' : ''));
  return lines;
}

/** Daily morning push: everything left to bake, split by delivery day, plus yesterday's sales. */
function morningSummary() {
  const t = bakeTotals(), lines = bakeLines(t);
  const days = Object.keys(t.days).sort((a, b) => t.days[a].sort - t.days[b].sort);
  if (days.length > 1 || (days.length === 1 && days[0] !== 'No day set')) {
    lines.push('', 'By day:');
    days.forEach(d => lines.push(d + ': ' + t.days[d].pcs + ' pcs, ' + t.days[d].orders + ' order' + (t.days[d].orders > 1 ? 's' : '')));
  }
  const tz = Session.getScriptTimeZone();
  const y = Utilities.formatDate(new Date(Date.now() - 864e5), tz, 'yyyy-MM-dd');
  try {
    const st = dayStats(y), all = allTimeConversion();
    recordDay(st);
    lines.push('', 'Yesterday: ' + st.orders + ' order' + (st.orders === 1 ? '' : 's') + ' · $' + st.sales.toFixed(2));
    lines.push('Bag scans: ' + st.scans + ' (' + st.people + ' people) · ' + st.qrOrders + ' QR order' + (st.qrOrders === 1 ? '' : 's') + ' · conversion ' + pct(st.rate));
    lines.push('All-time QR conversion: ' + pct(all.rate) + ' (' + all.qrOrders + ' of ' + all.people + ')');
  } catch (err) { console.error('stats ' + err); }
  const qr = PropertiesService.getScriptProperties().getProperty('QR_PROBLEM');
  lines.push(qr ? '🚨 Bag QR: ' + qr : '✅ Bag QR code working');
  push('☀️ Bake plan · ' + Utilities.formatDate(new Date(), tz, 'EEE MMM d'), lines.join('\n'), { tags: ['sunrise'], priority: 3 });
}

/* ---------------- QR scans, daily stats and conversion ---------------- */
// The bag QR (QR.io) sends people to greekcrumbtheory.com/?from=bag. The site logs each scan here once,
// and tags an order "QR scan" if that phone scanned a bag in the last 30 days.

const QR_LINK = 'https://qr.codes/M7aBSI';
const SCANS_SHEET = 'Scans';
const STATS_SHEET = 'Daily stats';
const STATS_HEADERS = ['Date', 'Scans', 'People who scanned', 'Paid orders', 'Paid orders from QR', 'Sales', 'QR conversion'];

function logScan(req) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SCANS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SCANS_SHEET);
    sh.appendRow(['Scanned at', 'Phone (anonymous id)']);
    sh.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#1d2f55').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('MMM d, h:mm am/pm');
  }
  sh.appendRow([new Date(), clean(req.visitor, 20) || 'unknown']);
  return { ok: true };
}

/** Scans, orders and conversion for one day (yyyy-MM-dd in the script's time zone). */
function dayStats(day) {
  const tz = Session.getScriptTimeZone(), same = d => d instanceof Date && Utilities.formatDate(d, tz, 'yyyy-MM-dd') === day;
  const st = { day, scans: 0, people: 0, orders: 0, qrOrders: 0, sales: 0 };
  const scans = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SCANS_SHEET);
  if (scans && scans.getLastRow() > 1) {
    const ids = {};
    scans.getRange(2, 1, scans.getLastRow() - 1, 2).getValues().forEach(v => { if (same(v[0])) { st.scans++; ids[v[1]] = 1; } });
    st.people = Object.keys(ids).length;
  }
  const sh = sheet(), n = sh.getLastRow() - 1, col = h => HEADERS.indexOf(h);
  if (n > 0) sh.getRange(2, 1, n, HEADERS.length).getValues().forEach(v => {
    if (!same(v[col('Paid at')]) || ['Canceled', 'Refunded'].includes(v[col('Status')])) return;
    st.orders++; st.sales += Number(v[col('Total')]) || 0;
    if (v[col('Source')] === 'QR scan') st.qrOrders++;
  });
  st.rate = st.people ? st.qrOrders / st.people : null;
  return st;
}

function pct(x) { return x == null ? 'n/a' : Math.round(x * 100) + '%'; }

/** Adds (or refreshes) one row per day on the "Daily stats" tab. QR conversion = paid QR orders ÷ people who scanned. */
function recordDay(st) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(STATS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(STATS_SHEET);
    sh.appendRow(STATS_HEADERS);
    sh.getRange(1, 1, 1, STATS_HEADERS.length).setFontWeight('bold').setBackground('#1d2f55').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  const date = Utilities.parseDate(st.day, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  let r = sh.getLastRow() + 1;
  if (sh.getLastRow() > 1) {
    const days = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(v => v[0] instanceof Date ? Utilities.formatDate(v[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : '');
    const i = days.indexOf(st.day);
    if (i >= 0) r = i + 2;
  }
  sh.getRange(r, 1, 1, 6).setValues([[date, st.scans, st.people, st.orders, st.qrOrders, st.sales]]);
  sh.getRange(r, 7).setFormula('=IF(C' + r + '>0, E' + r + '/C' + r + ', "")');
  sh.getRange(r, 1).setNumberFormat('ddd, MMM d');
  sh.getRange(r, 6).setNumberFormat('$#,##0.00');
  sh.getRange(r, 7).setNumberFormat('0%');
}

/** All-time QR conversion: people who scanned and later paid ÷ everyone who scanned. */
function allTimeConversion() {
  const scans = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SCANS_SHEET);
  if (!scans || scans.getLastRow() < 2) return { people: 0, qrOrders: 0, rate: null };
  const people = Object.keys(scans.getRange(2, 2, scans.getLastRow() - 1, 1).getValues().reduce((o, v) => (o[v[0]] = 1, o), {})).length;
  const sh = sheet(), n = sh.getLastRow() - 1, col = h => HEADERS.indexOf(h);
  let qrOrders = 0;
  if (n > 0) sh.getRange(2, 1, n, HEADERS.length).getValues().forEach(v => {
    if (v[col('Source')] === 'QR scan' && v[col('Paid at')] instanceof Date && !['Canceled', 'Refunded'].includes(v[col('Status')])) qrOrders++;
  });
  return { people, qrOrders, rate: people ? qrOrders / people : null };
}

/* ---------------- Bag QR health check (hourly) ---------------- */

/** Empty string if the bag QR lands on the site; otherwise what's wrong. */
function checkQr() {
  try {
    const r = UrlFetchApp.fetch(QR_LINK, { followRedirects: false, muteHttpExceptions: true });
    const to = String(r.getHeaders()['Location'] || r.getHeaders()['location'] || '');
    if (r.getResponseCode() < 300 || r.getResponseCode() >= 400) {
      return /deactivat/i.test(r.getContentText()) ? 'QR.io has DEACTIVATED the code (plan or payment problem)' : 'QR.io is not forwarding (HTTP ' + r.getResponseCode() + ')';
    }
    if (!/^https:\/\/(www\.)?greekcrumbtheory\.com\//.test(to)) return 'QR.io now sends people to ' + (to || 'nowhere') + ' instead of greekcrumbtheory.com';
    const site = UrlFetchApp.fetch(to, { muteHttpExceptions: true });
    if (site.getResponseCode() !== 200 || !/Crumb Theory/.test(site.getContentText())) return 'The website is not loading (HTTP ' + site.getResponseCode() + ')';
    return '';
  } catch (err) {
    return 'Could not reach QR.io: ' + String((err && err.message) || err).slice(0, 120);
  }
}

function qrHealth() {
  const props = PropertiesService.getScriptProperties();
  let problem = checkQr();
  if (problem) { Utilities.sleep(20000); problem = checkQr(); } // retry once so a blip doesn't wake anyone
  const was = props.getProperty('QR_PROBLEM');
  if (problem) {
    const last = Number(props.getProperty('QR_ALERTED_AT') || 0);
    if (problem !== was || Date.now() - last > 6 * 3600e3) {
      const msg = problem + '\n\nScans from the bags are NOT reaching the site. Check the QR.io dashboard (indulge@) and billing.';
      try { push('🚨 Bag QR code is broken', msg, { tags: ['rotating_light'], priority: 5, click: 'https://qr.io/dashboard/' }); } catch (e) { console.error(e); }
      MailApp.sendEmail(props.getProperty('NOTIFY_EMAIL') || 'indulge@greekcrumbtheory.com', '🚨 Crumb Theory bag QR code is broken', msg);
      props.setProperty('QR_ALERTED_AT', String(Date.now()));
    }
    props.setProperty('QR_PROBLEM', problem);
  } else if (was) {
    props.deleteProperty('QR_PROBLEM');
    try { push('✅ Bag QR code is working again', 'Scans are reaching greekcrumbtheory.com.', { tags: ['white_check_mark'], priority: 4 }); } catch (e) { console.error(e); }
  }
}

/** Run from the editor to check both phones get pushes. */
function testPush() {
  push('🧺 Test from Crumb Theory', 'If you can read this, order alerts are working.\n\n' + bakeLines(bakeTotals()).join('\n'), { tags: ['bread'] });
}

/** Run once from the editor: builds the Orders tab and turns on the 15-minute safety check and the 7am bake plan. */
function setup() {
  sheet();
  const triggers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  if (!triggers.includes('reconcile')) ScriptApp.newTrigger('reconcile').timeBased().everyMinutes(15).create();
  if (!triggers.includes('qrHealth')) ScriptApp.newTrigger('qrHealth').timeBased().everyHours(1).create();
  if (!triggers.includes('morningSummary')) ScriptApp.newTrigger('morningSummary').timeBased().everyDays(1).atHour(7).inTimezone('America/New_York').create();
  const key = PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY');
  console.log(key ? 'Stripe key found (' + key.slice(0, 8) + '…). Setup complete.' : 'Setup complete. Now add STRIPE_SECRET_KEY in Script properties.');
}
