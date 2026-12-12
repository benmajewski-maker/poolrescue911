/**
 * El Dorado Pool Rescue - Operations Web App backend
 *
 * IMPORTANT: This file is the source of truth for the Apps Script project
 * bound to / used by the Customers spreadsheet. After editing this file
 * here, copy its contents into the Apps Script editor (script.google.com)
 * and create a new deployment so the Web App URL picks up the changes.
 */

// Always read from this exact spreadsheet, regardless of which file
// the script project happens to be bound to.
const SPREADSHEET_ID = '1AjxwtbRM3mtNMlEu_xxxl8Bb27Le7jyXog7g3z3XM0A';

// Possible tab names for each dataset, in priority order. The first
// matching sheet name found in the spreadsheet is used. Update these
// lists if you rename tabs.
const CUSTOMERS_SHEET_NAMES = ['Customers'];
const SERVICE_REPORTS_SHEET_NAMES = ['Service Log', 'Service Reports', 'Visits', 'Reports'];
const CHEMICAL_LOG_SHEET_NAMES = ['Chemical Log', 'Chemical Usage'];
const MONTHLY_INVOICE_SHEET_NAMES = ['Monthly Invoice'];

function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getSheetByNames_(ss, names) {
  for (const name of names) {
    const sheet = ss.getSheetByName(name);
    if (sheet) return sheet;
  }
  return null;
}

// Reads a sheet into an array of objects keyed by the header row.
function sheetToObjects_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h).trim());
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.every(c => c === '' || c === null)) continue; // skip blank rows
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = row[idx]; });
    rows.push(obj);
  }
  return rows;
}

function jsonResponse_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// Checks the supplied passcode against the PASSCODE Script Property.
// If PASSCODE is not set, the check is skipped (locked-down behavior
// only kicks in once you set the property).
function checkPasscode_(passcode) {
  const expected = PropertiesService.getScriptProperties().getProperty('PASSCODE');
  if (!expected) return true;
  return passcode === expected;
}

function doGet(e) {
  const action = e.parameter.action;

  if (action === 'getCustomers') {
    return jsonResponse_(getCustomers_());
  }

  if (action === 'getLastReadings') {
    return jsonResponse_(getLastReadings_(e.parameter.customer));
  }

  if (action === 'getNextVisitSummary') {
    if (!checkPasscode_(e.parameter.passcode)) {
      return jsonResponse_({ error: 'Invalid passcode.' });
    }
    return jsonResponse_(getNextVisitSummary_());
  }

  if (action === 'getInvoiceData') {
    if (!checkPasscode_(e.parameter.passcode)) {
      return jsonResponse_({ error: 'Invalid passcode.' });
    }
    return jsonResponse_(getInvoiceData_(e.parameter.month));
  }

  if (action === 'getPendingCustomers') {
    const denied = requirePasscode_(e.parameter.passcode);
    if (denied) return jsonResponse_(denied);
    return jsonResponse_(getPendingCustomers_());
  }

  // Opened by a customer from the "pay by cash" link in their invoice email.
  // No passcode: the long random payment-link id in the link is the proof.
  if (action === 'cashAck') {
    return handleCashAck_(e.parameter.pl);
  }

  return jsonResponse_({ error: 'Unknown action: ' + action });
}

function doPost(e) {
  const params = e.parameter;

  if (params.action === 'createInvoice') {
    if (!checkPasscode_(params.passcode)) {
      return jsonResponse_({ error: 'Invalid passcode.' });
    }
    return jsonResponse_(createInvoice_(params));
  }

  // New customer sign-up. Public on purpose; it can only add a "Pending" row.
  if (params.action === 'submitIntake') {
    return jsonResponse_(submitIntake_(params));
  }

  if (params.action === 'approveCustomer' || params.action === 'dismissPending') {
    const denied = requirePasscode_(params.passcode);
    if (denied) return jsonResponse_(denied);
    return jsonResponse_(params.action === 'approveCustomer' ? approveCustomer_(params) : dismissPending_(params));
  }

  if (!params.customer_name) {
    return jsonResponse_({ error: 'Missing customer_name' });
  }

  appendServiceReport_(params);
  return jsonResponse_({ status: 'ok' });
}

// ── Customers ──────────────────────────────────────────────────

function getCustomers_() {
  const ss = getSpreadsheet_();
  const sheet = getSheetByNames_(ss, CUSTOMERS_SHEET_NAMES);
  if (!sheet) return [];

  const rows = sheetToObjects_(sheet);

  return rows
    .filter(r => String(r['Active']).trim().toLowerCase() !== 'no')
    .map(r => ({
      id: r['Customer ID'] || '',
      name: r['Full Name'] || '',
      email: r['Email'] || '',
      phone: r['Phone'] || '',
      address: r['Service Address'] || '',
      gallons: Number(r['Pool Gallons']) || 0,
      salt: String(r['Salt System'] || '').trim().toLowerCase() === 'yes' ? 'Yes' : 'No',
      plan: r['Service Plan'] || '',
      rate: Number(r['Monthly Rate ($)']) || 0,
      customTasks: r['Custom Tasks'] || ''
    }));
}

// ── New customer intake & approval ───────────────────────────────
// Flow: a customer fills in customer_intake.html -> a row lands in the
// "Pending Customers" tab -> the owner reviews it on new_customers.html and
// approves it, which adds the customer to the Customers tab with the next
// customer number. Nothing public ever writes straight to Customers.

const PENDING_SHEET_NAME = 'Pending Customers';
const PRICE_LIST_SHEET_NAMES = ['Price List'];
const PENDING_HEADERS = ['Pending ID', 'Submitted', 'Status', 'Full Name', 'Email', 'Phone',
  'Service Address', 'Pool Gallons', 'Salt System', 'Notes', 'Customer ID', 'Decided'];
const INTAKE_MAX_PENDING = 200;   // stop accepting if this many are waiting
const INTAKE_MAX_PER_HOUR = 30;   // all visitors combined

// Stricter than checkPasscode_: these actions expose or change customer data,
// so they are refused outright until a PASSCODE Script Property exists.
// Returns null when allowed, or an { error } object to send back.
function requirePasscode_(passcode) {
  const expected = PropertiesService.getScriptProperties().getProperty('PASSCODE');
  if (!expected) return { error: 'Set a PASSCODE in Script Properties before using the New Customers page.' };
  if (passcode !== expected) return { error: 'Invalid passcode.' };
  return null;
}

// Trims, flattens whitespace/control characters and caps the length.
function cleanText_(v, max) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u001F\u007F]+/g, ' ').replace(/\s+/g, ' ').trim();
  if (s.length > max) s = s.slice(0, max).trim();
  return s;
}

// A typed value must never be run as a spreadsheet formula.
function stripFormula_(s) {
  return String(s).replace(/^[=+\-@\s]+/, '');
}

const EMAIL_RE_ = /^[A-Za-z0-9][^\s@]*@[^\s@]+\.[^\s@]{2,}$/;
const PHONE_RE_ = /^[0-9+()\-.\s]*(?:\s?(?:x|ext\.?)\s?[0-9]+)?$/i;

function getPendingSheet_(ss, create) {
  let sheet = ss.getSheetByName(PENDING_SHEET_NAME);
  if (!sheet && create) {
    sheet = ss.insertSheet(PENDING_SHEET_NAME);
    sheet.appendRow(PENDING_HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// Reads the service plans and rates from the Price List tab. Falls back to a
// built-in list if the tab can't be read.
function getPlans_() {
  const fallback = [
    { plan: 'Basic', rate: 115 }, { plan: 'Essential', rate: 135 },
    { plan: 'Full Service', rate: 185 }, { plan: 'Premium', rate: 225 }
  ];
  try {
    const sheet = getSheetByNames_(getSpreadsheet_(), PRICE_LIST_SHEET_NAMES);
    if (!sheet) return fallback;
    const v = sheet.getDataRange().getValues();
    const start = v.findIndex(r => String(r[0]).trim() === 'Plan' && /monthly rate/i.test(String(r[1])));
    if (start < 0) return fallback;
    const plans = [];
    for (let i = start + 1; i < v.length; i++) {
      const name = String(v[i][0]).trim();
      const rate = Number(v[i][1]);
      if (!name || !(rate > 0)) break;
      plans.push({ plan: name, rate: rate });
    }
    return plans.length ? plans : fallback;
  } catch (err) {
    return fallback;
  }
}

// PUBLIC. Called by the customer's own form. Only ever adds a "Pending" row.
function submitIntake_(params) {
  // Hidden "website" box: real people never see it, bots fill it in.
  // Pretend it worked so they don't try again.
  if (cleanText_(params.website, 50)) return { ok: true };

  const name = stripFormula_(cleanText_(params.full_name, 100));
  const email = cleanText_(params.email, 120);
  const phone = cleanText_(params.phone, 30);
  const address = stripFormula_(cleanText_(params.address, 200));
  const notes = stripFormula_(cleanText_(params.notes, 500));
  let gallons = Number(String(params.gallons || '').replace(/,/g, ''));
  gallons = gallons > 0 && gallons <= 200000 ? Math.round(gallons) : '';
  const saltRaw = cleanText_(params.salt, 10).toLowerCase();
  const salt = saltRaw === 'yes' ? 'Yes' : saltRaw === 'no' ? 'No' : 'Not sure';

  if (name.length < 2) return { error: 'Please enter your full name.' };
  if (!EMAIL_RE_.test(email)) return { error: 'Please enter a valid email address.' };
  if (!PHONE_RE_.test(phone) || phone.replace(/\D/g, '').length < 7) {
    return { error: 'Please enter a valid phone number.' };
  }
  if (address.length < 6) return { error: 'Please enter your service address.' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { error: 'We are busy right now. Please try again in a minute.' };
  try {
    const cache = CacheService.getScriptCache();
    const bucket = 'intake_' + Utilities.formatDate(new Date(), 'GMT', 'yyyyMMddHH');
    const count = Number(cache.get(bucket)) || 0;
    if (count >= INTAKE_MAX_PER_HOUR) {
      return { error: 'Too many requests right now. Please try again later.' };
    }

    const ss = getSpreadsheet_();
    const sheet = getPendingSheet_(ss, true);
    const waiting = sheetToObjects_(sheet).filter(r => String(r['Status']).trim() === 'Pending').length;
    if (waiting >= INTAKE_MAX_PENDING) {
      return { error: 'Too many requests right now. Please try again later.' };
    }

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const valueMap = {
      'Pending ID': Utilities.getUuid().replace(/-/g, '').slice(0, 12),
      'Submitted': Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'),
      'Status': 'Pending',
      'Full Name': name,
      'Email': email,
      'Phone': phone,
      'Service Address': address,
      'Pool Gallons': gallons,
      'Salt System': salt,
      'Notes': notes
    };
    const row = headers.map(h => (h in valueMap) ? valueMap[h] : '');
    const nextRow = sheet.getLastRow() + 1;
    // Plain-text cells: keeps phone numbers and dates exactly as typed.
    sheet.getRange(nextRow, 1, 1, row.length).setNumberFormat('@');
    sheet.getRange(nextRow, 1, 1, row.length).setValues([row]);
    cache.put(bucket, String(count + 1), 3700);
  } finally {
    lock.releaseLock();
  }

  notifyOwnerIntake_(name);
  return { ok: true };
}

function notifyOwnerIntake_(name) {
  try {
    GmailApp.sendEmail(
      notifyEmail_(),
      'New customer request: ' + name,
      '',
      {
        htmlBody: '<p><strong>' + escapeHtml_(name) + '</strong> filled in the new customer form.</p>' +
                  '<p>Open your New Customers page to review and approve.</p>',
        name: 'El Dorado Pool Rescue'
      }
    );
  } catch (err) {
    console.error('New customer notice failed: ' + err);
  }
}

// OWNER ONLY. Everyone waiting for approval, plus the plan list.
function getPendingCustomers_() {
  const ss = getSpreadsheet_();
  const tz = Session.getScriptTimeZone();

  // Existing emails, so a repeat sign-up is flagged. A cell can hold several.
  const known = {};
  const custSheet = getSheetByNames_(ss, CUSTOMERS_SHEET_NAMES);
  (custSheet ? sheetToObjects_(custSheet) : []).forEach(r => {
    String(r['Email'] || '').toLowerCase().split(/[\s,;]+/).filter(Boolean).forEach(e => {
      known[e] = String(r['Customer ID'] || '') + ' ' + String(r['Full Name'] || '');
    });
  });

  const sheet = getPendingSheet_(ss, false);
  const pending = (sheet ? sheetToObjects_(sheet) : [])
    .filter(r => String(r['Status']).trim() === 'Pending')
    .map(r => ({
      id: String(r['Pending ID']),
      submitted: r['Submitted'] instanceof Date
        ? Utilities.formatDate(r['Submitted'], tz, 'MMM d, h:mm a') : String(r['Submitted'] || ''),
      name: String(r['Full Name'] || ''),
      email: String(r['Email'] || ''),
      phone: String(r['Phone'] || ''),
      address: String(r['Service Address'] || ''),
      gallons: Number(r['Pool Gallons']) || 0,
      salt: String(r['Salt System'] || ''),
      notes: String(r['Notes'] || ''),
      duplicate: known[String(r['Email'] || '').toLowerCase().trim()] || ''
    }));

  return { pending: pending, plans: getPlans_() };
}

function nextCustomerId_(sheet) {
  let max = 0;
  sheetToObjects_(sheet).forEach(r => {
    const m = /^C(\d+)$/i.exec(String(r['Customer ID']).trim());
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  return 'C' + String(max + 1).padStart(3, '0');
}

// Finds a Pending row by its Pending ID. Returns { sheet, headers, rowNumber } or null.
function findPendingRow_(pendingId) {
  const sheet = getPendingSheet_(getSpreadsheet_(), false);
  if (!sheet) return null;
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(h => String(h).trim());
  const idCol = headers.indexOf('Pending ID');
  const statusCol = headers.indexOf('Status');
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idCol]) === String(pendingId) && String(values[i][statusCol]).trim() === 'Pending') {
      return { sheet: sheet, headers: headers, rowNumber: i + 1 };
    }
  }
  return null;
}

function markPending_(found, status, customerId) {
  const when = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const set = (name, value) => {
    const col = found.headers.indexOf(name);
    if (col >= 0) found.sheet.getRange(found.rowNumber, col + 1).setValue(value);
  };
  set('Status', status);
  if (customerId) set('Customer ID', customerId);
  set('Decided', when);
}

// OWNER ONLY. Adds the customer to the Customers tab and closes the request.
// The owner can fix typos and sets the plan and rate here.
function approveCustomer_(params) {
  const name = stripFormula_(cleanText_(params.full_name, 100));
  const email = cleanText_(params.email, 120);
  const phone = cleanText_(params.phone, 30);
  const address = stripFormula_(cleanText_(params.address, 200));
  let gallons = Number(String(params.gallons || '').replace(/,/g, ''));
  gallons = gallons > 0 && gallons <= 200000 ? Math.round(gallons) : '';
  const salt = cleanText_(params.salt, 10).toLowerCase() === 'yes' ? 'Yes' : 'No';
  const plan = stripFormula_(cleanText_(params.plan, 40));
  const rate = Number(params.rate);

  if (name.length < 2) return { error: 'Please enter the customer\'s name.' };
  if (!EMAIL_RE_.test(email)) return { error: 'Please enter a valid email address.' };
  if (!PHONE_RE_.test(phone) || phone.replace(/\D/g, '').length < 7) return { error: 'Please enter a valid phone number.' };
  if (address.length < 6) return { error: 'Please enter the service address.' };
  if (!plan) return { error: 'Please choose a service plan.' };
  if (!(rate > 0 && rate <= 5000)) return { error: 'Please enter a monthly rate.' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { error: 'Busy, please try again in a moment.' };
  try {
    const found = findPendingRow_(params.pending_id);
    if (!found) return { error: 'That request was already handled.' };

    const ss = getSpreadsheet_();
    const custSheet = getSheetByNames_(ss, CUSTOMERS_SHEET_NAMES);
    if (!custSheet) return { error: 'Customers tab not found.' };

    const id = nextCustomerId_(custSheet);
    const headers = custSheet.getRange(1, 1, 1, custSheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const valueMap = {
      'Customer ID': id,
      'Full Name': name,
      'Email': email,
      'Phone': phone,
      'Service Address': address,
      'Pool Gallons': gallons,
      'Salt System': salt,
      'Service Plan': plan,
      'Monthly Rate ($)': rate,
      'Active': 'Yes'
    };
    custSheet.appendRow(headers.map(h => (h in valueMap) ? valueMap[h] : ''));
    markPending_(found, 'Approved', id);
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

// OWNER ONLY. Closes a request without adding the customer.
function dismissPending_(params) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { error: 'Busy, please try again in a moment.' };
  try {
    const found = findPendingRow_(params.pending_id);
    if (!found) return { error: 'That request was already handled.' };
    markPending_(found, 'Dismissed', '');
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// ── Last readings for a customer ─────────────────────────────────

function getLastReadings_(customerName) {
  if (!customerName) return {};

  const ss = getSpreadsheet_();
  const sheet = getSheetByNames_(ss, SERVICE_REPORTS_SHEET_NAMES);
  if (!sheet) return {};

  const rows = sheetToObjects_(sheet)
    .filter(r => String(r['Customer Name']).trim() === customerName.trim());

  if (rows.length === 0) return {};

  // Last row in the sheet for this customer = most recent visit.
  const last = rows[rows.length - 1];

  return {
    date: last['Date'] || '',
    chlorine: last['Chlorine'],
    ph: last['pH'],
    alkalinity: last['Alkalinity'],
    calcium: last['Calcium'],
    cya: last['CYA'],
    salt: last['Salt'],
    temp: last['Temp'],
    lsi: last['LSI Score'],
    notes: last['Tech Notes'] || '',
    next_visit_notes: last['Next Visit Notes'] || ''
  };
}

// ── Next visit summary (all customers) ───────────────────────

function getNextVisitSummary_() {
  const ss = getSpreadsheet_();
  const sheet = getSheetByNames_(ss, SERVICE_REPORTS_SHEET_NAMES);
  if (!sheet) return [];

  const rows = sheetToObjects_(sheet);

  // Get most recent row per customer
  const latestByCustomer = {};
  rows.forEach(r => {
    const name = String(r['Customer Name'] || '').trim();
    if (name) latestByCustomer[name] = r;
  });

  return Object.entries(latestByCustomer)
    .map(([name, row]) => ({
      name,
      date: row['Date'] || '',
      next_visit_notes: row['Next Visit Notes'] || ''
    }))
    .filter(c => c.next_visit_notes);
}

// ── Append a new service report row ───────────────────────────

function appendServiceReport_(params) {
  const ss = getSpreadsheet_();
  const sheet = getSheetByNames_(ss, SERVICE_REPORTS_SHEET_NAMES);
  if (!sheet) {
    throw new Error('Could not find a Service Reports sheet. Checked: ' + SERVICE_REPORTS_SHEET_NAMES.join(', '));
  }

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(h => String(h).trim());

  // Map header name -> value from the submitted form.
  const valueMap = {
    'Date': params.service_date || '',
    'Customer ID': params.customer_id || '',
    'Customer Name': params.customer_name || '',
    'Address': params.address || '',
    'Visit Type': params.visit_type || '',
    'Condition': params.condition || '',
    'Chlorine': params.chlorine || '',
    'pH': params.ph || '',
    'Alkalinity': params.alkalinity || '',
    'Calcium': params.calcium || '',
    'CYA': params.cya || '',
    'Salt': params.salt || '',
    'Temp': params.temp || '',
    'LSI Score': params.lsi_score || '',
    'Custom Tasks Done': params.tasks_done || '',
    'Tech Notes': params.notes || '',
    'Next Visit Notes': params.next_visit_notes || '',
    'Photos': params.photos || ''
  };

  const row = headers.map(h => (h in valueMap) ? valueMap[h] : '');
  sheet.appendRow(row);

  const chemicals = parseJsonSafe_(params.chemicals, []);
  appendChemicalLog_(params, chemicals);

  const photos = parseJsonSafe_(params.photos_data, []);
  sendServiceEmail_(params, chemicals, photos);
}

// ── Chemical Log ───────────────────────────────────────────────

function appendChemicalLog_(params, chemicals) {
  if (!chemicals.length) return;

  const ss = getSpreadsheet_();
  const sheet = getSheetByNames_(ss, CHEMICAL_LOG_SHEET_NAMES);
  if (!sheet) return;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(h => String(h).trim());

  const serviceDate = params.service_date ? new Date(params.service_date) : new Date();
  const nextMonth = new Date(serviceDate.getFullYear(), serviceDate.getMonth() + 1, 1);
  const billedMonth = Utilities.formatDate(nextMonth, Session.getScriptTimeZone(), 'MMMM yyyy');

  chemicals.forEach(chem => {
    const amount = Number(chem.amount) || 0;
    const costPerUnit = Number(chem.costPerUnit) || 0;
    const lineTotal = Math.round(amount * costPerUnit * 100) / 100;

    const valueMap = {
      'Date': params.service_date || '',
      'Customer ID': params.customer_id || '',
      'Customer Name': params.customer_name || '',
      'Chemical': chem.name || '',
      'Amount': amount,
      'Unit': chem.unit || '',
      'Cost/Unit ($)': costPerUnit,
      'Line Total ($)': lineTotal,
      'Billed Month': billedMonth
    };

    const row = headers.map(h => (h in valueMap) ? valueMap[h] : '');
    sheet.appendRow(row);
  });
}

// ── Email ────────────────────────────────────────────────────

function parseJsonSafe_(text, fallback) {
  if (!text) return fallback;
  try {
    return JSON.parse(text);
  } catch (err) {
    return fallback;
  }
}

function sendServiceEmail_(params, chemicals, photos) {
  if (!params.customer_email) return;

  try {
    const inlineImages = {};
    let photosHtml = '';

    photos.forEach((dataUrl, i) => {
      const match = String(dataUrl).match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
      if (!match) return;
      const contentType = match[1];
      const base64Data = match[2];
      const cid = 'photo' + i;
      inlineImages[cid] = Utilities.newBlob(Utilities.base64Decode(base64Data), contentType, cid + '.jpg');
      photosHtml += `<img src="cid:${cid}" style="max-width:280px;border-radius:6px;margin:4px;border:1px solid #ddd;">`;
    });

    const htmlBody = buildEmailBody_(params, chemicals, photosHtml);

    GmailApp.sendEmail(params.customer_email, 'Pool Service Report - ' + (params.service_date || ''), '', {
      htmlBody: htmlBody,
      inlineImages: inlineImages,
      name: 'El Dorado Pool Rescue',
      from: 'help@poolrescue911.net'
    });
  } catch (err) {
    // Don't fail the whole request if email sending fails.
    console.error('Email send failed: ' + err);
  }
}

// ── Invoicing / Stripe ───────────────────────────────────────

// Sheets auto-converts month strings like "June 2026" into Date objects.
// This normalizes either a Date or a string to "MMMM yyyy" for comparison.
function formatBilledMonth_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'MMMM yyyy');
  }
  return String(val).trim();
}

function getCurrentBillingMonth_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMMM yyyy');
}

// Returns each active customer's monthly service fee, chemical charges
// for the given billing month, and the total due.
function getInvoiceData_(month) {
  const billingMonth = month || getCurrentBillingMonth_();

  const customers = getCustomers_();

  const ss = getSpreadsheet_();
  const chemSheet = getSheetByNames_(ss, CHEMICAL_LOG_SHEET_NAMES);
  const chemRows = chemSheet ? sheetToObjects_(chemSheet) : [];

  return customers.map(c => {
    const chemicalTotal = chemRows
      .filter(r => String(r['Customer ID']).trim() === String(c.id).trim()
                 && formatBilledMonth_(r['Billed Month']) === billingMonth)
      .reduce((sum, r) => sum + (Number(r['Line Total ($)']) || 0), 0);

    return {
      id: c.id,
      name: c.name,
      email: c.email,
      plan: c.plan,
      serviceFee: c.rate,
      chemicalTotal: Math.round(chemicalTotal * 100) / 100,
      total: Math.round((c.rate + chemicalTotal) * 100) / 100,
      billingMonth: billingMonth
    };
  });
}

function getStripeKey_() {
  const key = PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY');
  if (!key) throw new Error('STRIPE_SECRET_KEY is not set in Script Properties.');
  return key;
}

// Single shared Stripe Product that all invoice Prices attach to, so the
// Products catalog doesn't get a new entry every time an invoice is generated.
const STRIPE_PRODUCT_ID = 'prod_V04yo9TW1MXNN0';

function stripeRequest_(path, payload) {
  const response = UrlFetchApp.fetch('https://api.stripe.com/v1/' + path, {
    method: 'post',
    headers: { Authorization: 'Bearer ' + getStripeKey_() },
    payload: payload,
    muteHttpExceptions: true
  });

  const body = JSON.parse(response.getContentText());
  if (response.getResponseCode() >= 300) {
    throw new Error('Stripe error: ' + (body.error && body.error.message ? body.error.message : response.getContentText()));
  }
  return body;
}

function stripeGet_(path) {
  const response = UrlFetchApp.fetch('https://api.stripe.com/v1/' + path, {
    method: 'get',
    headers: { Authorization: 'Bearer ' + getStripeKey_() },
    muteHttpExceptions: true
  });
  const body = JSON.parse(response.getContentText());
  if (response.getResponseCode() >= 300) {
    throw new Error('Stripe error: ' + (body.error && body.error.message ? body.error.message : response.getContentText()));
  }
  return body;
}

// ── Pay-by-cash acknowledgment ───────────────────────────────
// The invoice email has a "pay by cash" link. When a customer clicks it we
// save a note on the Stripe payment link and email the owner, so he knows to
// expect cash instead of an online payment. Clicking again does nothing new.

function cashAckUrl_(paymentLinkId) {
  const base = ScriptApp.getService().getUrl();
  return base ? base + '?action=cashAck&pl=' + encodeURIComponent(paymentLinkId) : '';
}

function cashPage_(title, message) {
  const html = `
    <div style="font-family:Arial,sans-serif;max-width:480px;margin:48px auto;padding:0 20px;text-align:center;color:#222;">
      <h2 style="color:#0c1a2c;">${escapeHtml_(title)}</h2>
      <p style="font-size:16px;line-height:1.5;">${escapeHtml_(message)}</p>
      <p style="color:#888;font-size:13px;margin-top:32px;">El Dorado Pool Rescue</p>
    </div>`;
  return HtmlService.createHtmlOutput(html).setTitle('El Dorado Pool Rescue');
}

function handleCashAck_(paymentLinkId) {
  const id = String(paymentLinkId || '');
  // Real Stripe payment-link ids look like plink_ followed by letters/digits.
  if (!/^plink_[A-Za-z0-9]+$/.test(id)) {
    return cashPage_('Link not recognized', 'Please contact us at help@poolrescue911.net and we will sort it out.');
  }

  try {
    const link = stripeGet_('payment_links/' + id);
    const md = link.metadata || {};
    // Only links created by this app carry a customer name.
    if (!md.customer_name) {
      return cashPage_('Link not recognized', 'Please contact us at help@poolrescue911.net and we will sort it out.');
    }

    if (!md.cash_ack) {
      // Email the owner first. Only if that works do we mark the link, so a
      // failed email can be retried by clicking the cash link again.
      if (notifyOwnerCash_(md)) {
        try {
          stripeRequest_('payment_links/' + id, {
            'metadata[cash_ack]': Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm")
          });
        } catch (err) {
          console.error('Could not save cash_ack on the Stripe link: ' + err);
        }
      }
    }
    return cashPage_('Thank you!', "We've noted that you'll pay by cash. No online payment is needed.");
  } catch (err) {
    console.error('Cash acknowledgment failed: ' + err);
    return cashPage_('Something went wrong', 'Please contact us at help@poolrescue911.net.');
  }
}

// Who gets the "cash payment expected" notice. Set a Script Property named
// NOTIFY_EMAIL (Project Settings > Script Properties) to choose the address.
// Without it we fall back to the script owner's own account, which needs an
// extra Google permission (userinfo.email) to be granted first.
function notifyEmail_() {
  const configured = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
  return configured && configured.trim() ? configured.trim() : Session.getEffectiveUser().getEmail();
}

// Returns true if the notice email was sent, false if it failed.
function notifyOwnerCash_(md) {
  try {
    const who = md.customer_name || 'A customer';
    const period = md.billing_month ? ' for ' + md.billing_month : '';
    const amt = md.amount ? ' ($' + md.amount + ')' : '';
    GmailApp.sendEmail(
      notifyEmail_(),
      'Cash payment expected: ' + who,
      '',
      {
        htmlBody: '<p><strong>' + escapeHtml_(who) + '</strong> clicked "pay by cash" on their invoice' +
                  escapeHtml_(period) + escapeHtml_(amt) + '.</p>' +
                  '<p>No online payment is expected. Watch for cash.</p>',
        name: 'El Dorado Pool Rescue'
      }
    );
    return true;
  } catch (err) {
    console.error('Cash notice email failed: ' + err);
    return false;
  }
}

// Creates a one-off Stripe Price for the invoice total, then a Payment
// Link pointing at it, and logs the result to the Monthly Invoice tab.
function createInvoice_(params) {
  const customerName = params.customer_name || '';
  const billingMonth = params.billing_month || getCurrentBillingMonth_();
  const amount = Number(params.amount) || 0;

  if (amount <= 0) {
    return { error: 'Invoice amount must be greater than 0.' };
  }

  const amountCents = Math.round(amount * 100);

  let priceNickname;
  if (params.customer_id) {
    priceNickname = 'Pool Service - ' + customerName + ' - ' + billingMonth;
    if (params.extra_description) {
      priceNickname += ' (+ ' + params.extra_description + ')';
    }
  } else {
    // One-time invoice with no recurring customer record.
    priceNickname = customerName + ' - ' + (params.extra_description || 'Service');
  }

  const price = stripeRequest_('prices', {
    'currency': 'usd',
    'unit_amount': String(amountCents),
    'product': STRIPE_PRODUCT_ID,
    'nickname': priceNickname,
    'metadata[customer_id]': params.customer_id || '',
    'metadata[customer_name]': customerName,
    'metadata[billing_month]': billingMonth
  });

  // The metadata is what the "pay by cash" link reads later, so the owner's
  // notice can say who, which month and how much.
  const paymentLink = stripeRequest_('payment_links', {
    'line_items[0][price]': price.id,
    'line_items[0][quantity]': '1',
    'metadata[customer_name]': customerName,
    'metadata[billing_month]': billingMonth,
    'metadata[amount]': amount.toFixed(2)
  });

  logInvoice_(params, billingMonth, amount, paymentLink.url);

  let emailed = false;
  if (params.customer_email) {
    emailed = sendInvoiceEmail_(params, billingMonth, amount, paymentLink.url, paymentLink.id);
  }

  return { url: paymentLink.url, emailed: emailed };
}

function escapeHtml_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, ch => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]
  ));
}

function money_(n) {
  return '$' + Number(n).toFixed(2);
}

// Builds the list of invoice lines shown in the customer's email.
// Each line is { label, html } where html is the right-hand side.
function buildInvoiceLines_(params, billingMonth, amount) {
  const lines = [];

  if (Number(params.service_fee) > 0) {
    lines.push({ label: 'Monthly Service (' + billingMonth + ')', html: money_(params.service_fee) });
  }

  // Chemicals: charged, or waived as a courtesy, or none at all (no line).
  if (Number(params.chemical_total) > 0) {
    lines.push({ label: 'Chemical Charges', html: money_(params.chemical_total) });
  } else if (String(params.chemical_waived) === '1' && Number(params.chemical_original) > 0) {
    lines.push({
      label: 'Chemical Charges',
      html: '<span style="color:#999;text-decoration:line-through;">' + money_(params.chemical_original) +
            '</span>&nbsp; <strong>No charge (courtesy)</strong>'
    });
  }

  // Extra items (baskets, repairs, etc.). New pages send a list; older pages
  // sent a single description + amount, which is still supported.
  let items = [];
  try { items = JSON.parse(params.extra_items || '[]'); } catch (err) { items = []; }
  if (items.length) {
    items.forEach(it => {
      const qty = Number(it.qty) || 1;
      const price = Number(it.price) || 0;
      const line = Number(it.line) || Math.round(qty * price * 100) / 100;
      const detail = qty !== 1 ? ' (' + qty + ' × ' + money_(price) + ')' : '';
      lines.push({ label: String(it.desc || 'Additional item') + detail, html: money_(line) });
    });
  } else if (params.extra_amount && Number(params.extra_amount) > 0) {
    lines.push({ label: params.extra_description || 'Additional Service', html: money_(params.extra_amount) });
  }

  if (lines.length === 0 && params.extra_description) {
    lines.push({ label: params.extra_description, html: money_(amount) });
  }
  return lines;
}

function sendInvoiceEmail_(params, billingMonth, amount, url, paymentLinkId) {
  try {
    const navy = '#0c1a2c';
    const gold = '#c8a548';

    const rows = buildInvoiceLines_(params, billingMonth, amount)
      .map(l => `<tr><td style="padding:4px 12px 4px 0;color:#666;">${escapeHtml_(l.label)}</td><td style="padding:4px 0;text-align:right;">${l.html}</td></tr>`)
      .join('');

    // "Pay by cash" link: lets the customer tell us they'll pay cash.
    const cashUrl = paymentLinkId ? cashAckUrl_(paymentLinkId) : '';
    const cashHtml = cashUrl
      ? `<p style="text-align:center;margin:0 0 20px;font-size:13px;color:#666;">Prefer to pay by cash? <a href="${escapeHtml_(cashUrl)}" style="color:${navy};font-weight:600;">Let us know</a> and we'll watch for it.</p>`
      : '';

    const htmlBody = `
    <div style="font-family:'Inter',Arial,sans-serif;max-width:600px;margin:0 auto;color:#222;">
      <div style="background:${navy};padding:20px;text-align:center;">
        <h1 style="font-family:'Oswald',sans-serif;color:${gold};font-size:20px;letter-spacing:.08em;margin:0;">EL DORADO POOL RESCUE</h1>
        <p style="color:#fff;font-size:12px;letter-spacing:.1em;text-transform:uppercase;margin:4px 0 0;">Invoice</p>
      </div>
      <div style="padding:20px;">
        <p>Hi ${params.customer_name},</p>
        <p>Here's your invoice${params.customer_id ? ' for ' + billingMonth : ''}:</p>
        <table style="border-collapse:collapse;font-size:14px;width:100%;margin:12px 0;">
          ${rows}
          <tr><td style="padding:8px 12px 4px 0;font-weight:700;border-top:1px solid #ddd;">Total Due</td><td style="padding:8px 0 4px;text-align:right;font-weight:700;border-top:1px solid #ddd;">$${amount.toFixed(2)}</td></tr>
        </table>
        <p style="text-align:center;margin:24px 0;">
          <a href="${url}" style="background:${gold};color:${navy};font-family:'Oswald',sans-serif;font-weight:700;letter-spacing:.05em;text-transform:uppercase;text-decoration:none;padding:14px 28px;border-radius:8px;display:inline-block;">Pay Invoice</a>
        </p>
        ${cashHtml}
        <p style="color:#666;font-size:12px;">If the button doesn't work, copy and paste this link: <br>${url}</p>
        <p style="margin-top:24px;color:#666;font-size:12px;">Thanks for choosing El Dorado Pool Rescue!</p>
      </div>
    </div>`;

    GmailApp.sendEmail(params.customer_email, 'Invoice from El Dorado Pool Rescue', '', {
      htmlBody: htmlBody,
      name: 'El Dorado Pool Rescue',
      from: 'help@poolrescue911.net'
    });
    return true;
  } catch (err) {
    console.error('Invoice email failed: ' + err);
    return false;
  }
}

function logInvoice_(params, billingMonth, amount, url) {
  const ss = getSpreadsheet_();
  const sheet = getSheetByNames_(ss, MONTHLY_INVOICE_SHEET_NAMES);
  if (!sheet) return;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(h => String(h).trim());

  const valueMap = {
    'Date': Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    'Customer ID': params.customer_id || '',
    'Customer Name': params.customer_name || '',
    'Billing Month': billingMonth,
    'Service Fee': Number(params.service_fee) || 0,
    'Chemical Charges': Number(params.chemical_total) || 0,
    'Extra Charges': Number(params.extra_amount) || 0,
    'Extra Description': params.extra_description || '',
    'Total': amount,
    'Payment Link': url,
    'Status': 'Sent'
  };

  const row = headers.map(h => (h in valueMap) ? valueMap[h] : '');
  sheet.appendRow(row);
}

function buildEmailBody_(params, chemicals, photosHtml) {
  const navy = '#0c1a2c';
  const gold = '#c8a548';

  const readingsRows = [
    ['Chlorine (ppm)', params.chlorine],
    ['pH', params.ph],
    ['Alkalinity (ppm)', params.alkalinity],
    ['Calcium (ppm)', params.calcium],
    ['CYA (ppm)', params.cya],
    ['Salt (ppm)', params.salt],
    ['Temp (°F)', params.temp],
    ['LSI Score', params.lsi_score]
  ].filter(([, v]) => v !== '' && v !== undefined && v !== null)
   .map(([label, v]) => `<tr><td style="padding:4px 12px 4px 0;color:#666;">${label}</td><td style="padding:4px 0;font-weight:600;">${v}</td></tr>`)
   .join('');

  const chemicalsHtml = chemicals.length
    ? `<h3 style="font-family:'Oswald',sans-serif;color:${navy};font-size:14px;letter-spacing:.05em;text-transform:uppercase;margin:20px 0 8px;">Chemicals Added</h3>
       <ul style="margin:0;padding-left:20px;color:#333;">
         ${chemicals.map(c => `<li>${c.name}: ${c.amount} ${c.unit}</li>`).join('')}
       </ul>`
    : '';

  return `
  <div style="font-family:'Inter',Arial,sans-serif;max-width:600px;margin:0 auto;color:#222;">
    <div style="background:${navy};padding:20px;text-align:center;">
      <h1 style="font-family:'Oswald',sans-serif;color:${gold};font-size:20px;letter-spacing:.08em;margin:0;">EL DORADO POOL RESCUE</h1>
      <p style="color:#fff;font-size:12px;letter-spacing:.1em;text-transform:uppercase;margin:4px 0 0;">Service Report</p>
    </div>
    <div style="padding:20px;">
      <p>Hi ${params.customer_name},</p>
      <p>Your pool was serviced on <strong>${params.service_date || ''}</strong> (${params.visit_type || ''}).</p>
      <p>Pool condition on arrival: <strong>${params.condition || '—'}</strong></p>

      <h3 style="font-family:'Oswald',sans-serif;color:${navy};font-size:14px;letter-spacing:.05em;text-transform:uppercase;margin:20px 0 8px;">Water Readings</h3>
      <table style="border-collapse:collapse;font-size:14px;">${readingsRows}</table>

      ${chemicalsHtml}

      ${params.tasks_done ? `<h3 style="font-family:'Oswald',sans-serif;color:${navy};font-size:14px;letter-spacing:.05em;text-transform:uppercase;margin:20px 0 8px;">Tasks Completed</h3><p style="color:#333;">${params.tasks_done}</p>` : ''}

      ${params.notes ? `<h3 style="font-family:'Oswald',sans-serif;color:${navy};font-size:14px;letter-spacing:.05em;text-transform:uppercase;margin:20px 0 8px;">Tech Notes</h3><p style="color:#333;">${params.notes}</p>` : ''}

      ${photosHtml ? `<h3 style="font-family:'Oswald',sans-serif;color:${navy};font-size:14px;letter-spacing:.05em;text-transform:uppercase;margin:20px 0 8px;">Photos</h3><div>${photosHtml}</div>` : ''}

      <p style="margin-top:24px;color:#666;font-size:12px;">Thanks for choosing El Dorado Pool Rescue!</p>
    </div>
  </div>`;
}
