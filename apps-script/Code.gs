/**
 * Steelco CRM demo: Google Sheet database API.
 * Paste this into Extensions > Apps Script of the "Steelco CRM database (demo)" sheet,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * The CRM website reads everything with GET and writes with POST.
 */
var TABS = { Customers: 'id', Orders: 'order_id', Enquiries: 'enquiry_id', FollowUps: 'followup_id', FormSubmissions: 'submitted_at', Activity: 'time', Deals: 'enquiry_id' };
var TZ = 'Asia/Kolkata';
var RATE = { 'Stainless steel': 3.2, 'Nickel alloys': 32, 'Special alloys': 22, 'Welding consumables': 14, 'Valves, pipes and fittings': 4 }; // ₹ lakh per MT, rough estimate

function doGet(e) {
  if (!validToken(e && e.parameter && e.parameter.tk)) return json({ ok: false, error: 'auth' });
  var out = { ok: true, updated: new Date().toISOString() };
  ['Customers', 'Orders', 'Enquiries', 'FollowUps', 'FormSubmissions'].forEach(function (n) { out[n] = readTab(n); });
  out.Deals = SpreadsheetApp.getActive().getSheetByName('Deals') ? readTab('Deals') : [];
  return json(out);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var b = JSON.parse((e.postData && e.postData.contents) || '{}');
    var res = { ok: true };
    var open = { form: 1, login: 1 }; // the customer form and sign-in work without a session
    if (!open[b.action] && !validToken(b.tk)) return json({ ok: false, error: 'auth' });
    switch (b.action) {
      case 'login': res.user = login(b.email, b.password, b.remember); break;
      case 'logout': dropToken(b.tk); break;
      case 'addCustomer': res.id = addCustomer(b.customer || {}, b.orders || []); break;
      case 'addCustomers': res.ids = (b.list || []).slice(0, 500).map(function (x) { return addCustomer(x.customer || {}, x.orders || []); }); break;
      case 'addEnquiry': res.id = addEnquiry(b.enquiry || {}); break;
      case 'addFollowup': res.id = addFollowup(b.followup || {}); break;
      case 'update': updateRow(b.sheet, b.id, b.patch || {}); break;
      case 'form': res.result = handleForm(b.form || {}); break;
      case 'sendMail': sendMail(b); break;
      case 'saveDeal': saveDeal(b.deal || {}); break;
      case 'log': break;
      default: throw new Error('Unknown action');
    }
    if (b.log) logEvent(b.log);
    return json(res);
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- sign-in ----------
 * Accounts live in the "Users" tab: email | password | name | role | active.
 * Only rows with role "Admin" and active "Yes" can sign in.
 * The Users tab is never returned by doGet.
 */
var SESSION_HOURS = 12, REMEMBER_DAYS = 7;

function usersTab() {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName('Users');
  if (!s) {
    s = ss.insertSheet('Users');
    s.getRange(1, 1, 1, 6).setValues([['email', 'password', 'name', 'role', 'active', 'last_login']]).setFontWeight('bold');
  }
  return s;
}

function login(email, password, remember) {
  var em = clean(email, 100).toLowerCase(), pw = String(password || '');
  var s = usersTab(), v = s.getDataRange().getValues(), h = v[0].map(function (x) { return String(x).trim().toLowerCase(); });
  var c = function (k) { return h.indexOf(k); };
  for (var r = 1; r < v.length; r++) {
    var row = v[r];
    if (String(row[c('email')]).trim().toLowerCase() !== em || !em) continue;
    if (String(row[c('password')]) !== pw || !pw) break;
    if (String(row[c('role')]).trim().toLowerCase() !== 'admin') throw new Error('Only admin accounts can open the CRM');
    if (['yes', 'true', 'active', 'y'].indexOf(String(row[c('active')]).trim().toLowerCase()) < 0) throw new Error('This account is switched off');
    if (c('last_login') >= 0) s.getRange(r + 1, c('last_login') + 1).setValue(nowStr());
    var name = clean(row[c('name')], 60) || em.split('@')[0];
    var tk = Utilities.getUuid(), exp = Date.now() + (remember ? REMEMBER_DAYS * 864e5 : SESSION_HOURS * 36e5);
    var props = PropertiesService.getScriptProperties();
    var all = props.getProperties(), now = Date.now();
    Object.keys(all).forEach(function (k) { if (k.indexOf('tk_') === 0) { try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (x) { props.deleteProperty(k); } } });
    props.setProperty('tk_' + tk, JSON.stringify({ em: em, exp: exp }));
    logEvent('Signed in: ' + em);
    var ini = name.split(/\s+/).map(function (w) { return w.charAt(0); }).join('').slice(0, 2).toUpperCase();
    return { email: em, name: name, role: 'Admin', ini: ini, token: tk, exp: exp };
  }
  Utilities.sleep(800); // slow down guessing
  throw new Error('Email or password is incorrect');
}

function validToken(tk) {
  if (!tk || !/^[0-9a-f-]{36}$/i.test(String(tk))) return false;
  var raw = PropertiesService.getScriptProperties().getProperty('tk_' + tk);
  if (!raw) return false;
  try { return JSON.parse(raw).exp > Date.now(); } catch (x) { return false; }
}

function dropToken(tk) { if (tk) PropertiesService.getScriptProperties().deleteProperty('tk_' + tk); }

/* ---------- helpers ---------- */
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function tab(n) { if (!TABS[n]) throw new Error('Unknown tab ' + n); return SpreadsheetApp.getActive().getSheetByName(n); }
function headers(s) { return s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String); }
function clean(v, max) { v = v == null ? '' : String(v).trim(); return v.slice(0, max || 300); }
function today(off) { var d = new Date(); d.setDate(d.getDate() + (off || 0)); return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function nowStr() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }

function readTab(n) {
  var s = tab(n), v = s.getDataRange().getValues(), h = v.shift().map(String);
  var timeTab = n === 'FormSubmissions' || n === 'Activity';
  var timeCols = { updated_at: 1 };
  return v.filter(function (r) { return String(r[0]) !== ''; }).map(function (r) {
    var o = {};
    h.forEach(function (k, i) { var x = r[i]; if (x instanceof Date) x = Utilities.formatDate(x, TZ, timeTab || timeCols[k] ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd'); o[k] = x; });
    return o;
  });
}

function lastDataRow(s) {
  var n = Math.max(s.getLastRow(), 1), col = s.getRange(1, 1, n, 1).getValues();
  for (var i = col.length - 1; i >= 0; i--) if (String(col[i][0]) !== '') return i + 1;
  return 1;
}

// Writes only the columns named in obj, so formula columns are left alone.
function append(n, obj) {
  var s = tab(n), h = headers(s), r = lastDataRow(s) + 1;
  h.forEach(function (k, i) {
    if (Object.prototype.hasOwnProperty.call(obj, k) && obj[k] !== undefined && obj[k] !== null) {
      var v = obj[k];
      if (typeof v === 'string' && /^[=+\-@]/.test(v)) v = "'" + v; // stop text from being read as a formula
      s.getRange(r, i + 1).setValue(v);
    }
  });
  return r;
}

function updateRow(n, id, patch) {
  var allowed = { Enquiries: ['stage', 'next_followup', 'requirement', 'quantity', 'value_lakh'], FollowUps: ['status', 'due_date', 'note', 'remark', 'updated_at'], FormSubmissions: ['status'] }[n];
  if (!allowed) throw new Error('This tab cannot be updated');
  var s = tab(n), v = s.getDataRange().getValues(), h = v[0].map(String), ki = h.indexOf(TABS[n]);
  for (var r = 1; r < v.length; r++) {
    if (String(v[r][ki]) === String(id)) {
      Object.keys(patch).forEach(function (k) { var ci = h.indexOf(k); if (ci >= 0 && allowed.indexOf(k) >= 0) s.getRange(r + 1, ci + 1).setValue(typeof patch[k] === 'number' ? patch[k] : clean(patch[k], 500)); });
      return;
    }
  }
  throw new Error('Row not found');
}

function nextNum(n, key) {
  var m = 0;
  readTab(n).forEach(function (r) { var x = parseInt(String(r[key]).replace(/\D/g, ''), 10) || 0; if (x > m) m = x; });
  return m + 1;
}

function findCustomer(company) {
  var c = clean(company).toLowerCase();
  return readTab('Customers').filter(function (r) { return String(r.company).toLowerCase() === c; })[0];
}

function logEvent(t) { append('Activity', { time: nowStr(), event: clean(t, 300) }); }

/* ---------- actions ---------- */
function addCustomer(c, orders) {
  if (!clean(c.company)) throw new Error('Company is required');
  var ex = findCustomer(c.company), id = ex ? ex.id : nextNum('Customers', 'id');
  if (!ex) append('Customers', { id: id, company: clean(c.company, 100), contact: clean(c.contact, 60), phone: clean(c.phone, 20), email: clean(c.email, 100), city: clean(c.city, 60), country: clean(c.country, 40), industry: clean(c.industry, 60) || 'Not set', owner: clean(c.owner, 30) || 'Rohan', created_on: today() });
  var n = nextNum('Orders', 'order_id');
  (orders || []).slice(0, 200).forEach(function (o) {
    append('Orders', { order_id: 'ORD-' + (n++), customer_id: id, company: clean(c.company, 100), order_date: clean(o.order_date, 10) || today(), product: clean(o.product, 120), value_lakh: Number(o.value_lakh) || 0 });
  });
  return id;
}

function addEnquiry(e) {
  var id = 'RFQ-' + nextNum('Enquiries', 'enquiry_id');
  append('Enquiries', { enquiry_id: id, customer_id: e.customer_id, company: clean(e.company, 100), requirement: clean(e.requirement, 500), quantity: clean(e.quantity, 100), value_lakh: Number(e.value_lakh) || 0, stage: e.stage || 'New RFQ', source: clean(e.source, 40) || 'CRM', created_on: today(), next_followup: e.next_followup || today() });
  return id;
}

function addFollowup(f) {
  var id = nextNum('FollowUps', 'followup_id');
  append('FollowUps', { followup_id: id, customer_id: f.customer_id, company: clean(f.company, 100), enquiry_id: clean(f.enquiry_id, 20), channel: clean(f.channel, 20) || 'Call', due_date: f.due_date || today(), note: clean(f.note, 500), status: 'Open', remark: clean(f.remark, 500), updated_at: f.updated_at ? clean(f.updated_at, 20) : '' });
  return id;
}

// Sends an order confirmation. Only to an email that is already saved for a customer,
// so the web app cannot be used to mail anyone else.
function sendMail(b) {
  var to = clean(b.to, 100).toLowerCase();
  var known = readTab('Customers').some(function (r) { return String(r.email).toLowerCase() === to; });
  if (!to || !known) throw new Error('Email is not a saved customer email');
  MailApp.sendEmail({ to: to, subject: clean(b.subject, 150), body: clean(b.body, 4000), name: 'Steelco Metal & Alloys (demo)' });
}

var DEAL_COLS = ['enquiry_id', 'customer_id', 'company', 'material', 'quantity', 'rate', 'deal_value_lakh', 'delivery', 'payment_terms', 'payment_mode', 'received_lakh', 'payment_status', 'due_date', 'invoice_no', 'closed_on', 'note', 'last_payment', 'order_stage', 'dispatch_date', 'eway_bill', 'weighment_slip', 'net_weight', 'vehicle_no'];
var DEAL_NUM = { customer_id: 1, deal_value_lakh: 1, received_lakh: 1 };

function dealsTab() {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName('Deals');
  if (!s) {
    s = ss.insertSheet('Deals');
    var h = DEAL_COLS.slice(0, 11).concat(['balance_lakh'], DEAL_COLS.slice(11));
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    s.getRange(1, 12).setFormula('={"balance_lakh";ARRAYFORMULA(IF(A2:A="","",ROUND(G2:G-K2:K,2)))}');
    s.setFrozenRows(1);
  }
  return s;
}

// Adds a deal, or updates the one with the same enquiry_id.
function saveDeal(d) {
  var id = clean(d.enquiry_id, 20);
  if (!id) throw new Error('enquiry_id is required');
  var s = dealsTab(), v = s.getDataRange().getValues(), h = v[0].map(String), row = 0;
  for (var r = 1; r < v.length; r++) if (String(v[r][0]) === id) { row = r + 1; break; }
  if (!row) row = lastDataRow(s) + 1;
  DEAL_COLS.forEach(function (k) {
    if (!Object.prototype.hasOwnProperty.call(d, k)) return;
    var ci = h.indexOf(k);
    if (ci < 0) { ci = h.length; h.push(k); s.getRange(1, ci + 1).setValue(k).setFontWeight('bold'); }
    var x = DEAL_NUM[k] ? (Number(d[k]) || 0) : clean(d[k], 500);
    if (typeof x === 'string' && /^[=+\-@]/.test(x)) x = "'" + x;
    s.getRange(row, ci + 1).setValue(x);
  });
}

function handleForm(f) {
  var name = clean(f.name, 60), company = clean(f.company, 100);
  if (!name || !company) throw new Error('Name and company are required');
  var items = (f.items || []).slice(0, 20).map(function (i) { return { cat: clean(i.cat, 40), g: clean(i.g, 40), f: clean(i.f, 30), s: clean(i.s, 120), q: Math.max(0, Number(i.q) || 0), u: clean(i.u, 10) }; });
  var certs = (f.certs || []).slice(0, 10).map(function (x) { return clean(x, 40); });
  var products = items.map(function (i) { return i.g + ' ' + i.f.toLowerCase() + (i.s ? ' ' + i.s : '') + ': ' + i.q + ' ' + i.u; }).join('; ');
  append('FormSubmissions', { submitted_at: nowStr(), name: name, company: company, phone: clean(f.phone, 20), email: clean(f.email, 100), delivery_to: clean(f.city, 80), needed_by: clean(f.when, 40), certificates: certs.join(', '), products: products, notes: clean(f.notes, 500), items_json: JSON.stringify(items), status: 'New' });

  var cid = addCustomer({ company: company, contact: name, phone: f.phone, email: f.email, city: f.city }, []);
  var kg = function (q, u) { return u === 'MT' ? q * 1000 : u === 'kg' ? q : u === 'metres' ? q * 12 : q * 25; };
  var value = Math.round(items.reduce(function (a, i) { return a + kg(i.q, i.u) / 1000 * (RATE[i.cat] || 5); }, 0) * 10) / 10;
  var requirement = items.map(function (i) { return i.g + ' ' + i.f.toLowerCase() + (i.s ? ' ' + i.s : ''); }).join(' + ') + (certs.length ? ', ' + certs.join(', ') : '');
  var qty = items.map(function (i) { return i.q + ' ' + i.u; }).join(' + ');

  // Fill an enquiry that only had the customer's name, otherwise open a new one.
  var pending = readTab('Enquiries').filter(function (r) { return String(r.customer_id) === String(cid) && !String(r.requirement); })[0];
  var eid;
  if (pending) { eid = pending.enquiry_id; updateRow('Enquiries', eid, { requirement: requirement, quantity: qty, value_lakh: value, next_followup: today() }); }
  else eid = addEnquiry({ customer_id: cid, company: company, requirement: requirement, quantity: qty, value_lakh: value, source: 'WhatsApp form' });
  addFollowup({ customer_id: cid, company: company, enquiry_id: eid, channel: 'Email', due_date: today(), note: 'Send quotation for ' + requirement });
  logEvent(company + ' submitted the requirement form: ' + eid);
  return { customer_id: cid, enquiry_id: eid };
}
