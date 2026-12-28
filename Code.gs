/**
 * EMUM CAPITAL SDN BHD (EMC) – Sales Visit Tracker
 * This is the data part. The app screen is on GitHub (index.html).
 * Paste into Extensions > Apps Script of an EMPTY Google Sheet, run "setup" once, then deploy as a Web app.
 */
const CFG = {
  COMPANY: 'EMUM CAPITAL SDN BHD',
  SHORT: 'EMC',
  TZ: 'Asia/Kuala_Lumpur',
  REMINDER_HOUR: 7,
  MAX_PHOTOS: 5,
  FAR_METERS: 1000,
  LEAVE_TYPES: ['MC', 'Annual leave', 'Off day', 'Emergency leave', 'Public holiday']
};
const S = { VISITS: 'Visits', CUSTOMERS: 'Customers', STAFF: 'Salespeople', SETTINGS: 'Settings', SUMMARY: 'Summary', LEAVE: 'Leave', CHECKINS: 'Check-ins', LIST: 'Customer list' };
const VISIT_HEADERS = ['Visit ID', 'Date & time', 'Salesperson', 'Customer', 'Contact person', 'Contact number', 'Purpose', 'Visit remarks', 'Latitude', 'Longitude',
  'GPS accuracy (m)', 'Typed location', 'Map', 'Photos', 'Revisit in (days)', 'Revisit due', 'Revisit status', 'Check-in time', 'Duration (min)', 'GPS check', 'Check-out time', 'Check-out note'];
const VC = { ID: 1, AT: 2, BY: 3, CUST: 4, CONTACT: 5, PHONE: 6, PURPOSE: 7, NOTES: 8, LAT: 9, LNG: 10, ACC: 11, LOC: 12, MAP: 13, PHOTO: 14, DAYS: 15, DUE: 16, STATUS: 17,
  CHECKIN: 18, DUR: 19, GPSCHK: 20, CHECKOUT: 21, CONOTE: 22 };
const CUSTOMER_HEADERS = ['Customer', 'Last contact person', 'Last contact number', 'Last visit', 'Last salesperson', 'Total visits', 'First added', 'Added by'];
const LIST_HEADERS = ['Customer', 'Salesperson', 'Contact person', 'Contact number'];
const STAFF_HEADERS = ['Name', 'PIN', 'Email (for reminders)', 'Role (Sales / Manager)', 'Active (Y/N)'];
const LEAVE_HEADERS = ['Date', 'Salesperson', 'Type', 'Remarks', 'Updated'];
const CHECKIN_HEADERS = ['Visit ID', 'Salesperson', 'Check-in time', 'Latitude', 'Longitude', 'Typed location', 'Status', 'Updated'];

/* ============================== SETUP (run once; safe to run again) ============================== */

function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(CFG.TZ);
  const make = (name, headers, textCols) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#152B45').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    (textCols || []).forEach(c => sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat('@'));
    return sh;
  };
  make(S.VISITS, VISIT_HEADERS, [VC.PHONE]);
  make(S.CUSTOMERS, CUSTOMER_HEADERS, [3]);
  make(S.LIST, LIST_HEADERS, [4]);
  const st = make(S.STAFF, STAFF_HEADERS, [2]);
  make(S.LEAVE, LEAVE_HEADERS, [1]);
  make(S.CHECKINS, CHECKIN_HEADERS);
  const myEmail = Session.getEffectiveUser().getEmail();
  if (st.getLastRow() < 2) {
    const pin = String(Math.floor(100000 + Math.random() * 900000));
    writeRow_(st, 2, ['Manager', pin, myEmail, 'Manager', 'Y']);
    Logger.log('First sign-in: name "Manager", PIN ' + pin + ' (also in the Salespeople tab).');
  }
  const se = make(S.SETTINGS, ['Setting', 'Value', 'Notes']);
  const have = se.getLastRow() > 1 ? se.getRange(2, 1, se.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  [
    ['Logo URL', '', 'Optional. Leave blank to use the built-in EMC logo. To change it, paste a Google Drive share link of the new logo.'],
    ['Manager summary email', myEmail, "Gets a daily summary of yesterday's visits and overdue revisits."],
    ['Daily visit target', '5', 'Number of customer visits each salesperson should make per day (shown as a ring on Home).'],
    ['App start date', ymd_(new Date()), 'Date the team started using the app (yyyy-mm-dd). Days before it are not counted in targets or reports.'],
    ['Rest day', 'Sunday', 'Weekly rest day, not counted in targets. For two days, write: Saturday, Sunday']
  ].forEach(r => {
    if (have.indexOf(r[0]) >= 0) return;
    const n = se.getLastRow() + 1;
    se.getRange(n, 2).setNumberFormat('@');
    se.getRange(n, 1, 1, 3).setValues([r]);
  });

  const sm = ss.getSheetByName(S.SUMMARY) || ss.insertSheet(S.SUMMARY);
  sm.clear();
  sm.getRange('A1').setValue('Visits this month by salesperson').setFontWeight('bold').setFontSize(13);
  sm.getRange('A2').setFormula('=IFERROR(QUERY(Visits!A:Q,"select C, count(A) where B >= date \'"&TEXT(EOMONTH(TODAY(),-1)+1,"yyyy-mm-dd")&"\' group by C order by count(A) desc label C \'Salesperson\', count(A) \'Visits\'",1),"No visits yet")');
  sm.getRange('D1').setValue('Open revisits overdue').setFontWeight('bold').setFontSize(13);
  sm.getRange('D2').setFormula('=IFERROR(QUERY(Visits!A:Q,"select C, D, E, F, P where Q = \'Open\' and P < date \'"&TEXT(TODAY(),"yyyy-mm-dd")&"\' order by P label C \'Salesperson\', D \'Customer\', E \'Contact\', F \'Number\', P \'Due\'",1),"None overdue")');

  const def = ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  photoFolder_();
  reportFolder_();

  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendDailyEmails').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendDailyEmails').timeBased().everyDays(1).atHour(CFG.REMINDER_HOUR).inTimezone(CFG.TZ).create();
  Logger.log('Setup complete.');
}

/** Adds the "EMC Sales" menu when the Google Sheet is opened. (Running it from the editor does nothing.) */
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('EMC Sales').addItem('Run setup', 'setup').addItem('Send reminder emails now', 'sendDailyEmails').addToUi();
  } catch (e) { Logger.log('To set up, choose "setup" in the dropdown and click Run.'); }
}

/* ============================== WEB API (called by the GitHub page) ============================== */

/** Opening the /exec link in a browser shows this, so you can check that the deployment works. */
function doGet() {
  return ContentService.createTextOutput('EMC Sales Visits server is running. Open the app from your GitHub link.');
}

/** The page sends {fn, args}. Only the functions listed in API can be called. */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const API = { getLoginInfo, login, refresh, saveVisit, startCheckin, cancelCheckin, snoozeReminder, closeReminder, setLeave,
      getCustomerHistory, mergeCustomers, getReport, exportReport, emailReport, getStaff, saveStaff, getDashboard };
    if (!Object.prototype.hasOwnProperty.call(API, req.fn)) throw new Error('Unknown request.');
    out = { ok: true, result: API[req.fn].apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function getLoginInfo() { return { staff: staff_().filter(s => s.active).map(s => s.name), logo: logoUrl_(), company: CFG.COMPANY }; }
function login(name, pin) { return bootstrap_(auth_(name, pin)); }
function refresh(name, pin) { return bootstrap_(auth_(name, pin)); }

/** Checks name + PIN. After 5 wrong PINs that name is locked for 15 minutes. */
function auth_(name, pin) {
  const nm = clean_(name), cache = CacheService.getScriptCache();
  const key = 'fail_' + Utilities.base64EncodeWebSafe(nm.toLowerCase(), Utilities.Charset.UTF_8).slice(0, 200);
  const fails = Number(cache.get(key)) || 0;
  if (fails >= 5) throw new Error('Too many wrong PINs. Please try again in 15 minutes.');
  const u = staff_().find(s => s.name === nm);
  if (!u || !u.active || !u.pin || u.pin !== clean_(pin)) {
    cache.put(key, String(fails + 1), 900);
    throw new Error('Incorrect PIN. Please try again.');
  }
  if (fails) cache.remove(key);
  return u;
}

/** Everything the app needs after sign-in. */
function bootstrap_(u) {
  const all = visits_(), now = new Date(), today = ymd_(now), mine = all.filter(v => v.by === u.name);
  const myL = leave_().filter(l => l.by === u.name).sort((a, b) => a.ymd < b.ymd ? -1 : 1);
  const lvOf = ds => (myL.find(l => l.ymd === ds) || {}).type || '';
  const start = startYmd_(), rest = restDays_(), sun = addDays_(today, -dow_(today)), week = [];
  for (let i = 0; i < 7; i++) {
    const ds = addDays_(sun, i);
    week.push({ d: ds, day: +ds.slice(8), dow: i, n: mine.filter(v => v.ymd === ds).length, rest: rest.indexOf(i) >= 0, pre: ds < start, leave: lvOf(ds), future: ds > today });
  }
  const soon = addDays_(today, 3);
  return {
    me: { name: u.name, role: u.role, email: u.email }, logo: logoUrl_(), target: target_(), startYmd: start, restDays: rest,
    week: week, leaveTypes: CFG.LEAVE_TYPES, leaveToday: lvOf(today),
    myLeaves: myL.map(l => ({ ymd: l.ymd, type: l.type, remarks: l.remarks })),
    today: mine.filter(v => v.ymd === today),
    weekCount: week.reduce((a, x) => a + x.n, 0),
    monthCount: mine.filter(v => v.ymd.slice(0, 7) === today.slice(0, 7)).length,
    due: mine.filter(v => v.status === 'Open' && v.dueYmd && v.dueYmd <= soon).sort((a, b) => a.dueYmd < b.dueYmd ? -1 : 1)
      .map(v => Object.assign({}, v, { overdueDays: diffDays_(v.dueYmd, today) })),
    customers: myCustomers_(u, all),
    history: mine.slice(0, 50)
  };
}

/** Customers a person may see: salespeople see the customers assigned to them in "Customer list" plus those they visited; managers see all. */
function myCustomers_(u, all) {
  const strip = s => s.replace(/^(No revisit|Closed)\s*[–-]\s*/, ''), nr = v => v && /^(No revisit|Closed)/.test(v.status) ? strip(v.status) : '';
  const isMgr = u.role === 'Manager', out = {}, latest = {};
  if (isMgr) {
    all.forEach(v => { const k = norm_(v.customer); if (!latest[k]) latest[k] = v; });
    customers_().forEach(c => { const k = norm_(c.name); out[k] = Object.assign({}, c, { noRevisit: nr(latest[k]) }); });
  } else {
    all.forEach(v => { // newest first
      if (v.by !== u.name) return;
      const k = norm_(v.customer);
      if (!out[k]) out[k] = { name: v.customer, contact: v.contact, phone: v.phone, last: fmt_(v.at, 'd MMM yyyy'), lastBy: u.name, visits: 0, addedYmd: v.ymd, addedBy: u.name, noRevisit: nr(v) };
      out[k].visits++; out[k].addedYmd = v.ymd;
    });
  }
  list_().forEach(c => { // assigned, not visited yet
    const k = norm_(c.name);
    if (out[k] || (!isMgr && norm_(c.by) !== norm_(u.name))) return;
    out[k] = { name: c.name, contact: c.contact, phone: c.phone, last: '–', lastBy: c.by, visits: 0, addedYmd: '', addedBy: '', noRevisit: '' };
  });
  return Object.keys(out).map(k => out[k]).sort((a, b) => a.name < b.name ? -1 : 1);
}
/** Customers given to salespeople in advance (tab "Customer list"). */
function list_() {
  const sh = sh_(S.LIST); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().map((r, i) => ({ row: i + 2, name: clean_(r[0]).toUpperCase().replace(/\s+/g, ' '), by: clean_(r[1]), contact: clean_(r[2]), phone: listPhone_(r[3]) })).filter(c => c.name);
}
/** "+60 12-345 6789 / 03-1234567" becomes "0123456789" (first number only). */
function listPhone_(v) {
  const d = fixPhone_(String(v == null ? '' : v).split(/[\/,;]/)[0].replace(/\D/g, '').replace(/^60/, '0'));
  return /^0\d{8,10}$/.test(d) ? d : '';
}
/** A customer already in "Customer list" is not counted as a new customer on its first visit. */
function newOnly_(arr) { const known = {}; list_().forEach(c => known[norm_(c.name)] = 1); return arr.filter(c => !known[norm_(c.name)]); }

/* ============================== VISITS ============================== */

/** Salesperson tapped Check in: record it straight away so the manager can see open check-ins. */
function startCheckin(name, pin, o) {
  const u = auth_(name, pin); o = o || {};
  const id = String(o.id || '');
  if (!/^V[\w-]{6,40}$/.test(id)) throw new Error('Invalid check-in.');
  const at = Number(o.at) && Math.abs(Date.now() - Number(o.at)) < 12 * 3600e3 ? new Date(Number(o.at)) : new Date();
  return locked_(() => {
    // The visit may already be submitted if this message arrived late
    const vs = sh_(S.VISITS);
    const done = vs.getLastRow() > 1 && vs.getRange(2, 1, vs.getLastRow() - 1, 1).getValues().some(r => String(r[0]) === id);
    const sh = sh_(S.CHECKINS), rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
    const i = rows.findIndex(r => String(r[0]) === id);
    if (i >= 0 && String(rows[i][1]) !== u.name) throw new Error('Invalid check-in.');
    writeRow_(sh, i >= 0 ? i + 2 : sh.getLastRow() + 1, [id, safe_(u.name), at, num_(o.lat), num_(o.lng), safe_(clean_(o.locText)), done ? 'Submitted' : 'Open', new Date()]);
    return true;
  });
}

/** Salesperson discarded an unfinished visit. */
function cancelCheckin(name, pin, id) {
  const u = auth_(name, pin);
  markCheckin_(String(id || ''), 'Discarded', u.name);
  return true;
}

/** p = {name,pin,customer,contact,phone,purpose,notes,lat,lng,acc,locText,revisitDays,noRevisit,photos:[dataURL],clientId,clientTime,checkInAt,checkOutAt} */
function saveVisit(p) {
  const u = auth_(p.name, p.pin);
  const cust = clean_(p.customer).toUpperCase().replace(/\s+/g, ' ').slice(0, 150), contact = properCase_(clean_(p.contact)).slice(0, 100);
  const phone = clean_(p.phone).replace(/\D/g, ''), notes = clean_(p.notes), purpose = clean_(p.purpose).slice(0, 200), loc = clean_(p.locText);
  if (!cust || !contact || !phone || !notes || !purpose) throw new Error('Please complete all required fields.');
  if (!/^0\d{8,10}$/.test(phone)) throw new Error('Invalid contact number.');
  const hasGps = num_(p.lat) !== '' && num_(p.lng) !== '';
  if (!hasGps && !loc) throw new Error('Please check in your location.');
  const photos = (p.photos || []).slice(0, CFG.MAX_PHOTOS).map(x => String(x).match(/^data:(image\/[a-z]+);base64,(.+)$/)).filter(Boolean);
  if (!photos.length) throw new Error('Please take at least one site photo.');
  const noRev = clean_(p.noRevisit).slice(0, 200);
  if (!p.revisitDays && !noRev) throw new Error('Please choose when to revisit, or No revisit with a reason.');
  const days = noRev ? 0 : Math.max(1, Math.min(365, parseInt(p.revisitDays, 10) || 7));

  locked_(() => {
    const ct = Number(p.clientTime), real = Date.now();
    const now = ct && ct <= real + 60e3 && ct > real - 7 * 864e5 ? new Date(ct) : new Date(); // sent later from the phone when there was no signal
    const stamp = fmt_(now, 'yyyy-MM-dd HHmm');
    const id = /^V[\w-]{6,40}$/.test(String(p.clientId || '')) ? String(p.clientId) : 'V' + fmt_(now, 'yyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
    const sh = sh_(S.VISITS), last = sh.getLastRow(), rows = last > 1 ? sh.getRange(2, 1, last - 1, VC.STATUS).getValues() : [];
    if (rows.some(r => String(r[0]) === id)) return; // already saved (resent after a weak signal)

    const ci = Number(p.checkInAt), co = Number(p.checkOutAt);
    const checkIn = ci && ci <= now.getTime() + 60e3 && ci > now.getTime() - 48 * 3600e3 ? new Date(ci) : null;
    const manualOut = !!(checkIn && co && co >= checkIn.getTime() && co <= now.getTime() + 60e3);
    const checkOut = manualOut ? new Date(co) : now;
    const dur = checkIn ? Math.max(0, Math.round((checkOut.getTime() - checkIn.getTime()) / 60000)) : '';

    // GPS check: compare with the usual place of this customer
    const pts = rows.filter(r => norm_(r[VC.CUST - 1]) === norm_(cust) && r[VC.LAT - 1] !== '' && r[VC.LNG - 1] !== '').map(r => [Number(r[VC.LAT - 1]), Number(r[VC.LNG - 1])]).slice(-5);
    let chk = 'No GPS (typed address)';
    if (hasGps && !pts.length) chk = 'First GPS visit';
    else if (hasGps) {
      const d = distM_(Number(p.lat), Number(p.lng), median_(pts.map(x => x[0])), median_(pts.map(x => x[1])));
      chk = d <= CFG.FAR_METERS ? 'OK · ' + Math.round(d) + ' m' : 'Far · ' + (d / 1000).toFixed(1) + ' km from usual';
    }

    // Photos: one Drive folder per visit
    const safeName = cust.replace(/[\\/:*?"<>|]/g, '');
    const folder = photoFolder_().createFolder(stamp + ' ' + safeName + ' (' + u.name + ')');
    photos.forEach((m, i) => folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], stamp + ' ' + safeName + ' ' + (i + 1) + '.jpg')));

    writeRow_(sh, last + 1, [id, now, safe_(u.name), safe_(cust), safe_(contact), phone, safe_(purpose), safe_(notes),
      num_(p.lat), num_(p.lng), hasGps ? Math.round(Number(p.acc) || 0) : '', safe_(loc),
      hasGps ? '=HYPERLINK("https://www.google.com/maps?q=' + Number(p.lat) + ',' + Number(p.lng) + '","Open map")' : '',
      '=HYPERLINK("' + folder.getUrl() + '","View ' + photos.length + ' photo' + (photos.length > 1 ? 's' : '') + '")',
      noRev ? 'No revisit' : days, noRev ? '' : kl_(addDays_(ymd_(now), days)), noRev ? 'No revisit – ' + noRev : 'Open',
      checkIn || '', dur, chk, checkOut, manualOut ? 'Entered by salesperson (submitted late)' : 'Auto (time of submit)'], [VC.PHONE]);

    // Close this salesperson's earlier reminders for the same customer
    rows.forEach((r, i) => {
      if (norm_(r[VC.CUST - 1]) === norm_(cust) && String(r[VC.BY - 1]) === u.name && r[VC.STATUS - 1] === 'Open') sh.getRange(i + 2, VC.STATUS).setValue('Done');
    });
    upsertCustomer_(cust, contact, phone, now, u.name);
    markCheckin_(id, 'Submitted', u.name);
  });
  return bootstrap_(u);
}

function upsertCustomer_(cust, contact, phone, at, by) {
  const sh = sh_(S.CUSTOMERS), last = sh.getLastRow(), rows = last > 1 ? sh.getRange(2, 1, last - 1, 8).getValues() : [];
  const i = rows.findIndex(r => norm_(r[0]) === norm_(cust));
  if (i < 0) return writeRow_(sh, last + 1, [safe_(cust), safe_(contact), phone, at, safe_(by), 1, at, safe_(by)], [3]);
  const r = rows[i], newer = !(r[3] instanceof Date) || at >= r[3];
  writeRow_(sh, i + 2, [safe_(r[0]), newer ? safe_(contact) : safe_(r[1]), newer ? phone : fixPhone_(r[2]), newer ? at : r[3], safe_(newer ? by : r[4]), (Number(r[5]) || 0) + 1, r[6] || at, safe_(r[7] || by)], [3]);
}

function markCheckin_(id, status, by) {
  const sh = sh_(S.CHECKINS); if (!sh || sh.getLastRow() < 2 || !id) return;
  const i = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().findIndex(r => String(r[0]) === id && String(r[1]) === by);
  if (i >= 0) sh.getRange(i + 2, 7, 1, 2).setValues([[status, new Date()]]);
}

function openCheckins_() {
  const sh = sh_(S.CHECKINS); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().filter(r => r[6] === 'Open' && r[2] instanceof Date)
    .map(r => ({ id: String(r[0]), by: String(r[1]), at: r[2].getTime(), ymd: ymd_(r[2]), mins: Math.max(0, Math.round((Date.now() - r[2].getTime()) / 60000)),
      lat: r[3] === '' ? null : Number(r[3]), lng: r[4] === '' ? null : Number(r[4]), locText: String(r[5] || '') }))
    .sort((a, b) => b.at - a.at);
}

/* ============================== REMINDERS & LEAVE ============================== */

function reminderRow_(u, id) {
  const sh = sh_(S.VISITS), last = sh.getLastRow(), rows = last > 1 ? sh.getRange(2, 1, last - 1, VC.STATUS).getValues() : [];
  const i = rows.findIndex(r => String(r[0]) === String(id));
  if (i < 0) throw new Error('Reminder not found.');
  if (u.role !== 'Manager' && String(rows[i][VC.BY - 1]) !== u.name) throw new Error('You can only change your own reminders.');
  if (rows[i][VC.STATUS - 1] !== 'Open') throw new Error('This reminder is already closed.');
  return i + 2;
}
function snoozeReminder(name, pin, id, days) {
  const u = auth_(name, pin), n = parseInt(days, 10);
  if (!(n >= 1 && n <= 365)) throw new Error('Choose a date between tomorrow and 1 year from now.');
  locked_(() => sh_(S.VISITS).getRange(reminderRow_(u, id), VC.DUE).setValue(kl_(addDays_(ymd_(new Date()), n))));
  return bootstrap_(u);
}
function closeReminder(name, pin, id, why) {
  const u = auth_(name, pin), w = clean_(why).slice(0, 200);
  if (!w) throw new Error('Choose a reason.');
  locked_(() => sh_(S.VISITS).getRange(reminderRow_(u, id), VC.STATUS).setValue('Closed – ' + w));
  return bootstrap_(u);
}

/** Mark (or clear with type '') a leave / off day for the signed-in person. */
function setLeave(name, pin, ymd, type, remarks) {
  const u = auth_(name, pin);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(ymd))) throw new Error('Invalid date.');
  if (type && CFG.LEAVE_TYPES.indexOf(type) < 0) throw new Error('Invalid leave type.');
  locked_(() => {
    const sh = sh_(S.LEAVE), i = leave_().findIndex(l => l.ymd === ymd && l.by === u.name);
    if (!type) { if (i >= 0) sh.deleteRow(i + 2); return; }
    writeRow_(sh, i >= 0 ? i + 2 : sh.getLastRow() + 1, [ymd, safe_(u.name), type, safe_(clean_(remarks).slice(0, 200)), new Date()], [1]);
  });
  return bootstrap_(u);
}

/* ============================== CUSTOMERS ============================== */

function getCustomerHistory(name, pin, customer) {
  const u = auth_(name, pin), key = norm_(customer), all = visits_();
  const vs = all.filter(v => norm_(v.customer) === key && (u.role === 'Manager' || v.by === u.name));
  const c = myCustomers_(u, all).find(x => norm_(x.name) === key) || null;
  return { customer: c ? c.name : clean_(customer), info: c, visits: vs.slice(0, 100), total: vs.length };
}

/** Manager: merge a duplicate customer into another one. */
function mergeCustomers(name, pin, from, to) {
  const u = manager_(name, pin, 'Only managers can merge customers.'), f = norm_(from), t = norm_(to);
  if (!f || !t || f === t) throw new Error('Choose two different customers.');
  locked_(() => {
    const cs = sh_(S.CUSTOMERS), cl = cs.getLastRow(), rows = cl > 1 ? cs.getRange(2, 1, cl - 1, 8).getValues() : [];
    const fi = rows.findIndex(r => norm_(r[0]) === f), ti = rows.findIndex(r => norm_(r[0]) === t);
    const ls = sh_(S.LIST), list = list_(), inF = list.filter(c => norm_(c.name) === f), inT = list.filter(c => norm_(c.name) === t);
    if ((fi < 0 && !inF.length) || (ti < 0 && !inT.length)) throw new Error('Customer not found.');
    const toName = ti >= 0 ? String(rows[ti][0]) : inT[0].name;
    const vs = sh_(S.VISITS), vl = vs.getLastRow();
    if (vl > 1) {
      const rg = vs.getRange(2, VC.CUST, vl - 1, 1);
      rg.setValues(rg.getValues().map(r => [safe_(norm_(r[0]) === f ? toName : r[0])]));
    }
    inF.slice().reverse().forEach(c => { // from the bottom up, so row numbers stay correct
      if (inT.some(x => norm_(x.by) === norm_(c.by))) ls.deleteRow(c.row); else ls.getRange(c.row, 1).setValue(safe_(toName));
    });
    if (fi < 0) return;
    if (ti < 0) { cs.getRange(fi + 2, 1).setValue(safe_(toName)); return; }
    const a = rows[fi], b = rows[ti], ms = d => d instanceof Date ? d.getTime() : 0, src = ms(a[3]) > ms(b[3]) ? a : b;
    const first = ms(a[6]) && ms(a[6]) < (ms(b[6]) || Infinity) ? a : b;
    writeRow_(cs, ti + 2, [safe_(b[0]), safe_(src[1]), fixPhone_(src[2]), src[3], safe_(src[4]), (Number(a[5]) || 0) + (Number(b[5]) || 0), first[6], safe_(first[7])], [3]);
    cs.deleteRow(fi + 2);
  });
  return bootstrap_(u);
}

/* ============================== TEAM ============================== */

/** Manager: list the team (PINs are never sent to the app). */
function getStaff(name, pin) { manager_(name, pin, 'Only managers can manage the team.'); return staffList_(); }
function staffList_() { return staff_().map(s => ({ name: s.name, email: s.email, role: s.role, active: s.active })); }

/** Manager: add a person, or change email / role / active / PIN of an existing one. */
function saveStaff(name, pin, s) {
  const u = manager_(name, pin, 'Only managers can manage the team.'); s = s || {};
  const nm = clean_(s.name).replace(/\s+/g, ' ').slice(0, 60), newPin = clean_(s.pin), email = clean_(s.email), role = s.role === 'Manager' ? 'Manager' : 'Sales';
  if (!nm) throw new Error('Please enter a name.');
  if (/^[=+\-@']/.test(nm)) throw new Error('Invalid name.');
  if (newPin && !/^\d{4,6}$/.test(newPin)) throw new Error('PIN must be 4 to 6 digits.');
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Please enter a valid email address.');
  locked_(() => {
    const sh = sh_(S.STAFF), list = staff_(), i = list.findIndex(x => x.name.toLowerCase() === nm.toLowerCase());
    if (s.isNew) {
      if (i >= 0) throw new Error('Someone called "' + nm + '" already exists.');
      if (!newPin) throw new Error('Please set a 4 to 6 digit PIN.');
      writeRow_(sh, sh.getLastRow() + 1, [nm, newPin, email, role, 'Y'], [2]);
      return;
    }
    if (i < 0) throw new Error('Person not found.');
    if (list[i].name === u.name && (role !== 'Manager' || !s.active)) throw new Error('You cannot remove your own manager access.');
    writeRow_(sh, list[i].row, [list[i].name, newPin || list[i].pin, email, role, s.active ? 'Y' : 'N'], [2]);
  });
  return staffList_();
}

/* ============================== MANAGER DASHBOARD ============================== */

function getDashboard(name, pin, ymd) {
  manager_(name, pin, 'Only managers can open the dashboard.');
  const todayStr = ymd_(new Date()), day = /^\d{4}-\d{2}-\d{2}$/.test(String(ymd)) ? String(ymd) : todayStr, isToday = day === todayStr;
  const target = target_(), all = visits_(), dayV = all.filter(v => v.ymd === day), leaves = leave_().filter(l => l.ymd === day);
  const open = isToday ? openCheckins_().filter(c => c.ymd === day) : [];
  const names = Array.from(new Set(sales_().concat(dayV.map(v => v.by))));
  const start = startYmd_(), pre = day < start, rest = restDays_().indexOf(dow_(day)) >= 0, fmtT = ms => ms ? fmt_(ms, 'h:mm a') : '';
  const flagged = v => /^(Far|No GPS)/.test(v.gpsChk);
  const people = names.map(n => {
    const vs = dayV.filter(v => v.by === n).sort((a, b) => (a.checkInMs || a.at) - (b.checkInMs || b.at));
    const lv = leaves.find(l => l.by === n), oc = open.find(c => c.by === n), lastEver = all.find(v => v.by === n), z = vs[vs.length - 1];
    return {
      name: n, visits: vs.length, target: target, status: oc ? 'atcustomer' : lv ? 'leave' : vs.length ? 'active' : rest || pre ? 'rest' : 'none',
      leave: lv ? lv.type : '', leaveRemarks: lv ? lv.remarks : '',
      open: oc ? { since: fmtT(oc.at), mins: oc.mins, lat: oc.lat, lng: oc.lng, locText: oc.locText } : null,
      first: z ? fmtT(vs[0].checkInMs || vs[0].at) : '', last: z ? fmtT(z.checkOutMs || z.at) : '', atMin: vs.reduce((a, v) => a + (v.dur || 0), 0),
      lastVisit: z ? z.customer : '', lastEver: lastEver ? lastEver.when : '', flagged: vs.filter(flagged).length, list: vs
    };
  });
  const order = { atcustomer: 0, active: 1, none: 2, leave: 3, rest: 4 };
  people.sort((a, b) => (order[a.status] - order[b.status]) || (b.visits - a.visits) || (a.name < b.name ? -1 : 1));
  const working = people.filter(p => p.status !== 'leave' && p.status !== 'rest');
  const overdue = all.filter(v => v.status === 'Open' && v.dueYmd && v.dueYmd < todayStr).sort((a, b) => a.dueYmd < b.dueYmd ? -1 : 1);
  return {
    day: day, isToday: isToday, rest: rest, pre: pre, startYmd: start, target: target, updated: fmtT(Date.now()),
    kpi: { visits: dayV.length, teamTarget: rest || pre ? 0 : working.length * target, active: people.filter(p => p.visits > 0 || p.open).length, working: working.length,
      atCustomer: people.filter(p => p.open).length, onLeave: people.filter(p => p.status === 'leave').length, noVisit: working.filter(p => !p.visits && !p.open).length,
      flagged: dayV.filter(flagged).length, overdue: overdue.length, newCustomers: newOnly_(customers_()).filter(c => c.addedYmd === day).length },
    people: people, feed: dayV, review: dayV.filter(flagged), overdue: overdue.slice(0, 100)
  };
}

/* ============================== MONTHLY REPORT ============================== */

/** ym = 'yyyy-MM'. Managers: who = '' for the whole team, or a salesperson's name. */
function getReport(name, pin, ym, who) {
  const u = auth_(name, pin), isMgr = u.role === 'Manager', team = isMgr && !who, person = isMgr ? clean_(who) : u.name;
  const todayStr = ymd_(new Date());
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(String(ym))) ym = todayStr.slice(0, 7);
  const prevYm = addDays_(ym + '-01', -1).slice(0, 7), dailyTarget = target_(), start = startYmd_(), rest = restDays_();
  const allV = visits_(), allL = leave_(), sales = sales_(), inM = (x, m) => x.ymd.slice(0, 7) === m;
  const people = team ? Array.from(new Set(sales.concat(allV.filter(v => inM(v, ym)).map(v => v.by)))) : [person];
  const inP = v => people.indexOf(v.by) >= 0;
  const vs = allV.filter(v => inM(v, ym) && inP(v)), ls = allL.filter(l => inM(l, ym) && inP(l));
  const pvs = allV.filter(v => inM(v, prevYm) && inP(v));
  const uniq = arr => new Set(arr.map(v => norm_(v.customer))).size, pct = (a, b) => b ? Math.round(a / b * 100) : 0, avg = (a, b) => b ? Math.round(a / b * 10) / 10 : 0;
  const durAvg = arr => { const d = arr.filter(v => v.dur > 0 && v.dur < 600); return d.length ? Math.round(d.reduce((a, v) => a + v.dur, 0) / d.length) : 0; };
  const daysOf = m => { const o = []; let d = m + '-01'; while (d.slice(0, 7) === m) { o.push(d); d = addDays_(d, 1); } return o; };

  // Revisit follow-up: was the customer visited again by the same salesperson before the due date?
  const byKey = {};
  allV.slice().reverse().forEach(v => { const k = v.by + '|' + norm_(v.customer); (byKey[k] = byKey[k] || []).push(v); });
  const revisitOf = arr => {
    const r = { due: 0, onTime: 0, late: 0, overdue: 0, closed: 0, upcoming: 0 };
    arr.forEach(v => {
      if (!v.dueYmd || v.dueYmd.slice(0, 7) !== ym) return;
      r.due++;
      if (/^Closed/.test(v.status)) { r.closed++; return; }
      const nx = byKey[v.by + '|' + norm_(v.customer)].find(x => x.at > v.at);
      if (nx) { if (nx.ymd <= v.dueYmd) r.onTime++; else r.late++; } else if (v.dueYmd < todayStr) r.overdue++; else r.upcoming++;
    });
    const judged = r.onTime + r.late + r.overdue;
    r.onTimePct = judged ? pct(r.onTime, judged) : null;
    return r;
  };

  const stats = (pn, m) => {
    const mv = allV.filter(v => v.by === pn && inM(v, m)), lset = {};
    allL.filter(l => l.by === pn && inM(l, m)).forEach(l => lset[l.ymd] = 1);
    let work = 0, visited = 0, planned = 0;
    daysOf(m).forEach(ds => {
      if (ds < start || rest.indexOf(dow_(ds)) >= 0 || lset[ds]) return;
      planned++;
      if (ds > todayStr) return;
      work++;
      if (mv.some(v => v.ymd === ds)) visited++;
    });
    return { visits: mv.length, customers: uniq(mv), work: work, visited: visited, planned: planned, leave: Object.keys(lset).length, avg: avg(mv.length, work), avgMin: durAvg(mv), gps: pct(mv.filter(v => v.lat != null).length, mv.length) };
  };
  const per = people.map(pn => {
    const s = stats(pn, ym);
    return Object.assign({ name: pn }, s, { target: s.planned * dailyTarget, expected: s.work * dailyTarget, onTimePct: revisitOf(allV.filter(v => v.by === pn)).onTimePct });
  }).sort((a, b) => b.visits - a.visits);
  const prevS = people.map(pn => stats(pn, prevYm)), sum = (arr, k) => arr.reduce((a, x) => a + (x[k] || 0), 0);
  const daily = daysOf(ym).map(ds => ({ d: ds, day: +ds.slice(8), dow: dow_(ds), n: vs.filter(v => v.ymd === ds).length, rest: rest.indexOf(dow_(ds)) >= 0, future: ds > todayStr, pre: ds < start,
    leave: team ? ls.filter(l => l.ymd === ds).length : (ls.find(l => l.ymd === ds) || {}).type || '' }));
  const cnt = arr => { const o = {}; arr.forEach(k => o[k] = (o[k] || 0) + 1); return Object.keys(o).map(k => ({ name: k, n: o[k] })).sort((a, b) => b.n - a.n); };
  const work = sum(per, 'work'), pWork = sum(prevS, 'work');
  const newCust = newOnly_(team ? customers_() : myCustomers_({ name: person, role: 'Sales' }, allV)).filter(c => c.addedYmd.slice(0, 7) === ym).length;
  const latest = {};
  allV.forEach(v => { if (!team && v.by !== person) return; const k = norm_(v.customer); if (!latest[k]) latest[k] = v; });
  const notVisited = Object.keys(latest).map(k => latest[k]).filter(v => !/^(No revisit|Closed)/.test(v.status))
    .map(v => ({ name: v.customer, last: fmt_(v.at, 'd MMM yyyy'), days: diffDays_(v.ymd, todayStr), by: v.by, contact: v.contact, phone: v.phone }))
    .filter(c => c.days >= 30).sort((a, b) => b.days - a.days).slice(0, 100);

  return {
    ym: ym, who: team ? '' : person, team: team, isManager: isMgr, nDays: daily.length, dailyTarget: dailyTarget, startYmd: start, restDays: rest, staff: isMgr ? sales : [],
    totals: { visits: vs.length, customers: uniq(vs), newCustomers: newCust, work: work, visited: sum(per, 'visited'), avg: avg(vs.length, work), leave: ls.length,
      gps: pct(vs.filter(v => v.lat != null).length, vs.length), avgMin: durAvg(vs), flagged: vs.filter(v => /^(Far|No GPS)/.test(v.gpsChk)).length, target: sum(per, 'target'), expected: sum(per, 'expected') },
    prev: { ym: prevYm, visits: pvs.length, customers: uniq(pvs), visited: sum(prevS, 'visited'), work: pWork, avg: avg(pvs.length, pWork) },
    revisit: revisitOf(allV.filter(inP)), notVisited: notVisited, daily: daily, byPurpose: cnt(vs.map(v => /^Others/.test(v.purpose) ? 'Others' : v.purpose)), topCustomers: cnt(vs.map(v => v.customer)),
    people: per, leaves: ls.sort((a, b) => a.ymd < b.ymd ? -1 : 1), visits: vs
  };
}

/** Manager: build the monthly report as a Google Sheet; returns links to open it, or download as Excel / PDF. */
function exportReport(name, pin, ym, who) {
  const u = manager_(name, pin, 'Only managers can download reports.'), r = getReport(name, pin, ym, who), t = r.totals;
  const title = CFG.SHORT + ' Sales Report – ' + fmt_(kl_(r.ym + '-15'), 'MMMM yyyy') + (r.team ? ' – Team' : ' – ' + r.who);
  const ss = SpreadsheetApp.create(title);
  ss.setSpreadsheetTimeZone(CFG.TZ);
  const table = (sh, row, heads, rows) => {
    sh.getRange(row, 1, 1, heads.length).setValues([heads]).setFontWeight('bold').setBackground('#152B45').setFontColor('#FFFFFF');
    if (rows.length) sh.getRange(row + 1, 1, rows.length, heads.length).setValues(rows.map(x => x.map(c => typeof c === 'string' ? safe_(c) : c)));
  };
  const s1 = ss.getSheets()[0].setName('Summary');
  s1.getRange(1, 1).setValue(title).setFontSize(14).setFontWeight('bold');
  s1.getRange(2, 1).setValue('Generated ' + fmt_(new Date(), 'd MMM yyyy, h:mm a') + ' by ' + u.name).setFontColor('#5F6B7A');
  const facts = [['Customer visits', t.visits], ['Monthly target', t.target + ' (' + (t.target ? Math.round(t.visits / t.target * 100) : 0) + '%)'],
    ['Revisits on time', r.revisit.onTimePct == null ? '–' : r.revisit.onTimePct + '% (' + r.revisit.onTime + ' on time, ' + r.revisit.late + ' late, ' + r.revisit.overdue + ' overdue)'],
    ['Customers not visited 30+ days', r.notVisited.length], ['Customers visited', t.customers], ['New customers', t.newCustomers],
    ['Days visited / work days', t.visited + ' of ' + t.work], ['Average visits per work day', t.avg], ['Average visit duration (min)', t.avgMin || '–'],
    ['Leave days', t.leave], ['GPS verified', t.gps + '%'], ['Check-ins to review', t.flagged], ['Visits in previous month', r.prev.visits]];
  s1.getRange(4, 1, facts.length, 2).setValues(facts).setHorizontalAlignment('left');
  s1.getRange(4, 1, facts.length, 1).setFontWeight('bold');
  if (r.team) table(s1, 18, ['Salesperson', 'Visits', 'Target', '% of target', 'Avg / day', 'Revisits on time', 'GPS verified', 'Avg min / visit', 'Days visited', 'Leave'],
    r.people.map(p => [p.name, p.visits, p.target, p.target ? Math.round(p.visits / p.target * 100) + '%' : '–', p.avg, p.onTimePct == null ? '–' : p.onTimePct + '%', p.gps + '%', p.avgMin || '–', p.visited + ' of ' + p.work, p.leave]));
  s1.autoResizeColumns(1, 10);
  table(ss.insertSheet('Daily'), 1, ['Date', 'Day', 'Customer visits'], r.daily.map(d => [d.d, ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][d.dow] + (d.rest ? ' (rest)' : ''), d.future ? '' : d.n]));
  const s3 = ss.insertSheet('Visits');
  s3.getRange('H:H').setNumberFormat('@');
  table(s3, 1, ['Date', 'Check-in', 'Check-out', 'Duration (min)', 'Salesperson', 'Customer', 'Contact', 'Number', 'Purpose', 'Visit remarks', 'GPS check', 'Revisit'],
    r.visits.slice().reverse().map(v => [v.ymd, v.checkIn, v.checkOut, v.dur == null ? '' : v.dur, v.by, v.customer, v.contact, v.phone, v.purpose, v.notes, v.gpsChk, v.status === 'Open' ? 'Due ' + v.dueText : v.status]));
  s3.setColumnWidth(10, 320); s3.getRange('J:J').setWrap(true); s3.setFrozenRows(1);
  table(ss.insertSheet('Top customers'), 1, ['Customer', 'Visits'], r.topCustomers.map(c => [c.name, c.n]));
  if (r.leaves.length) table(ss.insertSheet('MC & leave'), 1, ['Date', 'Salesperson', 'Type', 'Remarks'], r.leaves.map(l => [l.ymd, l.by, l.type, l.remarks]));
  if (r.notVisited.length) {
    const s6 = ss.insertSheet('Not visited 30+ days');
    s6.getRange('F:F').setNumberFormat('@');
    table(s6, 1, ['Customer', 'Last visit', 'Days ago', 'Last salesperson', 'Contact', 'Number'], r.notVisited.map(c => [c.name, c.last, c.days, c.by, c.contact, c.phone]));
    s6.autoResizeColumns(1, 6);
  }
  SpreadsheetApp.flush();
  const file = DriveApp.getFileById(ss.getId());
  file.moveTo(reportFolder_());
  try { if (u.email && u.email !== Session.getEffectiveUser().getEmail()) file.addViewer(u.email); } catch (e) {}
  const base = 'https://docs.google.com/spreadsheets/d/' + ss.getId();
  return { title: title, sheet: ss.getUrl(), xlsx: base + '/export?format=xlsx', pdf: base + '/export?format=pdf&portrait=false&fitw=true&gridlines=false&size=A4', id: ss.getId() };
}

/** Manager: build the report and email the Excel + PDF files as attachments (works with any email address). */
function emailReport(name, pin, ym, who) {
  const u = manager_(name, pin, 'Only managers can download reports.');
  if (!u.email) throw new Error('Please add your email address first (initials badge → Manage team).');
  const r = exportReport(name, pin, ym, who), safeTitle = r.title.replace(/[\\/:*?"<>|]/g, '');
  const atts = [DriveApp.getFileById(r.id).getAs('application/pdf').setName(safeTitle + '.pdf')];
  try {
    const x = UrlFetchApp.fetch(r.xlsx, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (x.getResponseCode() === 200) atts.unshift(x.getBlob().setName(safeTitle + '.xlsx'));
  } catch (e) {}
  MailApp.sendEmail({ to: u.email, subject: r.title, attachments: atts,
    htmlBody: mailWrap_(esc_(r.title), 'Your report is attached as ' + (atts.length > 1 ? 'Excel and PDF' : 'PDF') + '.', '<p style="font-size:14px;color:#37414F">Open the attachment on your phone or computer. No Google account is needed.</p>') });
  return { to: u.email, files: atts.length };
}

/* ============================== DAILY EMAILS (automatic, about 7 am) ============================== */

function sendDailyEmails() {
  const today = ymd_(new Date()), soon = addDays_(today, 1), all = visits_(), open = all.filter(v => v.status === 'Open' && v.dueYmd);
  const onLeave = {};
  leave_().filter(l => l.ymd === today).forEach(l => onLeave[l.by] = l.type);
  const T = '<table style="border-collapse:collapse;width:100%;font-size:14px">';
  staff_().filter(s => s.active && s.email && !onLeave[s.name]).forEach(s => {
    const mine = open.filter(v => v.by === s.name && v.dueYmd <= soon).sort((a, b) => a.dueYmd < b.dueYmd ? -1 : 1);
    if (!mine.length) return;
    try {
      MailApp.sendEmail({ to: s.email, subject: CFG.SHORT + ' – ' + mine.length + ' customer revisit(s) for you',
        htmlBody: mailWrap_('Good morning, ' + esc_(s.name), 'These customers are due for a revisit:', T + '<tr>' +
          ['Customer', 'Contact', 'Number', 'Due', 'Status'].map(h => '<th style="text-align:left;padding:8px;background:#EAF0F6;color:#152B45">' + h + '</th>').join('') + '</tr>' +
          mine.map(v => '<tr>' + td_(v.customer, true) + td_(v.contact) + td_(v.phone) + td_(v.dueText) +
            td_(v.dueYmd < today ? 'OVERDUE' : v.dueYmd === today ? 'Today' : 'Tomorrow', false, v.dueYmd <= today ? '#C62828' : '#B26A00') + '</tr>').join('') + '</table>') });
    } catch (e) { Logger.log(s.name + ': ' + e); }
  });
  const mgr = setting_('Manager summary email');
  if (!mgr) return;
  const y = addDays_(today, -1), yv = all.filter(v => v.ymd === y), per = {};
  yv.forEach(v => per[v.by] = (per[v.by] || 0) + 1);
  const rows = Object.keys(per).sort((a, b) => per[b] - per[a]).map(k => '<tr>' + td_(k, true) + td_(String(per[k])) + '</tr>').join('') || '<tr>' + td_('No visits recorded yesterday') + '</tr>';
  const lv = Object.keys(onLeave).map(k => '<tr>' + td_(k, true) + td_(onLeave[k]) + '</tr>').join('');
  MailApp.sendEmail({ to: mgr, subject: CFG.SHORT + ' – Daily sales visit summary (' + fmt_(kl_(y), 'd MMM yyyy') + ')',
    htmlBody: mailWrap_('Daily sales summary', yv.length + ' visit(s) yesterday · ' + open.filter(v => v.dueYmd < today).length + ' revisit(s) overdue', T + rows + '</table>' +
      (lv ? '<h3 style="color:#152B45;margin:20px 0 6px">On leave today</h3>' + T + lv + '</table>' : '')) });
}

/* ============================== READING THE SHEET ============================== */

function visits_() {
  const sh = sh_(S.VISITS); if (!sh || sh.getLastRow() < 2) return [];
  const n = sh.getLastRow() - 1, rows = sh.getRange(2, 1, n, VISIT_HEADERS.length).getValues(), fx = sh.getRange(2, VC.PHOTO, n, 1).getFormulas();
  const ms = x => x instanceof Date ? x.getTime() : null;
  return rows.map((r, i) => {
    const g = k => r[k - 1], at = ms(g(VC.AT)); if (!at || !g(VC.ID)) return null;
    const due = g(VC.DUE) instanceof Date ? g(VC.DUE) : null, ci = ms(g(VC.CHECKIN)), co = ms(g(VC.CHECKOUT));
    return {
      id: String(g(VC.ID)), at: at, ymd: ymd_(g(VC.AT)), when: fmt_(at, 'd MMM yyyy, h:mm a'), by: String(g(VC.BY)), customer: String(g(VC.CUST)), contact: String(g(VC.CONTACT)), phone: fixPhone_(g(VC.PHONE)),
      purpose: String(g(VC.PURPOSE)), notes: String(g(VC.NOTES)), lat: g(VC.LAT) === '' ? null : Number(g(VC.LAT)), lng: g(VC.LNG) === '' ? null : Number(g(VC.LNG)), acc: g(VC.ACC), locText: String(g(VC.LOC) || ''),
      photo: (String(fx[i][0]).match(/https:\/\/[^"]+/) || [''])[0], photoCount: parseInt(String(g(VC.PHOTO)).replace(/\D+/g, ''), 10) || 1,
      days: g(VC.DAYS), dueYmd: due ? ymd_(due) : '', dueText: due ? fmt_(due, 'd MMM yyyy') : '', status: String(g(VC.STATUS)),
      checkIn: ci ? fmt_(ci, 'h:mm a') : '', checkInMs: ci, dur: g(VC.DUR) === '' ? null : Number(g(VC.DUR)), gpsChk: String(g(VC.GPSCHK) || ''),
      checkOut: co ? fmt_(co, 'h:mm a') : '', checkOutMs: co || at, coManual: /^Entered/.test(String(g(VC.CONOTE)))
    };
  }).filter(Boolean).sort((a, b) => b.at - a.at);
}
function customers_() {
  const sh = sh_(S.CUSTOMERS); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().filter(r => String(r[0]).trim()).map(r => ({
    name: String(r[0]), contact: String(r[1]), phone: fixPhone_(r[2]), last: r[3] instanceof Date ? fmt_(r[3], 'd MMM yyyy') : '–', lastBy: String(r[4]), visits: Number(r[5]) || 0,
    addedYmd: r[6] instanceof Date ? ymd_(r[6]) : '', addedBy: String(r[7]) })).sort((a, b) => a.name < b.name ? -1 : 1);
}
function staff_() {
  const sh = sh_(S.STAFF); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().map((r, i) => ({ row: i + 2, name: String(r[0]).trim(), pin: String(r[1]).trim(), email: String(r[2]).trim(),
    role: /^m/i.test(String(r[3]).trim()) ? 'Manager' : 'Sales', active: !/^n/i.test(String(r[4]).trim()) })).filter(s => s.name);
}
function sales_() { return staff_().filter(s => s.active && s.role === 'Sales').map(s => s.name); }
/** Keeps the same order as the sheet (row = index + 2). */
function leave_() {
  const sh = sh_(S.LEAVE); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().map(r => ({ ymd: r[0] instanceof Date ? ymd_(r[0]) : String(r[0]).trim(), by: String(r[1]).trim(), type: String(r[2]).trim(), remarks: String(r[3] || '') }));
}
function setting_(key) {
  const sh = sh_(S.SETTINGS), row = sh ? sh.getDataRange().getValues().find(r => String(r[0]).trim() === key) : null, v = row ? row[1] : '';
  return v instanceof Date ? ymd_(v) : String(v == null ? '' : v).trim();
}
function target_() { return Math.max(1, parseInt(setting_('Daily visit target'), 10) || 5); }
function startYmd_() { const m = setting_('App start date').match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/); return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '2026-01-01'; }
function restDays_() { const s = setting_('Rest day').toLowerCase(); return ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'].map((d, i) => new RegExp('\\b' + d).test(s) ? i : -1).filter(i => i >= 0); }
function logoUrl_() {
  const v = setting_('Logo URL'), m = v.match(/(?:\/d\/|[?&]id=)([\w-]{20,})/);
  return m ? 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w600' : /^https:\/\//.test(v) ? v : '';
}
function folder_(prop, title) {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty(prop);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(title);
  props.setProperty(prop, f.getId());
  return f;
}
function photoFolder_() { return folder_('PHOTO_FOLDER', 'EMC – Visit Photos'); }
function reportFolder_() { return folder_('REPORT_FOLDER', 'EMC – Reports'); }

/* ============================== HELPERS ============================== */

function sh_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function manager_(name, pin, msg) { const u = auth_(name, pin); if (u.role !== 'Manager') throw new Error(msg); return u; }
function locked_(fn) { const l = LockService.getScriptLock(); l.waitLock(25000); try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); } }
/** Writes one row. textCols keep their leading zeros (phone numbers, PINs, dates typed as text). */
function writeRow_(sh, row, vals, textCols) {
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  (textCols || []).forEach(c => sh.getRange(row, c).setNumberFormat('@'));
  sh.getRange(row, 1, 1, vals.length).setValues([vals]);
}
function clean_(s) { return String(s == null ? '' : s).trim().slice(0, 2000); }
function safe_(s) { s = String(s == null ? '' : s); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function num_(v) { return v == null || v === '' || !isFinite(Number(v)) ? '' : Number(v); }
function norm_(s) { return String(s || '').trim().toLowerCase().replace(/\s+/g, ' '); }
function fmt_(d, f) { return Utilities.formatDate(new Date(d), CFG.TZ, f); }
function ymd_(d) { return fmt_(d, 'yyyy-MM-dd'); }
function kl_(ymd) { return new Date(ymd + 'T00:00:00+08:00'); }
function addDays_(ymd, n) { return new Date(new Date(ymd + 'T00:00:00Z').getTime() + n * 864e5).toISOString().slice(0, 10); }
function diffDays_(a, b) { return Math.round((new Date(b + 'T00:00:00Z') - new Date(a + 'T00:00:00Z')) / 864e5); }
function dow_(ymd) { return new Date(ymd + 'T00:00:00Z').getUTCDay(); }
function fixPhone_(v) { const s = String(v == null ? '' : v).trim(); return /^[1-9]\d{7,9}$/.test(s) ? '0' + s : s; }
function properCase_(s) {
  const low = ['bin', 'binti', 'bt', 'bte', 'a/l', 'a/p', '@'];
  return String(s).toLowerCase().replace(/\s+/g, ' ').split(' ').map((w, i) => i > 0 && low.indexOf(w) >= 0 ? w : w.replace(/(^|[-'(.])([a-z])/g, (m, a, b) => a + b.toUpperCase())).join(' ');
}
function distM_(a, b, c, d) {
  const t = Math.PI / 180, x = Math.pow(Math.sin((c - a) * t / 2), 2) + Math.cos(a * t) * Math.cos(c * t) * Math.pow(Math.sin((d - b) * t / 2), 2);
  return 12742000 * Math.asin(Math.sqrt(x));
}
function median_(arr) { const s = arr.slice().sort((x, y) => x - y), m = Math.floor(s.length / 2); return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function td_(s, bold, color) { return '<td style="padding:8px;border-bottom:1px solid #E1E6EC;' + (bold ? 'font-weight:600;' : '') + (color ? 'color:' + color + ';font-weight:600;' : '') + '">' + esc_(s) + '</td>'; }
function mailWrap_(title, sub, body) {
  return '<div style="font-family:Arial,sans-serif;max-width:640px;margin:auto;border:1px solid #E1E6EC;border-radius:10px;overflow:hidden"><div style="background:#152B45;color:#fff;padding:18px 22px;font-weight:bold;letter-spacing:.04em">' + CFG.COMPANY +
    '</div><div style="padding:22px"><h2 style="margin:0 0 4px;color:#131C28">' + title + '</h2><p style="margin:0 0 16px;color:#5F6B7A">' + sub + '</p>' + body + '</div></div>';
}
