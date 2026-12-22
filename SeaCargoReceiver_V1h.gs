/**
 * Hanul Sea Cargo receiver  (V1h)
 * Receives requests from the Sea Cargo wizard (index.html), saves them to a Google Sheet and emails the Hanul team ONLY.
 * The email is forward-ready: a team strip on top, then the client-facing message you forward from your Titan mailbox.
 * Same behaviour as the Air Cargo receiver: duplicate guard (same email + same request within 10 minutes), hourly cap,
 * Status dropdown, and a switch (SEND_CUSTOMER_EMAIL) if you ever want customers emailed directly.
 *
 * Upgrading from V1b: clasp push, deploy with the SAME deployment id, then run upgradeSheet() ONCE from the editor.
 * First time ever: run setup() once (creates the Sheet and asks for permission).
 */
const CFG = {
  VERSION: 'V1h',
  SEND_CUSTOMER_EMAIL: false,   // false = only notify the Hanul team
  DUP_WINDOW_MIN: 10,
  ADMIN_EMAIL: 'hanulservices@gmail.com',
  SHEET_TITLE: 'Hanul Sea Cargo Requests',
  TAB: 'Requests',
  MIN_OPEN_MS: 5000,            // faster than this = probably a bot
  MAX_PER_HOUR: 40,             // most requests accepted per hour
  MAX_PER_EMAIL_HOUR: 5,
  STATUSES: ['New', 'Contacted', 'Paid', 'Loaded', 'Shipped', 'Done'],
  EMAIL_SUBJECT: '[Hanul Services] Solo & Consolidated Sea Cargo Box Request'
};

// Prices are in KRW; the form converts to PHP with the live rate (+3%, never below 0.045) and sends the rate it used (fx.rate).
const KRW = {box: {S: {LUZ: 35000, VIS: 40000, MIN: 45000}, M: {LUZ: 70000, VIS: 80000, MIN: 90000}, J: {LUZ: 110000, VIS: 120000, MIN: 130000}},
  c30: 25000, cul: {S: 30000, M: 35000, J: 40000}, day: 1000,
  pbox: {S: {LUZ: 40000, VIS: 45000, MIN: 45000}, M: {LUZ: 80000, VIS: 90000, MIN: 90000}, J: {LUZ: 120000, VIS: 130000, MIN: 130000}},
  pcons: {S: 40000, M: 50000, J: 70000}, pmonth: 30000, ppick: 20000};
const PRE_FREE = 60;
const ADDONS = {cs: ['Convenience Store (반택) Pick Up', 1000, 'Parcel'], cv: ['Contents Verification', 3000, 'Parcel'], io: ['Inclusions Only', 1500, 'Album'], uv: ['Unboxing Video', 5000, 'Parcel'],
  wm: ['Weight Measurement', 1500, 'Parcel'], ct: ['Combine Tubes into One', 2000, 'Tube'], vp: ['Vacuum Packaging', 7000, 'Vacuum Pack'], bf: ['Box Folding', 1000, 'Goods'],
  rc: ['Re-Consolidation', 10000, 'Parcel'], xr: ['Exchange and Return (Domestic)', 10000, 'Parcel'], pc: ['Picture', 1000, 'Parcel'], ib: ['Inner Box Protection', 5000, 'Inner Box']};
const STORE_FREE = 30, FX_FALLBACK = 0.045;
const TYPES = {SOLO: 'Solo Box only', C30: 'Solo Consolidated Box (30-day free storage)', CUL: 'Solo Consolidated Box (unlimited free storage)', PRE: 'Premium Consolidated Box (60-day free storage)'};
const TYPES_CLIENT = {SOLO: 'Solo Box only', C30: 'Solo Consolidated Box (with 30-day free storage)', CUL: 'Solo Consolidated Box (with unlimited free storage)', PRE: 'Premium Consolidated Box (with 60-day free storage)'};

const HEADERS = ['Timestamp (PHT)', 'Reference', 'Status', 'Service', 'Box size', 'Province', 'Region', 'ETA', 'Parcels (est.)', 'Est. kg (low)', 'Est. kg (high)',
  'Contents', 'Items arrive in KR', 'Est. loading', 'Storage days', 'Box fee', 'Consolidation fee', 'Storage fee', 'Est. total', 'To be confirmed',
  'Name', 'Email', 'Viber', 'Notes', 'Server total', 'Mismatch?', 'Version', 'FX rate used (PHP/KRW)', 'Live rate (PHP/KRW)', 'Remote area?', 'Handling acknowledged', 'Boxes', 'Add-ons', 'Add-ons fee', 'Domestic pick-up fee', 'Est. total (high)', 'Size confirmed'];

/* ---------- setup (run once) ---------- */
function setup() {
  const p = PropertiesService.getScriptProperties();
  let id = p.getProperty('SHEET_ID'), ss;
  if (id) ss = SpreadsheetApp.openById(id); else { ss = SpreadsheetApp.create(CFG.SHEET_TITLE); p.setProperty('SHEET_ID', ss.getId()); }
  let sh = ss.getSheetByName(CFG.TAB);
  if (!sh) { sh = ss.getSheets()[0]; sh.setName(CFG.TAB); }
  if (sh.getLastRow() === 0) { sh.appendRow(HEADERS); sh.setFrozenRows(1); sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#eaf6fd'); statusRule_(sh); }
  console.log('Sheet ready: ' + ss.getUrl());
  return ss.getUrl();
}
/** Run ONCE after upgrading from V1b. Adds the Status dropdown and refreshes the header row. Existing rows are kept. */
function upgradeSheet() {
  const sh = sheet_();
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#eaf6fd'); sh.setFrozenRows(1);
  const last = sh.getLastRow();
  if (last > 1) { const r = sh.getRange(2, 3, last - 1, 1); r.setValues(r.getValues().map(function (x) { return [x[0] || 'New']; })); }
  statusRule_(sh);
  console.log('Sheet upgraded. Columns: ' + HEADERS.length);
}
function statusRule_(sh) { sh.getRange(2, 3, 2000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CFG.STATUSES, true).setAllowInvalid(false).build()); }

/* ---------- web app ---------- */
function doGet() { return json_({ok: true, service: 'HanulSeaCargoReceiver', v: CFG.VERSION}); }
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (b.action !== 'submit') return json_({ok: false, error: 'Unknown action'});
    return json_(submit_(b));
  } catch (err) {
    console.error(err && err.stack || err);
    return json_({ok: false, error: 'Server error. Please try again.'});
  } finally { try { lock.releaseLock(); } catch (x) {} }
}

function submit_(b) {
  if (b.hp) return {ok: true, reference: String(b.reference || 'OK')};                       // honeypot: pretend success
  if (Number(b.openMs) < CFG.MIN_OPEN_MS) return {ok: true, reference: String(b.reference || 'OK')};
  const T = String(b.type || ''), S = String(b.size || ''), R = String(b.region || '');
  if (!TYPES[T]) return {ok: false, error: 'Invalid service type'};
  if (['S', 'M', 'J', 'ODD', 'UNK'].indexOf(S) < 0) return {ok: false, error: 'Invalid box size'};
  if (S === 'UNK' && T === 'SOLO') return {ok: false, error: 'Please choose a box size'};
  if (['LUZ', 'VIS', 'MIN'].indexOf(R) < 0) return {ok: false, error: 'Invalid region'};
  const name = clean_(b.name, 80), email = clean_(b.email, 120).toLowerCase(), viber = clean_(b.viber, 30);
  if (name.length < 2) return {ok: false, error: 'Name is required'};
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return {ok: false, error: 'Valid email is required'};
  if (!/^[0-9+\-\s()]{7,20}$/.test(viber)) return {ok: false, error: 'Valid Viber number is required'};
  if (b.agreedTerms !== 'Yes' || b.agreedBilling !== 'Yes' || b.agreedDeclaration !== 'Yes') return {ok: false, error: 'Agreements are required'};
  if (T === 'C30' && b.agreedHandling !== 'Yes') return {ok: false, error: 'Please confirm how consolidation handling works for the 30-day option'};

  const sh = sheet_();
  const dup = findDuplicate_(sh, email, T, S, clean_(b.province, 40)); if (dup) return {ok: true, reference: dup, duplicate: true};
  const cache = CacheService.getScriptCache(), hk = 'hr_' + Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyyMMddHH'), hn = Number(cache.get(hk) || 0);
  if (hn >= CFG.MAX_PER_HOUR) return {ok: false, error: 'We are receiving many requests right now. Please try again in a few minutes.'};
  const ek = 'rl_' + Utilities.base64EncodeWebSafe(email).slice(0, 40), en = Number(cache.get(ek) || 0);
  if (en >= CFG.MAX_PER_EMAIL_HOUR) return {ok: false, error: 'Too many requests. Please try again later.'};
  cache.put(hk, String(hn + 1), 3700); cache.put(ek, String(en + 1), 3600);

  // server-side price check (never trust the browser): same KRW tables, using the rate the form reports (must look sane)
  const fx = b.fx || {}, okRate = Number(fx.rate) > 0.03 && Number(fx.rate) < 0.07, rate = okRate ? Number(fx.rate) : FX_FALLBACK;
  const toPhp = function (k) { return Math.ceil(Number((k * rate).toFixed(4))); };
  const n = T === 'PRE' && (S === 'S' || S === 'UNK') ? Math.min(20, Math.max(1, Math.floor(Number(b.boxes)) || 1)) : 1;
  const days = Math.max(0, Math.floor(Number(b.storageDays) || 0));
  const addons = [];
  if (T === 'PRE' && Array.isArray(b.addons)) b.addons.slice(0, 12).forEach(function (a) { const d = ADDONS[String(a.id)]; if (!d) return; const qty = Math.min(99, Math.max(1, Math.floor(Number(a.qty)) || 1)); addons.push({t: d[0], u: d[2], k: d[1], qty: qty, php: toPhp(d[1]) * qty * n, krw: d[1] * qty * n}); });
  const addonsPhp = addons.reduce(function (s, a) { return s + a.php; }, 0), addonsKrw = addons.reduce(function (s, a) { return s + a.krw; }, 0);
  // price one box size (storage, add-ons and fees are all per box; pick-up fee only for a single Mini/Small box)
  const price = function (sz, unk) {
    const bk = T === 'PRE' ? KRW.pbox : KRW.box, odd = sz === 'ODD';
    const months = T === 'PRE' && days > PRE_FREE ? Math.ceil((days - PRE_FREE) / 30) : 0;
    const p = {sz: sz, months: months, kBox: odd ? 0 : bk[sz][R] * n, kCons: T === 'C30' ? KRW.c30 : (odd ? 0 : (T === 'CUL' ? KRW.cul[sz] : (T === 'PRE' ? KRW.pcons[sz] * n : 0)))};
    p.box = odd ? 0 : toPhp(bk[sz][R]) * n;
    p.consol = T === 'C30' ? toPhp(KRW.c30) : (odd ? 0 : (T === 'CUL' ? toPhp(KRW.cul[sz]) : (T === 'PRE' ? toPhp(KRW.pcons[sz]) * n : 0)));
    p.storage = T === 'C30' && days > STORE_FREE ? (days - STORE_FREE) * toPhp(KRW.day) : months * toPhp(KRW.pmonth) * n;
    p.kStorage = T === 'C30' && days > STORE_FREE ? (days - STORE_FREE) * KRW.day : months * KRW.pmonth * n;
    p.pickup = T === 'PRE' && sz === 'S' && n === 1 && !unk ? toPhp(KRW.ppick) : 0;
    p.total = p.box + p.consol + p.storage + p.pickup + addonsPhp;
    return p;
  };
  const unk = S === 'UNK', lo = unk ? price('S', true) : price(S, false), hi = unk ? price('J', true) : null;
  const box = lo.box, consol = lo.consol, storage = lo.storage, pickup = lo.pickup, months = lo.months;
  const serverTotal = lo.total, serverHi = hi ? hi.total : 0, est = b.estimate || {}, estHi = b.estimateHi || {};
  const mismatch = !okRate || Math.abs(serverTotal - (Number(est.total) || 0)) > 1 || (unk && Math.abs(serverHi - (Number(estHi.total) || 0)) > 1);

  const refs = sh.getLastRow() > 1 ? sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  let ref = String(b.reference || '').replace(/[^A-Z0-9-]/gi, '').slice(0, 24) || ('HSB-' + Date.now());
  while (refs.indexOf(ref) >= 0) ref += 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'.charAt(Math.floor(Math.random() * 32));

  const tbd = (est.tbd || []).map(function (x) { return clean_(x, 160); });
  sh.appendRow([Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd HH:mm:ss'), ref, 'New', TYPES[T], sizeCell_(S), clean_(b.province, 40), R, clean_(b.eta, 20),
    Number(b.parcels) || '', Number(b.estKgLo) || '', Number(b.estKgHi) || '', clean_(b.contentsText, 200), clean_(b.arrive, 12), clean_(b.loadingDate, 12), days || '',
    box || '', consol || '', storage || '', serverTotal, (unk ? ['Range: PHP ' + serverTotal + ' ~ ' + serverHi].concat(tbd) : tbd).join(' | '), name, email, viber, clean_(b.notes, 400), serverTotal, mismatch ? 'CHECK' : '', CFG.VERSION,
    rate, Number(fx.live) || '', b.remote ? 'YES' : '', T === 'C30' ? 'Yes' : 'N/A', n, addons.map(function (a) { return a.t + ' x' + a.qty + (n > 1 ? ' x' + n + ' boxes' : ''); }).join('; '), addonsPhp || '', pickup || '', unk ? serverHi : '', unk ? 'No' : 'Yes'].map(safe_));

  const ctx = {b: b, ref: ref, name: name, email: email, viber: viber, T: T, S: S, R: R, rate: rate, fx: fx, box: box, consol: consol, storage: storage, total: serverTotal, days: days, mismatch: mismatch, tbd: tbd, n: n, months: months, pickup: pickup, addons: addons, lo: lo, hi: hi, unk: unk, pickupK: pickup ? KRW.ppick : 0, totalHi: serverHi};
  try { notifyAdmin_(ctx); } catch (x) { console.error('Admin email failed: ' + x); }
  if (CFG.SEND_CUSTOMER_EMAIL) { try { sendCustomerEmail_(ctx); } catch (x) { console.error('Customer email failed: ' + x); } }
  return {ok: true, reference: ref};
}

/** Same email + same service/box/province within DUP_WINDOW_MIN minutes = the customer double-submitted. Returns the earlier reference, or ''. */
function findDuplicate_(sh, email, T, S, prov) {
  const last = sh.getLastRow(); if (last < 2) return '';
  const n = Math.min(30, last - 1), vals = sh.getRange(last - n + 1, 1, n, 23).getValues(), now = Date.now();
  for (let i = vals.length - 1; i >= 0; i--) {
    const r = vals[i], t = new Date(String(r[0]).replace(' ', 'T') + '+08:00').getTime();
    if (isNaN(t) || now - t > CFG.DUP_WINDOW_MIN * 60000) continue;
    if (String(r[21]).toLowerCase() === email && String(r[3]) === TYPES[T] && String(r[4]) === sizeCell_(S) && String(r[5]) === prov) return String(r[1]);
  }
  return '';
}

/* ---------- email ---------- */
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]; }); }
function dfmt_(iso) { try { if (!/^\d{4}-\d{2}-\d{2}$/.test(String(iso))) return ''; return Utilities.formatDate(new Date(iso + 'T12:00:00+08:00'), 'Asia/Manila', 'EEE, MMM d, yyyy'); } catch (e) { return String(iso); } }
function kw_(n) { return 'KRW ' + Number(n).toLocaleString('en-US'); }
function php_(n) { return 'PHP ' + Number(n).toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2}); }

/** Branded, forward-ready message (same framed look as the Air Cargo email). `internal` = optional HTML strip shown on top for the team. */
function buildEmail_(c, internal) {
  const b = c.b, sch = b.schedule || {}, odd = c.S === 'ODD', unk = c.unk;
  const heading = function (t) { return '<div style="margin:22px 0 8px;font-size:13px;font-weight:bold;letter-spacing:.6px;color:#1d75bd;border-left:4px solid #27a9e1;padding-left:8px">' + t + '</div>'; };
  const bullets = function (a) { return '<ul style="margin:0 0 6px;padding-left:20px">' + a.filter(function (x) { return x; }).map(function (x) { return '<li style="margin:0 0 5px">' + x + '</li>'; }).join('') + '</ul>'; };
  const kv = function (k, v) { return (v === '' || v == null) ? '' : k + ': <b>' + v + '</b>'; };
  const clientTbd = c.tbd.filter(function (x) { return x.indexOf('(internal)') < 0; });
  const boxLabel = unk ? 'Not sure yet (our team will confirm the final box size and count after your parcels arrive)' : odd ? 'Special / odd own box (quoted on arrival at our Korea warehouse)' : esc_(clean_(b.sizeLabel, 40)) + (b.sizeDim ? ' (' + esc_(clean_(b.sizeDim, 40)) + ')' : '');
  const fee = function (k, krw, php) { return kv(k, kw_(krw) + ' (' + php_(php) + ')'); };
  const feeR = function (k, k1, p1, k2, p2) { return k1 === k2 ? fee(k, k1, p1) : kv(k, kw_(k1) + ' ~ ' + kw_(k2) + ' (' + php_(p1) + ' ~ ' + php_(p2) + ')'); };
  const costs = [], many = c.n > 1 ? ' (' + c.n + ' boxes)' : '';
  if (!odd) costs.push(feeR('Box Cargo Fee' + many, c.lo.kBox, c.lo.box, (c.hi || c.lo).kBox, (c.hi || c.lo).box));
  if (c.T !== 'SOLO' && !(odd && c.T !== 'C30')) costs.push(feeR('Consolidation Fee' + many, c.lo.kCons, c.lo.consol, (c.hi || c.lo).kCons, (c.hi || c.lo).consol));
  if (c.T === 'C30' && c.storage) costs.push(fee('Storage Fee (after 30 free days)', (c.days - STORE_FREE) * KRW.day, c.storage));
  if (c.T === 'PRE' && c.storage) costs.push(fee('Storage Fee (after 60 free days, ' + c.months + ' month' + (c.months === 1 ? '' : 's') + (c.n > 1 ? ', per box' : '') + ')', c.lo.kStorage, c.storage));
  if (c.pickup) costs.push(fee('Domestic Pick-Up Fee (1 Mini/Small box)', KRW.ppick, c.pickup));
  c.addons.forEach(function (a) { costs.push(fee(esc_(a.t) + ' x ' + a.qty + (c.n > 1 ? ' x ' + c.n + ' boxes' : '') + ' (' + esc_(a.u) + ')', a.krw, a.php)); });
  const totalTxt = odd && !c.total ? 'Quoted on Arrival' : unk ? php_(c.total) + ' ~ ' + php_(c.totalHi) : php_(c.total) + (clientTbd.length || odd ? ' + items to be confirmed' : '');
  const tbd = clientTbd.length ? '<p style="margin:6px 0 0;font-size:13px;color:#58595b">Not yet included, to be confirmed by our team: ' + clientTbd.map(esc_).join('; ') + '.</p>' : '';
  const vatOf = function (p) { return {k: Math.round((p.kBox + c.pickupK) * 0.1), p: Math.ceil((p.box + c.pickup) * 0.1)}; };
  const va = vatOf(c.lo), vb = c.hi ? vatOf(c.hi) : va;
  const vatTxt = va.k === vb.k ? kw_(va.k) + ' (' + php_(va.p) + ')' : kw_(va.k) + ' ~ ' + kw_(vb.k) + ' (' + php_(va.p) + ' ~ ' + php_(vb.p) + ')';
  const vat = c.T === 'PRE' ? '<p style="margin:6px 0 0;font-size:13px;color:#58595b"><b>10% VAT is not included.</b> It applies to the cargo box fee and the Domestic Pick-up fee (if applicable).' + (odd ? '' : ' Estimated VAT: <b>' + vatTxt + '</b>, for information only and not added to the total.') + '</p>' : '';
  const unkNote = unk ? '<p style="margin:6px 0 0;font-size:13px;color:#58595b"><b>Box size not final.</b> The total is a range from Mini/Small to Jumbo. Our team confirms the final box size' + (c.T === 'PRE' ? ' and count' : '') + ' after your parcels arrive, and you are billed for the boxes actually used.</p>' : '';
  const sched = [kv('Items Must Reach Korea By', esc_(sch.close || '')), kv('Consolidation', esc_(sch.cons || '')), kv('Pick Up', esc_(sch.pick || '')), kv('Cargo Loading', esc_(sch.load || '')),
    kv('Estimated Arrival', esc_(sch.etaLo ? sch.etaLo + ' ~ ' + sch.etaHi : '')), kv('Free Storage Until', esc_(sch.free || ''))];
  const hasSched = sched.some(function (x) { return x; });
  const inner =
    (internal || '') +
    '<p>Hi <b>' + esc_(c.name) + '</b>,</p>' +
    '<p>Your box request was received.</p>' +
    '<p style="background:#fffbeb;border:1px solid #fcd34d;border-radius:8px;padding:10px 12px"><b>Please check your Viber account</b> (' + esc_(c.viber) + '). We will create your group chat there and send the Korea warehouse details.</p>' +
    heading('FOR REFERENCE') + bullets([
      kv('Type', esc_(TYPES_CLIENT[c.T])), kv('Box', boxLabel),
      kv('Destination', esc_(clean_(b.province, 40)) + ' (' + esc_(clean_(b.regionLabel, 20)) + ')'), kv('ETA', esc_(clean_(b.regionLabel, 20) + ' ' + clean_(b.eta, 20))),
      kv('Name', esc_(c.name)), kv('Email', esc_(c.email)), kv('Viber Number', esc_(c.viber)),
      kv('Contents', esc_(clean_(b.contentsText, 200))), c.b.parcels ? kv('Parcels', esc_(String(Number(b.parcels)))) : '',
      kv('Items Reach Our Korea Warehouse', esc_(dfmt_(clean_(b.arrive, 12)))), kv('Notes', esc_(clean_(b.notes, 400))),
      c.T === 'C30' ? 'Consolidation handling (30-day option): <b>Parcels are consolidated as received, tracking-number photo only. I understand: Yes</b>' : '',
      c.T === 'CUL' ? 'Consolidation handling: <b>Basic quantity checking, repackaging and photo taking</b>' : '',
      c.T === 'PRE' ? 'Includes: <b>' + esc_('Repackaging, package splitting, extra bubble wrap, tube removal, photocard protection with cardboard and consolidation photo record') + '</b>' : '',
      c.T === 'PRE' ? kv('Boxes', String(c.n)) : '',
      "I read and understand Hanul Services' Terms &amp; Conditions: <b>Yes</b>"]) +
    heading('ESTIMATED COST') + bullets(costs.concat([kv('Estimated Total', esc_(totalTxt))])) + tbd + unkNote + vat +
    '<p style="margin:10px 0 0;font-size:13px;color:#58595b"><b>Estimate only.</b> Prices are set in KRW and shown in PHP at the live rate. Final billing uses the live rate on the day of payment. Rates may change without prior notice. Your invoice is sent once the cargo is subject for loading and must be settled ASAP.</p>' +
    (hasSched ? heading('ESTIMATED SCHEDULE') + bullets(sched) + '<p style="margin:6px 0 0;font-size:13px;color:#58595b">Schedules may change depending on pick up availability, loading volume and holidays.' + (c.T === 'PRE' ? ' Consolidation at our Busan warehouse has no fixed schedule and can be slower than the unlimited option, but once your box is loaded, shipping time is the same for all cargo. These dates are rough.' : '') + '</p>' : '') +
    '<p style="margin-top:22px"><b>Thank you.</b><br>Hanul Services</p>';
  const html = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#f1f2f2" style="width:100%;background:#f1f2f2;font-family:Arial,Helvetica,sans-serif"><tr><td align="center" style="padding:24px 12px">' +
    '<table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" bgcolor="#ffffff" style="width:100%;max-width:600px;background:#ffffff;border:1px solid #c7eafb;border-radius:14px;border-collapse:separate;border-spacing:0">' +
    '<tr><td align="left" style="padding:22px 24px;color:#231f20;font-size:14px;line-height:1.55;word-break:break-word">' + inner + '</td></tr>' +
    '<tr><td align="center" bgcolor="#eaf6fd" style="background:#eaf6fd;padding:12px 24px;font-size:12px;color:#58595b;border-radius:0 0 13px 13px">Reference No. <b style="color:#1d75bd">' + esc_(c.ref) + '</b></td></tr></table></td></tr></table>';
  const plain = 'Hi ' + c.name + ', your box request was received (' + c.ref + '). Please check your Viber account (' + c.viber + '). Estimated total: ' + totalTxt + '. Estimate only; final billing uses the live rate on the day of payment. - Hanul Services';
  return {html: html, plain: plain};
}

function sendCustomerEmail_(c) {
  const m = buildEmail_(c, '');
  MailApp.sendEmail({to: c.email, replyTo: CFG.ADMIN_EMAIL, name: 'Hanul Services', subject: CFG.EMAIL_SUBJECT, body: m.plain, htmlBody: m.html});
}

function notifyAdmin_(c) {
  const b = c.b, url = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getUrl();
  const warn = (c.mismatch ? '<br><b style="color:#b91c1c">CHECK: the total sent by the browser differs from the server total (PHP ' + esc_(String(Number(b.estimate && b.estimate.total) || 0)) + ' vs ' + c.total + ').</b>' : '') +
    (b.remote ? '<br><b style="color:#b45309">Remote / island area: ask the cargo company about an extra fee.</b>' : '') +
    ((b.fx && b.fx.fallback) ? '<br>Rate used: ' + c.rate + ' (live rate was unavailable, baseline used)' : '<br>Rate used: ' + c.rate + ' PHP per KRW');
  const internal = '<div style="background:#f1f2f2;border:1px dashed #9ca3af;border-radius:8px;padding:10px 12px;margin-bottom:16px;font-size:12.5px;color:#374151"><b>FOR THE HANUL TEAM ONLY. Delete this box before forwarding.</b><br>Forward to: <b>' + esc_(c.email) + '</b><br>Suggested subject: <b>' + esc_(CFG.EMAIL_SUBJECT) + '</b><br>Viber: ' + esc_(c.viber) + (b.notes ? '<br>Client notes: ' + esc_(clean_(b.notes, 400)) : '') + warn + '<br><a href="' + url + '">Open the Sheet</a></div>';
  const m = buildEmail_(c, internal);
  const lines = ['New Sea Cargo request: ' + c.ref, '', 'Service: ' + TYPES[c.T], 'Box: ' + clean_(b.sizeLabel, 40), 'Destination: ' + clean_(b.province, 40) + ' (' + c.R + ')', 'Estimated total: PHP ' + c.total + (c.unk ? ' ~ ' + c.totalHi : '') + (c.mismatch ? '  (CHECK)' : ''),
    'Client: ' + c.name + ' | ' + c.email + ' | Viber ' + c.viber, 'Contents: ' + clean_(b.contentsText, 200), b.notes ? 'Notes: ' + clean_(b.notes, 400) : '', b.remote ? 'REMOTE AREA: check for extra fee' : '', '', 'Sheet: ' + url].filter(function (x) { return x !== ''; });
  MailApp.sendEmail({to: CFG.ADMIN_EMAIL, replyTo: c.email, name: 'Hanul Sea Cargo Form', subject: '[Sea Cargo] ' + c.ref + ' · ' + c.name + (c.mismatch ? ' · CHECK' : ''), body: lines.join('\n'), htmlBody: m.html});
}

/* ---------- helpers ---------- */
function sizeCell_(S) { return S === 'ODD' ? 'Special / odd own box' : (S === 'UNK' ? 'Not sure yet' : S); }
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 200); }
function safe_(v) { if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v; return v === undefined || v === null ? '' : v; }   // blocks spreadsheet formula injection
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) { setup(); return sheet_(); }
  const ss = SpreadsheetApp.openById(id);
  return ss.getSheetByName(CFG.TAB) || ss.getSheets()[0];
}
/** Optional: change the admin email stored for older versions; V1e reads CFG.ADMIN_EMAIL above. */

/** Sends a fake request so you can test the whole flow (Sheet row + admin email). Delete the test row afterwards. */
function testSubmit() {
  const r = submit_({action: 'submit', reference: 'HSB-TEST-' + Math.floor(Math.random() * 900 + 100), type: 'PRE', size: 'S', sizeLabel: 'Mini/Small Box', sizeDim: '55 × 38 × 40 cm', boxes: 1, addons: [{id: 'cv', qty: 2}], province: 'Davao del Sur', region: 'MIN', regionLabel: 'Luzon', eta: '2–3 weeks',
    parcels: 4, estKgLo: 10, estKgHi: 20, contentsText: 'Regular items, Paper products w/o covers', arrive: '2027-01-05', loadingDate: '2027-01-15', storageDays: 35,
    schedule: {close: 'Thu, Jan 7, 2027', cons: 'Fri, Jan 8, 2027', pick: 'Mon, Jan 11, 2027', load: 'Fri, Jan 15, 2027', etaLo: 'Fri, Jan 29, 2027', etaHi: 'Fri, Feb 5, 2027', free: ''},
    fx: {rate: 0.045, live: 0.0437, adj: 1.03}, remote: false, estimate: {total: 0, tbd: []},
    name: 'Test User', email: 'test@example.com', viber: '09171234567', notes: 'test', agreedTerms: 'Yes', agreedBilling: 'Yes', agreedDeclaration: 'Yes', agreedHandling: 'Yes', hp: '', openMs: 999999});
  console.log(JSON.stringify(r));
}
