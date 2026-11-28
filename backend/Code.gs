/**
 * CRICKET NET BOOKING APP v2 — Google Apps Script backend (JSON API)
 * -------------------------------------------------------------------
 * The phone app (hosted on GitHub Pages) talks to this script with POST requests.
 * Storage: this Google Sheet. Email: the Gmail that deploys. Proof videos: Google Drive.
 * Push notifications: Firebase Cloud Messaging (optional — paste service-account JSON in Script Properties as FCM_SA).
 *
 * 1) Run setup() once.   2) Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
 */

const TZ = 'Asia/Kolkata';
// The bookings Google Sheet (works both as a standalone script and inside the sheet).
const SHEET_ID = '1UdxpfIFN7riWC8RMRZr9fanmUghZX9NmMdu2OS2CYxY';
function book_() {
  try { const a = SpreadsheetApp.getActiveSpreadsheet(); if (a) return a; } catch (e) {}
  return SpreadsheetApp.openById(SHEET_ID);
}

const HEADERS = {
  Users:    ['id','name','fatherName','mobile','email','village','address','isMinorGuardian','createdAt','termsVersion','termsAcceptedAt','status','lang'],
  Bookings: ['id','date','time','userId','role','status','price','payment','payMethod','addedBy','approvedBy','creditConsentAt','creditId','note','remindedAt','createdAt','updatedAt','askedReviewAt','pairId','offerId','bookedBy','guestName'],
  Credits:  ['id','bookingId','userId','date','time','reason','proofUrl','proofFileId','note','status','createdAt','decidedAt','decidedBy','usedBookingId','expiresOn'],
  Seasons:  ['name','from','to','open','close'],
  Settings: ['key','value','help'],
  Holidays: ['date','name'],
  Blocks:   ['date','time','reason'],
  Tokens:   ['token','userId','isAdmin','lang','createdAt'],
  Offers:   ['id','titleEn','titleTe','bodyEn','bodyTe','start','end','priceWeekday','pricePeak','active','createdAt','pairOnly','maxMembers','perUser'],
  Reviews:  ['id','userId','bookingId','rating','text','status','createdAt'],
  AuditLog: ['time','actor','action','details']
};

const DEFAULT_SETTINGS = [
  ['APP_NAME_EN','MALLEPU CRICKET NETS','App name in English'],
  ['APP_NAME_TE','మల్లెపు క్రికెట్ నెట్స్','App name in Telugu'],
  ['VILLAGE','Vengalaipalle','Your village name'],
  ['TAGLINE_EN','Practise today, perform tomorrow','Short line under the name'],
  ['TAGLINE_TE','ఈరోజు ప్రాక్టీస్, రేపు అదరగొట్టు','Short line under the name (Telugu)'],
  ['LOCATION_URL','','Google Maps link of the net (share location → copy link). Shows a Get directions button'],
  ['LOCATION_TEXT','','Landmark / directions text, e.g. Near Hanuman temple, Vengalaipalle'],
  ['APP_URL','https://01peacefultrading.github.io/mallepu-nets/','Link of the phone app (GitHub Pages)'],
  ['PRICE_WEEKDAY','100','₹ per person per hour, Mon–Fri'],
  ['PRICE_PEAK','200','₹ per person per hour, Sat/Sun, holidays and day after a holiday'],
  ['MIN_PLAYERS','2','Minimum players for a slot to run'],
  ['STANDARD_PLAYERS','4','Standard players per slot (best quality: 15+ min batting & bowling each)'],
  ['EXTRA_PERCENT','50','Extra % charged for each player beyond STANDARD_PLAYERS (on any price)'],
  ['MAX_PLAYERS','20','Maximum players per slot'],
  ['DAYS_AHEAD','7','How many days ahead people can book'],
  ['CANCEL_HOURS','3','Cancel/postpone allowed until this many hours before slot (paid amount becomes a make-up credit, no refund). Players are asked to tell 4–5 hours before'],
  ['CLAIM_HOURS','24','Rain/disturbance proof must be uploaded within this many hours after the slot ends'],
  ['CREDIT_DAYS','30','Make-up credit must be used within this many days'],
  ['MAX_VIDEO_MB','25','Largest proof video allowed (MB)'],
  ['UPI_ID','','Your UPI ID, e.g. name@okaxis'],
  ['CONTACT_PHONE','','Phone / WhatsApp shown to players'],
  ['CONTACT_EMAIL','mallepucricketnets@gmail.com','Contact email shown to players'],
  ['ADMIN_PIN','change-me-now','Admin PIN — CHANGE THIS before sharing the app'],
  ['ADMIN_EMAIL','mallepucricketnets@gmail.com','Gets an email for new bookings and proof uploads (optional)'],
  ['TERMS_VERSION','v4-2026-11','Change this to make everyone accept terms again'],
  ['EXEMPT_EMAILS','mallepucricketnets@gmail.com','Comma-separated emails that skip OTP (e.g. your own)'],
  ['MOTIVATION_HOURS','5,16','IST hours to send motivation notifications to everyone (blank = off)'],
  ['REMIND_BEFORE_MIN','60','Send slot reminder about this many minutes before start'],
  ['FCM_PROJECT','mallepu-nets','Firebase project id for notifications'],
  ['ASK_REVIEW','YES','Send "share your experience" notification after a slot (YES/NO)']
];

// Seasonal timings. from/to are MM-DD (inclusive). Slots are 1 hour from open until close.
const DEFAULT_SEASONS = [
  ['Winter', '12-01', '02-14', '06:00', '18:00'],
  ['Summer', '02-15', '06-30', '05:30', '18:30'],
  ['Rainy',  '07-01', '11-30', '06:00', '18:00']
];

// Telangana general holidays: festival day AND next day charged PRICE_PEAK. Edit the Holidays tab.
const DEFAULT_HOLIDAYS = [
  ['2026-12-25','Christmas'],
  ['2026-12-26','Boxing Day / Day after Christmas'],
  ['2027-01-14','Bhogi (tentative)'],
  ['2027-01-15','Sankranti (tentative)'],
  ['2027-01-26','Republic Day']
];

const MOTIVATION = {
  en: [
    ['Only one life 🏏', 'Enjoy it and keep it fit. Book your net hour today!'],
    ['Bored of exercise?', 'Play the game you love and get fit without noticing. ₹100 an hour.'],
    ['Match coming up?', 'Practise today, perform tomorrow. Slots are open now.'],
    ['Put the phone down 📵', 'Pick the bat up. One hour at the net beats hours of scrolling.'],
    ['Stay active, stay young', 'Old age comes late, less illness, more life. See you at the net!'],
    ['Skip the junk food 🍔', 'Spend that ₹100 on your health instead. Book a slot.'],
    ['Call your friends 👥', 'Up to 6 players per slot. Make it a daily habit together.']
  ],
  te: [
    ['ఒకటే జీవితం 🏏', 'ఆనందించండి, ఫిట్‌గా ఉండండి. ఈరోజే మీ నెట్ గంట బుక్ చేయండి!'],
    ['వ్యాయామం బోర్ కొడుతోందా?', 'మీకు ఇష్టమైన ఆట ఆడండి, తెలియకుండానే ఫిట్ అవ్వండి. గంటకు ₹100.'],
    ['మ్యాచ్ దగ్గర్లో ఉందా?', 'ఈరోజు ప్రాక్టీస్ చేయండి, రేపు అదరగొట్టండి. స్లాట్‌లు ఖాళీగా ఉన్నాయి.'],
    ['ఫోన్ పక్కన పెట్టు 📵', 'బ్యాట్ చేతబట్టు. గంటల స్క్రోలింగ్ కంటే ఒక గంట నెట్ మేలు.'],
    ['చురుకుగా ఉండు, యవ్వనంగా ఉండు', 'వృద్ధాప్యం ఆలస్యం, రోగాలు తక్కువ, జీవితం ఎక్కువ. నెట్ దగ్గర కలుద్దాం!'],
    ['జంక్ ఫుడ్ మానేయండి 🍔', 'ఆ ₹100 మీ ఆరోగ్యంపై ఖర్చు చేయండి. స్లాట్ బుక్ చేయండి.'],
    ['స్నేహితులను పిలవండి 👥', 'ఒక్కో స్లాట్‌లో 6 మంది వరకు. కలిసి రోజూ అలవాటు చేసుకోండి.']
  ]
};

/* ============================== SETUP ============================== */

function setup() {
  const ss = book_();
  Object.keys(HEADERS).forEach(function (name) {
    let s = ss.getSheetByName(name);
    if (!s) s = ss.insertSheet(name);
    if (s.getLastRow() === 0) {
      s.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]).setFontWeight('bold');
      s.setFrozenRows(1);
    }
    s.getRange(1, 1, 2000, HEADERS[name].length).setNumberFormat('@'); // keep as plain text
  });
  const fill = function (name, rows) { const s = ss.getSheetByName(name); if (s.getLastRow() === 1) s.getRange(2, 1, rows.length, rows[0].length).setValues(rows); };
  fill('Settings', DEFAULT_SETTINGS);
  const stS = ss.getSheetByName('Settings'); const have = stS.getRange(1, 1, stS.getLastRow(), 1).getValues().map(function (r) { return String(r[0]); });
  DEFAULT_SETTINGS.forEach(function (r) { if (have.indexOf(r[0]) < 0) stS.appendRow(r); });
  fill('Seasons', DEFAULT_SEASONS);
  fill('Holidays', DEFAULT_HOLIDAYS);
  const os = ss.getSheetByName('Offers');
  if (os.getLastRow() === 1) {
    const t0 = todayIST();
    os.getRange(2, 1, 1, HEADERS.Offers.length).setValues([[id('O'), 'Launch offer: 2 players from just ₹100!', 'ప్రారంభ ఆఫర్: ఇద్దరికి కేవలం ₹100 నుండి!',
      'Mon–Fri ₹100 for 2, Sat/Sun & holidays ₹200 for 2. First 50 players only. Book with a friend and practise together. Try it once and share your experience!', 'సోమ–శుక్ర ఇద్దరికి ₹100, శని/ఆది & సెలవుల్లో ఇద్దరికి ₹200. మొదటి 50 మందికి మాత్రమే. స్నేహితుడితో కలిసి బుక్ చేసి ప్రాక్టీస్ చేయండి. ఒక్కసారి ఆడి మీ అనుభవం చెప్పండి!',
      t0, addDays(t0, 10), '50', '100', 'YES', nowIST(), 'YES', '50', '1']]);
  }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  // hourly job for reminders + motivation notifications
  if (typeof ScriptApp.getProjectTriggers === 'function') {
    ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'cron') ScriptApp.deleteTrigger(t); });
    ScriptApp.newTrigger('cron').timeBased().everyMinutes(30).create();
  }
  proofFolder();
  return 'Setup done. Fill the Settings tab (ADMIN_PIN, UPI_ID, CONTACT_PHONE, APP_URL), then Deploy as Web app.';
}

/* ============================== WEB ENTRY ============================== */

function doGet(e) {
  const url = cfg('APP_URL');
  if (url) return HtmlService.createHtmlOutput('<script>window.top.location.href=' + JSON.stringify(url) + '</script><a href="' + url + '">Open app</a>');
  return ContentService.createTextOutput(JSON.stringify({ ok: true, msg: 'Cricket Net API is running' })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let out;
  try {
    const body = JSON.parse(e.postData.contents);
    out = api(body.action, body.payload || {});
  } catch (err) { out = { ok: false, error: 'Bad request' }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function api(action, p) {
  p = p || {};
  try {
    const fn = ACTIONS[action];
    if (!fn) throw new Error('Unknown action');
    return { ok: true, data: fn(p) };
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  }
}

/* ============================== HELPERS ============================== */

function sheet(name) { return book_().getSheetByName(name); }

function norm(v) {
  if (v instanceof Date) {
    const hm = Utilities.formatDate(v, TZ, 'HH:mm:ss');
    if (v.getFullYear && v.getFullYear() < 1901) return Utilities.formatDate(v, TZ, 'HH:mm'); // a time-only cell
    return Utilities.formatDate(v, TZ, hm === '00:00:00' ? 'yyyy-MM-dd' : "yyyy-MM-dd'T'HH:mm:ss");
  }
  return v === null || v === undefined ? '' : String(v);
}

function readAll(name) {
  const s = sheet(name);
  const last = s.getLastRow();
  if (last < 2) return [];
  const h = HEADERS[name];
  return s.getRange(2, 1, last - 1, h.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    h.forEach(function (k, j) { o[k] = norm(r[j]); });
    return o;
  }).filter(function (o) { return String(o[h[0]]) !== ''; });
}

function appendRow(name, obj) {
  const h = HEADERS[name];
  sheet(name).appendRow(h.map(function (k) { return obj[k] === undefined ? '' : String(obj[k]); }));
}

function updateRow(name, row, obj) {
  const h = HEADERS[name];
  const rng = sheet(name).getRange(row, 1, 1, h.length);
  const cur = rng.getValues()[0];
  h.forEach(function (k, j) { if (k in obj) cur[j] = String(obj[k]); });
  rng.setValues([cur]);
}

let _cfgCache = null;
function cfg(key) {
  if (!_cfgCache) {
    _cfgCache = {};
    DEFAULT_SETTINGS.forEach(function (r) { _cfgCache[r[0]] = r[1]; });
    readAll('Settings').forEach(function (r) { _cfgCache[r.key] = String(r.value); });
  }
  return _cfgCache[key];
}
function num(key) { return Number(cfg(key)); }

function nowIST() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function todayIST() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function nowMinIST() { const s = Utilities.formatDate(new Date(), TZ, 'HH:mm'); return toMin(s); }

function toMin(t) { const p = String(t).split(':'); return Number(p[0]) * 60 + Number(p[1] || 0); }
function fromMin(m) { return ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2); }
function normTime(t) { t = String(t || ''); if (/^\d{1,2}$/.test(t)) t = t + ':00'; return fromMin(toMin(t)); }
function slotStartMs(dateStr, time) { return new Date(dateStr + 'T' + normTime(time) + ':00+05:30').getTime(); }

function addDays(dateStr, n) {
  const d = new Date(dateStr + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
function dayOfWeek(dateStr) { return new Date(dateStr + 'T12:00:00Z').getUTCDay(); }

function id(prefix) { return prefix + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase(); }
function cleanEmail(e) { return String(e || '').trim().toLowerCase(); }
function cleanMobile(m) { const d = String(m || '').replace(/\D/g, ''); return d.length > 10 ? d.slice(-10) : d; }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

function audit(actor, action, details) {
  appendRow('AuditLog', { time: nowIST(), actor: actor, action: action, details: JSON.stringify(details || {}) });
}

function fmtTime(t) {
  const m = toMin(t), h = Math.floor(m / 60), mm = m % 60;
  return ((h % 12) || 12) + (mm ? ':' + ('0' + mm).slice(-2) : '') + ' ' + (h < 12 ? 'AM' : 'PM');
}
function fmtTimeTe(t) {
  const m = toMin(t), h = Math.floor(m / 60), mm = m % 60;
  const part = h < 12 ? 'ఉదయం' : (h < 16 ? 'మధ్యాహ్నం' : (h < 19 ? 'సాయంత్రం' : 'రాత్రి'));
  return part + ' ' + ((h % 12) || 12) + (mm ? ':' + ('0' + mm).slice(-2) : '');
}

/* -------- signed tokens -------- */
function sign(text) {
  const secret = PropertiesService.getScriptProperties().getProperty('SECRET');
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, secret)).replace(/=+$/, '').slice(0, 32);
}
function makeToken(subject, days) { const body = subject + '.' + (Date.now() + days * 86400000); return body + '.' + sign(body); }
function readToken(tok) {
  const parts = String(tok || '').split('.');
  if (parts.length !== 3) return null;
  const body = parts[0] + '.' + parts[1];
  if (sign(body) !== parts[2] || Number(parts[1]) < Date.now()) return null;
  return parts[0];
}
function requireUser(p) {
  const uid = readToken(p.token);
  if (!uid || uid === 'ADMIN') throw new Error('LOGIN_REQUIRED');
  const u = readAll('Users').find(function (x) { return x.id === uid; });
  if (!u) throw new Error('LOGIN_REQUIRED');
  if (u.status === 'BLOCKED') throw new Error('Your account is blocked. Please contact admin.');
  return u;
}
function requireAdmin(p) { if (readToken(p.adminToken) !== 'ADMIN') throw new Error('ADMIN_LOGIN_REQUIRED'); }
function userMap() { const m = {}; readAll('Users').forEach(function (u) { m[u.id] = u; }); return m; }

/* ============================== SEASONS & PRICING ============================== */

function seasonFor(dateStr) {
  const md = dateStr.slice(5);
  const rows = readAll('Seasons');
  const list = rows.length ? rows : DEFAULT_SEASONS.map(function (r) { return { name: r[0], from: r[1], to: r[2], open: r[3], close: r[4] }; });
  for (let i = 0; i < list.length; i++) {
    const s = list[i], f = String(s.from), t = String(s.to);
    const inRange = f <= t ? (md >= f && md <= t) : (md >= f || md <= t); // handles Dec→Feb wrap
    if (inRange) return { name: s.name, open: normTime(s.open), close: normTime(s.close) };
  }
  return { name: 'Default', open: '06:00', close: '18:00' };
}

function slotTimes(dateStr) {
  const s = seasonFor(dateStr), out = [];
  for (let m = toMin(s.open); m + 60 <= toMin(s.close); m += 60) out.push(fromMin(m));
  return out;
}

function holidayMap() { const m = {}; readAll('Holidays').forEach(function (h) { m[String(h.date)] = h.name; }); return m; }

function activeOffer(dateStr, offers) {
  return (offers || readAll('Offers')).find(function (o) { return o.active === 'YES' && o.pairOnly !== 'YES' && String(o.start) <= dateStr && String(o.end) >= dateStr; });
}

/* ---------- pair offer (book 2 players together, first N members) ---------- */
const OFFER_USED = ['CONFIRMED', 'PENDING', 'CREDIT_PENDING', 'RAIN_OFF', 'NO_SHOW'];
function offerUsage(o, bookings) {
  const per = {};
  (bookings || readAll('Bookings')).forEach(function (b) { if (b.offerId === o.id && OFFER_USED.indexOf(b.status) >= 0) per[b.userId] = (per[b.userId] || 0) + 1; });
  return { members: Object.keys(per).length, per: per };
}
function pairOfferFor(dateStr, offers, bookings, userId) {
  const o = (offers || readAll('Offers')).find(function (x) { return x.active === 'YES' && x.pairOnly === 'YES' && String(x.start) <= dateStr && String(x.end) >= dateStr; });
  if (!o) return null;
  const base = basePrice(dateStr);
  const each = base.peak ? Number(o.pricePeak || base.price) : Number(o.priceWeekday || base.price);
  const use = offerUsage(o, bookings), max = Number(o.maxMembers || 0), perUser = Number(o.perUser || 0);
  return { id: o.id, titleEn: o.titleEn, titleTe: o.titleTe, each: each, pair: each * 2, regularPair: base.price * 2,
    maxMembers: max, usedMembers: use.members, spotsLeft: max ? Math.max(0, max - use.members) : null,
    myLeft: userId && perUser ? Math.max(0, perUser - (use.per[userId] || 0)) : (perUser ? perUser : null), _use: use, _o: o };
}
function canUseOffer(po, userId) {
  if (!po) return 'No offer for this day';
  const per = po._use.per[userId] || 0, perUser = Number(po._o.perUser || 0);
  if (perUser && per >= perUser) return 'already';
  if (po.maxMembers && !per && po.usedMembers >= po.maxMembers) return 'full';
  return '';
}

/** Price after any running offer. regular = what it would cost without the offer. */
function priceInfo(dateStr, hol, offers) {
  const base = basePrice(dateStr, hol);
  const o = activeOffer(dateStr, offers);
  if (!o) return base;
  const op = base.peak ? (o.pricePeak !== '' ? Number(o.pricePeak) : base.price) : (o.priceWeekday !== '' ? Number(o.priceWeekday) : base.price);
  if (!(op < base.price)) return base;
  return { price: op, peak: base.peak, reason: base.reason, regular: base.price, offer: o.titleEn, offerTe: o.titleTe, offerId: o.id };
}

/** Player number `pos` in a slot: beyond STANDARD_PLAYERS pays EXTRA_PERCENT more. */
function posPrice(base, pos) {
  return pos > num('STANDARD_PLAYERS') ? Math.round(Number(base) * (1 + num('EXTRA_PERCENT') / 100)) : Number(base);
}
function displayName(b, users) { return b.guestName ? b.guestName : String((users[b.userId] || {}).name || ''); }

function basePrice(dateStr, hol) {
  hol = hol || holidayMap();
  const dow = dayOfWeek(dateStr), prev = addDays(dateStr, -1);
  if (hol[dateStr]) return { price: num('PRICE_PEAK'), peak: true, reason: hol[dateStr] };
  if (hol[prev])    return { price: num('PRICE_PEAK'), peak: true, reason: 'Day after ' + hol[prev] };
  if (dow === 0 || dow === 6) return { price: num('PRICE_PEAK'), peak: true, reason: dow === 0 ? 'Sunday' : 'Saturday' };
  return { price: num('PRICE_WEEKDAY'), peak: false, reason: '' };
}

/* ============================== OTP ============================== */

function isExempt(email) {
  return String(cfg('EXEMPT_EMAILS') || '').split(',').map(cleanEmail).filter(String).indexOf(cleanEmail(email)) >= 0;
}

function sendOtp(p) {
  const email = cleanEmail(p.email);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Please enter a valid email');
  const purpose = p.purpose || 'login';
  const cache = CacheService.getScriptCache();
  const rlKey = 'rl_' + email, count = Number(cache.get(rlKey) || 0);
  if (count >= 5) throw new Error('Too many OTP requests. Try again after 1 hour.');
  cache.put(rlKey, String(count + 1), 3600);
  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put('otp_' + purpose + '_' + email, code, 600);
  const titles = { register: ['Accept terms & register', 'నిబంధనల అంగీకారం & నమోదు'], login: ['Login', 'లాగిన్'], credit: ['Pay-later agreement', 'తర్వాత చెల్లింపు ఒప్పందం'] };
  const t = titles[purpose] || titles.login;
  MailApp.sendEmail({
    to: email, name: cfg('APP_NAME_EN'), subject: cfg('APP_NAME_EN') + ' OTP: ' + code,
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px"><h2 style="color:#0b6b3a">' + cfg('APP_NAME_EN') + ' / ' + cfg('APP_NAME_TE') + '</h2>' +
      '<p><b>' + t[0] + ' / ' + t[1] + '</b></p><p style="font-size:28px;letter-spacing:6px"><b>' + code + '</b></p>' +
      '<p>Valid for 10 minutes. Do not share this OTP.<br>ఈ OTP 10 నిమిషాలు మాత్రమే పనిచేస్తుంది. ఎవరితోనూ పంచుకోవద్దు.</p>' +
      (purpose !== 'login' ? '<p>By entering this OTP you agree to the terms shown in the app.<br>ఈ OTP నమోదు చేయడం ద్వారా యాప్‌లో చూపిన నిబంధనలను మీరు అంగీకరిస్తున్నారు.</p>' : '') + '</div>'
  });
  return { sent: true };
}

function verifyOtp(email, purpose, code) {
  email = cleanEmail(email);
  if (isExempt(email)) return true;
  const cache = CacheService.getScriptCache(), key = 'otp_' + purpose + '_' + email, want = cache.get(key);
  if (!want || String(code).trim() !== want) throw new Error('Wrong or expired OTP / OTP తప్పు లేదా గడువు ముగిసింది');
  cache.remove(key);
  return true;
}

/* ============================== TERMS ============================== */

function seasonText(te) {
  const rows = readAll('Seasons');
  const mon = te ? ['','జనవరి','ఫిబ్రవరి','మార్చి','ఏప్రిల్','మే','జూన్','జులై','ఆగస్టు','సెప్టెంబర్','అక్టోబర్','నవంబర్','డిసెంబర్']
                 : ['','Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const d = function (md) { const p = String(md).split('-'); return Number(p[1]) + ' ' + mon[Number(p[0])]; };
  return rows.map(function (s) {
    return d(s.from) + ' – ' + d(s.to) + ': ' + (te ? fmtTimeTe(s.open) + ' – ' + fmtTimeTe(s.close) : fmtTime(s.open) + ' – ' + fmtTime(s.close));
  }).join('; ');
}

function termsText() {
  const v = { pw: cfg('PRICE_WEEKDAY'), pp: cfg('PRICE_PEAK'), ch: cfg('CANCEL_HOURS'), mn: cfg('MIN_PLAYERS'), mx: cfg('MAX_PLAYERS'), cl: cfg('CLAIM_HOURS'), cd: cfg('CREDIT_DAYS') };
  const en = [
    'Slots & timings: 1-hour slots. ' + seasonText(false) + '. Fees: ₹' + v.pw + ' per person per hour Monday–Friday; ₹' + v.pp + ' on Saturdays, Sundays, Telangana government holidays and the day after such a holiday. Offers shown in the app may lower these fees for a limited time. Fees are paid before play (UPI/cash) unless the admin has approved credit.',
    'Group size: The standard is ' + cfg('STANDARD_PLAYERS') + ' players per slot, so everyone gets at least 15 minutes of batting and 15 minutes of bowling each hour, and the nets last longer. Up to ' + v.mx + ' players may play; each player beyond ' + cfg('STANDARD_PLAYERS') + ' pays ' + cfg('EXTRA_PERCENT') + '% extra (on normal, weekend or offer prices). A new player can join an already-booked slot only after an existing member approves. Whoever adds friends or guests to a booking is responsible for them following these terms; anyone in the group may pay for everyone.',
    'No refunds — make-up slot instead: Money paid is never refunded. If play is stopped by rain or another disturbance, upload a short video/photo proof in the app within ' + v.cl + ' hours after the slot. After the admin checks and accepts it, you get a free make-up slot (next hour, next day or any free slot as you like) to be used within ' + v.cd + ' days. If you cannot come, please tell us 4–5 hours before: you can cancel or postpone in the app until ' + v.ch + ' hours before the slot, and a paid amount then becomes a make-up slot you can book any time within ' + v.cd + ' days (next week or next month). A confirmed slot that is neither cancelled in time nor played expires: it is not refunded and any unpaid amount is still due. Make-up slots not used within ' + v.cd + ' days also expire.',
    'Conduct: Fighting, abuse, scolding, hitting anyone, alcohol, smoking and betting are not allowed at the net. The organisers may stop play and remove anyone who breaks these rules, without refund.',
    'Own risk: Cricket carries a risk of injury from the ball, bat or falls. You play at your own risk and are responsible for your own safety gear (helmet, pads and gloves are recommended). The organisers are not responsible for injuries, quarrels or fights between players, or loss of personal belongings.',
    'Damage: Any damage to the net, mat, stumps, lights or other property caused by you or your group must be paid for by you / your group. If it is not paid, the organisers may recover it through legal action.',
    'Pay later (credit): If the admin adds a session for you on credit, you agree to pay the full amount later. Your OTP acceptance is your written agreement. Unpaid dues may be recovered through legal action and new bookings may be blocked until dues are cleared.',
    'Minors: Players under 18 may play only with a parent/guardian\'s consent; the parent/guardian accepts these terms on their behalf.',
    'Your details & notifications: Your name, father\'s name, mobile, email, village and proof videos are used only for bookings, contact, make-up checks and recovering dues. They are not sold. If you allow notifications, the app sends reminders and fitness messages; you can turn them off in your phone settings.',
    'Acceptance: Accepting with an email OTP is your electronic agreement to these terms. A copy is emailed to you in English and Telugu. The organisers may update these terms; you will be asked to accept again.'
  ];
  const te = [
    'స్లాట్‌లు & సమయాలు: గంటకో స్లాట్. ' + seasonText(true) + '. ఫీజు: సోమవారం–శుక్రవారం ఒక్కొక్కరికి గంటకు ₹' + v.pw + '; శని, ఆదివారాలు, తెలంగాణ ప్రభుత్వ సెలవు రోజులు మరియు ఆ సెలవు తర్వాతి రోజు ₹' + v.pp + '. యాప్‌లో చూపే ఆఫర్‌లు కొంతకాలం ఈ ఫీజును తగ్గించవచ్చు. అడ్మిన్ అప్పు (క్రెడిట్) ఆమోదించకపోతే, ఆడే ముందే ఫీజు (UPI/నగదు) చెల్లించాలి.',
    'గ్రూప్ పరిమాణం: ఒక్కో స్లాట్‌కు ప్రామాణికం ' + cfg('STANDARD_PLAYERS') + ' మంది — దీనివల్ల ప్రతి గంటలో ప్రతి ఒక్కరికీ కనీసం 15 నిమిషాల బ్యాటింగ్, 15 నిమిషాల బౌలింగ్ లభిస్తుంది, నెట్లు కూడా ఎక్కువ కాలం మన్నుతాయి. గరిష్ఠంగా ' + v.mx + ' మంది ఆడవచ్చు; ' + cfg('STANDARD_PLAYERS') + ' మందికి మించిన ప్రతి ఆటగాడు ' + cfg('EXTRA_PERCENT') + '% అదనంగా చెల్లించాలి (సాధారణ, వారాంతపు లేదా ఆఫర్ ధరలపై). ఇప్పటికే బుక్ అయిన స్లాట్‌లో కొత్తవారు చేరాలంటే, అందులో ఉన్న సభ్యుడు ఆమోదించాలి. బుకింగ్‌కు స్నేహితులు లేదా అతిథులను చేర్చిన వ్యక్తి వారు ఈ నిబంధనలు పాటించేలా బాధ్యత వహించాలి; గ్రూప్‌లో ఎవరైనా అందరి తరఫున చెల్లించవచ్చు.',
    'డబ్బు తిరిగి ఇవ్వబడదు — బదులుగా మేకప్ స్లాట్: చెల్లించిన డబ్బు ఎప్పుడూ తిరిగి ఇవ్వబడదు. వర్షం లేదా ఇతర అంతరాయం వల్ల ఆట ఆగిపోతే, స్లాట్ తర్వాత ' + v.cl + ' గంటల లోపు యాప్‌లో చిన్న వీడియో/ఫోటో ఆధారం అప్‌లోడ్ చేయండి. అడ్మిన్ పరిశీలించి అంగీకరించిన తర్వాత, మీకు ఉచిత మేకప్ స్లాట్ లభిస్తుంది (తర్వాతి గంట, తర్వాతి రోజు లేదా మీకు నచ్చిన ఖాళీ స్లాట్), దాన్ని ' + v.cd + ' రోజుల లోపు వాడుకోవాలి. రాలేకపోతే, దయచేసి 4–5 గంటల ముందే చెప్పండి: స్లాట్‌కు ' + v.ch + ' గంటల ముందు వరకు యాప్‌లో రద్దు లేదా వాయిదా చేయవచ్చు; అప్పుడు చెల్లించిన మొత్తం మేకప్ స్లాట్‌గా మారుతుంది, దాన్ని ' + v.cd + ' రోజుల లోపు (వచ్చే వారం లేదా వచ్చే నెల) ఎప్పుడైనా బుక్ చేసుకోవచ్చు. సమయానికి రద్దు చేయకుండా, ఆడకుండా ఉన్న నిర్ధారిత స్లాట్ గడువు ముగుస్తుంది: డబ్బు తిరిగి ఇవ్వబడదు, చెల్లించాల్సిన మొత్తం చెల్లించాల్సిందే. ' + v.cd + ' రోజుల్లో వాడని మేకప్ స్లాట్‌లకు కూడా గడువు ముగుస్తుంది.',
    'ప్రవర్తన: నెట్ దగ్గర గొడవలు, తిట్టడం, ఎవరినైనా కొట్టడం, మద్యం, పొగ తాగడం, బెట్టింగ్ నిషేధం. ఈ నియమాలు ఉల్లంఘిస్తే ఆటను ఆపి, డబ్బు తిరిగి ఇవ్వకుండా బయటకు పంపే హక్కు నిర్వాహకులకు ఉంది.',
    'స్వంత బాధ్యత: క్రికెట్‌లో బంతి, బ్యాట్ లేదా పడిపోవడం వల్ల గాయాలయ్యే ప్రమాదం ఉంది. మీరు మీ స్వంత బాధ్యతతో ఆడుతున్నారు; హెల్మెట్, ప్యాడ్స్, గ్లవ్స్ వంటి రక్షణ సామగ్రి మీ బాధ్యత. ఆటగాళ్ల గాయాలు, గొడవలు, కొట్లాటలు లేదా వ్యక్తిగత వస్తువుల నష్టానికి నిర్వాహకులు బాధ్యులు కారు.',
    'నష్టం: మీరు లేదా మీ గ్రూప్ వల్ల నెట్, మ్యాట్, వికెట్లు, లైట్లు లేదా ఇతర ఆస్తికి నష్టం జరిగితే, ఆ ఖర్చు మీరే / మీ గ్రూపే చెల్లించాలి. చెల్లించకపోతే, నిర్వాహకులు చట్టపరమైన చర్యల ద్వారా వసూలు చేసుకోవచ్చు.',
    'తర్వాత చెల్లింపు (క్రెడిట్): అడ్మిన్ మీ పేరున క్రెడిట్‌పై సెషన్ జోడిస్తే, ఆ మొత్తాన్ని తర్వాత పూర్తిగా చెల్లిస్తానని మీరు అంగీకరిస్తున్నారు. మీ OTP అంగీకారమే మీ లిఖిత ఒప్పందం. బకాయిలు చెల్లించకపోతే చట్టపరంగా వసూలు చేయవచ్చు, బకాయి తీరే వరకు కొత్త బుకింగ్‌లు నిలిపివేయవచ్చు.',
    'మైనర్లు: 18 ఏళ్ల లోపు వారు తల్లిదండ్రులు/సంరక్షకుల అనుమతితోనే ఆడాలి; వారి తరఫున తల్లిదండ్రులు/సంరక్షకులు ఈ నిబంధనలు అంగీకరిస్తారు.',
    'మీ వివరాలు & నోటిఫికేషన్‌లు: మీ పేరు, తండ్రి పేరు, మొబైల్, ఇమెయిల్, ఊరు మరియు ఆధార వీడియోలు కేవలం బుకింగ్, సంప్రదింపు, మేకప్ పరిశీలన మరియు బకాయిల వసూలు కోసమే వాడతాం; ఎవరికీ అమ్మము. మీరు నోటిఫికేషన్‌లు అనుమతిస్తే, యాప్ రిమైండర్‌లు మరియు ఫిట్‌నెస్ సందేశాలు పంపుతుంది; ఫోన్ సెట్టింగ్స్‌లో ఆపవచ్చు.',
    'అంగీకారం: ఇమెయిల్ OTP ద్వారా అంగీకరించడమే ఈ నిబంధనలకు మీ ఎలక్ట్రానిక్ ఒప్పందం. దాని కాపీ ఇంగ్లీష్ మరియు తెలుగులో మీ ఇమెయిల్‌కు పంపబడుతుంది. నిర్వాహకులు నిబంధనలు మార్చవచ్చు; అప్పుడు మళ్లీ అంగీకరించమని అడుగుతాం.'
  ];
  return { version: cfg('TERMS_VERSION'), en: en, te: te };
}

function emailTermsCopy(u, extraTitle, extraLines) {
  const t = termsText();
  const li = function (arr) { return '<ol>' + arr.map(function (x) { return '<li style="margin-bottom:6px">' + x + '</li>'; }).join('') + '</ol>'; };
  MailApp.sendEmail({
    to: u.email, name: cfg('APP_NAME_EN'),
    subject: (extraTitle || 'Terms accepted') + ' — ' + cfg('APP_NAME_EN') + ' (' + t.version + ')',
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5"><h2 style="color:#0b6b3a">' + cfg('APP_NAME_EN') + ' / ' + cfg('APP_NAME_TE') + '</h2>' +
      '<p><b>Name / పేరు:</b> ' + esc(u.name) + ' &nbsp; <b>Father / తండ్రి:</b> ' + esc(u.fatherName) +
      '<br><b>Mobile:</b> ' + esc(u.mobile) + ' &nbsp; <b>Village / ఊరు:</b> ' + esc(u.village) +
      '<br><b>Accepted on / అంగీకరించిన సమయం:</b> ' + nowIST() + ' IST via email OTP</p>' +
      (extraLines ? '<div style="background:#fff6e0;padding:10px;border-radius:6px">' + extraLines + '</div>' : '') +
      '<h3>Terms & Conditions (English)</h3>' + li(t.en) + '<h3>నియమ నిబంధనలు (తెలుగు)</h3>' + li(t.te) +
      '<p style="color:#666">Keep this email as your copy. / ఈ ఇమెయిల్‌ను మీ కాపీగా ఉంచుకోండి.</p></div>'
  });
}

/* ============================== PUSH NOTIFICATIONS (Firebase) ============================== */

/** Firebase project id: Settings FCM_PROJECT (simple mode, uses this Google account) or from the FCM_SA service-account JSON. */
function fcmProject_() {
  const sa = PropertiesService.getScriptProperties().getProperty('FCM_SA');
  if (sa) { try { return JSON.parse(sa).project_id; } catch (e) {} }
  return cfg('FCM_PROJECT') || '';
}
function fcmAccessToken_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('fcm_at'); if (hit) return hit;
  const saJson = PropertiesService.getScriptProperties().getProperty('FCM_SA');
  if (!saJson) return cfg('FCM_PROJECT') ? ScriptApp.getOAuthToken() : null;
  const sa = JSON.parse(saJson);
  const enc = function (o) { return Utilities.base64EncodeWebSafe(JSON.stringify(o)).replace(/=+$/, ''); };
  const now = Math.floor(Date.now() / 1000);
  const head = enc({ alg: 'RS256', typ: 'JWT' });
  const claim = enc({ iss: sa.client_email, scope: 'https://www.googleapis.com/auth/firebase.messaging', aud: 'https://oauth2.googleapis.com/token', iat: now, exp: now + 3600 });
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeRsaSha256Signature(head + '.' + claim, sa.private_key)).replace(/=+$/, '');
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', { method: 'post', payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: head + '.' + claim + '.' + sig }, muteHttpExceptions: true });
  const tok = JSON.parse(res.getContentText()).access_token;
  if (tok) cache.put('fcm_at', tok, 3000);
  return tok || null;
}

/** Send to a list of Tokens rows. msgFn(lang) -> [title, body]. */
function pushTo(rows, msgFn, link) {
  if (!rows.length) return 0;
  const at = fcmAccessToken_(); if (!at) return 0;
  const pid = fcmProject_(); if (!pid) return 0;
  const url = 'https://fcm.googleapis.com/v1/projects/' + pid + '/messages:send';
  const reqs = rows.map(function (r) {
    const m = msgFn(r.lang === 'en' ? 'en' : 'te');
    return { url: url, method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + at, 'x-goog-user-project': pid }, muteHttpExceptions: true,
      payload: JSON.stringify({ message: { token: r.token, data: { title: m[0], body: m[1], link: link || cfg('APP_URL') || '' }, webpush: { headers: { Urgency: 'high', TTL: '3600' } } } }) };
  });
  let sent = 0;
  for (let i = 0; i < reqs.length; i += 50) {
    const res = UrlFetchApp.fetchAll(reqs.slice(i, i + 50));
    res.forEach(function (x, j) {
      const code = x.getResponseCode();
      if (code === 200) sent++;
      else if (code === 404 || code === 400) removeToken_(rows[i + j].token); // expired/uninstalled
    });
  }
  return sent;
}
function removeToken_(token) {
  const r = readAll('Tokens').find(function (x) { return x.token === token; });
  if (r) sheet('Tokens').deleteRow(r._row);
}
function tokensFor(userIds) { return readAll('Tokens').filter(function (t) { return userIds.indexOf(t.userId) >= 0; }); }
function pushUsers(userIds, msgFn, link) { try { return pushTo(tokensFor(userIds), msgFn, link); } catch (e) { return 0; } }
function pushAdmins(msgFn, link) { try { return pushTo(readAll('Tokens').filter(function (t) { return t.isAdmin === 'YES'; }), msgFn, link); } catch (e) { return 0; } }

function saveToken(p) {
  if (!p.fcmToken) throw new Error('No token');
  let userId = '', isAdmin = 'NO';
  if (readToken(p.adminToken) === 'ADMIN') isAdmin = 'YES';
  const uid = readToken(p.token); if (uid && uid !== 'ADMIN') userId = uid;
  const existing = readAll('Tokens').find(function (x) { return x.token === p.fcmToken; });
  const row = { token: p.fcmToken, userId: userId || (existing && existing.userId) || '', isAdmin: isAdmin === 'YES' || (existing && existing.isAdmin === 'YES') ? 'YES' : 'NO', lang: p.lang === 'en' ? 'en' : 'te', createdAt: nowIST() };
  if (existing) updateRow('Tokens', existing._row, row); else appendRow('Tokens', row);
  return { ok: true };
}

/** Runs every 30 minutes (trigger made by setup): slot reminders + motivation messages. */
function cron() {
  _cfgCache = null;
  const today = todayIST(), nowMs = Date.now();
  // 1) reminders
  const before = num('REMIND_BEFORE_MIN') * 60000;
  const users = userMap();
  readAll('Bookings').forEach(function (b) {
    if (b.status !== 'CONFIRMED' || b.guestName || b.remindedAt || (String(b.date) !== today && String(b.date) !== addDays(today, 1))) return;
    const st = slotStartMs(String(b.date), b.time);
    if (st - nowMs > 0 && st - nowMs <= before + 15 * 60000) {
      pushUsers([b.userId], function (l) {
        return l === 'en' ? ['🏏 Your net slot at ' + fmtTime(b.time), 'Get ready! Carry water and your kit. Tap for directions.']
                          : ['🏏 ' + fmtTimeTe(b.time) + ' కి మీ నెట్ స్లాట్', 'సిద్ధంగా ఉండండి! నీళ్లు, కిట్ తెచ్చుకోండి. దారి కోసం నొక్కండి.'];
      }, cfg('LOCATION_URL') || appUrl());
      updateRow('Bookings', b._row, { remindedAt: nowIST() });
    }
  });
  // 1b) after the slot: ask to share experience
  if (cfg('ASK_REVIEW') !== 'NO') {
    const reviewed = {}; readAll('Reviews').forEach(function (r) { reviewed[r.userId] = (reviewed[r.userId] || 0) + 1; });
    readAll('Bookings').forEach(function (b) {
      if (b.status !== 'CONFIRMED' || b.guestName || b.askedReviewAt || String(b.date) < addDays(today, -1)) return;
      const end = slotStartMs(String(b.date), b.time) + 3600000;
      if (nowMs - end >= 15 * 60000 && nowMs - end <= 6 * 3600000) {
        if (!reviewed[b.userId]) pushUsers([b.userId], function (l) {
          return l === 'en' ? ['How was your practice? ⭐', 'Share your experience and confidence — it helps others start too!']
                            : ['మీ ప్రాక్టీస్ ఎలా ఉంది? ⭐', 'మీ అనుభవం, ఆత్మవిశ్వాసం పంచుకోండి — ఇతరులకు స్ఫూర్తి!'];
        }, appUrl() + '?tab=my');
        updateRow('Bookings', b._row, { askedReviewAt: nowIST() });
      }
    });
  }
  // 2) motivation (once per configured hour per day)
  const hours = String(cfg('MOTIVATION_HOURS') || '').split(',').map(function (x) { return x.trim(); }).filter(String);
  const hourNow = String(Math.floor(nowMinIST() / 60));
  if (hours.indexOf(hourNow) >= 0) {
    const props = PropertiesService.getScriptProperties(), key = 'mot_' + today + '_' + hourNow;
    if (!props.getProperty(key)) {
      props.setProperty(key, '1');
      const idx = (Number(today.replace(/-/g, '')) + Number(hourNow)) % MOTIVATION.en.length;
      pushTo(readAll('Tokens'), function (l) { return MOTIVATION[l][idx]; });
    }
  }
  // 3) expire old make-up credits
  readAll('Credits').forEach(function (c) {
    if (c.status === 'APPROVED' && !c.usedBookingId && c.expiresOn && c.expiresOn < today) updateRow('Credits', c._row, { status: 'EXPIRED' });
  });
}

/* ============================== USERS ============================== */

function publicUser(u) {
  return { id: u.id, name: u.name, fatherName: u.fatherName, mobile: u.mobile, email: u.email, village: u.village, address: u.address, needsTerms: u.termsVersion !== cfg('TERMS_VERSION') };
}

function register(p) {
  const email = cleanEmail(p.email), mobile = cleanMobile(p.mobile);
  if (!p.name || !p.fatherName || !p.village) throw new Error('Name, father name and village are required');
  if (mobile.length !== 10) throw new Error('Enter a 10-digit mobile number');
  if (!p.acceptTerms) throw new Error('Please accept the terms');
  const users = readAll('Users');
  if (users.some(function (u) { return u.email === email; })) throw new Error('This email is already registered. Please login.');
  if (users.some(function (u) { return u.mobile === mobile; })) throw new Error('This mobile is already registered. Please login.');
  verifyOtp(email, 'register', p.otp);
  const u = { id: id('U'), name: String(p.name).trim(), fatherName: String(p.fatherName).trim(), mobile: mobile, email: email,
    village: String(p.village).trim(), address: String(p.address || '').trim(), isMinorGuardian: p.minor ? 'YES' : 'NO',
    createdAt: nowIST(), termsVersion: cfg('TERMS_VERSION'), termsAcceptedAt: nowIST(), status: 'ACTIVE', lang: p.lang === 'en' ? 'en' : 'te' };
  appendRow('Users', u);
  audit(u.id, 'REGISTER_TERMS_ACCEPTED', { version: u.termsVersion, minorGuardian: u.isMinorGuardian });
  try { emailTermsCopy(u, 'Welcome! Terms accepted'); } catch (e) { audit('SYSTEM', 'EMAIL_FAIL', { e: String(e) }); }
  return { token: makeToken(u.id, 90), user: publicUser(u) };
}

function findUserByLogin(login) {
  const s = String(login || '').trim().toLowerCase(), m = cleanMobile(s);
  return readAll('Users').find(function (u) { return u.email === s || (m.length === 10 && u.mobile === m); });
}
function maskEmail(e) { const p = e.split('@'); return p[0].slice(0, 2) + '***@' + p[1]; }

function loginOtp(p) {
  const u = findUserByLogin(p.login);
  if (!u) throw new Error('Not registered. Please register first. / నమోదు కాలేదు, ముందు నమోదు చేసుకోండి.');
  if (isExempt(u.email)) return { exempt: true, emailHint: maskEmail(u.email) };
  sendOtp({ email: u.email, purpose: 'login' });
  return { sent: true, emailHint: maskEmail(u.email) };
}
function login(p) {
  const u = findUserByLogin(p.login);
  if (!u) throw new Error('Not registered');
  verifyOtp(u.email, 'login', p.otp);
  audit(u.id, 'LOGIN', {});
  return { token: makeToken(u.id, 90), user: publicUser(u) };
}
function acceptNewTerms(p) {
  const u = requireUser(p);
  verifyOtp(u.email, 'register', p.otp);
  updateRow('Users', u._row, { termsVersion: cfg('TERMS_VERSION'), termsAcceptedAt: nowIST() });
  audit(u.id, 'TERMS_REACCEPTED', { version: cfg('TERMS_VERSION') });
  try { emailTermsCopy(u, 'Updated terms accepted'); } catch (e) {}
  return { ok: true };
}

/* ============================== SLOTS ============================== */

const ACTIVE = ['CONFIRMED', 'CREDIT_PENDING'];          // take a place in the slot
const LIVE = ['CONFIRMED', 'CREDIT_PENDING', 'PENDING'];  // user is "in" or waiting

function isPast(dateStr, time) {
  const t = todayIST();
  if (dateStr < t) return true;
  if (dateStr > t) return false;
  return toMin(time) <= nowMinIST(); // a running slot is closed for new bookings
}
function blocksFor(dateStr) { return readAll('Blocks').filter(function (b) { return String(b.date) === dateStr; }); }
function sameSlot(b, dateStr, time) { return String(b.date) === dateStr && normTime(b.time) === normTime(time); }
function memberBookings(dateStr, time, all) {
  return (all || readAll('Bookings')).filter(function (b) { return sameSlot(b, dateStr, time) && ACTIVE.indexOf(b.status) >= 0; });
}

function getDay(p) {
  const dateStr = p.date || todayIST();
  const uid = readToken(p.token);
  const users = userMap();
  const all = readAll('Bookings').filter(function (b) { return String(b.date) === dateStr; });
  const blocks = blocksFor(dateStr), pi = priceInfo(dateStr), season = seasonFor(dateStr);
  const slots = slotTimes(dateStr).map(function (tm) {
    const here = all.filter(function (b) { return normTime(b.time) === tm; });
    const members = here.filter(function (b) { return ACTIVE.indexOf(b.status) >= 0; });
    const blk = blocks.find(function (b) { return String(b.time) === 'ALL' || normTime(b.time) === tm; });
    const mine = here.find(function (b) { return b.userId === uid && !b.guestName && LIVE.indexOf(b.status) >= 0; });
    return {
      time: tm, count: members.length, pendingCount: here.filter(function (b) { return b.status === 'PENDING'; }).length,
      max: num('MAX_PLAYERS'), min: num('MIN_PLAYERS'), past: isPast(dateStr, tm), blocked: blk ? (blk.reason || 'Closed') : '',
      myStatus: mine ? mine.status : '', myBookingId: mine ? mine.id : '',
      standard: num('STANDARD_PLAYERS'),
      members: members.map(function (b) { const u = users[b.userId] || {}; return { name: b.guestName ? b.guestName : String(u.name || '').split(' ')[0], village: b.guestName ? 'guest' : (u.village || ''), role: b.role }; })
    };
  });
  const po = pairOfferFor(dateStr, null, null, uid && uid !== 'ADMIN' ? uid : null);
  const pairOffer = po ? { id: po.id, titleEn: po.titleEn, titleTe: po.titleTe, each: po.each, pair: po.pair, regularPair: po.regularPair, spotsLeft: po.spotsLeft, maxMembers: po.maxMembers,
    canUse: uid && uid !== 'ADMIN' ? !canUseOffer(po, uid) : (po.spotsLeft === null || po.spotsLeft > 0) } : null;
  return { date: dateStr, price: pi.price, peak: pi.peak, reason: pi.reason, regular: pi.regular || '', offer: pi.offer || '', offerTe: pi.offerTe || '', season: season, slots: slots, pairOffer: pairOffer };
}

function checkBookable(dateStr, time, ignoreWindow) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) throw new Error('Bad date');
  time = normTime(time);
  if (slotTimes(dateStr).indexOf(time) < 0) throw new Error('Outside timings for this season');
  if (isPast(dateStr, time)) throw new Error('This slot time has already passed');
  if (!ignoreWindow && dateStr > addDays(todayIST(), num('DAYS_AHEAD'))) throw new Error('Booking opens ' + cfg('DAYS_AHEAD') + ' days in advance');
  const blk = blocksFor(dateStr).find(function (b) { return String(b.time) === 'ALL' || normTime(b.time) === time; });
  if (blk) throw new Error('Slot closed: ' + (blk.reason || 'by admin'));
  return time;
}

function availableCredit(userId, creditId, all) {
  const today = todayIST();
  return (all || readAll('Credits')).find(function (c) {
    return c.id === creditId && c.userId === userId && c.status === 'APPROVED' && !c.usedBookingId && (!c.expiresOn || c.expiresOn >= today);
  });
}

function book(p) {
  const u = requireUser(p);
  if (u.termsVersion !== cfg('TERMS_VERSION')) throw new Error('TERMS_REQUIRED');
  const role = ['BAT', 'BOWL', 'BOTH'].indexOf(p.role) >= 0 ? p.role : 'BOTH';
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    _cfgCache = null;
    const time = checkBookable(p.date, p.time);
    const all = readAll('Bookings');
    let credit = null;
    if (p.creditId) {
      credit = availableCredit(u.id, p.creditId);
      if (!credit) throw new Error('This make-up credit is not available');
    } else if (all.some(function (b) { return b.userId === u.id && b.payment === 'CREDIT' && ['CONFIRMED', 'RAIN_OFF'].indexOf(b.status) >= 0 && b.date < addDays(todayIST(), -30); })) {
      throw new Error('Please clear your pending dues first / ముందు బకాయి చెల్లించండి');
    }
    const here = all.filter(function (b) { return sameSlot(b, p.date, time); });
    if (here.some(function (b) { return b.userId === u.id && !b.guestName && LIVE.indexOf(b.status) >= 0; })) throw new Error('You already booked / requested this slot');
    const members = here.filter(function (b) { return ACTIVE.indexOf(b.status) >= 0; });
    if (members.length >= num('MAX_PLAYERS')) throw new Error('Slot is full / స్లాట్ నిండిపోయింది');
    const status = members.length === 0 ? 'CONFIRMED' : 'PENDING';
    const b = { id: id('B'), date: p.date, time: time, userId: u.id, role: role, status: status,
      price: credit ? 0 : posPrice(priceInfo(p.date).price, members.length + 1), payment: credit ? 'MAKEUP' : 'UNPAID', payMethod: '', addedBy: 'SELF', bookedBy: u.id,
      approvedBy: status === 'CONFIRMED' ? 'FIRST_BOOKER' : '', creditConsentAt: '', creditId: credit ? credit.id : '',
      note: (credit ? 'Make-up for ' + credit.date + ' ' + credit.time + '. ' : '') + String(p.note || '').slice(0, 200), remindedAt: '', createdAt: nowIST(), updatedAt: nowIST() };
    appendRow('Bookings', b);
    if (credit) updateRow('Credits', credit._row, { usedBookingId: b.id });
    audit(u.id, 'BOOK', { id: b.id, date: b.date, time: time, status: status, credit: b.creditId });
    const url = appUrl();
    if (status === 'PENDING') {
      const users = userMap();
      members.forEach(function (m) {
        const mu = users[m.userId]; if (!mu) return;
        try {
          MailApp.sendEmail({ to: mu.email, name: cfg('APP_NAME_EN'),
            subject: 'Approve ' + u.name + ' to join your ' + fmtTime(time) + ' slot on ' + p.date,
            htmlBody: '<div style="font-family:Arial;font-size:15px"><p><b>' + esc(u.name) + '</b> (s/o ' + esc(u.fatherName) + ', ' + esc(u.village) + ') wants to join your slot <b>' + p.date + ' ' + fmtTime(time) + '</b> as <b>' + role + '</b>.</p>' +
              '<p><b>' + esc(u.name) + '</b> మీ స్లాట్‌లో చేరాలనుకుంటున్నారు. ఆమోదించండి లేదా తిరస్కరించండి.</p>' +
              '<p><a href="' + url + '?req=' + b.id + '" style="background:#0b6b3a;color:#fff;padding:10px 16px;border-radius:6px;text-decoration:none">Open app to Approve / ఆమోదించండి</a></p></div>' });
        } catch (e) {}
      });
      pushUsers(members.map(function (m) { return m.userId; }), function (l) {
        return l === 'en' ? ['🔔 Join request', u.name + ' wants to join your ' + fmtTime(time) + ' slot (' + p.date + '). Tap to approve.']
                          : ['🔔 చేరిక అభ్యర్థన', u.name + ' మీ ' + fmtTimeTe(time) + ' స్లాట్‌లో (' + p.date + ') చేరాలనుకుంటున్నారు. ఆమోదించండి.'];
      }, url + '?req=' + b.id);
    }
    notifyAdmin('New ' + status + ' booking: ' + u.name + ' ' + p.date + ' ' + fmtTime(time) + (credit ? ' (make-up)' : ''));
    return { booking: b, needsApproval: status === 'PENDING', shareText: shareText(u, b, url) };
  } finally { lock.releaseLock(); }
}

function shareText(u, b, url) {
  const when = b.date + ' ' + fmtTime(b.time);
  if (b.status === 'PENDING')
    return '🏏 ' + u.name + ' wants to join our net slot ' + when + '. Please approve: ' + url + '?req=' + b.id +
      '\n🏏 ' + u.name + ' మన నెట్ స్లాట్ (' + when + ') లో చేరాలనుకుంటున్నారు. ఆమోదించండి: ' + url + '?req=' + b.id;
  return '🏏 I booked the cricket net ' + when + '. Join me, max ' + cfg('MAX_PLAYERS') + ' players: ' + url + '?d=' + b.date + '&t=' + b.time +
    '\n🏏 నేను క్రికెట్ నెట్ ' + when + ' బుక్ చేశాను. నాతో ఆడటానికి రండి: ' + url + '?d=' + b.date + '&t=' + b.time;
}

function appUrl() { const u = cfg('APP_URL'); if (u) return u.replace(/\/?$/, '/'); try { return ScriptApp.getService().getUrl(); } catch (e) { return ''; } }

function notifyAdmin(msg) {
  pushAdmins(function () { return ['🏏 Net admin', msg]; }, appUrl() + 'admin/');
  const to = cfg('ADMIN_EMAIL'); if (!to) return;
  try { MailApp.sendEmail(to, '[Net] ' + msg, msg + '\n\n' + appUrl() + 'admin/'); } catch (e) {}
}

/** When a make-up booking is cancelled/rejected, give the credit back. */
function releaseCredit(b) {
  if (b.payment !== 'MAKEUP' || !b.creditId) return;
  const c = readAll('Credits').find(function (x) { return x.id === b.creditId && x.usedBookingId === b.id; });
  if (c) updateRow('Credits', c._row, { usedBookingId: '' });
}

function decide(p) {
  const u = requireUser(p);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const all = readAll('Bookings');
    const req = all.find(function (b) { return b.id === p.bookingId; });
    if (!req || req.status !== 'PENDING') throw new Error('This request is no longer pending');
    const members = memberBookings(String(req.date), req.time, all);
    if (!members.some(function (m) { return m.userId === u.id; })) throw new Error('Only players of this slot can approve');
    const group = [req].concat(pairMates(req, all).filter(function (x) { return x.status === 'PENDING'; }));
    if (p.approve) {
      if (members.length + group.length > num('MAX_PLAYERS')) throw new Error('Slot is full');
      group.forEach(function (g) { updateRow('Bookings', g._row, { status: 'CONFIRMED', approvedBy: u.id, updatedAt: nowIST() }); });
    } else {
      group.forEach(function (g) { updateRow('Bookings', g._row, { status: 'REJECTED', approvedBy: u.id, updatedAt: nowIST() }); releaseCredit(g); });
    }
    if (group.length > 1) pushUsers(group.slice(1).map(function (g) { return g.userId; }), function (l) {
      return p.approve ? (l === 'en' ? ['✅ You are in!', 'Approved for ' + req.date + ' ' + fmtTime(req.time)] : ['✅ మీరు చేరారు!', req.date + ' ' + fmtTimeTe(req.time) + ' కి ఆమోదం లభించింది'])
                       : (l === 'en' ? ['Request not approved', 'Try another slot.'] : ['అభ్యర్థన ఆమోదించబడలేదు', 'వేరే స్లాట్ ప్రయత్నించండి.']);
    });
    audit(u.id, p.approve ? 'APPROVE' : 'REJECT', { id: req.id });
    const ru = readAll('Users').find(function (x) { return x.id === req.userId; });
    const when = req.date + ' ' + fmtTime(req.time);
    pushUsers([req.userId], function (l) {
      return p.approve ? (l === 'en' ? ['✅ You are in!', 'Approved for ' + when + '. See you at the net.'] : ['✅ మీరు చేరారు!', when + ' కి ఆమోదం లభించింది. నెట్ దగ్గర కలుద్దాం.'])
                       : (l === 'en' ? ['Request not approved', 'Try another slot for ' + req.date + '.'] : ['అభ్యర్థన ఆమోదించబడలేదు', 'వేరే స్లాట్ ప్రయత్నించండి.']);
    });
    if (ru) try { MailApp.sendEmail(ru.email, (p.approve ? 'Approved ✅ ' : 'Not approved ❌ ') + when, (p.approve ? 'You are in! / మీ చేరిక ఆమోదించబడింది!' : 'Your join request was not approved. / మీ అభ్యర్థన ఆమోదించబడలేదు.') + '\n' + appUrl()); } catch (e) {}
    return { ok: true };
  } finally { lock.releaseLock(); }
}

function getRequest(p) {
  const u = requireUser(p);
  const all = readAll('Bookings');
  const b = all.find(function (x) { return x.id === p.bookingId; });
  if (!b) throw new Error('Request not found');
  const ru = readAll('Users').find(function (x) { return x.id === b.userId; }) || {};
  const members = memberBookings(String(b.date), b.time, all);
  const um = userMap(); const pm = pairMates(b, all).map(function (x) { return displayName(x, um); });
  return { id: b.id, date: b.date, time: b.time, role: b.role, status: b.status, name: ru.name + (pm.length ? ' + ' + pm.join(', ') : ''), fatherName: ru.fatherName, village: ru.village,
    canDecide: b.status === 'PENDING' && members.some(function (m) { return m.userId === u.id; }) };
}

function owes(b) {
  return ['CONFIRMED', 'RAIN_OFF', 'NO_SHOW'].indexOf(b.status) >= 0 &&
    (b.payment === 'CREDIT' || (b.payment === 'UNPAID' && isPast(String(b.date), b.time)));
}

function myData(p) {
  const u = requireUser(p);
  const all = readAll('Bookings'), users = userMap(), credits = readAll('Credits').filter(function (c) { return c.userId === u.id; });
  const claimWin = num('CLAIM_HOURS') * 3600000;
  const myReviews = readAll('Reviews').filter(function (r) { return r.userId === u.id; });
  const mine = all.filter(function (b) { return b.userId === u.id && !b.guestName; })
    .sort(function (a, b) { return (b.date + b.time).localeCompare(a.date + a.time); }).slice(0, 60)
    .map(function (b) {
      const mates = memberBookings(String(b.date), b.time, all).map(function (m) { const mu = users[m.userId] || {}; return { name: m.guestName || mu.name, role: m.role, mobile: m.userId === u.id || m.guestName ? '' : mu.mobile }; });
      const grp = b.pairId ? all.filter(function (x) { return x.pairId === b.pairId && LIVE.concat(['RAIN_OFF']).indexOf(x.status) >= 0; }) : [];
      const start = slotStartMs(String(b.date), b.time);
      const claim = credits.find(function (c) { return c.bookingId === b.id; });
      return { id: b.id, date: b.date, time: normTime(b.time), role: b.role, status: b.status, price: Number(b.price), payment: b.payment, addedBy: b.addedBy,
        canReview: ['CONFIRMED', 'RAIN_OFF'].indexOf(b.status) >= 0 && Date.now() > start + 3600000 && !myReviews.some(function (r) { return r.bookingId === b.id; }),
        past: isPast(String(b.date), b.time), mates: mates, claim: claim ? claim.status : '', pairWith: b.offerId ? pairMates(b, all).map(function (x) { return displayName(x, users); }).join(', ') : '', offer: !!b.offerId,
        isBooker: !b.bookedBy || b.bookedBy === u.id, group: grp.map(function (x) { return { name: displayName(x, users), price: Number(x.price), guest: !!x.guestName, payment: x.payment, status: x.status }; }),
        groupTotal: grp.reduce(function (s, x) { return s + Number(x.price || 0); }, 0), groupDue: grp.filter(function (x) { return x.payment === 'UNPAID' || x.payment === 'CREDIT'; }).reduce(function (s, x) { return s + Number(x.price || 0); }, 0),
        canClaim: b.status === 'CONFIRMED' && !claim && Date.now() >= start && Date.now() <= start + 3600000 + claimWin };
    });
  const mySlots = all.filter(function (b) { return b.userId === u.id && ACTIVE.indexOf(b.status) >= 0 && !isPast(String(b.date), b.time); });
  const seenPair = {};
  const requests = all.filter(function (b) {
    if (b.status !== 'PENDING' || !mySlots.some(function (s) { return sameSlot(b, String(s.date), s.time); })) return false;
    if (b.pairId) { if (seenPair[b.pairId]) return false; seenPair[b.pairId] = 1; }
    return true;
  }).map(function (b) { const ru = users[b.userId] || {}; const pm = pairMates(b, all).map(function (x) { return displayName(x, users); });
    return { id: b.id, date: b.date, time: normTime(b.time), role: b.role, name: displayName(b, users) + (pm.length ? ' + ' + pm.join(', ') : ''), fatherName: ru.fatherName, village: ru.village }; });
  const dues = all.filter(function (b) { return b.userId === u.id && owes(b); }).reduce(function (s, b) { return s + Number(b.price || 0); }, 0);
  const today = todayIST();
  const creditList = credits.map(function (c) {
    const usable = c.status === 'APPROVED' && !c.usedBookingId && (!c.expiresOn || c.expiresOn >= today);
    return { id: c.id, date: c.date, time: c.time, reason: c.reason, status: usable ? 'AVAILABLE' : (c.usedBookingId ? 'USED' : c.status), expiresOn: c.expiresOn };
  }).sort(function (a, b) { return a.status === 'AVAILABLE' ? -1 : 1; });
  return { user: publicUser(u), bookings: mine, requests: requests, dues: dues, credits: creditList };
}

function cancel(p) {
  const u = requireUser(p);
  const b = readAll('Bookings').find(function (x) { return x.id === p.bookingId && x.userId === u.id; });
  if (!b) throw new Error('Booking not found');
  if (LIVE.indexOf(b.status) < 0) throw new Error('Already ' + b.status);
  const start = slotStartMs(String(b.date), b.time);
  if (b.status !== 'PENDING' && start - Date.now() < num('CANCEL_HOURS') * 3600000)
    throw new Error('Cancellation closes ' + cfg('CANCEL_HOURS') + ' hours before the slot. If rain stops play, upload proof after the slot.');
  updateRow('Bookings', b._row, { status: 'CANCELLED', updatedAt: nowIST() });
  releaseCredit(b);
  const wholeGroup = !!b.offerId || !b.bookedBy || b.bookedBy === u.id;
  pairMates(b).forEach(function (x) {
    if (LIVE.indexOf(x.status) < 0 || !wholeGroup) return;
    updateRow('Bookings', x._row, { status: 'CANCELLED', updatedAt: nowIST() });
    if (!x.guestName) pushUsers([x.userId], function (l) { return l === 'en' ? ['Slot cancelled', u.name + ' cancelled the group slot ' + b.date + ' ' + fmtTime(b.time)] : ['స్లాట్ రద్దు', u.name + ' ' + b.date + ' ' + fmtTimeTe(b.time) + ' గ్రూప్ స్లాట్ రద్దు చేశారు']; });
    releaseCredit(x);
    if (x.payment === 'PAID') createCredit(x, 'CANCEL', '', '', 'Group cancelled in time — kept as make-up', 'SYSTEM');
  });
  let made = false;
  if (b.payment === 'PAID') { createCredit(b, 'CANCEL', '', '', 'Cancelled in time — paid amount kept as make-up', 'SYSTEM'); made = true; }
  audit(u.id, 'CANCEL', { id: b.id, payment: b.payment, makeup: made });
  notifyAdmin('Cancelled: ' + u.name + ' ' + b.date + ' ' + fmtTime(b.time) + (made ? ' (paid → make-up credit)' : ''));
  return { ok: true, makeup: made };
}

/* ============================== RAIN / DISTURBANCE MAKE-UP ============================== */

function proofFolder() {
  const props = PropertiesService.getScriptProperties();
  const fid = props.getProperty('PROOF_FOLDER');
  if (fid) { try { return DriveApp.getFolderById(fid); } catch (e) {} }
  const f = DriveApp.createFolder('Cricket Net — Rain proofs');
  props.setProperty('PROOF_FOLDER', f.getId());
  return f;
}

function createCredit(b, reason, url, fileId, note, decidedBy, statusOverride) {
  const approved = !statusOverride || statusOverride === 'APPROVED';
  const c = { id: id('C'), bookingId: b.id, userId: b.userId, date: b.date, time: normTime(b.time), reason: reason, proofUrl: url || '', proofFileId: fileId || '',
    note: note || '', status: statusOverride || 'APPROVED', createdAt: nowIST(), decidedAt: approved ? nowIST() : '', decidedBy: approved ? decidedBy : '',
    usedBookingId: '', expiresOn: approved ? addDays(todayIST(), num('CREDIT_DAYS')) : '' };
  appendRow('Credits', c);
  return c;
}

/** Player uploads a short video/photo proof that rain/disturbance stopped play. */
function claimMakeup(p) {
  const u = requireUser(p);
  const b = readAll('Bookings').find(function (x) { return x.id === p.bookingId && x.userId === u.id; });
  if (!b || b.status !== 'CONFIRMED') throw new Error('Booking not found');
  const start = slotStartMs(String(b.date), b.time);
  if (Date.now() < start) throw new Error('You can upload proof only after your slot starts');
  if (Date.now() > start + 3600000 + num('CLAIM_HOURS') * 3600000) throw new Error('Proof upload time is over (' + cfg('CLAIM_HOURS') + ' hours after slot)');
  if (readAll('Credits').some(function (c) { return c.bookingId === b.id; })) throw new Error('Proof already submitted for this booking');
  if (!p.fileData) throw new Error('Please attach a short video or photo');
  const bytes = Utilities.base64Decode(String(p.fileData).replace(/^data:[^,]+,/, ''));
  if (bytes.length > num('MAX_VIDEO_MB') * 1024 * 1024) throw new Error('File too big. Max ' + cfg('MAX_VIDEO_MB') + ' MB — record 10–20 seconds only.');
  const mime = /^(video|image)\//.test(p.mimeType || '') ? p.mimeType : 'video/mp4';
  const name = b.date + '_' + normTime(b.time).replace(':', '') + '_' + u.name.replace(/[^A-Za-z0-9]+/g, '_') + '_' + (p.fileName || 'proof');
  const file = proofFolder().createFile(Utilities.newBlob(bytes, mime, name));
  const c = createCredit(b, p.reason === 'DISTURBANCE' ? 'DISTURBANCE' : 'RAIN', file.getUrl(), file.getId(), String(p.note || '').slice(0, 300), '', 'PENDING');
  audit(u.id, 'MAKEUP_CLAIM', { credit: c.id, booking: b.id, file: file.getId() });
  notifyAdmin('Proof uploaded for make-up: ' + u.name + ' ' + b.date + ' ' + fmtTime(b.time) + ' (' + c.reason + ')');
  return { credit: c };
}

/* ============================== PAY-LATER CONSENT ============================== */

function creditConsent(p) {
  const u = requireUser(p);
  const b = readAll('Bookings').find(function (x) { return x.id === p.bookingId && x.userId === u.id; });
  if (!b || b.status !== 'CREDIT_PENDING') throw new Error('Nothing to accept');
  verifyOtp(u.email, 'credit', p.otp);
  updateRow('Bookings', b._row, { status: 'CONFIRMED', payment: 'CREDIT', creditConsentAt: nowIST(), updatedAt: nowIST() });
  audit(u.id, 'CREDIT_CONSENT', { id: b.id, amount: b.price, date: b.date, time: b.time });
  try {
    emailTermsCopy(u, 'Pay-later agreement accepted', '<b>Pay-later agreement / తర్వాత చెల్లింపు ఒప్పందం</b><br>Session: ' + b.date + ' ' + fmtTime(b.time) +
      '<br>Amount / మొత్తం: <b>₹' + b.price + '</b> — added by admin on credit. I agree to pay this amount later.<br>ఈ మొత్తాన్ని తర్వాత చెల్లిస్తానని నేను అంగీకరిస్తున్నాను.');
  } catch (e) {}
  return { ok: true };
}
function creditOtp(p) { const u = requireUser(p); if (isExempt(u.email)) return { exempt: true }; return sendOtp({ email: u.email, purpose: 'credit' }); }
function termsOtp(p) { const u = requireUser(p); if (isExempt(u.email)) return { exempt: true }; return sendOtp({ email: u.email, purpose: 'register' }); }

/* ============================== ADMIN ============================== */

function adminLogin(p) {
  if (cfg('ADMIN_PIN') === 'change-me-now') throw new Error('PIN_NOT_SET');
  if (!p.pin || String(p.pin) !== String(cfg('ADMIN_PIN'))) { audit('ADMIN?', 'ADMIN_LOGIN_FAIL', {}); throw new Error('Wrong PIN'); }
  audit('ADMIN', 'ADMIN_LOGIN', {});
  return { adminToken: makeToken('ADMIN', 30) };
}

/** Owner sets or resets the admin PIN in the app: OTP goes to ADMIN_EMAIL (never skipped). */
function adminPinOtp(p) {
  const to = cleanEmail(cfg('ADMIN_EMAIL'));
  if (!to) throw new Error('ADMIN_EMAIL is not set in the Settings tab');
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('rl_adminpin') || 0);
  if (n >= 5) throw new Error('Too many requests. Try again after 1 hour.');
  cache.put('rl_adminpin', String(n + 1), 3600);
  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put('otp_adminpin', code, 600);
  MailApp.sendEmail({ to: to, name: cfg('APP_NAME_EN'), subject: cfg('APP_NAME_EN') + ' admin PIN code: ' + code,
    htmlBody: '<div style="font-family:Arial;font-size:15px"><p>Code to set your admin PIN / అడ్మిన్ PIN సెట్ చేయడానికి కోడ్:</p><p style="font-size:28px;letter-spacing:6px"><b>' + code + '</b></p><p>Valid 10 minutes. If you did not ask for this, ignore this email.</p></div>' });
  audit('ADMIN?', 'ADMIN_PIN_OTP', {});
  return { sentTo: maskEmail(to) };
}
function adminSetPin(p) {
  const cache = CacheService.getScriptCache(), want = cache.get('otp_adminpin');
  if (!want || String(p.otp || '').trim() !== want) throw new Error('Wrong or expired code');
  const pin = String(p.newPin || '').trim();
  if (!/^\d{4,8}$/.test(pin)) throw new Error('PIN must be 4 to 8 digits');
  cache.remove('otp_adminpin');
  const row = readAll('Settings').find(function (r) { return r.key === 'ADMIN_PIN'; });
  if (row) updateRow('Settings', row._row, { value: pin }); else appendRow('Settings', { key: 'ADMIN_PIN', value: pin, help: 'Admin PIN' });
  _cfgCache = null;
  audit('ADMIN', 'ADMIN_PIN_SET', {});
  return { adminToken: makeToken('ADMIN', 30) };
}

function adminDay(p) {
  requireAdmin(p);
  const dateStr = p.date || todayIST(), users = userMap();
  const credits = readAll('Credits');
  const list = readAll('Bookings').filter(function (b) { return String(b.date) === dateStr && ['CANCELLED', 'REJECTED'].indexOf(b.status) < 0; })
    .sort(function (a, b) { return normTime(a.time).localeCompare(normTime(b.time)); })
    .map(function (b) { const u = users[b.userId] || {}; const c = credits.find(function (x) { return x.bookingId === b.id; });
      return { id: b.id, time: normTime(b.time), name: b.guestName ? b.guestName + ' (guest of ' + u.name + ')' : u.name, fatherName: b.guestName ? '' : u.fatherName, mobile: u.mobile, village: u.village, role: b.role, status: b.status,
        price: Number(b.price), payment: b.payment, payMethod: b.payMethod, addedBy: b.addedBy, claim: c ? c.status : '', pair: !!b.pairId, offer: !!b.offerId }; });
  const collected = list.filter(function (b) { return b.payment === 'PAID'; }).reduce(function (s, b) { return s + b.price; }, 0);
  return { date: dateStr, price: priceInfo(dateStr), season: seasonFor(dateStr), times: slotTimes(dateStr), list: list, blocks: blocksFor(dateStr), collected: collected };
}

function adminUsers(p) {
  requireAdmin(p);
  const q = String(p.q || '').toLowerCase();
  return readAll('Users').filter(function (u) { return !q || [u.name, u.fatherName, u.mobile, u.email, u.village].join(' ').toLowerCase().indexOf(q) >= 0; })
    .slice(0, 50).map(function (u) { return { id: u.id, name: u.name, fatherName: u.fatherName, mobile: u.mobile, email: u.email, village: u.village, status: u.status }; });
}

function waLink(mobile, text) { return 'https://wa.me/91' + cleanMobile(mobile) + '?text=' + encodeURIComponent(text); }

function adminAddBooking(p) {
  requireAdmin(p);
  const u = readAll('Users').find(function (x) { return x.id === p.userId; });
  if (!u) throw new Error('Player not found (ask them to register first)');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const time = checkBookable(p.date, p.time, true);
    const members = memberBookings(p.date, time);
    if (members.length >= num('MAX_PLAYERS')) throw new Error('Slot is full');
    if (members.some(function (m) { return m.userId === u.id; })) throw new Error('Already in this slot');
    const credit = p.payMode === 'CREDIT';
    const b = { id: id('B'), date: p.date, time: time, userId: u.id, role: p.role || 'BOTH', status: credit ? 'CREDIT_PENDING' : 'CONFIRMED',
      price: p.price ? Number(p.price) : posPrice(priceInfo(p.date).price, members.length + 1), payment: credit ? 'CREDIT' : (p.payMode === 'PAID' ? 'PAID' : 'UNPAID'),
      payMethod: p.payMode === 'PAID' ? (p.payMethod || 'CASH') : '', addedBy: 'ADMIN', approvedBy: 'ADMIN', creditConsentAt: '', creditId: '',
      note: credit ? 'Added by admin on credit' : 'Added by admin', remindedAt: '', createdAt: nowIST(), updatedAt: nowIST() };
    appendRow('Bookings', b);
    audit('ADMIN', 'ADMIN_ADD', { id: b.id, user: u.id, payMode: p.payMode });
    const when = b.date + ' ' + fmtTime(time);
    if (credit) {
      try { MailApp.sendEmail({ to: u.email, name: cfg('APP_NAME_EN'), subject: 'Please accept pay-later: ₹' + b.price + ' for ' + when,
        htmlBody: '<p>Admin added a net session for you on credit (₹' + b.price + '). Open the app → My Bookings → <b>Accept pay later</b> with OTP.</p><p>అడ్మిన్ మీ పేరున క్రెడిట్‌పై సెషన్ జోడించారు (₹' + b.price + '). యాప్ → నా బుకింగ్‌లు → <b>తర్వాత చెల్లింపు అంగీకరించండి</b>.</p><p><a href="' + appUrl() + '?tab=my">' + appUrl() + '</a></p>' }); } catch (e) {}
      pushUsers([u.id], function (l) { return l === 'en' ? ['Accept pay-later', 'Admin added ' + when + ' on credit (₹' + b.price + '). Tap to accept with OTP.'] : ['తర్వాత చెల్లింపు అంగీకరించండి', 'అడ్మిన్ ' + when + ' క్రెడిట్‌పై జోడించారు (₹' + b.price + '). OTP తో అంగీకరించండి.']; }, appUrl() + '?tab=my');
    } else {
      pushUsers([u.id], function (l) { return l === 'en' ? ['🏏 Slot booked', 'Admin booked ' + when + ' for you.'] : ['🏏 స్లాట్ బుక్ అయింది', 'అడ్మిన్ మీకు ' + when + ' బుక్ చేశారు.']; }, appUrl() + '?tab=my');
    }
    return { booking: b, waLink: waLink(u.mobile, credit
      ? 'Hi ' + u.name + ', I added your cricket net slot ' + when + ' on credit (₹' + b.price + '). Please open the app and accept the pay-later agreement with OTP: ' + appUrl() + '?tab=my'
      : 'Hi ' + u.name + ', your cricket net slot ' + when + ' is booked. ' + appUrl()) };
  } finally { lock.releaseLock(); }
}

function adminSetPayment(p) {
  requireAdmin(p);
  const b = readAll('Bookings').find(function (x) { return x.id === p.bookingId; });
  if (!b) throw new Error('Not found');
  const patch = { payment: p.payment, updatedAt: nowIST() };
  if (p.payment === 'PAID') patch.payMethod = p.payMethod || 'CASH';
  updateRow('Bookings', b._row, patch);
  if (p.both !== false) pairMates(b).forEach(function (x) { if (x.payment !== 'MAKEUP') updateRow('Bookings', x._row, patch); });
  audit('ADMIN', 'SET_PAYMENT', { id: b.id, from: b.payment, to: p.payment, method: p.payMethod, pair: b.pairId });
  return { ok: true };
}

function adminSetStatus(p) {
  requireAdmin(p);
  const b = readAll('Bookings').find(function (x) { return x.id === p.bookingId; });
  if (!b) throw new Error('Not found');
  if (['CONFIRMED', 'CANCELLED', 'REJECTED', 'NO_SHOW'].indexOf(p.status) < 0) throw new Error('Bad status');
  updateRow('Bookings', b._row, { status: p.status, updatedAt: nowIST() });
  if (p.status === 'CANCELLED' || p.status === 'REJECTED') releaseCredit(b);
  audit('ADMIN', 'SET_STATUS', { id: b.id, from: b.status, to: p.status });
  return { ok: true };
}

function adminBlock(p) {
  requireAdmin(p);
  const tm = p.time === 'ALL' ? 'ALL' : normTime(p.time);
  if (p.remove) {
    const b = readAll('Blocks').find(function (x) { return String(x.date) === p.date && (String(x.time) === tm || (tm !== 'ALL' && x.time !== 'ALL' && normTime(x.time) === tm)); });
    if (b) sheet('Blocks').deleteRow(b._row);
  } else appendRow('Blocks', { date: p.date, time: tm, reason: p.reason || 'Closed' });
  audit('ADMIN', p.remove ? 'UNBLOCK' : 'BLOCK', { date: p.date, time: tm, reason: p.reason });
  return { ok: true };
}

/** Admin says "rain stopped this slot": every confirmed player gets a make-up credit, no video needed. */
function adminRainOff(p) {
  requireAdmin(p);
  const tm = normTime(p.time);
  const existing = readAll('Credits');
  const members = readAll('Bookings').filter(function (b) { return sameSlot(b, p.date, tm) && b.status === 'CONFIRMED'; });
  let n = 0;
  members.forEach(function (b) {
    if (existing.some(function (c) { return c.bookingId === b.id; })) return;
    createCredit(b, p.reason === 'DISTURBANCE' ? 'DISTURBANCE' : 'RAIN', '', '', 'Declared by admin', 'ADMIN');
    updateRow('Bookings', b._row, { status: 'RAIN_OFF', updatedAt: nowIST() });
    n++;
  });
  pushUsers(members.map(function (b) { return b.userId; }), function (l) {
    return l === 'en' ? ['🌧️ Make-up slot given', 'Play on ' + p.date + ' ' + fmtTime(tm) + ' was stopped. Pick any free slot in the app — no extra charge.']
                      : ['🌧️ మేకప్ స్లాట్ ఇవ్వబడింది', p.date + ' ' + fmtTimeTe(tm) + ' ఆట ఆగిపోయింది. యాప్‌లో ఏదైనా ఖాళీ స్లాట్ ఎంచుకోండి — అదనపు ఛార్జ్ లేదు.'];
  }, appUrl() + '?tab=my');
  audit('ADMIN', 'RAIN_OFF', { date: p.date, time: tm, credits: n });
  return { credits: n };
}

function adminClaims(p) {
  requireAdmin(p);
  const users = userMap();
  return readAll('Credits').filter(function (c) { return p.all || c.status === 'PENDING'; })
    .sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); }).slice(0, 100)
    .map(function (c) { const u = users[c.userId] || {}; return { id: c.id, name: u.name, mobile: u.mobile, village: u.village, date: c.date, time: c.time, reason: c.reason,
      proofUrl: c.proofUrl, note: c.note, status: c.status, createdAt: c.createdAt, used: !!c.usedBookingId, expiresOn: c.expiresOn }; });
}

function adminDecideClaim(p) {
  requireAdmin(p);
  const c = readAll('Credits').find(function (x) { return x.id === p.creditId; });
  if (!c || c.status !== 'PENDING') throw new Error('Not pending');
  const approve = !!p.approve;
  updateRow('Credits', c._row, { status: approve ? 'APPROVED' : 'REJECTED', decidedAt: nowIST(), decidedBy: 'ADMIN', expiresOn: approve ? addDays(todayIST(), num('CREDIT_DAYS')) : '', note: c.note + (p.note ? ' | Admin: ' + p.note : '') });
  if (approve) {
    const b = readAll('Bookings').find(function (x) { return x.id === c.bookingId; });
    if (b && b.status === 'CONFIRMED') updateRow('Bookings', b._row, { status: 'RAIN_OFF', updatedAt: nowIST() });
    if (b && b.pairId) readAll('Bookings').forEach(function (x) {
      if (x.pairId === b.pairId && x.guestName && x.userId === c.userId && x.status === 'CONFIRMED') {
        createCredit(x, c.reason, c.proofUrl, c.proofFileId, 'Guest ' + x.guestName + ' (same proof)', 'ADMIN');
        updateRow('Bookings', x._row, { status: 'RAIN_OFF', updatedAt: nowIST() });
      }
    });
  }
  audit('ADMIN', approve ? 'CLAIM_APPROVE' : 'CLAIM_REJECT', { credit: c.id });
  pushUsers([c.userId], function (l) {
    return approve ? (l === 'en' ? ['✅ Make-up slot approved', 'Pick any free slot within ' + cfg('CREDIT_DAYS') + ' days in My Bookings.'] : ['✅ మేకప్ స్లాట్ ఆమోదించబడింది', 'నా బుకింగ్‌లలో ' + cfg('CREDIT_DAYS') + ' రోజుల లోపు ఖాళీ స్లాట్ ఎంచుకోండి.'])
                   : (l === 'en' ? ['Make-up not approved', 'The proof could not be accepted. Contact admin.'] : ['మేకప్ ఆమోదించబడలేదు', 'ఆధారం అంగీకరించబడలేదు. అడ్మిన్‌ను సంప్రదించండి.']);
  }, appUrl() + '?tab=my');
  return { ok: true };
}

function adminDues(p) {
  requireAdmin(p);
  const users = userMap(), by = {};
  readAll('Bookings').forEach(function (b) {
    const o = owes(b), awaiting = b.status === 'CREDIT_PENDING';
    if (!o && !awaiting) return;
    const u = users[b.userId] || { name: '?' };
    by[b.userId] = by[b.userId] || { userId: b.userId, name: u.name, fatherName: u.fatherName, mobile: u.mobile, village: u.village, total: 0, items: [] };
    if (o) by[b.userId].total += Number(b.price || 0);
    by[b.userId].items.push({ id: b.id, date: b.date, time: normTime(b.time), price: Number(b.price), payment: b.payment, status: b.status, consentAt: b.creditConsentAt });
  });
  const list = Object.keys(by).map(function (k) {
    const d = by[k];
    d.waLink = waLink(d.mobile, 'Hi ' + d.name + ', your pending cricket net dues are ₹' + d.total + '. Please pay to UPI ' + (cfg('UPI_ID') || '') + '. Thank you!\n' + d.name + ' గారు, మీ క్రికెట్ నెట్ బకాయి ₹' + d.total + '. దయచేసి చెల్లించండి. ధన్యవాదాలు!');
    return d;
  }).sort(function (a, b) { return b.total - a.total; });
  return { list: list, grand: list.reduce(function (s, d) { return s + d.total; }, 0) };
}

function adminSetUserStatus(p) {
  requireAdmin(p);
  const u = readAll('Users').find(function (x) { return x.id === p.userId; });
  if (!u) throw new Error('Not found');
  updateRow('Users', u._row, { status: p.status === 'BLOCKED' ? 'BLOCKED' : 'ACTIVE' });
  audit('ADMIN', 'USER_STATUS', { user: u.id, status: p.status });
  return { ok: true };
}

/** Admin sends a custom notification to everyone (e.g. "Net closed today for repair"). */
function adminBroadcast(p) {
  requireAdmin(p);
  if (!p.title || !p.body) throw new Error('Title and message needed');
  const sent = pushTo(readAll('Tokens'), function (l) { return l === 'en' || !p.titleTe ? [p.title, p.body] : [p.titleTe, p.bodyTe || p.body]; });
  audit('ADMIN', 'BROADCAST', { title: p.title, sent: sent });
  return { sent: sent, devices: readAll('Tokens').length };
}

function basePriceSample(o, peak) {
  const regular = peak ? num('PRICE_PEAK') : num('PRICE_WEEKDAY');
  const v = peak ? o.pricePeak : o.priceWeekday;
  return { regular: regular, offer: v === '' || v == null ? regular : Number(v) };
}

/** Book 2 players together on the pair offer: me + a registered friend (by mobile). */
function bookPair(p) {
  const u = requireUser(p);
  if (u.termsVersion !== cfg('TERMS_VERSION')) throw new Error('TERMS_REQUIRED');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    _cfgCache = null;
    const time = checkBookable(p.date, p.time);
    const users = readAll('Users');
    const m = cleanMobile(p.partnerMobile);
    const f = users.find(function (x) { return x.mobile === m; });
    if (!f) throw new Error('PARTNER_NOT_REGISTERED');
    if (f.id === u.id) throw new Error('Enter your friend\'s mobile, not yours');
    if (f.status === 'BLOCKED') throw new Error('Your friend\'s account is blocked');
    if (f.termsVersion !== cfg('TERMS_VERSION')) throw new Error('Your friend must open the app and accept the latest terms first');
    const all = readAll('Bookings');
    const po = pairOfferFor(p.date, null, all, u.id);
    [u, f].forEach(function (x) {
      const why = canUseOffer(po, x.id);
      if (why === 'full') throw new Error('Sorry, the offer is full (first ' + po.maxMembers + ' players) / ఆఫర్ పూర్తయింది');
      if (why === 'already') throw new Error((x.id === u.id ? 'You have' : x.name + ' has') + ' already used this offer');
      if (why) throw new Error(why);
    });
    if (po.maxMembers && po.usedMembers + [u, f].filter(function (x) { return !po._use.per[x.id]; }).length > po.maxMembers)
      throw new Error('Only ' + po.spotsLeft + ' offer spot left. Book normally or with someone who already joined.');
    const here = all.filter(function (b) { return sameSlot(b, p.date, time); });
    [u, f].forEach(function (x) { if (here.some(function (b) { return b.userId === x.id && LIVE.indexOf(b.status) >= 0; })) throw new Error(x.name + ' is already in this slot'); });
    const members = here.filter(function (b) { return ACTIVE.indexOf(b.status) >= 0; });
    if (members.length + 2 > num('MAX_PLAYERS')) throw new Error('Not enough space for 2 players in this slot');
    const status = members.length === 0 ? 'CONFIRMED' : 'PENDING';
    const pairId = id('P');
    let pos = members.length;
    const mk = function (x, role) {
      pos++;
      return { id: id('B'), date: p.date, time: time, userId: x.id, role: role, status: status, price: posPrice(po.each, pos), payment: 'UNPAID', payMethod: '', addedBy: 'SELF', bookedBy: u.id,
        approvedBy: status === 'CONFIRMED' ? 'FIRST_BOOKER' : '', creditConsentAt: '', creditId: '', note: 'Pair offer with ' + (x.id === u.id ? f.name : u.name),
        remindedAt: '', createdAt: nowIST(), updatedAt: nowIST(), askedReviewAt: '', pairId: pairId, offerId: po.id };
    };
    const b1 = mk(u, ['BAT', 'BOWL', 'BOTH'].indexOf(p.role) >= 0 ? p.role : 'BOTH'), b2 = mk(f, ['BAT', 'BOWL', 'BOTH'].indexOf(p.partnerRole) >= 0 ? p.partnerRole : 'BOTH');
    appendRow('Bookings', b1); appendRow('Bookings', b2);
    audit(u.id, 'BOOK_PAIR', { pairId: pairId, partner: f.id, date: p.date, time: time, status: status, offer: po.id });
    const when = p.date + ' ' + fmtTime(time), url = appUrl();
    pushUsers([f.id], function (l) {
      return l === 'en' ? ['🏏 ' + u.name + ' booked you a net slot', when + ' — launch offer ₹' + po.each + ' each. See you there!']
                        : ['🏏 ' + u.name + ' మీకు నెట్ స్లాట్ బుక్ చేశారు', when + ' — ప్రారంభ ఆఫర్ ఒక్కొక్కరికి ₹' + po.each + '. కలుద్దాం!'];
    }, url + '?tab=my');
    try { MailApp.sendEmail(f.email, u.name + ' booked you a cricket net slot: ' + when, u.name + ' booked a pair slot for you both on ' + when + ' (₹' + po.each + ' each).\n' + u.name + ' మీ ఇద్దరికీ ' + when + ' స్లాట్ బుక్ చేశారు.\n' + url); } catch (e) {}
    if (status === 'PENDING') {
      const um = userMap();
      pushUsers(members.map(function (x) { return x.userId; }), function (l) {
        return l === 'en' ? ['🔔 Join request', u.name + ' + ' + f.name + ' want to join your ' + fmtTime(time) + ' slot. Tap to approve.']
                          : ['🔔 చేరిక అభ్యర్థన', u.name + ' + ' + f.name + ' మీ ' + fmtTimeTe(time) + ' స్లాట్‌లో చేరాలనుకుంటున్నారు.'];
      }, url + '?req=' + b1.id);
      members.forEach(function (x) { const mu = um[x.userId]; if (mu) try { MailApp.sendEmail(mu.email, 'Approve ' + u.name + ' + ' + f.name + ' for ' + when, 'Open the app to approve: ' + url + '?req=' + b1.id); } catch (e) {} });
    }
    notifyAdmin('Pair offer booking: ' + u.name + ' + ' + f.name + ' ' + when + ' (' + status + ')');
    const share = '🏏 ' + u.name + ' + ' + f.name + ': ' + when + ' @ ' + cfg('APP_NAME_EN') + ' — launch offer ₹' + po.pair + ' for 2! ' + url;
    return { booking: b1, partner: { name: f.name }, needsApproval: status === 'PENDING', shareText: share, pairPrice: Number(b1.price) + Number(b2.price) };
  } finally { lock.releaseLock(); }
}

/* ---------- group booking: me + registered friends (by mobile) + guests (by name) ---------- */
function cleanPlayers(u, p, here) {
  const users = readAll('Users');
  const friends = (p.friends || []).map(function (f) {
    const m = cleanMobile(f.mobile);
    const fu = users.find(function (x) { return x.mobile === m; });
    if (!fu) throw new Error('PARTNER_NOT_REGISTERED:' + m);
    if (fu.id === u.id) throw new Error('Do not add your own mobile');
    if (fu.status === 'BLOCKED') throw new Error(fu.name + '\'s account is blocked');
    if (here.some(function (b) { return b.userId === fu.id && !b.guestName && LIVE.indexOf(b.status) >= 0; })) throw new Error(fu.name + ' is already in this slot');
    return { user: fu, role: ['BAT', 'BOWL', 'BOTH'].indexOf(f.role) >= 0 ? f.role : 'BOTH' };
  });
  const ids = friends.map(function (f) { return f.user.id; });
  if (ids.some(function (x, i) { return ids.indexOf(x) !== i; })) throw new Error('The same friend is added twice');
  const guests = (p.guests || []).map(function (g) {
    const n = String(g.name || '').trim().slice(0, 40);
    if (!n) throw new Error('Enter a name for each guest');
    return { name: n, role: ['BAT', 'BOWL', 'BOTH'].indexOf(g.role) >= 0 ? g.role : 'BOTH' };
  });
  return { friends: friends, guests: guests };
}

function makeGroupRows(u, dateStr, time, list, status, groupId, startPos, credits, bookerRole) {
  const base = priceInfo(dateStr).price;
  let pos = startPos;
  const rows = [];
  const add = function (userId, guestName, role, payer) {
    pos++;
    const c = payer && credits.length ? credits.shift() : null;
    rows.push({ id: id('B'), date: dateStr, time: time, userId: userId, role: role, status: status, price: c ? 0 : posPrice(base, pos),
      payment: c ? 'MAKEUP' : 'UNPAID', payMethod: '', addedBy: 'SELF', approvedBy: status === 'CONFIRMED' ? 'FIRST_BOOKER' : '', creditConsentAt: '',
      creditId: c ? c.id : '', note: guestName ? 'Guest of ' + u.name : (userId === u.id ? '' : 'Added by ' + u.name), remindedAt: '', createdAt: nowIST(), updatedAt: nowIST(),
      askedReviewAt: '', pairId: groupId, offerId: '', bookedBy: u.id, guestName: guestName || '', _credit: c });
  };
  if (bookerRole) add(u.id, '', bookerRole, true);
  list.friends.forEach(function (f) { add(f.user.id, '', f.role, false); });
  list.guests.forEach(function (g) { add(u.id, g.name, g.role, true); });
  return rows;
}

function saveGroupRows(rows) {
  rows.forEach(function (r) {
    const c = r._credit; delete r._credit;
    appendRow('Bookings', r);
    if (c) updateRow('Credits', c._row, { usedBookingId: r.id });
  });
}

function myUsableCredits(userId) {
  const t = todayIST();
  return readAll('Credits').filter(function (c) { return c.userId === userId && c.status === 'APPROVED' && !c.usedBookingId && (!c.expiresOn || c.expiresOn >= t); })
    .sort(function (a, b) { return String(a.expiresOn).localeCompare(String(b.expiresOn)); });
}

function groupNotify(u, rows, status, members, dateStr, time) {
  const when = dateStr + ' ' + fmtTime(time), url = appUrl();
  const friendIds = rows.filter(function (r) { return r.userId !== u.id; }).map(function (r) { return r.userId; });
  pushUsers(friendIds, function (l) {
    return l === 'en' ? ['🏏 ' + u.name + ' added you to a net slot', when + '. See you there!'] : ['🏏 ' + u.name + ' మిమ్మల్ని నెట్ స్లాట్‌లో చేర్చారు', when + '. కలుద్దాం!'];
  }, url + '?tab=my');
  if (status === 'PENDING' && members.length) {
    pushUsers(members.map(function (x) { return x.userId; }), function (l) {
      return l === 'en' ? ['🔔 Join request', u.name + ' + ' + (rows.length - 1) + ' want to join your ' + fmtTime(time) + ' slot. Tap to approve.']
                        : ['🔔 చేరిక అభ్యర్థన', u.name + ' + ' + (rows.length - 1) + ' మంది మీ ' + fmtTimeTe(time) + ' స్లాట్‌లో చేరాలనుకుంటున్నారు.'];
    }, url + '?req=' + rows[0].id);
  }
  notifyAdmin('Group booking: ' + u.name + ' (' + rows.length + ' players) ' + when + ' — ' + status);
}

function bookGroup(p) {
  const u = requireUser(p);
  if (u.termsVersion !== cfg('TERMS_VERSION')) throw new Error('TERMS_REQUIRED');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    _cfgCache = null;
    const time = checkBookable(p.date, p.time);
    const all = readAll('Bookings');
    const here = all.filter(function (b) { return sameSlot(b, p.date, time); });
    if (here.some(function (b) { return b.userId === u.id && !b.guestName && LIVE.indexOf(b.status) >= 0; })) throw new Error('You already booked this slot. Use "Add players" in My Bookings.');
    const list = cleanPlayers(u, p, here);
    const members = here.filter(function (b) { return ACTIVE.indexOf(b.status) >= 0; });
    const total = 1 + list.friends.length + list.guests.length;
    if (members.length + total > num('MAX_PLAYERS')) throw new Error('Only ' + Math.max(0, num('MAX_PLAYERS') - members.length) + ' places left in this slot');
    const status = members.length === 0 ? 'CONFIRMED' : 'PENDING';
    const rows = makeGroupRows(u, p.date, time, list, status, id('G'), members.length, p.useCredits ? myUsableCredits(u.id) : [], ['BAT', 'BOWL', 'BOTH'].indexOf(p.role) >= 0 ? p.role : 'BOTH');
    saveGroupRows(rows);
    audit(u.id, 'BOOK_GROUP', { group: rows[0].pairId, players: rows.length, date: p.date, time: time, status: status });
    groupNotify(u, rows, status, members, p.date, time);
    const users = userMap();
    const out = rows.map(function (r) { return { name: displayName(r, users), price: Number(r.price), guest: !!r.guestName, makeup: r.payment === 'MAKEUP' }; });
    const totalPrice = out.reduce(function (s, r) { return s + r.price; }, 0);
    return { booking: rows[0], rows: out, total: totalPrice, needsApproval: status === 'PENDING',
      shareText: '🏏 ' + u.name + ' + ' + (rows.length - 1) + ' friends: ' + p.date + ' ' + fmtTime(time) + ' @ ' + cfg('APP_NAME_EN') + '. Join us: ' + appUrl() + '?d=' + p.date + '&t=' + time };
  } finally { lock.releaseLock(); }
}

/** Booker adds more friends/guests to an existing booking (same slot, same status). */
function addPlayers(p) {
  const u = requireUser(p);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    _cfgCache = null;
    const all = readAll('Bookings');
    const b = all.find(function (x) { return x.id === p.bookingId && x.userId === u.id && !x.guestName; });
    if (!b || ['CONFIRMED', 'PENDING'].indexOf(b.status) < 0) throw new Error('Booking not found');
    if (b.bookedBy && b.bookedBy !== u.id) throw new Error('Only the person who made the booking can add players');
    if (isPast(String(b.date), b.time)) throw new Error('This slot has already started');
    const here = all.filter(function (x) { return sameSlot(x, String(b.date), b.time); });
    const list = cleanPlayers(u, p, here);
    const count = list.friends.length + list.guests.length;
    if (!count) throw new Error('Add at least one player');
    const members = here.filter(function (x) { return ACTIVE.indexOf(x.status) >= 0; });
    if (members.length + count > num('MAX_PLAYERS')) throw new Error('Only ' + Math.max(0, num('MAX_PLAYERS') - members.length) + ' places left in this slot');
    let gid = b.pairId;
    if (!gid) { gid = id('G'); updateRow('Bookings', b._row, { pairId: gid, bookedBy: u.id }); }
    const rows = makeGroupRows(u, String(b.date), normTime(b.time), list, b.status, gid, members.length, p.useCredits ? myUsableCredits(u.id) : [], null);
    saveGroupRows(rows);
    audit(u.id, 'ADD_PLAYERS', { group: gid, added: rows.length });
    rows.unshift(b);
    groupNotify(u, rows, b.status, [], String(b.date), b.time);
    const users = userMap();
    const added = rows.slice(1).map(function (r) { return { name: displayName(r, users), price: Number(r.price), guest: !!r.guestName, makeup: r.payment === 'MAKEUP' }; });
    return { added: added, addedTotal: added.reduce(function (s, r) { return s + r.price; }, 0) };
  } finally { lock.releaseLock(); }
}

/** Cost preview for adding n players to a slot (what the app shows before confirming). */
function quote(p) {
  const time = normTime(p.time);
  const members = memberBookings(p.date, time).length;
  const base = priceInfo(p.date).price, n = Math.max(1, Math.min(num('MAX_PLAYERS'), Number(p.count) || 1));
  const each = [];
  for (let i = 1; i <= n; i++) each.push(posPrice(base, members + i));
  return { base: base, each: each, total: each.reduce(function (s, x) { return s + x; }, 0), already: members, standard: num('STANDARD_PLAYERS'), extraPct: num('EXTRA_PERCENT') };
}

function pairMates(b, all) { return b.pairId ? (all || readAll('Bookings')).filter(function (x) { return x.pairId === b.pairId && x.id !== b.id; }) : []; }

/* ============================== REVIEWS ============================== */

function addReview(p) {
  const u = requireUser(p);
  const b = readAll('Bookings').find(function (x) { return x.id === p.bookingId && x.userId === u.id; });
  if (!b || ['CONFIRMED', 'RAIN_OFF'].indexOf(b.status) < 0) throw new Error('You can review only a slot you played');
  if (Date.now() < slotStartMs(String(b.date), b.time) + 3600000) throw new Error('Share your experience after the slot ends');
  if (readAll('Reviews').some(function (r) { return r.bookingId === b.id; })) throw new Error('Already shared for this slot. Thank you!');
  const rating = Math.max(1, Math.min(5, Number(p.rating) || 5));
  const text = String(p.text || '').trim().slice(0, 400);
  const r = { id: id('R'), userId: u.id, bookingId: b.id, rating: rating, text: text, status: 'PENDING', createdAt: nowIST() };
  appendRow('Reviews', r);
  audit(u.id, 'REVIEW', { id: r.id, rating: rating });
  notifyAdmin('New review ' + rating + '★ from ' + u.name + (text ? ': ' + text.slice(0, 60) : ''));
  return { ok: true };
}

/* ============================== MARKETING (admin) ============================== */

function adminOffers(p) {
  requireAdmin(p);
  const all = readAll('Bookings');
  return readAll('Offers').sort(function (a, b) { return String(b.start).localeCompare(String(a.start)); })
    .map(function (o) { const u = offerUsage(o, all); o.usedMembers = u.members; o.usedBookings = Object.keys(u.per).reduce(function (s, k) { return s + u.per[k]; }, 0); return o; });
}

function adminSaveOffer(p) {
  requireAdmin(p);
  if (!p.titleEn || !p.start || !p.end) throw new Error('Title, start and end date are needed');
  if (p.end < p.start) throw new Error('End date is before start date');
  const row = { titleEn: p.titleEn, titleTe: p.titleTe || p.titleEn, bodyEn: p.bodyEn || '', bodyTe: p.bodyTe || p.bodyEn || '', start: p.start, end: p.end,
    priceWeekday: p.priceWeekday === '' || p.priceWeekday == null ? '' : Number(p.priceWeekday), pricePeak: p.pricePeak === '' || p.pricePeak == null ? '' : Number(p.pricePeak),
    active: p.active === 'NO' ? 'NO' : 'YES', pairOnly: p.pairOnly === 'YES' || p.pairOnly === true ? 'YES' : 'NO',
    maxMembers: p.maxMembers ? Number(p.maxMembers) : '', perUser: p.perUser ? Number(p.perUser) : '' };
  const ex = p.id && readAll('Offers').find(function (o) { return o.id === p.id; });
  if (ex) updateRow('Offers', ex._row, row);
  else { row.id = id('O'); row.createdAt = nowIST(); appendRow('Offers', row); }
  audit('ADMIN', 'OFFER_SAVE', { id: ex ? ex.id : row.id, title: row.titleEn });
  return { id: ex ? ex.id : row.id };
}

function adminPushOffer(p) {
  requireAdmin(p);
  const o = readAll('Offers').find(function (x) { return x.id === p.id; });
  if (!o) throw new Error('Offer not found');
  const sent = pushTo(readAll('Tokens'), function (l) { return l === 'en' ? ['🎉 ' + o.titleEn, o.bodyEn || 'Book now!'] : ['🎉 ' + (o.titleTe || o.titleEn), o.bodyTe || o.bodyEn || 'ఇప్పుడే బుక్ చేయండి!']; }, appUrl());
  audit('ADMIN', 'OFFER_PUSH', { id: o.id, sent: sent });
  const wa = '🎉 *' + o.titleEn + '*\n' + (o.bodyEn || '') + '\n🎉 *' + (o.titleTe || '') + '*\n' + (o.bodyTe || '') +
    '\n🏏 ' + cfg('APP_NAME_EN') + ', ' + cfg('VILLAGE') + (cfg('LOCATION_URL') ? '\n📍 ' + cfg('LOCATION_URL') : '') + '\n📲 Book: ' + appUrl();
  return { sent: sent, devices: readAll('Tokens').length, waText: wa };
}

function adminReviews(p) {
  requireAdmin(p);
  const users = userMap();
  return readAll('Reviews').sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); }).slice(0, 100)
    .map(function (r) { const u = users[r.userId] || {}; return { id: r.id, name: u.name, village: u.village, mobile: u.mobile, rating: Number(r.rating), text: r.text, status: r.status, createdAt: r.createdAt }; });
}
function adminSetReview(p) {
  requireAdmin(p);
  const r = readAll('Reviews').find(function (x) { return x.id === p.id; });
  if (!r) throw new Error('Not found');
  updateRow('Reviews', r._row, { status: p.status === 'APPROVED' ? 'APPROVED' : 'HIDDEN' });
  audit('ADMIN', 'REVIEW_' + (p.status === 'APPROVED' ? 'SHOW' : 'HIDE'), { id: r.id });
  return { ok: true };
}

function adminStats(p) {
  requireAdmin(p);
  const t = todayIST(), from = addDays(t, -30);
  const bk = readAll('Bookings').filter(function (b) { return String(b.date) >= from && String(b.date) <= t; });
  const played = bk.filter(function (b) { return ['CONFIRMED', 'RAIN_OFF'].indexOf(b.status) >= 0; });
  return { players: readAll('Users').length, devices: readAll('Tokens').length, bookings30: played.length,
    collected30: played.filter(function (b) { return b.payment === 'PAID'; }).reduce(function (s, b) { return s + Number(b.price || 0); }, 0),
    today: bk.filter(function (b) { return String(b.date) === t && ['CONFIRMED', 'CREDIT_PENDING'].indexOf(b.status) >= 0; }).length };
}

/* ============================== CONFIG FOR APP ============================== */

function getConfig() {
  const hol = holidayMap(), offers = readAll('Offers'), days = [];
  for (let i = 0; i <= num('DAYS_AHEAD'); i++) {
    const d = addDays(todayIST(), i), pi = priceInfo(d, hol, offers);
    days.push({ date: d, dow: dayOfWeek(d), price: pi.price, peak: pi.peak, reason: pi.reason, regular: pi.regular || '' });
  }
  const today = todayIST(), users = userMap();
  const liveOffers = offers.filter(function (o) { return o.active === 'YES' && String(o.end) >= today; })
    .map(function (o) {
      const use = offerUsage(o), max = Number(o.maxMembers || 0);
      const wk = basePriceSample(o, false), pk = basePriceSample(o, true);
      return { id: o.id, titleEn: o.titleEn, titleTe: o.titleTe, bodyEn: o.bodyEn, bodyTe: o.bodyTe, start: o.start, end: o.end,
        priceWeekday: o.priceWeekday, pricePeak: o.pricePeak, pairOnly: o.pairOnly === 'YES', maxMembers: max, usedMembers: use.members,
        spotsLeft: max ? Math.max(0, max - use.members) : null, pairPrice: wk.offer * 2, pairRegular: wk.regular * 2, pairRegularPeak: pk.regular * 2, pairPricePeak: pk.offer * 2 };
    });
  const reviews = readAll('Reviews').filter(function (r) { return r.status === 'APPROVED'; })
    .sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); }).slice(0, 12)
    .map(function (r) { const u = users[r.userId] || {}; return { name: String(u.name || '').split(' ')[0], village: u.village || '', rating: Number(r.rating), text: r.text }; });
  return {
    appNameEn: cfg('APP_NAME_EN'), appNameTe: cfg('APP_NAME_TE'), village: cfg('VILLAGE'),
    taglineEn: cfg('TAGLINE_EN'), taglineTe: cfg('TAGLINE_TE'), locationUrl: cfg('LOCATION_URL'), locationText: cfg('LOCATION_TEXT'),
    offers: liveOffers, reviews: reviews,
    seasons: readAll('Seasons').map(function (s) { return { name: s.name, from: s.from, to: s.to, open: normTime(s.open), close: normTime(s.close) }; }),
    seasonNow: seasonFor(todayIST()),
    priceWeekday: num('PRICE_WEEKDAY'), pricePeak: num('PRICE_PEAK'), min: num('MIN_PLAYERS'), max: num('MAX_PLAYERS'), standard: num('STANDARD_PLAYERS'), extraPct: num('EXTRA_PERCENT'),
    cancelHours: num('CANCEL_HOURS'), claimHours: num('CLAIM_HOURS'), creditDays: num('CREDIT_DAYS'), maxVideoMb: num('MAX_VIDEO_MB'),
    upi: cfg('UPI_ID'), phone: cfg('CONTACT_PHONE'), email: cfg('CONTACT_EMAIL'),
    days: days, terms: termsText(), url: appUrl(), today: todayIST(), push: !!fcmProject_()
  };
}

const ACTIONS = {
  getConfig: getConfig,
  sendRegisterOtp: function (p) {
    const email = cleanEmail(p.email), users = readAll('Users');
    if (users.some(function (u) { return u.email === email; })) throw new Error('Email already registered. Please login.');
    if (users.some(function (u) { return u.mobile === cleanMobile(p.mobile); })) throw new Error('Mobile already registered. Please login.');
    if (isExempt(email)) return { exempt: true };
    return sendOtp({ email: email, purpose: 'register' });
  },
  register: register, loginOtp: loginOtp, login: login,
  me: function (p) { return publicUser(requireUser(p)); },
  termsOtp: termsOtp, acceptNewTerms: acceptNewTerms, saveToken: saveToken,
  getDay: getDay, book: book, decide: decide, getRequest: getRequest, myData: myData, cancel: cancel, claimMakeup: claimMakeup,
  creditOtp: creditOtp, creditConsent: creditConsent,
  adminLogin: adminLogin, adminDay: adminDay, adminUsers: adminUsers, adminAddBooking: adminAddBooking,
  adminSetPayment: adminSetPayment, adminSetStatus: adminSetStatus, adminBlock: adminBlock, adminDues: adminDues,
  adminSetUserStatus: adminSetUserStatus, adminRainOff: adminRainOff, adminClaims: adminClaims, adminDecideClaim: adminDecideClaim,
  adminBroadcast: adminBroadcast, addReview: addReview, bookPair: bookPair, bookGroup: bookGroup, addPlayers: addPlayers, quote: quote,
  adminOffers: adminOffers, adminSaveOffer: adminSaveOffer, adminPushOffer: adminPushOffer,
  adminReviews: adminReviews, adminSetReview: adminSetReview, adminStats: adminStats,
  adminPinOtp: adminPinOtp, adminSetPin: adminSetPin
};
