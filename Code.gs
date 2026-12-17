/**
 * তরুণ ব্লাড ডোনেশন, সিলেট — Backend v8 (clone): Google Apps Script (V8) + Google Spreadsheet
 * ==============================================================================
 * Deploy করার নিয়ম:
 *   1. একটি Google Spreadsheet খুলুন (নাম দিন যেমন "TorunBlood DB")।
 *   2. Extensions → Apps Script → এই ফাইলের পুরো কোড paste করুন → Save।
 *   3. উপরের function তালিকা থেকে setup() বেছে Run করুন (প্রথমবার permission
 *      চাইলে Allow দিন)। এতে donors, requests, volunteers, reports tab তৈরি হবে।
 *      (setup না চালালেও প্রতিটি request-এ tab auto-create হয়; পুরনো sheet থাকলে
 *      v4-এর নতুন column-গুলো header-এর শেষে auto যোগ হয়ে যায় — migration।)
 *   4. Deploy → New deployment → Web app → Execute as: Me,
 *      Who has access: Anyone → Deploy। পাওয়া Web App URL-টি frontend-এ বসান।
 *   5. কোড বদলালে Deploy → Manage deployments → Edit → New version দিতে হবে।
 *
 * Admin setup (deploy-এর পর একবারই):
 *   - Admin password কোডে বা repo-তে কখনো লেখা হয় না। Deploy-এর পর frontend-এর
 *     admin পেজ থেকে (অথবা POST action "setupAdmin" দিয়ে) একবার password বসান —
 *     অন্তত ৮ অক্ষর। শুধু salt + SHA-256 hash PropertiesService-এ থাকে।
 *   - একবার setup হয়ে গেলে setupAdmin আর কাজ করবে না; password বদলাতে
 *     adminLogin করে adminChangePassword ব্যবহার করুন।
 *   - Login-এ ১২ ঘণ্টার session token পাওয়া যায়; server-এ শুধু token-এর hash থাকে।
 *
 * PIN ব্যবস্থা (নিজের তথ্য):
 *   - দাতা/অনুরোধকারী নিবন্ধনের সময় জন্ম তারিখ (dob) + ৪–৬ সংখ্যার PIN দিতে পারেন।
 *     PIN কখনো plain text-এ রাখা হয় না — salt + SHA-256 hash sheet-এ থাকে,
 *     কোনো API response-এ pin_hash/pin_salt যায় না (admin-এও না)।
 *   - নাম + জন্ম তারিখ + PIN দিয়ে myLookup/myUpdateDonor/myUpdateRequest চলবে।
 *   - পুরনো record (PIN ছাড়া) গোপন code দিয়ে myClaim করে PIN বসানো যায়।
 *   - পুরনো গোপন code-এর পথ (fulfill/update/legacy update) আগের মতোই চলবে।
 *   - ভুল PIN/password চেষ্টা ১৫ মিনিটে ৫ বার হলে সাময়িক lockout হয়।
 *
 * জেলা: canonical নাম ইংরেজি (Dhaka, Chattogram, …)। পুরনো বাংলা জেলা মান
 * (ঢাকা, চট্টগ্রাম, …) input-এও চলবে, output-এ ইংরেজি হয়ে আসবে।
 *
 * v5 — WhatsApp/screenshot import + OneSignal push:
 *   - createRequest-এ optional source ('web'|'whatsapp'|'screenshot'), sourceText
 *     (মূল মেসেজ; শুধু admin দেখতে পাবেন, public output-এ কখনো নয়), hemoglobin,
 *     neededTimeText। whatsapp/screenshot হলে contactName ঐচ্ছিক (খালি হলে
 *     "WhatsApp থেকে"), কিন্তু PIN দিলে contactName + contactDob বাধ্যতামূলক।
 *   - OneSignal: admin panel থেকে adminPushSetup দিয়ে App ID + REST key বসান;
 *     দুটোই Script Properties-এ (ONESIGNAL_APP_ID / ONESIGNAL_REST_KEY) থাকে,
 *     REST key কোনো response-এ ফেরত যায় না। GET pushConfig শুধু App ID দেয়
 *     (frontend SDK init-এর জন্য)। নতুন আবেদন তৈরি হলেই দুই ধাপে push যায়:
 *     আগে matching tag (group + district + available='true'), তারপর বাকিরা
 *     (complement filter, যাতে matching-রা দুবার না পায়)। Tag মান: group যেমন
 *     'O+', district যেমন 'Sylhet', available 'true'/'false'।
 *   - Push পাঠাতে UrlFetchApp লাগে — v5 deploy-এর পর প্রথমবার script owner-কে
 *     নতুন external-request permission অনুমোদন করতে হতে পারে (editor থেকে
 *     setup() বা যেকোনো function একবার Run করে Allow দিন)।
 *
 * v6 — Android অ্যাপে Firebase (FCM) push:
 *   - অ্যাপ registerFcmToken দিয়ে token + group/district পাঠায় (fcm_tokens tab)।
 *   - adminFcmSetup দিয়ে service account JSON বসালে client_email/private_key/
 *     project_id Script Properties-এ থাকে — কোনো response-এ ফেরত যায় না।
 *   - নতুন আবেদনে OneSignal-এর পাশাপাশি FCM HTTP v1-এ push যায়: আগে matching
 *     group+district (HIGH priority), তারপর বাকিরা। মৃত token sheet থেকে মুছে যায়।
 *
 * v7 — status tracking, duplicate সতর্কতা, দাতা reconfirm, admin log, backup:
 *   - requests.status: active → donor_found → donor_on_way → fulfilled / cancelled
 *     (+ hidden admin-এর)। updateRequestStatus দিয়ে owner (code/PIN) বা admin
 *     ধাপ বদলাতে পারবেন; fulfilled/cancelled/hidden public feed-এ আসে না।
 *   - একই ফোন+গ্রুপ+হাসপাতালের ৪৮ ঘণ্টার মধ্যে একাধিক active আবেদন থাকলে
 *     adminOverview-এর duplicates-এ "সম্ভাব্য duplicate" সতর্কতা আসে (আটকায় না)।
 *   - donors-এ last_confirmed_at + contact_time (anytime/daytime/urgent_only)।
 *   - admin_logs tab-এ admin-এর গুরুত্বপূর্ণ কাজের log থাকে।
 *   - dailyBackup(): spreadsheet-এর তারিখসহ copy Drive-এ, ১৪ দিনের পুরনো backup
 *     trash-এ। একবার setupBackupTrigger() চালালে প্রতিদিনের trigger বসবে
 *     (Drive permission চাইলে Allow দিন)।
 *
 * v8 — super admin দাতা merge:
 *   - adminExportDonors (admin token): সব দাতার পূর্ণ তথ্য, pin_hash/pin_salt ও
 *     গোপন code ছাড়া। adminImportDonors {donors:[...]}: একই ফোন+গ্রুপ থাকলে
 *     skip, নতুন id+গোপন code, PIN থাকে না; যোগ/skip/ভুল সংখ্যা ফেরত।
 *
 * Admin (sheet থেকে সরাসরিও করা যায়):
 *   - donors tab-এ status কলামে hidden লিখলে দাতা তালিকা থেকে লুকিয়ে যাবে,
 *     active লিখলে ফিরে আসবে। paused কলামে TRUE দিলে সাময়িক বিরতি।
 *   - requests tab-এ status: active / donor_found / donor_on_way / fulfilled / cancelled / hidden।
 *   - report_count ৩+ হলে status auto hidden হয়; যাচাই করে active করে ফেরত আনুন।
 *   - code কলামটি গোপন কোড — কারো সঙ্গে share করবেন না।
 */

// ---------- ধ্রুবক ----------
var GROUPS = ['A+', 'A-', 'B+', 'B-', 'AB+', 'AB-', 'O+', 'O-'];
// কোন গ্রুপের রোগীকে কোন কোন গ্রুপের দাতা রক্ত দিতে পারেন
var COMPATIBLE_DONORS = {
  'A+': ['A+', 'A-', 'O+', 'O-'],
  'A-': ['A-', 'O-'],
  'B+': ['B+', 'B-', 'O+', 'O-'],
  'B-': ['B-', 'O-'],
  'AB+': ['A+', 'A-', 'B+', 'B-', 'AB+', 'AB-', 'O+', 'O-'],
  'AB-': ['A-', 'B-', 'AB-', 'O-'],
  'O+': ['O+', 'O-'],
  'O-': ['O-']
};
// canonical জেলা: ইংরেজি, A–Z (৬৪টি)
var DISTRICTS = ['Bagerhat','Bandarban','Barguna','Barisal','Bhola','Bogra','Brahmanbaria','Chandpur','Chapainawabganj','Chattogram','Chuadanga',"Cox's Bazar",'Cumilla','Dhaka','Dinajpur','Faridpur','Feni','Gaibandha','Gazipur','Gopalganj','Habiganj','Jamalpur','Jashore','Jhalokati','Jhenaidah','Joypurhat','Khagrachhari','Khulna','Kishoreganj','Kurigram','Kushtia','Lakshmipur','Lalmonirhat','Madaripur','Magura','Manikganj','Meherpur','Moulvibazar','Munshiganj','Mymensingh','Naogaon','Narail','Narayanganj','Narsingdi','Natore','Netrokona','Nilphamari','Noakhali','Pabna','Panchagarh','Patuakhali','Pirojpur','Rajbari','Rajshahi','Rangamati','Rangpur','Satkhira','Shariatpur','Sherpur','Sirajganj','Sunamganj','Sylhet','Tangail','Thakurgaon'];
// পুরনো (v3) বাংলা জেলা মান → canonical ইংরেজি
var DISTRICT_BN_TO_EN = {
  'ঢাকা': 'Dhaka', 'গাজীপুর': 'Gazipur', 'নারায়ণগঞ্জ': 'Narayanganj', 'টাঙ্গাইল': 'Tangail',
  'কিশোরগঞ্জ': 'Kishoreganj', 'মানিকগঞ্জ': 'Manikganj', 'মুন্সীগঞ্জ': 'Munshiganj', 'নরসিংদী': 'Narsingdi',
  'ফরিদপুর': 'Faridpur', 'গোপালগঞ্জ': 'Gopalganj', 'মাদারীপুর': 'Madaripur', 'রাজবাড়ী': 'Rajbari',
  'শরীয়তপুর': 'Shariatpur', 'ময়মনসিংহ': 'Mymensingh', 'জামালপুর': 'Jamalpur', 'নেত্রকোণা': 'Netrokona',
  'শেরপুর': 'Sherpur', 'চট্টগ্রাম': 'Chattogram', 'কক্সবাজার': "Cox's Bazar", 'কুমিল্লা': 'Cumilla',
  'ব্রাহ্মণবাড়িয়া': 'Brahmanbaria', 'চাঁদপুর': 'Chandpur', 'ফেনী': 'Feni', 'খাগড়াছড়ি': 'Khagrachhari',
  'লক্ষ্মীপুর': 'Lakshmipur', 'নোয়াখালী': 'Noakhali', 'রাঙামাটি': 'Rangamati', 'বান্দরবান': 'Bandarban',
  'রাজশাহী': 'Rajshahi', 'বগুড়া': 'Bogra', 'জয়পুরহাট': 'Joypurhat', 'নওগাঁ': 'Naogaon',
  'নাটোর': 'Natore', 'চাঁপাইনবাবগঞ্জ': 'Chapainawabganj', 'পাবনা': 'Pabna', 'সিরাজগঞ্জ': 'Sirajganj',
  'খুলনা': 'Khulna', 'বাগেরহাট': 'Bagerhat', 'চুয়াডাঙ্গা': 'Chuadanga', 'যশোর': 'Jashore',
  'ঝিনাইদহ': 'Jhenaidah', 'কুষ্টিয়া': 'Kushtia', 'মাগুরা': 'Magura', 'মেহেরপুর': 'Meherpur',
  'নড়াইল': 'Narail', 'সাতক্ষীরা': 'Satkhira', 'বরিশাল': 'Barisal', 'বরগুনা': 'Barguna',
  'ভোলা': 'Bhola', 'ঝালকাঠি': 'Jhalokati', 'পটুয়াখালী': 'Patuakhali', 'পিরোজপুর': 'Pirojpur',
  'সিলেট': 'Sylhet', 'হবিগঞ্জ': 'Habiganj', 'মৌলভীবাজার': 'Moulvibazar', 'সুনামগঞ্জ': 'Sunamganj',
  'রংপুর': 'Rangpur', 'দিনাজপুর': 'Dinajpur', 'গাইবান্ধা': 'Gaibandha', 'কুড়িগ্রাম': 'Kurigram',
  'লালমনিরহাট': 'Lalmonirhat', 'নীলফামারী': 'Nilphamari', 'পঞ্চগড়': 'Panchagarh', 'ঠাকুরগাঁও': 'Thakurgaon'
};
var URGENCIES = ['critical', 'urgent', 'normal'];
var REQUEST_SOURCES = ['web', 'whatsapp', 'screenshot'];
var GENDERS = ['male', 'female', 'na'];
var CONTACT_TIMES = ['anytime', 'daytime', 'urgent_only'];
var REQUEST_STATUSES = ['active', 'donor_found', 'donor_on_way', 'fulfilled', 'cancelled'];
var REQUEST_FEED_STATUSES = ['active', 'donor_found', 'donor_on_way'];
var BAD_WORDS = ['fuck', 'shit', 'bitch', 'bastard', 'মাদারচোদ', 'খানকি', 'চোদা', 'বেশ্যা', 'হারামজাদা'];
// নতুন column সবসময় শেষে যোগ হয়, যাতে পুরনো sheet-এর ক্রম না ভাঙে
var HEADERS = {
  donors: ['id','created_at','name','group','district','area','phone','whatsapp','gender','birth_year','weight','last_donation','never_donated','phone_public','paused','status','code','report_count','dob','pin_hash','pin_salt','verified','updated_at','notify_enabled','notify_group','notify_district','last_confirmed_at','contact_time'],
  requests: ['id','created_at','patient_name','hide_patient_name','problem','group','bags','hospital','district','area','needed_at','urgency','contact_name','phone','relation','note','status','code','report_count','contact_dob','pin_hash','pin_salt','updated_at','source','source_text','hemoglobin','needed_time_text'],
  volunteers: ['id','created_at','name','district','phone','interest','camp_interest','note','status','updated_at'],
  reports: ['id','created_at','type','target_id','reason'],
  fcm_tokens: ['token','group','district','updated_at','created_at'],
  admin_logs: ['id','created_at','action','tab','target_id','detail']
};
var TEXT_COLS = ['phone', 'whatsapp', 'dob', 'contact_dob', 'token']; // text হিসেবে রাখা হয় (0/তারিখ বিকৃতি রোধে)
var LOCKOUT_MSG = 'অনেকবার ভুল চেষ্টা হয়েছে। ১৫ মিনিট পরে আবার চেষ্টা করুন।';

/** ইংরেজি (case-insensitive) বা বাংলা জেলা দিলে canonical ইংরেজি, নইলে null */
function normalizeDistrict_(v) {
  if (v === undefined || v === null) return null;
  var s = String(v).replace(/\s+/g, ' ').trim();
  if (!s) return null;
  if (DISTRICT_BN_TO_EN[s]) return DISTRICT_BN_TO_EN[s];
  var key = s.toLowerCase().replace(/[’‘]/g, "'");
  for (var i = 0; i < DISTRICTS.length; i++) {
    if (DISTRICTS[i].toLowerCase() === key) return DISTRICTS[i];
  }
  return null;
}

// ---------- Sheet সাহায্যকারী ----------
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function ensureSheets() {
  var ss = ss_();
  Object.keys(HEADERS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) {
      try { sh = ss.insertSheet(name); }
      catch (e) { sh = ss.getSheetByName(name); } // সমান্তরাল request-এ তৈরি হয়ে গেলে
    }
    if (!sh) return;
    if (sh.getLastRow() === 0) { sh.appendRow(HEADERS[name]); return; }
    // migration: পুরনো sheet-এ অনুপস্থিত column header-এর শেষে যোগ করা
    var lastCol = sh.getLastColumn ? sh.getLastColumn()
      : ((sh.getDataRange().getValues()[0] || []).length);
    if (!lastCol) { sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]); return; }
    var head = sh.getRange(1, 1, 1, lastCol).getValues()[0]
      .map(function (h) { return String(h == null ? '' : h).trim(); });
    while (head.length && !head[head.length - 1]) head.pop();
    var missing = HEADERS[name].filter(function (h) { return head.indexOf(h) === -1; });
    if (missing.length) {
      sh.getRange(1, head.length + 1, 1, missing.length).setValues([missing]);
    }
  });
}

function setup() {
  ensureSheets();
  Logger.log('setup সম্পন্ন: donors, requests, volunteers, reports, fcm_tokens, admin_logs');
  Logger.log('v7: প্রতিদিনের backup চালু করতে একবার setupBackupTrigger() Run করুন (Drive permission চাইলে Allow দিন)।');
}

/** Sheet-এর সব row object আকারে; _row = sheet-এর ১-ভিত্তিক row নম্বর */
function readRows_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) return [];
  var values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  var head = values[0].map(function (h) { return String(h).trim(); });
  var out = [];
  for (var r = 1; r < values.length; r++) {
    if (values[r].join('') === '') continue;
    var obj = { _row: r + 1 };
    head.forEach(function (h, c) { if (h) obj[h] = values[r][c]; });
    out.push(obj);
  }
  return out;
}

function appendObj_(name, obj) {
  var sh = ss_().getSheetByName(name);
  sh.appendRow(HEADERS[name].map(function (h) {
    return obj[h] === undefined || obj[h] === null ? '' : obj[h];
  }));
  // মোবাইল নম্বর/জন্ম তারিখ যেন সংখ্যা বা Date হয়ে বিকৃত না হয় — text হিসেবে আবার বসানো
  var row = sh.getLastRow();
  TEXT_COLS.forEach(function (h) {
    var c = HEADERS[name].indexOf(h);
    if (c >= 0 && obj[h]) sh.getRange(row, c + 1).setNumberFormat('@').setValue(String(obj[h]));
  });
}

function setCell_(name, row, col, value) {
  var c = HEADERS[name].indexOf(col);
  if (c < 0) return;
  var range = ss_().getSheetByName(name).getRange(row, c + 1);
  if (TEXT_COLS.indexOf(col) !== -1) range.setNumberFormat('@').setValue(value == null ? '' : String(value));
  else range.setValue(value);
}

// ---------- সাধারণ সাহায্যকারী ----------
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function fail_(msg) { return { ok: false, error: msg }; }

function clean_(v, max) {
  if (v === undefined || v === null) return '';
  return String(v).replace(/<[^>]*>/g, ' ').replace(/^[=+\-@]+/, '')
    .replace(/\s+/g, ' ').trim().slice(0, max || 500);
}
/**
 * বহু-লাইনের লেখা (WhatsApp মূল মেসেজ) sanitize: newline সংরক্ষণ করে,
 * script/style block পুরোপুরি বাদ, বাকি HTML tag বাদ, formula-injection রোধে
 * শুরুর = + - @ ছেঁটে ফেলা হয় (sheet cell যেন formula না হয়)।
 */
function cleanMultiline_(v, max) {
  if (v === undefined || v === null) return '';
  var s = String(v).replace(/\r\n?/g, '\n')
    .replace(/<script[\s\S]*?<\/script\s*>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style\s*>/gi, ' ')
    .replace(/<[^>]*>/g, ' ')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, ' ');
  s = s.split('\n').map(function (line) {
    return line.replace(/[ \t]+/g, ' ').trim();
  }).join('\n').replace(/\n{3,}/g, '\n\n').trim();
  s = s.replace(/^[=+\-@\t]+/, '').trim();
  return s.slice(0, max || 2000).trim();
}
function hasBadWord_(s) {
  var low = String(s || '').toLowerCase();
  return BAD_WORDS.some(function (w) { return low.indexOf(w) !== -1; });
}
function truthy_(v) { return v === true || v === 1 || /^(true|yes|হ্যাঁ)$/i.test(String(v || '').trim()); }

function normalizePhone_(v) {
  var p = String(v || '').replace(/[\s\-()]/g, '');
  if (p.indexOf('+880') === 0) p = '0' + p.slice(4);
  else if (p.indexOf('880') === 0 && p.length === 13) p = '0' + p.slice(3);
  return /^01[3-9]\d{8}$/.test(p) ? p : null;
}

function parseDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return isNaN(v) ? null : v;
  var s = String(v).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  var d = m ? new Date(+m[1], +m[2] - 1, +m[3]) : new Date(s);
  return isNaN(d) ? null : d;
}
function iso_(v) { var d = parseDate_(v); return d ? d.toISOString() : null; }

/** যেকোনো সংরক্ষিত তারিখ মান থেকে 'YYYY-MM-DD' (local), না পারলে '' */
function dateOnly_(v) {
  if (!v) return '';
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v.trim())) return v.trim();
  var d = parseDate_(v);
  if (!d) return '';
  var p = function (n) { return (n < 10 ? '0' : '') + n; };
  return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
}

/** dob যাচাই: 'YYYY-MM-DD', আসল তারিখ, ভবিষ্যতের নয়; ঠিক থাকলে ঐ string, নইলে null */
function validDob_(v) {
  var s = String(v == null ? '' : v).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  var y = +m[1], mo = +m[2], da = +m[3];
  var d = new Date(y, mo - 1, da);
  if (d.getFullYear() !== y || d.getMonth() !== mo - 1 || d.getDate() !== da) return null;
  if (y < 1900 || d > new Date()) return null;
  return s;
}
function ageFromDob_(dob, now) {
  var p = dob.split('-');
  var age = now.getFullYear() - (+p[0]);
  var m = now.getMonth() + 1, da = now.getDate();
  if (m < +p[1] || (m === +p[1] && da < +p[2])) age--; // এ বছরের জন্মদিন এখনো আসেনি
  return age;
}

function makeId_() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
}
function makeCode_() {
  var chars = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // বিভ্রান্তিকর 0/O/1/I/L বাদ
  var c = '';
  for (var i = 0; i < 6; i++) c += chars.charAt(Math.floor(Math.random() * chars.length));
  return c;
}

/** নাম/লেখা যাচাই: দৈর্ঘ্য + খারাপ শব্দ; সমস্যা থাকলে error বার্তা, নইলে null */
function checkText_(label, value, min, max) {
  if (value.length < min) return label + ' ঠিকমতো লিখুন।';
  if (value.length > max) return label + ' বেশি লম্বা হয়ে গেছে।';
  if (hasBadWord_(value)) return 'অশালীন শব্দ ব্যবহার করা যাবে না।';
  return null;
}
function checkGroupDistrict_(group, district) {
  if (GROUPS.indexOf(group) === -1) return 'সঠিক রক্তের গ্রুপ বেছে নিন।';
  if (!normalizeDistrict_(district)) return 'সঠিক জেলা বেছে নিন।';
  return null;
}

// ---------- PIN / hash / rate limit ----------
function hashSecret_(salt, secret) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, String(salt) + ':' + String(secret), Utilities.Charset.UTF_8);
  var hex = '';
  for (var i = 0; i < bytes.length; i++) {
    var b = bytes[i] & 0xff; // Apps Script signed byte দেয়
    hex += (b < 16 ? '0' : '') + b.toString(16);
  }
  return hex;
}
function makeSalt_() {
  var hex = '0123456789abcdef', s = '';
  for (var i = 0; i < 16; i++) s += hex.charAt(Math.floor(Math.random() * 16));
  return s;
}
function validPin_(pin) { return /^\d{4,6}$/.test(String(pin == null ? '' : pin)); }
function pinGiven_(b) { return b.pin !== undefined && b.pin !== null && b.pin !== ''; }
function pinMatches_(row, pin) {
  return !!(row && row.pin_hash && row.pin_salt &&
    pin !== undefined && pin !== null && pin !== '' &&
    hashSecret_(String(row.pin_salt), String(pin)) === String(row.pin_hash));
}

function props_() { return PropertiesService.getScriptProperties(); }
function rlKey_(scope, ident) { return 'rl_' + hashSecret_('ratelimit', scope + ':' + ident); }
function rlRead_(key) {
  var raw = props_().getProperty(key);
  if (!raw) return null;
  try {
    var o = JSON.parse(raw);
    if (!o || Date.now() - o.t >= 15 * 60000) { props_().deleteProperty(key); return null; }
    return o;
  } catch (e) { return null; }
}
function rlLocked_(key) { var o = rlRead_(key); return !!(o && o.n >= 5); }
function rlFail_(key) {
  var o = rlRead_(key) || { n: 0, t: Date.now() };
  o.n++;
  props_().setProperty(key, JSON.stringify(o));
}
function rlClear_(key) { props_().deleteProperty(key); }

// ---------- Eligibility / মেয়াদ ----------
function donorEligibility_(d, now) {
  if (truthy_(d.never_donated) || !d.last_donation) return { available: true, daysUntilAvailable: 0 };
  var last = parseDate_(d.last_donation);
  if (!last) return { available: true, daysUntilAvailable: 0 };
  var need = String(d.gender) === 'male' ? 90 : 120; // পুরুষ ৯০ দিন, নারী/অন্যান্য ১২০ দিন
  var passed = Math.floor((now - last) / 86400000);
  return { available: passed >= need, daysUntilAvailable: Math.max(0, need - passed) };
}
function requestExpired_(r, now) {
  var needed = parseDate_(r.needed_at), created = parseDate_(r.created_at);
  if (needed && now - needed > 2 * 86400000) return true;   // প্রয়োজনীয় তারিখের ২ দিন পর
  if (created && now - created > 7 * 86400000) return true; // তৈরির ৭ দিন পর
  return false;
}

// ---------- GET ----------
function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (p.action === 'ping') return json_({ ok: true, pong: true, time: new Date().toISOString() });
    // App ID public (frontend SDK init); REST key কখনো নয়
    if (p.action === 'pushConfig') return json_({ ok: true, appId: pushAppId_() });
    ensureSheets();
    if (p.action === 'stats') return json_({ ok: true, stats: getStats_() });
    if (p.action === 'donors') return json_({ ok: true, donors: getDonors_(p) });
    if (p.action === 'requests') return json_({ ok: true, requests: getRequests_(p) });
    if (p.action === 'areas') return json_({ ok: true, areas: getAreas_(p) });
    return json_(fail_('অজানা অনুরোধ।'));
  } catch (err) {
    return json_(fail_('সার্ভারে সমস্যা হয়েছে, আবার চেষ্টা করুন।'));
  }
}

function getStats_() {
  var now = new Date();
  var donors = readRows_('donors').filter(function (d) { return d.status === 'active'; });
  var requests = readRows_('requests');
  var districts = {};
  donors.forEach(function (d) {
    var c = normalizeDistrict_(d.district) || String(d.district || '').trim();
    if (c) districts[c] = true; // বাংলা/ইংরেজি একই জেলা একবারই গোনা হয়
  });
  return {
    totalDonors: donors.length,
    availableDonors: donors.filter(function (d) {
      return !truthy_(d.paused) && donorEligibility_(d, now).available;
    }).length,
    activeRequests: requests.filter(function (r) {
      return REQUEST_FEED_STATUSES.indexOf(r.status) !== -1 && !requestExpired_(r, now);
    }).length,
    fulfilledRequests: requests.filter(function (r) { return r.status === 'fulfilled'; }).length,
    districtsCovered: Object.keys(districts).length
  };
}

function getDonors_(p) {
  var now = new Date();
  var distFilter = p.district ? normalizeDistrict_(p.district) : null;
  var compat = p.compatibleFor ? COMPATIBLE_DONORS[p.compatibleFor] : null;
  return readRows_('donors')
    .filter(function (d) { return d.status === 'active' && !truthy_(d.paused); })
    .filter(function (d) { return !p.group || d.group === p.group; })
    .filter(function (d) {
      return !p.compatibleFor || (compat && compat.indexOf(d.group) !== -1);
    })
    .filter(function (d) { return !p.district || normalizeDistrict_(d.district) === distFilter; })
    .filter(function (d) {
      if (!p.area) return true;
      var q = String(p.area).toLowerCase(), area = String(d.area || '').toLowerCase();
      if (area.indexOf(q) !== -1) return true;
      // ওসমানীনগর বাংলা/ইংরেজি দুই বানানেই মিলবে
      var osmani = ['ওসমানীনগর', 'osmaninagar', 'usmaninagar'];
      return osmani.indexOf(q) !== -1 &&
        osmani.some(function (o) { return area.indexOf(o) !== -1; });
    })
    .map(function (d) {
      var el = donorEligibility_(d, now);
      var pub = truthy_(d.phone_public);
      return {
        id: String(d.id), name: String(d.name || ''), group: String(d.group || ''),
        district: normalizeDistrict_(d.district) || String(d.district || ''),
        area: String(d.area || ''),
        available: el.available, daysUntilAvailable: el.daysUntilAvailable,
        lastDonation: iso_(d.last_donation),
        lastConfirmedAt: iso_(d.last_confirmed_at),
        contactTime: CONTACT_TIMES.indexOf(d.contact_time) !== -1 ? d.contact_time : '',
        verified: truthy_(d.verified),
        // privacy: phone_public false হলে নম্বর কখনো পাঠানো হয় না
        phone: pub ? (String(d.phone || '') || null) : null,
        whatsapp: pub ? (String(d.whatsapp || '') || null) : null,
        phonePublic: pub
      };
    })
    .sort(function (a, b) {
      if (a.available !== b.available) return a.available ? -1 : 1;
      return a.daysUntilAvailable - b.daysUntilAvailable;
    });
}

function getRequests_(p) {
  var now = new Date();
  var rank = { critical: 0, urgent: 1, normal: 2 };
  var distFilter = p.district ? normalizeDistrict_(p.district) : null;
  return readRows_('requests')
    .filter(function (r) { return REQUEST_FEED_STATUSES.indexOf(r.status) !== -1 && !requestExpired_(r, now); })
    .filter(function (r) { return !p.group || r.group === p.group; })
    .filter(function (r) { return !p.district || normalizeDistrict_(r.district) === distFilter; })
    .sort(function (a, b) {
      var d = (rank[a.urgency] !== undefined ? rank[a.urgency] : 2) -
              (rank[b.urgency] !== undefined ? rank[b.urgency] : 2);
      if (d) return d;
      return (parseDate_(b.created_at) || 0) - (parseDate_(a.created_at) || 0); // নতুন আগে
    })
    .map(function (r) {
      return {
        id: String(r.id),
        patientName: truthy_(r.hide_patient_name) ? null : (String(r.patient_name || '') || null),
        problem: String(r.problem || ''), group: String(r.group || ''),
        bags: Number(r.bags) || 0, hospital: String(r.hospital || ''),
        district: normalizeDistrict_(r.district) || String(r.district || ''),
        area: String(r.area || ''),
        neededAt: iso_(r.needed_at), urgency: String(r.urgency || 'normal'),
        contactName: String(r.contact_name || ''), phone: String(r.phone || ''),
        whatsapp: String(r.phone || '') || null, relation: String(r.relation || ''),
        note: String(r.note || ''), createdAt: iso_(r.created_at), status: String(r.status || ''),
        // source_text (মূল মেসেজ) public নয় — শুধু admin দেখতে পাবেন
        source: String(r.source || '') || 'web',
        hemoglobin: String(r.hemoglobin || ''),
        neededTimeText: String(r.needed_time_text || '')
      };
    });
}

function getAreas_(p) {
  var distFilter = p.district ? normalizeDistrict_(p.district) : null;
  if (p.district && !distFilter) return [];
  var seen = {}, areas = [];
  readRows_('donors')
    .filter(function (d) { return d.status === 'active'; })
    .filter(function (d) { return !p.district || normalizeDistrict_(d.district) === distFilter; })
    .forEach(function (d) {
      var area = String(d.area || '').trim();
      if (!area) return;
      var key = area.toLowerCase();
      if (!seen[key]) { seen[key] = true; areas.push(area); }
    });
  return areas.sort(function (a, b) { return a.localeCompare(b); });
}

// ---------- POST ----------
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    ensureSheets();
    var body;
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
    catch (err) { return json_(fail_('ভুল তথ্য পাঠানো হয়েছে।')); }
    var handlers = {
      registerDonor: registerDonor_, createRequest: createRequest_,
      fulfillRequest: fulfillRequest_, updateRequestStatus: updateRequestStatus_, report: report_,
      joinVolunteer: joinVolunteer_, updateDonorAvailability: updateDonorAvailability_,
      myLookup: myLookup_, myUpdateDonor: myUpdateDonor_,
      myUpdateRequest: myUpdateRequest_, myClaim: myClaim_,
      setupAdmin: setupAdmin_, adminLogin: adminLogin_,
      adminChangePassword: adminChangePassword_, adminOverview: adminOverview_,
      adminList: adminList_, adminUpdate: adminUpdate_,
      adminDelete: adminDelete_, adminResetPin: adminResetPin_, adminLogs: adminLogs_,
      adminExportDonors: adminExportDonors_, adminImportDonors: adminImportDonors_,
      adminPushSetup: adminPushSetup_, adminPushStatus: adminPushStatus_,
      adminPushTest: adminPushTest_,
      registerFcmToken: registerFcmToken_, deleteFcmToken: deleteFcmToken_,
      adminFcmSetup: adminFcmSetup_, adminFcmStatus: adminFcmStatus_,
      adminFcmTest: adminFcmTest_
    };
    if (!handlers[body.action]) return json_(fail_('অজানা অনুরোধ।'));
    return json_(handlers[body.action](body));
  } catch (err) {
    return json_(fail_('সার্ভারে সমস্যা হয়েছে, আবার চেষ্টা করুন।'));
  } finally {
    lock.releaseLock();
  }
}

function registerDonor_(b) {
  var name = clean_(b.name, 60), area = clean_(b.area, 80);
  var district = normalizeDistrict_(b.district);
  var err = checkText_('নাম', name, 2, 60) || checkText_('এলাকা', area, 0, 80) ||
            checkGroupDistrict_(b.group, b.district);
  if (err) return fail_(err);
  if (!truthy_(b.consent)) return fail_('সম্মতি দেওয়া বাধ্যতামূলক।');
  var phone = normalizePhone_(b.phone);
  if (!phone) return fail_('সঠিক মোবাইল নম্বর দিন (01 দিয়ে শুরু, ১১ সংখ্যা)।');
  var whatsapp = '';
  if (truthy_(b.whatsappSame)) whatsapp = phone;
  else if (b.whatsapp) {
    whatsapp = normalizePhone_(b.whatsapp);
    if (!whatsapp) return fail_('সঠিক WhatsApp নম্বর দিন।');
  }
  var gender = GENDERS.indexOf(b.gender) !== -1 ? b.gender : 'na';
  // dob থাকলে বয়স dob থেকে; না থাকলে পুরনো birthYear পথ (backward compat)
  var dob = '', birthYear = '';
  if (b.dob !== undefined && b.dob !== null && b.dob !== '') {
    dob = validDob_(b.dob);
    if (!dob) return fail_('জন্ম তারিখ ঠিকমতো দিন (YYYY-MM-DD)।');
    var age = ageFromDob_(dob, new Date());
    if (age < 18) return fail_('রক্তদাতার বয়স অন্তত ১৮ হতে হবে');
    if (age > 70) return fail_('রক্তদাতার বয়স ৭০-এর বেশি হলে নিবন্ধন করা যাবে না।');
    birthYear = +dob.slice(0, 4);
  } else if (b.birthYear) {
    birthYear = parseInt(b.birthYear, 10);
    if (isNaN(birthYear)) return fail_('জন্ম সাল ঠিকমতো দিন।');
    var ageByYear = new Date().getFullYear() - birthYear;
    if (ageByYear < 18) return fail_('রক্তদাতার বয়স অন্তত ১৮ হতে হবে');
    if (ageByYear > 70) return fail_('রক্তদাতার বয়স ৭০-এর বেশি হলে নিবন্ধন করা যাবে না।');
  }
  var pinSalt = '', pinHash = '';
  if (pinGiven_(b)) {
    if (!validPin_(b.pin)) return fail_('PIN ৪ থেকে ৬ সংখ্যার হতে হবে।');
    pinSalt = makeSalt_();
    pinHash = hashSecret_(pinSalt, String(b.pin));
  }
  var weight = b.weight ? Number(b.weight) : '';
  if (weight !== '' && (isNaN(weight) || weight < 25 || weight > 250)) return fail_('ওজন ঠিকমতো দিন।');
  var never = truthy_(b.neverDonated);
  var last = never ? null : parseDate_(b.lastDonation);
  if (!never && b.lastDonation && !last) return fail_('শেষ রক্তদানের তারিখ ঠিকমতো দিন।');
  if (last && last > new Date()) return fail_('শেষ রক্তদানের তারিখ ভবিষ্যতের হতে পারে না।');

  var contactTime = (b.contactTime === undefined || b.contactTime === null || b.contactTime === '')
    ? 'anytime' : String(b.contactTime);
  if (CONTACT_TIMES.indexOf(contactTime) === -1) return fail_('যোগাযোগের সময় ঠিকমতো বেছে নিন।');

  // push notification পছন্দ (ঐচ্ছিক); group/district না দিলে নিজেরটাই ধরা হয়
  var notify = parseNotify_(b, b.group, district);
  if (notify.error) return fail_(notify.error);

  var duplicate = readRows_('donors').some(function (d) {
    return d.status === 'active' && String(d.phone) === phone && d.group === b.group;
  });
  if (duplicate) return fail_('এই নম্বর ও গ্রুপে আপনি আগেই নিবন্ধিত। তথ্য আপডেট করতে আপনার গোপন কোড ব্যবহার করুন।');

  var id = makeId_(), code = makeCode_(), nowIso = new Date().toISOString();
  appendObj_('donors', {
    id: id, created_at: nowIso, name: name, group: b.group,
    district: district, area: area, phone: phone, whatsapp: whatsapp, gender: gender,
    birth_year: birthYear, weight: weight, last_donation: last ? last.toISOString() : '',
    never_donated: never, phone_public: truthy_(b.phonePublic), paused: false,
    status: 'active', code: code, report_count: 0,
    dob: dob, pin_hash: pinHash, pin_salt: pinSalt, verified: false, updated_at: nowIso,
    notify_enabled: notify.enabled, notify_group: notify.group, notify_district: notify.district,
    last_confirmed_at: nowIso, contact_time: contactTime
  });
  return { ok: true, id: id, code: code };
}

/**
 * Donor push পছন্দ পড়া: notifyEnabled/notifyGroup/notifyDistrict
 * (snake_case alias-ও চলবে)। defaultGroup/defaultDistrict null হলে
 * (myUpdateDonor-এ) অনুপস্থিত field undefined থাকে = বদলাবে না।
 */
function parseNotify_(src, defaultGroup, defaultDistrict) {
  function pick(camel, snake) {
    return src[camel] !== undefined ? src[camel] : src[snake];
  }
  var enabled = pick('notifyEnabled', 'notify_enabled');
  var group = pick('notifyGroup', 'notify_group');
  var district = pick('notifyDistrict', 'notify_district');
  var out = {};
  out.enabled = enabled === undefined
    ? (defaultGroup === null ? undefined : false) : truthy_(enabled);
  if (group === undefined) {
    out.group = defaultGroup === null ? undefined : defaultGroup;
  } else if (group === null || group === '') {
    out.group = defaultGroup === null ? '' : defaultGroup;
  } else if (GROUPS.indexOf(group) === -1) {
    return { error: 'সঠিক রক্তের গ্রুপ বেছে নিন।' };
  } else {
    out.group = group;
  }
  if (district === undefined) {
    out.district = defaultDistrict === null ? undefined : defaultDistrict;
  } else if (district === null || district === '') {
    out.district = defaultDistrict === null ? '' : defaultDistrict;
  } else {
    out.district = normalizeDistrict_(district);
    if (!out.district) return { error: 'সঠিক জেলা বেছে নিন।' };
  }
  return out;
}

function createRequest_(b) {
  var patientName = clean_(b.patientName, 60), problem = clean_(b.problem, 500),
      hospital = clean_(b.hospital, 120), area = clean_(b.area, 80),
      contactName = clean_(b.contactName, 60), relation = clean_(b.relation, 60),
      note = clean_(b.note, 500);
  var district = normalizeDistrict_(b.district);
  // v5 import: source/sourceText/hemoglobin/neededTimeText (সব ঐচ্ছিক)
  var source = (b.source === undefined || b.source === null || b.source === '') ? 'web' : String(b.source);
  if (REQUEST_SOURCES.indexOf(source) === -1) return fail_('সঠিক source বেছে নিন।');
  var quickImport = source !== 'web'; // whatsapp/screenshot quick পথ
  var sourceText = cleanMultiline_(b.sourceText, 2000);
  var hemoglobin = clean_(b.hemoglobin, 40), neededTimeText = clean_(b.neededTimeText, 80);
  var err = checkText_('রোগীর নাম', patientName, 0, 60) || checkText_('সমস্যা', problem, 2, 500) ||
            checkText_('হাসপাতাল', hospital, 2, 120) || checkText_('এলাকা', area, 0, 80) ||
            // quick import-এ contactName ঐচ্ছিক; দিলে আগের মতোই যাচাই
            (contactName || !quickImport ? checkText_('যোগাযোগের নাম', contactName, 2, 60) : null) ||
            checkText_('সম্পর্ক', relation, 0, 60) ||
            checkText_('নোট', note, 0, 500) ||
            checkText_('হিমোগ্লোবিন', hemoglobin, 0, 40) ||
            checkText_('সময়', neededTimeText, 0, 80) ||
            checkGroupDistrict_(b.group, b.district);
  if (err) return fail_(err);
  if (quickImport && !contactName) {
    // PIN দিলে নাম ছাড়া পরে manage করা যাবে না — তাই বাধ্যতামূলক
    if (pinGiven_(b)) return fail_('PIN দিলে যোগাযোগের নাম ও জন্ম তারিখ দিতে হবে।');
    contactName = 'WhatsApp থেকে';
  }
  if (!truthy_(b.consent)) return fail_('সম্মতি দেওয়া বাধ্যতামূলক।');
  var bags = parseInt(b.bags, 10);
  if (isNaN(bags) || bags < 1 || bags > 20) return fail_('ব্যাগের সংখ্যা ১ থেকে ২০-এর মধ্যে হতে হবে।');
  var urgency = b.urgency || 'normal';
  if (URGENCIES.indexOf(urgency) === -1) return fail_('সঠিক জরুরিতা বেছে নিন।');
  var phone = normalizePhone_(b.phone);
  if (!phone) return fail_('সঠিক মোবাইল নম্বর দিন (01 দিয়ে শুরু, ১১ সংখ্যা)।');
  var needed = parseDate_(b.neededAt);
  if (!needed) return fail_('কবে রক্ত লাগবে সেই তারিখ ঠিকমতো দিন।');
  var contactDob = '';
  if (b.contactDob !== undefined && b.contactDob !== null && b.contactDob !== '') {
    contactDob = validDob_(b.contactDob);
    if (!contactDob) return fail_('জন্ম তারিখ ঠিকমতো দিন (YYYY-MM-DD)।');
  }
  var pinSalt = '', pinHash = '';
  if (pinGiven_(b)) {
    if (!validPin_(b.pin)) return fail_('PIN ৪ থেকে ৬ সংখ্যার হতে হবে।');
    // quick import-এ PIN থাকলে contactName (উপরে যাচাই) + contactDob দুটোই লাগবে
    if (quickImport && !contactDob) return fail_('PIN দিলে যোগাযোগের নাম ও জন্ম তারিখ দিতে হবে।');
    pinSalt = makeSalt_();
    pinHash = hashSecret_(pinSalt, String(b.pin));
  }

  var hourAgo = Date.now() - 3600000;
  var recent = readRows_('requests').filter(function (r) {
    var c = parseDate_(r.created_at);
    return String(r.phone) === phone && c && c.getTime() > hourAgo;
  }).length;
  if (recent >= 3) return fail_('এক ঘণ্টায় সর্বোচ্চ ৩টি অনুরোধ করা যাবে। কিছুক্ষণ পরে আবার চেষ্টা করুন।');

  var id = makeId_(), code = makeCode_(), nowIso = new Date().toISOString();
  appendObj_('requests', {
    id: id, created_at: nowIso, patient_name: patientName,
    hide_patient_name: truthy_(b.hidePatientName), problem: problem, group: b.group,
    bags: bags, hospital: hospital, district: district, area: area,
    needed_at: needed.toISOString(), urgency: urgency, contact_name: contactName,
    phone: phone, relation: relation, note: note, status: 'active', code: code, report_count: 0,
    contact_dob: contactDob, pin_hash: pinHash, pin_salt: pinSalt, updated_at: nowIso,
    source: source, source_text: sourceText, hemoglobin: hemoglobin, needed_time_text: neededTimeText
  });
  // push ব্যর্থ হলেও আবেদন তৈরি সফলই থাকবে (ভেতরে try/catch)
  sendPushForRequest_({ group: b.group, bags: bags, hospital: hospital, district: district });
  sendFcmForRequest_({ group: b.group, bags: bags, hospital: hospital, district: district });
  return { ok: true, id: id, code: code };
}

function findById_(name, id) {
  var rows = readRows_(name);
  for (var i = 0; i < rows.length; i++) if (String(rows[i].id) === String(id)) return rows[i];
  return null;
}
function codeMatches_(row, code) {
  return row && String(row.code || '').trim().toUpperCase() === String(code || '').trim().toUpperCase() && !!code;
}
function normName_(v) {
  return String(v || '').replace(/\s+/g, ' ').trim().toLowerCase();
}
/** নাম + dob + PIN ঐ record-এর সঙ্গে মিলছে কিনা (donor: name/dob, request: contact_name/contact_dob) */
function identityMatches_(row, type, name, dob, pin) {
  if (!row || !normName_(name)) return false;
  var rowName = type === 'request' ? row.contact_name : row.name;
  var rowDob = dateOnly_(type === 'request' ? row.contact_dob : row.dob);
  return normName_(rowName) === normName_(name) &&
    !!rowDob && rowDob === String(dob || '').trim() &&
    pinMatches_(row, pin);
}
/** legacy গোপন code অথবা নাম+dob+PIN — যেকোনো একটা মিললেই auth সফল */
function authMatches_(row, type, b) {
  return codeMatches_(row, b.code) || identityMatches_(row, type, b.name, b.dob, b.pin);
}

function fulfillRequest_(b) {
  var r = findById_('requests', b.id);
  if (!r) return fail_('অনুরোধটি পাওয়া যায়নি।');
  if (!authMatches_(r, 'request', b)) return fail_('গোপন কোড মিলছে না।');
  if (r.status !== 'fulfilled') setCell_('requests', r._row, 'status', 'fulfilled');
  setCell_('requests', r._row, 'updated_at', new Date().toISOString());
  return { ok: true };
}

function updateDonorAvailability_(b) {
  var d = findById_('donors', b.id);
  if (!d) return fail_('দাতার তথ্য পাওয়া যায়নি।');
  if (!authMatches_(d, 'donor', b)) return fail_('গোপন কোড মিলছে না।');
  if (b.lastDonation !== undefined && b.lastDonation !== null && b.lastDonation !== '') {
    var last = parseDate_(b.lastDonation);
    if (!last) return fail_('শেষ রক্তদানের তারিখ ঠিকমতো দিন।');
    if (last > new Date()) return fail_('শেষ রক্তদানের তারিখ ভবিষ্যতের হতে পারে না।');
    setCell_('donors', d._row, 'last_donation', last.toISOString());
    setCell_('donors', d._row, 'never_donated', false);
  }
  if (b.paused !== undefined && b.paused !== null) {
    setCell_('donors', d._row, 'paused', truthy_(b.paused));
  }
  if (b.contactTime !== undefined && b.contactTime !== null && b.contactTime !== '') {
    if (CONTACT_TIMES.indexOf(b.contactTime) === -1) return fail_('যোগাযোগের সময় ঠিকমতো বেছে নিন।');
    setCell_('donors', d._row, 'contact_time', b.contactTime);
  }
  if (truthy_(b.confirmAvailable)) {
    // "এখনো প্রস্তুত আছি" — নিশ্চিতের সময় আপডেট + বিরতি তুলে নেওয়া
    setCell_('donors', d._row, 'last_confirmed_at', new Date().toISOString());
    setCell_('donors', d._row, 'paused', false);
  }
  setCell_('donors', d._row, 'updated_at', new Date().toISOString());
  return { ok: true };
}

/** আবেদনের ধাপ বদলানো: owner (গোপন code / নাম+dob+PIN) অথবা admin token */
function updateRequestStatus_(b) {
  var r = findById_('requests', b.id);
  if (!r) return fail_('অনুরোধটি পাওয়া যায়নি।');
  var isAdmin = !!(b.token && adminAuth_(b.token));
  if (!isAdmin && !authMatches_(r, 'request', b)) return fail_('তথ্য মিলছে না।');
  var status = String(b.status || '');
  if (REQUEST_STATUSES.indexOf(status) === -1) {
    return fail_('সঠিক অবস্থা বেছে নিন (active/donor_found/donor_on_way/fulfilled/cancelled)।');
  }
  if (r.status === 'hidden' && !isAdmin) return fail_('এই আবেদনটি এখন বদলানো যাবে না।');
  setCell_('requests', r._row, 'status', status);
  setCell_('requests', r._row, 'updated_at', new Date().toISOString());
  if (isAdmin) logAdmin_('updateRequestStatus', 'requests', b.id, 'status: ' + r.status + ' → ' + status);
  return { ok: true, status: status, record: requestRecord_(findById_('requests', b.id)) };
}

function report_(b) {
  if (b.type !== 'request' && b.type !== 'donor') return fail_('ভুল রিপোর্টের ধরন।');
  var reason = clean_(b.reason, 500);
  var tab = b.type === 'request' ? 'requests' : 'donors';
  var target = findById_(tab, b.id);
  if (!target) return fail_('যেটি রিপোর্ট করছেন তা পাওয়া যায়নি।');
  appendObj_('reports', {
    id: makeId_(), created_at: new Date().toISOString(),
    type: b.type, target_id: String(b.id), reason: reason
  });
  var count = (Number(target.report_count) || 0) + 1;
  setCell_(tab, target._row, 'report_count', count);
  if (count >= 3) setCell_(tab, target._row, 'status', 'hidden'); // admin active করে ফেরত আনতে পারবেন
  return { ok: true };
}

function joinVolunteer_(b) {
  var name = clean_(b.name, 60), interest = clean_(b.interest, 200), note = clean_(b.note, 500);
  var err = checkText_('নাম', name, 2, 60) || checkText_('আগ্রহ', interest, 0, 200) ||
            checkText_('নোট', note, 0, 500);
  if (err) return fail_(err);
  var district = normalizeDistrict_(b.district);
  if (!district) return fail_('সঠিক জেলা বেছে নিন।');
  var phone = normalizePhone_(b.phone);
  if (!phone) return fail_('সঠিক মোবাইল নম্বর দিন (01 দিয়ে শুরু, ১১ সংখ্যা)।');
  var id = makeId_(), nowIso = new Date().toISOString();
  appendObj_('volunteers', {
    id: id, created_at: nowIso, name: name, district: district,
    phone: phone, interest: interest, camp_interest: truthy_(b.campInterest),
    note: note, status: 'active', updated_at: nowIso
  });
  return { ok: true, id: id };
}

// ---------- নিজের তথ্য (নাম + dob + PIN) ----------
/** নিজের পূর্ণ record — code/pin কখনো নয়, নিজের phoneসহ, district ইংরেজি */
function donorRecord_(d) {
  return {
    id: String(d.id), name: String(d.name || ''), group: String(d.group || ''),
    district: normalizeDistrict_(d.district) || String(d.district || ''),
    area: String(d.area || ''), phone: String(d.phone || ''),
    whatsapp: String(d.whatsapp || ''), gender: String(d.gender || 'na'),
    dob: dateOnly_(d.dob) || null,
    birthYear: d.birth_year ? Number(d.birth_year) : null,
    weight: d.weight ? Number(d.weight) : null,
    lastDonation: dateOnly_(d.last_donation) || null,
    neverDonated: truthy_(d.never_donated), phonePublic: truthy_(d.phone_public),
    paused: truthy_(d.paused), verified: truthy_(d.verified),
    notifyEnabled: truthy_(d.notify_enabled),
    notifyGroup: String(d.notify_group || ''),
    notifyDistrict: normalizeDistrict_(d.notify_district) || String(d.notify_district || ''),
    lastConfirmedAt: iso_(d.last_confirmed_at),
    contactTime: CONTACT_TIMES.indexOf(d.contact_time) !== -1 ? d.contact_time : '',
    status: String(d.status || ''),
    createdAt: iso_(d.created_at), updatedAt: iso_(d.updated_at)
  };
}
function requestRecord_(r) {
  return {
    id: String(r.id), patientName: String(r.patient_name || ''),
    hidePatientName: truthy_(r.hide_patient_name),
    problem: String(r.problem || ''), group: String(r.group || ''),
    bags: Number(r.bags) || 0, hospital: String(r.hospital || ''),
    district: normalizeDistrict_(r.district) || String(r.district || ''),
    area: String(r.area || ''), neededAt: dateOnly_(r.needed_at) || null,
    urgency: String(r.urgency || 'normal'), contactName: String(r.contact_name || ''),
    phone: String(r.phone || ''), relation: String(r.relation || ''),
    note: String(r.note || ''), status: String(r.status || ''),
    source: String(r.source || '') || 'web',
    hemoglobin: String(r.hemoglobin || ''),
    neededTimeText: String(r.needed_time_text || ''),
    contactDob: dateOnly_(r.contact_dob) || null,
    createdAt: iso_(r.created_at), updatedAt: iso_(r.updated_at)
  };
}
function ownRecord_(type, row) {
  return type === 'request' ? requestRecord_(row) : donorRecord_(row);
}

function myLookup_(b) {
  if (b.type !== 'donor' && b.type !== 'request') return fail_('তথ্য মিলছে না।');
  var tab = b.type === 'request' ? 'requests' : 'donors';
  var key = rlKey_('myLookup', b.type + ':' + normName_(b.name) + ':' + String(b.dob || '').trim());
  if (rlLocked_(key)) return fail_(LOCKOUT_MSG);
  var matches = readRows_(tab).filter(function (row) {
    return identityMatches_(row, b.type, b.name, b.dob, b.pin);
  });
  if (!matches.length) {
    rlFail_(key);
    // কোনটা ভুল তা বলা হয় না
    return fail_('তথ্য মিলছে না। নাম, জন্ম তারিখ ও PIN যাচাই করে আবার চেষ্টা করুন।');
  }
  rlClear_(key);
  var records = matches.map(function (row) { return ownRecord_(b.type, row); });
  return { ok: true, type: b.type, record: records[0], records: records };
}

function myUpdateDonor_(b) {
  var d = findById_('donors', b.id);
  if (!d) return fail_('দাতার তথ্য পাওয়া যায়নি।');
  if (!authMatches_(d, 'donor', b)) return fail_('তথ্য মিলছে না।');
  var f = b.fields || {}, u = {};
  if (f.name !== undefined) {
    u.name = clean_(f.name, 60);
    var e1 = checkText_('নাম', u.name, 2, 60); if (e1) return fail_(e1);
  }
  if (f.area !== undefined) {
    u.area = clean_(f.area, 80);
    var e2 = checkText_('এলাকা', u.area, 0, 80); if (e2) return fail_(e2);
  }
  if (f.district !== undefined) {
    u.district = normalizeDistrict_(f.district);
    if (!u.district) return fail_('সঠিক জেলা বেছে নিন।');
  }
  if (f.phone !== undefined) {
    u.phone = normalizePhone_(f.phone);
    if (!u.phone) return fail_('সঠিক মোবাইল নম্বর দিন (01 দিয়ে শুরু, ১১ সংখ্যা)।');
  }
  var finalPhone = u.phone !== undefined ? u.phone : String(d.phone || '');
  if (f.whatsappSame !== undefined && truthy_(f.whatsappSame)) {
    u.whatsapp = finalPhone;
  } else if (f.whatsapp !== undefined) {
    if (f.whatsapp === '' || f.whatsapp === null) u.whatsapp = '';
    else {
      u.whatsapp = normalizePhone_(f.whatsapp);
      if (!u.whatsapp) return fail_('সঠিক WhatsApp নম্বর দিন।');
    }
  }
  if (f.phonePublic !== undefined) u.phone_public = truthy_(f.phonePublic);
  if (f.paused !== undefined) u.paused = truthy_(f.paused);
  if (f.weight !== undefined) {
    if (f.weight === '' || f.weight === null) u.weight = '';
    else {
      u.weight = Number(f.weight);
      if (isNaN(u.weight) || u.weight < 25 || u.weight > 250) return fail_('ওজন ঠিকমতো দিন।');
    }
  }
  if (f.gender !== undefined) {
    if (GENDERS.indexOf(f.gender) === -1) return fail_('সঠিক লিঙ্গ বেছে নিন।');
    u.gender = f.gender;
  }
  if (f.neverDonated !== undefined && truthy_(f.neverDonated)) {
    u.never_donated = true;
    u.last_donation = '';
  } else {
    if (f.neverDonated !== undefined) u.never_donated = false;
    if (f.lastDonation !== undefined) {
      if (f.lastDonation === '' || f.lastDonation === null) u.last_donation = '';
      else {
        var last = parseDate_(f.lastDonation);
        if (!last) return fail_('শেষ রক্তদানের তারিখ ঠিকমতো দিন।');
        if (last > new Date()) return fail_('শেষ রক্তদানের তারিখ ভবিষ্যতের হতে পারে না।');
        u.last_donation = last.toISOString();
        u.never_donated = false;
      }
    }
  }
  if (f.contactTime !== undefined) {
    if (f.contactTime === '' || f.contactTime === null) u.contact_time = '';
    else if (CONTACT_TIMES.indexOf(f.contactTime) === -1) return fail_('যোগাযোগের সময় ঠিকমতো বেছে নিন।');
    else u.contact_time = f.contactTime;
  }
  if (truthy_(f.confirmAvailable)) {
    u.last_confirmed_at = new Date().toISOString();
    u.paused = false;
  }
  var notify = parseNotify_(f, null, null);
  if (notify.error) return fail_(notify.error);
  if (notify.enabled !== undefined) u.notify_enabled = notify.enabled;
  if (notify.group !== undefined) u.notify_group = notify.group;
  if (notify.district !== undefined) u.notify_district = notify.district;
  if (u.phone !== undefined && u.phone !== String(d.phone || '')) {
    var duplicate = readRows_('donors').some(function (o) {
      return String(o.id) !== String(d.id) && o.status === 'active' &&
        String(o.phone) === u.phone && o.group === d.group;
    });
    if (duplicate) return fail_('এই নম্বর ও গ্রুপে আগেই একজন নিবন্ধিত আছেন।');
  }
  Object.keys(u).forEach(function (col) { setCell_('donors', d._row, col, u[col]); });
  setCell_('donors', d._row, 'updated_at', new Date().toISOString());
  return { ok: true, record: donorRecord_(findById_('donors', b.id)) };
}

function myUpdateRequest_(b) {
  var r = findById_('requests', b.id);
  if (!r) return fail_('অনুরোধটি পাওয়া যায়নি।');
  if (!authMatches_(r, 'request', b)) return fail_('তথ্য মিলছে না।');
  var f = b.fields || {}, u = {};
  var textFields = [
    ['problem', 'problem', 'সমস্যা', 2, 500], ['hospital', 'hospital', 'হাসপাতাল', 2, 120],
    ['area', 'area', 'এলাকা', 0, 80], ['note', 'note', 'নোট', 0, 500],
    ['patientName', 'patient_name', 'রোগীর নাম', 0, 60], ['relation', 'relation', 'সম্পর্ক', 0, 60],
    ['hemoglobin', 'hemoglobin', 'হিমোগ্লোবিন', 0, 40],
    ['neededTimeText', 'needed_time_text', 'সময়', 0, 80]
  ];
  for (var i = 0; i < textFields.length; i++) {
    var tf = textFields[i];
    if (f[tf[0]] !== undefined) {
      u[tf[1]] = clean_(f[tf[0]], tf[4]);
      var te = checkText_(tf[2], u[tf[1]], tf[3], tf[4]);
      if (te) return fail_(te);
    }
  }
  if (f.bags !== undefined) {
    u.bags = parseInt(f.bags, 10);
    if (isNaN(u.bags) || u.bags < 1 || u.bags > 20) return fail_('ব্যাগের সংখ্যা ১ থেকে ২০-এর মধ্যে হতে হবে।');
  }
  if (f.district !== undefined) {
    u.district = normalizeDistrict_(f.district);
    if (!u.district) return fail_('সঠিক জেলা বেছে নিন।');
  }
  if (f.neededAt !== undefined) {
    var needed = parseDate_(f.neededAt);
    if (!needed) return fail_('কবে রক্ত লাগবে সেই তারিখ ঠিকমতো দিন।');
    u.needed_at = needed.toISOString();
  }
  if (f.urgency !== undefined) {
    if (URGENCIES.indexOf(f.urgency) === -1) return fail_('সঠিক জরুরিতা বেছে নিন।');
    u.urgency = f.urgency;
  }
  if (f.phone !== undefined) {
    u.phone = normalizePhone_(f.phone);
    if (!u.phone) return fail_('সঠিক মোবাইল নম্বর দিন (01 দিয়ে শুরু, ১১ সংখ্যা)।');
  }
  if (f.hidePatientName !== undefined) u.hide_patient_name = truthy_(f.hidePatientName);
  if (f.status !== undefined) {
    if (REQUEST_STATUSES.indexOf(f.status) === -1) {
      return fail_('সঠিক অবস্থা বেছে নিন (active/donor_found/donor_on_way/fulfilled/cancelled)।');
    }
    u.status = f.status;
  }
  Object.keys(u).forEach(function (col) { setCell_('requests', r._row, col, u[col]); });
  setCell_('requests', r._row, 'updated_at', new Date().toISOString());
  return { ok: true, record: requestRecord_(findById_('requests', b.id)) };
}

function myClaim_(b) {
  if (b.type !== 'donor' && b.type !== 'request') return fail_('তথ্য মিলছে না।');
  var tab = b.type === 'request' ? 'requests' : 'donors';
  var key = rlKey_('myClaim', b.type + ':' + String(b.id || ''));
  if (rlLocked_(key)) return fail_(LOCKOUT_MSG);
  var row = findById_(tab, b.id);
  if (!row || !codeMatches_(row, b.code)) {
    rlFail_(key);
    return fail_('তথ্য মিলছে না। কোড যাচাই করে আবার চেষ্টা করুন।');
  }
  if (row.pin_hash) return fail_('PIN আগেই সেট করা আছে। PIN ভুলে গেলে admin-এর সঙ্গে যোগাযোগ করুন।');
  var dob = validDob_(b.dob);
  if (!dob) return fail_('জন্ম তারিখ ঠিকমতো দিন (YYYY-MM-DD)।');
  if (!validPin_(b.pin)) return fail_('PIN ৪ থেকে ৬ সংখ্যার হতে হবে।');
  var salt = makeSalt_();
  setCell_(tab, row._row, b.type === 'request' ? 'contact_dob' : 'dob', dob);
  if (b.type === 'donor') setCell_(tab, row._row, 'birth_year', +dob.slice(0, 4));
  setCell_(tab, row._row, 'pin_salt', salt);
  setCell_(tab, row._row, 'pin_hash', hashSecret_(salt, String(b.pin)));
  setCell_(tab, row._row, 'updated_at', new Date().toISOString());
  rlClear_(key);
  return { ok: true, type: b.type, record: ownRecord_(b.type, findById_(tab, b.id)) };
}

// ---------- Admin activity log (v7) ----------
/** admin-এর গুরুত্বপূর্ণ কাজ admin_logs tab-এ লেখা; ব্যর্থ হলে মূল কাজ আটকাবে না */
function logAdmin_(action, tab, targetId, detail) {
  try {
    appendObj_('admin_logs', {
      id: makeId_(), created_at: new Date().toISOString(),
      action: clean_(action, 60), tab: clean_(tab, 40),
      target_id: clean_(targetId, 60), detail: clean_(detail, 300)
    });
  } catch (e) { /* log ব্যর্থ হলেও admin-এর কাজ সফল থাকবে */ }
}
function recentAdminLogs_(limit) {
  return readRows_('admin_logs').slice(-(limit || 20)).reverse().map(function (r) {
    return {
      id: String(r.id || ''), createdAt: iso_(r.created_at),
      action: String(r.action || ''), tab: String(r.tab || ''),
      targetId: String(r.target_id || ''), detail: String(r.detail || '')
    };
  });
}
function adminLogs_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  var limit = parseInt(b.limit, 10);
  if (isNaN(limit) || limit < 1 || limit > 100) limit = 50;
  return { ok: true, logs: recentAdminLogs_(limit) };
}

// ---------- Admin ----------
// password/token কখনো plain text-এ থাকে না: PropertiesService-এ শুধু salt+hash,
// session-এর শুধু hash + মেয়াদ।
function adminSessions_() {
  var raw = props_().getProperty('admin_sessions');
  var arr = [];
  try { arr = raw ? JSON.parse(raw) : []; } catch (e) { arr = []; }
  if (!Array.isArray(arr)) arr = [];
  var now = Date.now();
  return arr.filter(function (s) { return s && s.h && s.exp > now; }); // মেয়াদ পেরোনো পরিষ্কার
}
function saveAdminSessions_(arr) {
  props_().setProperty('admin_sessions', JSON.stringify(arr.slice(-20)));
}
function adminAuth_(token) {
  if (!token) return false;
  var h = hashSecret_('admin-session', String(token));
  var sessions = adminSessions_();
  saveAdminSessions_(sessions); // পরিষ্কার করা তালিকা ফেরত রাখা
  return sessions.some(function (s) { return s.h === h; });
}
function makeToken_() {
  try {
    if (Utilities.getUuid) {
      return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    }
  } catch (e) { /* নিচের fallback */ }
  return makeSalt_() + makeSalt_() + makeSalt_() + makeSalt_();
}

function setupAdmin_(b) {
  if (props_().getProperty('admin_hash')) return fail_('Admin আগেই setup করা আছে।');
  var password = String(b.password || '');
  if (password.length < 8) return fail_('Admin password অন্তত ৮ অক্ষরের হতে হবে।');
  var salt = makeSalt_();
  props_().setProperty('admin_salt', salt);
  props_().setProperty('admin_hash', hashSecret_(salt, password));
  return { ok: true };
}

function adminLogin_(b) {
  var salt = props_().getProperty('admin_salt');
  var hash = props_().getProperty('admin_hash');
  if (!hash || !salt) return fail_('Admin এখনো setup করা হয়নি।');
  var key = rlKey_('adminLogin', 'admin');
  if (rlLocked_(key)) return fail_(LOCKOUT_MSG);
  if (hashSecret_(salt, String(b.password || '')) !== hash) {
    rlFail_(key);
    return fail_('Password মিলছে না।');
  }
  rlClear_(key);
  var token = makeToken_();
  var exp = Date.now() + 12 * 3600000; // ১২ ঘণ্টা
  var sessions = adminSessions_();
  sessions.push({ h: hashSecret_('admin-session', token), exp: exp });
  saveAdminSessions_(sessions);
  return { ok: true, token: token, expiresAt: new Date(exp).toISOString() };
}

function adminChangePassword_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  var salt = props_().getProperty('admin_salt');
  var hash = props_().getProperty('admin_hash');
  if (!hash || hashSecret_(salt, String(b.oldPassword || '')) !== hash) {
    return fail_('বর্তমান password মিলছে না।');
  }
  var newPassword = String(b.newPassword || '');
  if (newPassword.length < 8) return fail_('Admin password অন্তত ৮ অক্ষরের হতে হবে।');
  var newSalt = makeSalt_();
  props_().setProperty('admin_salt', newSalt);
  props_().setProperty('admin_hash', hashSecret_(newSalt, newPassword));
  // বর্তমান session রেখে বাকি সব session বাতিল
  var h = hashSecret_('admin-session', String(b.token));
  saveAdminSessions_(adminSessions_().filter(function (s) { return s.h === h; }));
  logAdmin_('adminChangePassword', '', '', 'Admin password বদলানো হয়েছে');
  return { ok: true };
}

var BOOL_COLS = ['phone_public', 'paused', 'never_donated', 'verified', 'hide_patient_name', 'camp_interest', 'notify_enabled'];
/** admin-এর জন্য পুরো row: সব column, district ইংরেজি, pin_hash/pin_salt বাদ, codeসহ */
function adminRow_(tab, row) {
  var obj = {};
  HEADERS[tab].forEach(function (h) {
    if (h === 'pin_hash' || h === 'pin_salt') return;
    var v = row[h] === undefined ? '' : row[h];
    if (v instanceof Date) {
      v = (h === 'dob' || h === 'contact_dob') ? dateOnly_(v) : v.toISOString();
    }
    if (h === 'district' || h === 'notify_district') v = normalizeDistrict_(v) || String(v || '');
    if (BOOL_COLS.indexOf(h) !== -1) v = truthy_(v);
    obj[h] = v;
  });
  return obj;
}

function adminOverview_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  var donors = readRows_('donors'), requests = readRows_('requests');
  var volunteers = readRows_('volunteers'), reports = readRows_('reports');
  function dupPhones(rows, kind) {
    var counts = {};
    rows.forEach(function (r) {
      var p = String(r.phone || '').trim();
      if (p) counts[p] = (counts[p] || 0) + 1;
    });
    return Object.keys(counts)
      .filter(function (p) { return counts[p] > 1; })
      .map(function (p) { return { phone: p, count: counts[p], kind: kind }; });
  }
  // v7: একই ফোন+গ্রুপ+হাসপাতালের ৪৮ ঘণ্টার মধ্যে একাধিক সক্রিয় আবেদন = সম্ভাব্য duplicate
  var cutoff48 = Date.now() - 48 * 3600000;
  var reqGroups = {};
  requests.forEach(function (r) {
    if (REQUEST_FEED_STATUSES.indexOf(r.status) === -1) return;
    var c = parseDate_(r.created_at);
    if (!c || c.getTime() < cutoff48) return;
    var key = String(r.phone || '').trim() + '|' + String(r.group || '') + '|' +
      String(r.hospital || '').replace(/\s+/g, ' ').trim().toLowerCase();
    if (!reqGroups[key]) reqGroups[key] = [];
    reqGroups[key].push(r);
  });
  var requestDuplicates = Object.keys(reqGroups)
    .filter(function (k) { return reqGroups[k].length > 1; })
    .map(function (k) {
      var rows = reqGroups[k];
      return {
        phone: String(rows[0].phone || ''), group: String(rows[0].group || ''),
        hospital: String(rows[0].hospital || ''), count: rows.length,
        kind: 'request_duplicate',
        ids: rows.map(function (r) { return String(r.id); })
      };
    });
  var duplicates = dupPhones(donors, 'donor').concat(dupPhones(requests, 'request'))
    .concat(requestDuplicates)
    .sort(function (a, b2) { return b2.count - a.count || a.phone.localeCompare(b2.phone); });
  return {
    ok: true,
    counts: {
      donors: {
        total: donors.length,
        active: donors.filter(function (d) { return d.status === 'active'; }).length,
        hidden: donors.filter(function (d) { return d.status === 'hidden'; }).length,
        paused: donors.filter(function (d) { return d.status === 'active' && truthy_(d.paused); }).length
      },
      requests: {
        total: requests.length,
        active: requests.filter(function (r) { return REQUEST_FEED_STATUSES.indexOf(r.status) !== -1; }).length,
        donorFound: requests.filter(function (r) { return r.status === 'donor_found'; }).length,
        donorOnWay: requests.filter(function (r) { return r.status === 'donor_on_way'; }).length,
        fulfilled: requests.filter(function (r) { return r.status === 'fulfilled'; }).length,
        cancelled: requests.filter(function (r) { return r.status === 'cancelled'; }).length,
        hidden: requests.filter(function (r) { return r.status === 'hidden'; }).length
      },
      volunteers: volunteers.length,
      reports: reports.length
    },
    duplicates: duplicates,
    recentReports: reports.slice(-20).reverse().map(function (r) { return adminRow_('reports', r); }),
    recentLogs: recentAdminLogs_(20)
  };
}


// ---------- Super admin দাতা merge (export/import) ----------
// দুই সংগঠনের সাইটের মধ্যে দাতা কপি করার জন্য। দুটো action-ই admin token
// ছাড়া চলবে না। Export-এ pin_hash/pin_salt আর গোপন code কখনো যাবে না;
// import-এ নতুন id + নতুন গোপন code তৈরি হয় (code ফেরত দেওয়া হয় না),
// PIN থাকে না — দাতা পরে admin-এর মাধ্যমে বা নতুন নিবন্ধনে ঠিক করবেন।
var DONOR_EXPORT_FIELDS = ['name','group','district','area','phone','whatsapp','gender',
  'birth_year','weight','last_donation','never_donated','phone_public','paused','status',
  'dob','verified','notify_enabled','notify_group','notify_district',
  'last_confirmed_at','contact_time','created_at'];

function adminExportDonors_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  var donors = readRows_('donors').map(function (row) {
    var full = adminRow_('donors', row);
    var out = {};
    DONOR_EXPORT_FIELDS.forEach(function (h) { out[h] = full[h] === undefined ? '' : full[h]; });
    return out;
  });
  logAdmin_('adminExportDonors', 'donors', '', 'Super admin merge: ' + donors.length + ' জন দাতা export');
  return { ok: true, count: donors.length, donors: donors };
}

function adminImportDonors_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  if (!Array.isArray(b.donors)) return fail_('donors তালিকা দিন।');
  if (b.donors.length > 2000) return fail_('একবারে সর্বোচ্চ ২০০০ জন দাতা import করা যাবে।');
  var existing = {};
  readRows_('donors').forEach(function (d) {
    var p = normalizePhone_(d.phone);
    if (p && d.group) existing[p + '|' + d.group] = true;
  });
  var added = 0, skipped = 0, invalid = 0;
  var nowIso = new Date().toISOString();
  b.donors.forEach(function (src) {
    if (!src || typeof src !== 'object') { invalid++; return; }
    var name = clean_(src.name, 60), area = clean_(src.area, 80);
    var district = normalizeDistrict_(src.district);
    var phone = normalizePhone_(src.phone);
    if (name.length < 2 || hasBadWord_(name) || !district ||
        GROUPS.indexOf(src.group) === -1 || !phone) { invalid++; return; }
    var key = phone + '|' + src.group;
    if (existing[key]) { skipped++; return; }
    var whatsapp = src.whatsapp ? (normalizePhone_(src.whatsapp) || '') : '';
    var dob = src.dob ? (validDob_(dateOnly_(src.dob)) || '') : '';
    var birthYear = dob ? +dob.slice(0, 4)
      : (parseInt(src.birth_year, 10) || '');
    if (birthYear !== '' && (birthYear < 1900 || birthYear > new Date().getFullYear())) birthYear = '';
    var weight = src.weight ? Number(src.weight) : '';
    if (weight !== '' && (isNaN(weight) || weight < 25 || weight > 250)) weight = '';
    var never = truthy_(src.never_donated);
    var last = never ? null : parseDate_(src.last_donation);
    if (last && last > new Date()) last = null;
    var contactTime = CONTACT_TIMES.indexOf(src.contact_time) !== -1 ? src.contact_time : 'anytime';
    var notifyGroup = GROUPS.indexOf(src.notify_group) !== -1 ? src.notify_group : src.group;
    var notifyDistrict = normalizeDistrict_(src.notify_district) || district;
    var created = parseDate_(src.created_at);
    var confirmed = parseDate_(src.last_confirmed_at);
    appendObj_('donors', {
      id: makeId_(), created_at: created ? created.toISOString() : nowIso,
      name: name, group: src.group, district: district, area: area,
      phone: phone, whatsapp: whatsapp,
      gender: GENDERS.indexOf(src.gender) !== -1 ? src.gender : 'na',
      birth_year: birthYear, weight: weight,
      last_donation: last ? last.toISOString() : '', never_donated: never,
      phone_public: truthy_(src.phone_public), paused: truthy_(src.paused),
      status: src.status === 'hidden' ? 'hidden' : 'active',
      code: makeCode_(), report_count: 0,
      dob: dob, pin_hash: '', pin_salt: '', verified: truthy_(src.verified),
      updated_at: nowIso,
      notify_enabled: truthy_(src.notify_enabled),
      notify_group: notifyGroup, notify_district: notifyDistrict,
      last_confirmed_at: confirmed ? confirmed.toISOString() : '',
      contact_time: contactTime
    });
    existing[key] = true;
    added++;
  });
  logAdmin_('adminImportDonors', 'donors', '',
    'Super admin merge import: যোগ ' + added + ', duplicate skip ' + skipped + ', ভুল ' + invalid);
  return { ok: true, added: added, skipped: skipped, invalid: invalid, total: b.donors.length };
}

function adminList_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  if (!HEADERS[b.tab]) return fail_('ভুল tab।');
  return {
    ok: true,
    rows: readRows_(b.tab).map(function (row) { return adminRow_(b.tab, row); })
  };
}

var ADMIN_FIELDS = {
  donors: ['name','group','district','area','phone','whatsapp','gender','dob','weight','last_donation','never_donated','phone_public','paused','status','verified','notify_enabled','notify_group','notify_district','contact_time','last_confirmed_at'],
  requests: ['patient_name','hide_patient_name','problem','group','bags','hospital','district','area','needed_at','urgency','contact_name','phone','relation','note','status','source','source_text','hemoglobin','needed_time_text'],
  volunteers: ['name','district','phone','interest','camp_interest','note','status'],
  reports: ['reason']
};
var ADMIN_STATUS = {
  donors: ['active', 'hidden'],
  requests: ['active', 'donor_found', 'donor_on_way', 'fulfilled', 'cancelled', 'hidden'],
  volunteers: ['active', 'hidden'],
  reports: []
};
var ADMIN_TEXT = {
  name: ['নাম', 2, 60], area: ['এলাকা', 0, 80], patient_name: ['রোগীর নাম', 0, 60],
  problem: ['সমস্যা', 2, 500], hospital: ['হাসপাতাল', 2, 120], contact_name: ['যোগাযোগের নাম', 2, 60],
  relation: ['সম্পর্ক', 0, 60], note: ['নোট', 0, 500], interest: ['আগ্রহ', 0, 200], reason: ['কারণ', 0, 500],
  hemoglobin: ['হিমোগ্লোবিন', 0, 40], needed_time_text: ['সময়', 0, 80]
};

function adminUpdate_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  if (!HEADERS[b.tab]) return fail_('ভুল tab।');
  var row = findById_(b.tab, b.id);
  if (!row) return fail_('তথ্যটি পাওয়া যায়নি।');
  var f = b.fields || {}, u = {};
  var allowed = ADMIN_FIELDS[b.tab];
  for (var i = 0; i < allowed.length; i++) {
    var col = allowed[i];
    if (f[col] === undefined) continue;
    var v = f[col];
    if (col === 'group') {
      if (GROUPS.indexOf(v) === -1) return fail_('সঠিক রক্তের গ্রুপ বেছে নিন।');
      u[col] = v;
    } else if (col === 'district') {
      u[col] = normalizeDistrict_(v);
      if (!u[col]) return fail_('সঠিক জেলা বেছে নিন।');
    } else if (col === 'notify_group') {
      if (v === '' || v === null) u[col] = '';
      else if (GROUPS.indexOf(v) === -1) return fail_('সঠিক রক্তের গ্রুপ বেছে নিন।');
      else u[col] = v;
    } else if (col === 'notify_district') {
      if (v === '' || v === null) u[col] = '';
      else {
        u[col] = normalizeDistrict_(v);
        if (!u[col]) return fail_('সঠিক জেলা বেছে নিন।');
      }
    } else if (col === 'contact_time') {
      if (v === '' || v === null) u[col] = '';
      else if (CONTACT_TIMES.indexOf(v) === -1) return fail_('যোগাযোগের সময় ঠিকমতো বেছে নিন।');
      else u[col] = v;
    } else if (col === 'source') {
      if (REQUEST_SOURCES.indexOf(v) === -1) return fail_('সঠিক source বেছে নিন।');
      u[col] = v;
    } else if (col === 'source_text') {
      u[col] = cleanMultiline_(v, 2000);
    } else if (col === 'phone' || col === 'whatsapp') {
      if (col === 'whatsapp' && (v === '' || v === null)) u[col] = '';
      else {
        u[col] = normalizePhone_(v);
        if (!u[col]) return fail_('সঠিক মোবাইল নম্বর দিন (01 দিয়ে শুরু, ১১ সংখ্যা)।');
      }
    } else if (col === 'dob') {
      if (v === '' || v === null) u[col] = '';
      else {
        u[col] = validDob_(v);
        if (!u[col]) return fail_('জন্ম তারিখ ঠিকমতো দিন (YYYY-MM-DD)।');
        u.birth_year = +u[col].slice(0, 4);
      }
    } else if (col === 'gender') {
      if (GENDERS.indexOf(v) === -1) return fail_('সঠিক লিঙ্গ বেছে নিন।');
      u[col] = v;
    } else if (col === 'weight') {
      if (v === '' || v === null) u[col] = '';
      else {
        u[col] = Number(v);
        if (isNaN(u[col]) || u[col] < 25 || u[col] > 250) return fail_('ওজন ঠিকমতো দিন।');
      }
    } else if (col === 'bags') {
      u[col] = parseInt(v, 10);
      if (isNaN(u[col]) || u[col] < 1 || u[col] > 20) return fail_('ব্যাগের সংখ্যা ১ থেকে ২০-এর মধ্যে হতে হবে।');
    } else if (col === 'urgency') {
      if (URGENCIES.indexOf(v) === -1) return fail_('সঠিক জরুরিতা বেছে নিন।');
      u[col] = v;
    } else if (col === 'status') {
      if (ADMIN_STATUS[b.tab].indexOf(v) === -1) return fail_('সঠিক status বেছে নিন।');
      u[col] = v;
    } else if (col === 'last_donation' || col === 'needed_at' || col === 'last_confirmed_at') {
      if (v === '' || v === null) u[col] = '';
      else {
        var dt = parseDate_(v);
        if (!dt) return fail_('তারিখ ঠিকমতো দিন।');
        u[col] = dt.toISOString();
      }
    } else if (BOOL_COLS.indexOf(col) !== -1) {
      u[col] = truthy_(v);
    } else if (ADMIN_TEXT[col]) {
      var spec = ADMIN_TEXT[col];
      u[col] = clean_(v, spec[2]);
      var te = checkText_(spec[0], u[col], spec[1], spec[2]);
      if (te) return fail_(te);
    } else {
      u[col] = v;
    }
  }
  Object.keys(u).forEach(function (col) { setCell_(b.tab, row._row, col, u[col]); });
  if (HEADERS[b.tab].indexOf('updated_at') !== -1) {
    setCell_(b.tab, row._row, 'updated_at', new Date().toISOString());
  }
  var changed = Object.keys(u);
  if (changed.length) {
    var detail = 'বদলানো field: ' + changed.join(', ');
    if (u.verified !== undefined) detail += ' · verified=' + u.verified;
    if (u.status !== undefined) detail += ' · status: ' + row.status + ' → ' + u.status;
    logAdmin_('adminUpdate', b.tab, b.id, detail);
  }
  return { ok: true, row: adminRow_(b.tab, findById_(b.tab, b.id)) };
}

function adminDelete_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  if (!HEADERS[b.tab]) return fail_('ভুল tab।');
  var row = findById_(b.tab, b.id);
  if (!row) return fail_('তথ্যটি পাওয়া যায়নি।');
  ss_().getSheetByName(b.tab).deleteRow(row._row);
  logAdmin_('adminDelete', b.tab, b.id,
    'মুছে ফেলা হয়েছে: ' + clean_(row.name || row.contact_name || row.hospital || '', 80));
  return { ok: true };
}

function adminResetPin_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  if (b.type !== 'donor' && b.type !== 'request') return fail_('ভুল ধরন।');
  var tab = b.type === 'request' ? 'requests' : 'donors';
  var row = findById_(tab, b.id);
  if (!row) return fail_('তথ্যটি পাওয়া যায়নি।');
  if (b.newPin !== undefined && b.newPin !== null && b.newPin !== '') {
    if (!validPin_(b.newPin)) return fail_('PIN ৪ থেকে ৬ সংখ্যার হতে হবে।');
    var salt = makeSalt_();
    setCell_(tab, row._row, 'pin_salt', salt);
    setCell_(tab, row._row, 'pin_hash', hashSecret_(salt, String(b.newPin)));
  } else {
    // PIN মুছে দেওয়া — user পুরনো code দিয়ে আবার myClaim করতে পারবেন
    setCell_(tab, row._row, 'pin_salt', '');
    setCell_(tab, row._row, 'pin_hash', '');
  }
  setCell_(tab, row._row, 'updated_at', new Date().toISOString());
  rlClear_(rlKey_('myClaim', b.type + ':' + String(b.id || '')));
  logAdmin_('adminResetPin', tab, b.id, 'PIN reset করা হয়েছে');
  return { ok: true };
}

// ---------- OneSignal push (v5) ----------
// App ID + REST key Script Properties-এ থাকে; REST key কোনো response-এ যায় না।
// Tag মান frontend-এর সঙ্গে মিলিয়ে: group 'O+', district 'Sylhet', available 'true'/'false'।
var PUSH_URL = 'https://jonaki-bd.github.io/torun-blood/#requests'; /* parent: repo নাম আলাদা হলে বদলে দেবেন */
var ONESIGNAL_API = 'https://onesignal.com/api/v1/notifications';

function pushAppId_() {
  var id = props_().getProperty('ONESIGNAL_APP_ID');
  return id ? String(id) : null;
}
function pushRestKey_() {
  var key = props_().getProperty('ONESIGNAL_REST_KEY');
  return key ? String(key) : null;
}
function pushConfigured_() { return !!(pushAppId_() && pushRestKey_()); }

/**
 * নতুন আবেদনের দুই ধাপের push payload (pure function — test-এ যাচাই হয়)।
 * req: {group, bags, hospital, district}। ফেরত: [matching, বাকিরা]।
 * ধাপ ১: group = G AND district = D AND available = 'true' (জোরালো, priority 10)।
 * ধাপ ২: complement — group != G OR district != D OR group/district tag নেই
 *        (matching-রা দুবার পাবে না; priority 5)।
 */
function buildPushPayloads_(req, appId) {
  var group = String(req.group || ''), district = String(req.district || '');
  var bags = Number(req.bags) || 0, hospital = String(req.hospital || '');
  var body = group + ' গ্রুপের ' + bags + ' ব্যাগ রক্ত দরকার — ' + hospital + ', ' + district + '।';
  function base(title, priority, filters) {
    return {
      app_id: appId,
      headings: { en: title },
      contents: { en: body },
      url: PUSH_URL,
      priority: priority,
      ttl: 86400,
      filters: filters,
      data: { type: 'blood_request', group: group, district: district }
    };
  }
  var matching = base('🩸 আপনার গ্রুপের জরুরি রক্ত দরকার', 10, [
    { field: 'tag', key: 'group', value: group, relation: '=' },
    { operator: 'AND' },
    { field: 'tag', key: 'district', value: district, relation: '=' },
    { operator: 'AND' },
    { field: 'tag', key: 'available', value: 'true', relation: '=' }
  ]);
  var rest = base('🩸 জরুরি রক্তের আবেদন', 5, [
    { field: 'tag', key: 'group', value: group, relation: '!=' },
    { operator: 'OR' },
    { field: 'tag', key: 'district', value: district, relation: '!=' },
    { operator: 'OR' },
    { field: 'tag', key: 'group', relation: 'not_exists' },
    { operator: 'OR' },
    { field: 'tag', key: 'district', relation: 'not_exists' },
    { operator: 'OR' },
    { field: 'tag', key: 'available', value: 'true', relation: '!=' },
    { operator: 'OR' },
    { field: 'tag', key: 'available', relation: 'not_exists' }
  ]);
  return [matching, rest];
}

/** একটি payload OneSignal-এ পাঠানো; ফেরত {status, recipients, id} (key কখনো নয়) */
function sendPushPayload_(payload, restKey) {
  var res = UrlFetchApp.fetch(ONESIGNAL_API, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Basic ' + restKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  var out = { status: res.getResponseCode(), recipients: null, id: null };
  try {
    var parsed = JSON.parse(res.getContentText() || '{}');
    if (parsed) {
      if (parsed.recipients !== undefined) out.recipients = parsed.recipients;
      if (parsed.id) out.id = String(parsed.id);
    }
  } catch (e) { /* response parse না হলেও status-ই যথেষ্ট */ }
  return out;
}

/** নতুন আবেদনে দুই ধাপে push; configured না থাকলে/ব্যর্থ হলে নীরবে বাদ */
function sendPushForRequest_(req) {
  try {
    if (!pushConfigured_()) return;
    var payloads = buildPushPayloads_(req, pushAppId_());
    var key = pushRestKey_();
    for (var i = 0; i < payloads.length; i++) { // matching আগে
      try { sendPushPayload_(payloads[i], key); } catch (e) { /* পরের ধাপ তবু চলবে */ }
    }
  } catch (e) { /* push ব্যর্থ হলে আবেদন তৈরি ব্যর্থ হবে না */ }
}

function adminPushSetup_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  var appId = String(b.appId == null ? '' : b.appId).trim();
  if (!appId || /\s/.test(appId) || appId.length > 100) return fail_('সঠিক OneSignal App ID দিন।');
  props_().setProperty('ONESIGNAL_APP_ID', appId);
  var restKey = String(b.restKey == null ? '' : b.restKey).trim();
  if (restKey) props_().setProperty('ONESIGNAL_REST_KEY', restKey); // খালি হলে আগেরটাই থাকে
  logAdmin_('adminPushSetup', '', '', 'OneSignal push setup সংরক্ষণ করা হয়েছে');
  return { ok: true, configured: pushConfigured_(), appId: pushAppId_() };
}

function adminPushStatus_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  return { ok: true, configured: pushConfigured_(), appId: pushAppId_() };
}

function adminPushTest_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  if (!pushConfigured_()) return fail_('OneSignal এখনো setup করা হয়নি।');
  try {
    var result = sendPushPayload_({
      app_id: pushAppId_(),
      headings: { en: '🩸 তরুণ ব্লাড ডোনেশন test notification' },
      contents: { en: 'Push notification ঠিকমতো কাজ করছে।' },
      url: PUSH_URL,
      priority: 10,
      ttl: 3600,
      // tag থাকুক বা না থাকুক — সব subscriber
      filters: [
        { field: 'tag', key: 'available', relation: 'exists' },
        { operator: 'OR' },
        { field: 'tag', key: 'available', relation: 'not_exists' }
      ],
      data: { type: 'push_test' }
    }, pushRestKey_());
    if (result.status < 200 || result.status >= 300) {
      return fail_('Push পাঠাতে সমস্যা হয়েছে (HTTP ' + result.status + ')। App ID ও REST key যাচাই করুন।');
    }
    return { ok: true, sent: true, recipients: result.recipients, id: result.id };
  } catch (e) {
    return fail_('Push পাঠাতে সমস্যা হয়েছে। আবার চেষ্টা করুন।');
  }
}

// ---------- Firebase Cloud Messaging (v6, Android অ্যাপ) ----------
// Service account-এর client_email/private_key/project_id Script Properties-এ থাকে
// (FCM_CLIENT_EMAIL / FCM_PRIVATE_KEY / FCM_PROJECT_ID) — কোনো response-এ যায় না।
// Token fcm_tokens tab-এ; নতুন আবেদনে matching group+district আগে (HIGH), বাকিরা পরে।
var FCM_SCOPE = 'https://www.googleapis.com/auth/firebase.messaging';
var FCM_TOKEN_URL = 'https://oauth2.googleapis.com/token';
var FCM_CHANNEL_ID = 'blood_requests'; // Android অ্যাপের notification channel-এর সঙ্গে মিলিয়ে

function fcmConfigured_() {
  var p = props_();
  return !!(p.getProperty('FCM_CLIENT_EMAIL') && p.getProperty('FCM_PRIVATE_KEY') &&
            p.getProperty('FCM_PROJECT_ID'));
}

/** FCM token-এর আকার যাচাই: দৈর্ঘ্য + charset (instanceId:APA91b… ধরনের) */
function validFcmToken_(t) {
  return typeof t === 'string' && t.length >= 20 && t.length <= 4096 &&
    /^[A-Za-z0-9_\-:.]+$/.test(t);
}

/** অ্যাপ থেকে token নিবন্ধন/হালনাগাদ (upsert)। group/district খালি চলবে। */
function registerFcmToken_(b) {
  var token = String(b.token == null ? '' : b.token).trim();
  if (!validFcmToken_(token)) return fail_('সঠিক notification token পাওয়া যায়নি।');
  var group = String(b.group == null ? '' : b.group).trim();
  if (group && GROUPS.indexOf(group) === -1) return fail_('সঠিক রক্তের গ্রুপ দিন।');
  var district = '';
  if (b.district) {
    district = normalizeDistrict_(b.district);
    if (!district) return fail_('সঠিক জেলা দিন।');
  }
  var nowIso = new Date().toISOString();
  var rows = readRows_('fcm_tokens');
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i].token || '') === token) {
      setCell_('fcm_tokens', rows[i]._row, 'group', group);
      setCell_('fcm_tokens', rows[i]._row, 'district', district);
      setCell_('fcm_tokens', rows[i]._row, 'updated_at', nowIso);
      return { ok: true, registered: true, updated: true };
    }
  }
  appendObj_('fcm_tokens', {
    token: token, group: group, district: district,
    updated_at: nowIso, created_at: nowIso
  });
  return { ok: true, registered: true, updated: false };
}

/** অ্যাপে নোটিফিকেশন বন্ধ করলে token মুছে ফেলা (token জানাটাই যথেষ্ট প্রমাণ) */
function deleteFcmToken_(b) {
  var token = String(b.token == null ? '' : b.token).trim();
  if (!validFcmToken_(token)) return fail_('সঠিক notification token পাওয়া যায়নি।');
  var rows = readRows_('fcm_tokens');
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i].token || '') === token) {
      ss_().getSheetByName('fcm_tokens').deleteRow(rows[i]._row);
      return { ok: true, deleted: true };
    }
  }
  return { ok: true, deleted: false };
}

function adminFcmSetup_(b) {
  // One-time bootstrap: allowed without admin token only while FCM is not yet
  // configured (same pattern as setupAdmin). Once configured, admin token required.
  if (fcmConfigured_() && !adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  var sa = b.serviceAccountJson;
  if (typeof sa === 'string') {
    try { sa = JSON.parse(sa); } catch (e) { return fail_('Service account JSON ঠিকমতো পড়া যায়নি।'); }
  }
  if (!sa || typeof sa !== 'object') return fail_('Service account JSON দিন।');
  var email = String(sa.client_email || '').trim();
  var key = String(sa.private_key || '').replace(/\\n/g, '\n').trim();
  var projectId = String(sa.project_id || '').trim();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return fail_('JSON-এ সঠিক client_email নেই।');
  if (key.indexOf('-----BEGIN PRIVATE KEY-----') === -1 ||
      key.indexOf('-----END PRIVATE KEY-----') === -1) return fail_('JSON-এ সঠিক private_key নেই।');
  if (!/^[a-z0-9][a-z0-9\-]{2,60}$/.test(projectId)) return fail_('JSON-এ সঠিক project_id নেই।');
  var p = props_();
  p.setProperty('FCM_CLIENT_EMAIL', email);
  p.setProperty('FCM_PRIVATE_KEY', key);
  p.setProperty('FCM_PROJECT_ID', projectId);
  try { CacheService.getScriptCache().remove('fcm_access_token'); } catch (e) {}
  logAdmin_('adminFcmSetup', '', '', 'Firebase (FCM) setup সংরক্ষণ করা হয়েছে · project: ' + projectId);
  return { ok: true, configured: fcmConfigured_(), projectId: projectId };
}

function adminFcmStatus_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  return {
    ok: true,
    configured: fcmConfigured_(),
    projectId: props_().getProperty('FCM_PROJECT_ID') || null,
    tokenCount: readRows_('fcm_tokens').length
  };
}

function adminFcmTest_(b) {
  if (!adminAuth_(b.token)) return fail_('Admin session মেয়াদ শেষ বা ভুল। আবার login করুন।');
  if (!fcmConfigured_()) return fail_('Firebase এখনো setup করা হয়নি।');
  var title = clean_(b.title, 80) || '🩸 Test notification';
  var body = clean_(b.body, 200) || 'অ্যাপের push notification ঠিকমতো কাজ করছে।';
  var rows = readRows_('fcm_tokens');
  if (!rows.length) return { ok: true, sent: 0, failed: 0, removed: 0, tokenCount: 0 };
  var result = sendFcmToRows_(rows, title, body, { type: 'fcm_test' }, true);
  return { ok: true, sent: result.sent, failed: result.failed, removed: result.removed,
           tokenCount: rows.length };
}

/** base64url (padding ছাড়া) — string বা byte array দুটোই চলবে */
function b64url_(input) {
  return Utilities.base64EncodeWebSafe(input).replace(/=+$/, '');
}

/** Service account JWT বানিয়ে OAuth access token; CacheService-এ ~৫০ মিনিট cache */
function fcmAccessToken_() {
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) {}
  if (cache) {
    var cached = cache.get('fcm_access_token');
    if (cached) return cached;
  }
  var p = props_();
  var now = Math.floor(Date.now() / 1000);
  var header = b64url_(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  var claims = b64url_(JSON.stringify({
    iss: p.getProperty('FCM_CLIENT_EMAIL'),
    scope: FCM_SCOPE,
    aud: FCM_TOKEN_URL,
    iat: now,
    exp: now + 3600
  }));
  var signingInput = header + '.' + claims;
  var signature = Utilities.computeRsaSha256Signature(
    signingInput, p.getProperty('FCM_PRIVATE_KEY'));
  var jwt = signingInput + '.' + b64url_(signature);
  var res = UrlFetchApp.fetch(FCM_TOKEN_URL, {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: 'grant_type=' + encodeURIComponent('urn:ietf:params:oauth:grant-type:jwt-bearer') +
             '&assertion=' + encodeURIComponent(jwt),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() < 200 || res.getResponseCode() >= 300) {
    throw new Error('FCM OAuth ব্যর্থ (HTTP ' + res.getResponseCode() + ')');
  }
  var parsed = JSON.parse(res.getContentText() || '{}');
  if (!parsed.access_token) throw new Error('FCM OAuth token পাওয়া যায়নি');
  var ttl = Math.min(3000, Math.max(60, (Number(parsed.expires_in) || 3600) - 300));
  if (cache) { try { cache.put('fcm_access_token', parsed.access_token, ttl); } catch (e) {} }
  return parsed.access_token;
}

/** একটি FCM HTTP v1 message payload (pure function — test-এ যাচাই হয়) */
function buildFcmMessage_(token, title, body, data, highPriority) {
  var dataStrings = {};
  Object.keys(data || {}).forEach(function (k) { dataStrings[k] = String(data[k]); });
  dataStrings.url = PUSH_URL;
  return {
    message: {
      token: token,
      notification: { title: title, body: body },
      data: dataStrings,
      android: {
        priority: highPriority ? 'HIGH' : 'NORMAL',
        ttl: '86400s',
        notification: { channel_id: FCM_CHANNEL_ID, sound: 'default' }
      }
    }
  };
}

/** token মৃত কিনা: UNREGISTERED, অথবা token-সংক্রান্ত INVALID_ARGUMENT */
function fcmErrorIsDeadToken_(status, responseText) {
  var text = String(responseText || '');
  if (text.indexOf('UNREGISTERED') !== -1) return true;
  if (status === 404) return true;
  if (text.indexOf('INVALID_ARGUMENT') !== -1 &&
      /token|registration/i.test(text)) return true;
  return false;
}

/** matching group+district আগে, বাকিরা পরে (pure function) */
function partitionFcmTokens_(rows, group, district) {
  var matching = [], rest = [];
  rows.forEach(function (r) {
    if (String(r.group || '') === group && String(r.district || '') === district &&
        group && district) matching.push(r);
    else rest.push(r);
  });
  return [matching, rest];
}

/**
 * একদল token-row-তে FCM পাঠানো (fetchAll, ১০০ করে chunk)।
 * মৃত token sheet থেকে মুছে ফেলা হয়। ফেরত {sent, failed, removed}।
 */
function sendFcmToRows_(rows, title, body, data, highPriority) {
  var out = { sent: 0, failed: 0, removed: 0 };
  if (!rows.length) return out;
  var accessToken = fcmAccessToken_();
  var url = 'https://fcm.googleapis.com/v1/projects/' +
    encodeURIComponent(props_().getProperty('FCM_PROJECT_ID')) + '/messages:send';
  var deadRows = [];
  for (var start = 0; start < rows.length; start += 100) {
    var chunk = rows.slice(start, start + 100);
    var requests = chunk.map(function (r) {
      return {
        url: url,
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + accessToken },
        payload: JSON.stringify(buildFcmMessage_(
          String(r.token), title, body, data, highPriority)),
        muteHttpExceptions: true
      };
    });
    var responses = UrlFetchApp.fetchAll(requests);
    responses.forEach(function (res, i) {
      var status = res.getResponseCode();
      if (status >= 200 && status < 300) { out.sent++; return; }
      out.failed++;
      if (fcmErrorIsDeadToken_(status, res.getContentText())) deadRows.push(chunk[i]._row);
    });
  }
  if (deadRows.length) {
    var sh = ss_().getSheetByName('fcm_tokens');
    deadRows.sort(function (a, b) { return b - a; }); // নিচ থেকে মুছলে row নম্বর সরে না
    deadRows.forEach(function (rowNum) {
      try { sh.deleteRow(rowNum); out.removed++; } catch (e) {}
    });
  }
  return out;
}

/** নতুন আবেদনে FCM: matching আগে (HIGH), বাকিরা পরে; ব্যর্থতা নীরবে বাদ */
function sendFcmForRequest_(req) {
  try {
    if (!fcmConfigured_()) return;
    var rows = readRows_('fcm_tokens').filter(function (r) {
      return validFcmToken_(String(r.token || ''));
    });
    if (!rows.length) return;
    var group = String(req.group || ''), district = String(req.district || '');
    var bags = Number(req.bags) || 0, hospital = String(req.hospital || '');
    var body = group + ' গ্রুপের ' + bags + ' ব্যাগ রক্ত দরকার — ' + hospital + ', ' + district + '।';
    var data = { type: 'blood_request', group: group, district: district };
    var parts = partitionFcmTokens_(rows, group, district);
    try {
      sendFcmToRows_(parts[0], '🩸 আপনার গ্রুপের জরুরি রক্ত দরকার', body, data, true);
    } catch (e) { /* matching ব্যর্থ হলেও বাকিদেরটা চলবে */ }
    try {
      sendFcmToRows_(parts[1], '🩸 জরুরি রক্তের আবেদন', body, data, false);
    } catch (e) {}
  } catch (e) { /* FCM ব্যর্থ হলে আবেদন তৈরি ব্যর্থ হবে না */ }
}

// ---------- স্বয়ংক্রিয় backup (v7) ----------
// dailyBackup(): spreadsheet-এর তারিখসহ copy Drive-এ রাখে, ১৪ দিনের পুরনো
// backup trash-এ পাঠায়। setupBackupTrigger() একবার চালালে প্রতিদিনের trigger
// বসবে (Drive permission চাইলে Allow দিতে হবে)।
var BACKUP_PREFIX = 'তরুণ ব্লাড ডোনেশন backup ';
var BACKUP_KEEP_DAYS = 14;

function backupName_(date) {
  var y = date.getFullYear();
  var m = String(date.getMonth() + 1).padStart(2, '0');
  var d = String(date.getDate()).padStart(2, '0');
  return BACKUP_PREFIX + y + '-' + m + '-' + d;
}

function dailyBackup() {
  var ss = ss_();
  var file = DriveApp.getFileById(ss.getId());
  var copy = file.makeCopy(backupName_(new Date()));
  // পুরনো backup পরিষ্কার: নামে prefix থাকা ও ১৪ দিনের বেশি পুরনো ফাইল trash-এ
  var cutoff = Date.now() - BACKUP_KEEP_DAYS * 86400000;
  var trashed = 0;
  var files = DriveApp.searchFiles(
    "name contains '" + BACKUP_PREFIX.trim() + "' and trashed = false");
  while (files.hasNext()) {
    var f = files.next();
    if (f.getId() === copy.getId()) continue;
    if (f.getName().indexOf(BACKUP_PREFIX) !== 0) continue;
    if (f.getDateCreated().getTime() < cutoff) { f.setTrashed(true); trashed++; }
  }
  Logger.log('backup তৈরি: ' + copy.getName() + ' · পুরনো backup trash: ' + trashed);
  return { ok: true, name: copy.getName(), trashed: trashed };
}

/** একবার চালালেই প্রতিদিন ভোর ~৩টায় dailyBackup চলবে; পুরনো একই trigger সরিয়ে দেয় */
function setupBackupTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(3).create();
  Logger.log('daily backup trigger বসানো হয়েছে (প্রতিদিন ভোর ~৩টা)।');
  return { ok: true };
}
