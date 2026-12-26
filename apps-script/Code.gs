/**
 * მეგობარი თათი: შეკვეთების სკრიპტი (Google Apps Script).
 * ეს კოდი ცხრილს "მეგობარი თათი: მართვა და შეკვეთები" ეკუთვნის.
 * საიტი აქედან კითხულობს პარამეტრებს (doGet) და აქ აგზავნის შეკვეთებს (doPost).
 */

var TZ = 'Asia/Tbilisi';
var SHEET_SETTINGS = 'პარამეტრები';
var SHEET_PRODUCTS = 'პროდუქტები';
var SHEET_ORDERS = 'შეკვეთები';
var DAYS_AHEAD = 14;
var STATUS_NEW = 'ახალი';
var STATUS_DELIVERED = 'მიტანილი';
var STATUS_CANCELLED = 'გაუქმებული';

// სოფლები: [ფასის ჯგუფი, სახელი, მიმართულება]. საიტზეც იგივე სია უნდა იყოს.
// ფასის ჯგუფი: near = fee_near, mid = fee_mid, far = fee_far (პარამეტრების ჩანართში).
var AREAS = {
  tskneti: ['near', 'წყნეთი', 'სამხრეთი'], tsavkisi: ['near', 'წავკისი', 'სამხრეთი'], shindisi: ['near', 'შინდისი', 'სამხრეთი'],
  okrokana: ['near', 'ოქროყანა', 'სამხრეთი'], tabakhmela: ['near', 'ტაბახმელა', 'სამხრეთი'],
  kojori: ['mid', 'კოჯორი', 'სამხრეთი'], kiketi: ['mid', 'კიკეთი', 'სამხრეთი'],
  lilo: ['mid', 'ლილო', 'აღმოსავლეთი'], teleti: ['mid', 'თელეთი', 'აღმოსავლეთი'], vaziani: ['mid', 'ვაზიანი', 'აღმოსავლეთი'],
  norio: ['far', 'ნორიო', 'აღმოსავლეთი'], martkopi: ['far', 'მარტყოფი', 'აღმოსავლეთი'], gamarjveba: ['far', 'გამარჯვება', 'აღმოსავლეთი']
};
var WEEKDAYS = { 'კვირა': 0, 'ორშაბათი': 1, 'სამშაბათი': 2, 'ოთხშაბათი': 3, 'ხუთშაბათი': 4, 'პარასკევი': 5, 'შაბათი': 6 };

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function dateKey_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }

function normDate_(v) {
  if (v instanceof Date) return dateKey_(v);
  var s = String(v || '').trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{1,2})[.\/](\d{1,2})[.\/](\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return '';
}

function readSettings_() {
  var rows = ss_().getSheetByName(SHEET_SETTINGS).getDataRange().getValues();
  var s = {};
  for (var i = 1; i < rows.length; i++) if (rows[i][0]) s[String(rows[i][0]).trim()] = rows[i][2];
  var closed = [];
  var rawClosed = s.closed_dates;
  if (rawClosed instanceof Date) closed.push(dateKey_(rawClosed));
  else String(rawClosed || '').split(/[,;\n]+/).forEach(function (x) { var k = normDate_(x); if (k) closed.push(k); });
  var daysOff = [];
  String(s.days_off || '').split(/[,;\n]+/).forEach(function (x) { var w = WEEKDAYS[String(x).trim()]; if (w !== undefined) daysOff.push(w); });
  var on = s.orders_on;
  return {
    ordersOn: on === true || String(on).toUpperCase() === 'TRUE',
    pauseMessage: String(s.pause_message || ''),
    dailyLimit: Number(s.daily_limit) || 5,
    cutoffHour: s.cutoff_hour === '' || s.cutoff_hour == null || isNaN(Number(s.cutoff_hour)) ? 18 : Number(s.cutoff_hour),
    daysOff: daysOff,
    closedDates: closed,
    freeFrom: Number(s.free_from) || 0,
    fees: { near: Number(s.fee_near) || 0, mid: Number(s.fee_mid) || 0, far: Number(s.fee_far) || 0 },
    shopEmail: String(s.shop_email || '').trim(),
    shopPhone: String(s.shop_phone || '').trim(),
    customerEmails: s.customer_emails === true || String(s.customer_emails).toUpperCase() === 'TRUE'
  };
}

function readProducts_() {
  var rows = ss_().getSheetByName(SHEET_PRODUCTS).getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    list.push({ id: String(r[0]).trim(), ka: String(r[1]), en: String(r[2]), size: String(r[3]),
      cost: r[4] === '' ? null : Number(r[4]), price: Number(r[5]) || 0, stock: r[6] === true || String(r[6]).toUpperCase() === 'TRUE' });
  }
  return list;
}

// რამდენი შეკვეთაა თითოეულ დღეზე (გაუქმებულის გარდა).
function countsByDate_() {
  var sh = ss_().getSheetByName(SHEET_ORDERS);
  var last = sh.getLastRow();
  var counts = {};
  if (last < 2) return counts;
  var vals = sh.getRange(2, 1, last - 1, 18).getValues();
  vals.forEach(function (r) {
    if (r[17] === STATUS_CANCELLED) return;
    var k = normDate_(r[2]);
    if (k) counts[k] = (counts[k] || 0) + 1;
  });
  return counts;
}

// დღეს შეკვეთა არ მიიღება. ხვალისთვის შეკვეთა cutoff_hour საათამდე (თბილისის დროით) მიიღება.
function availableDays_(settings) {
  var counts = countsByDate_();
  var now = new Date();
  var hour = Number(Utilities.formatDate(now, TZ, 'H'));
  var days = [];
  for (var i = 1; i <= DAYS_AHEAD; i++) {
    var d = new Date(now.getTime() + i * 86400000);
    var k = dateKey_(d);
    var wd = Number(Utilities.formatDate(d, TZ, 'u')) % 7; // 1=ორშაბათი ... 7=კვირა
    var state = 'open';
    if (settings.daysOff.indexOf(wd) >= 0 || settings.closedDates.indexOf(k) >= 0) state = 'closed';
    else if (i === 1 && hour >= settings.cutoffHour) state = 'closed';
    else if ((counts[k] || 0) >= settings.dailyLimit) state = 'full';
    days.push({ date: k, state: state });
  }
  return days;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// საიტი ითხოვს პარამეტრებს. შეკვეთების რაოდენობა და ლიმიტი აქედან არ ჩანს.
function doGet() {
  var s = readSettings_();
  var products = readProducts_().map(function (p) { return { id: p.id, ka: p.ka, en: p.en, size: p.size, price: p.price, stock: p.stock }; });
  return json_({ ok: true, ordersOn: s.ordersOn, pauseMessage: s.pauseMessage, freeFrom: s.freeFrom, fees: s.fees, cutoffHour: s.cutoffHour,
    shopEmail: s.shopEmail, shopPhone: s.shopPhone, customerEmails: s.customerEmails, products: products, days: availableDays_(s) });
}

function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); }

// საიტი აგზავნის შეკვეთას.
function doPost(e) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return json_({ ok: false, error: 'busy' }); }
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    if (body.website) return json_({ ok: true }); // სპამის ფარული ველი
    var s = readSettings_();
    if (body.action === 'cancel') return json_(cancelOrder_(body, s));
    if (!s.ordersOn) return json_({ ok: false, error: 'paused' });

    var name = clean_(body.name, 80), phone = clean_(body.phone, 30), email = clean_(body.email, 120);
    var address = clean_(body.address, 200), lang = body.lang === 'en' ? 'en' : 'ka';
    var payment = body.payment === 'transfer' ? 'გადარიცხვა (თიბისი)' : 'ნაღდი';
    if (!name || !phone || !address) return json_({ ok: false, error: 'missing' });
    if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) email = '';

    var area = AREAS[body.area];
    if (!area) return json_({ ok: false, error: 'area' });

    var day = availableDays_(s).filter(function (d) { return d.date === body.date; })[0];
    if (!day || day.state !== 'open') return json_({ ok: false, error: 'date' });

    var products = readProducts_();
    var items = [], bags = 0, sum = 0, cost = 0, costKnown = true;
    var cart = body.cart || {};
    products.forEach(function (p) {
      var q = Math.max(0, Math.min(20, Math.floor(Number(cart[p.id]) || 0)));
      if (!q) return;
      if (!p.stock) throw new Error('stock');
      items.push(p.ka + ' × ' + q);
      bags += q; sum += p.price * q;
      if (p.cost === null) costKnown = false; else cost += p.cost * q;
    });
    if (!bags) return json_({ ok: false, error: 'empty' });

    var fee = sum >= s.freeFrom ? 0 : (s.fees[area[0]] || 0);
    var total = sum + fee;

    var sh = ss_().getSheetByName(SHEET_ORDERS);
    var row = sh.getLastRow() + 1;
    var no = row - 1;
    sh.getRange(row, 1, 1, 20).setValues([[no, new Date(), "'" + body.date, name, "'" + phone, email, area[1], area[2],
      address, items.join(', '), bags, sum, fee, total, costKnown ? cost : '',
      '=IF(R' + row + '="' + STATUS_CANCELLED + '",0,IF(O' + row + '="","",L' + row + '-O' + row + '))',
      payment, STATUS_NEW, lang, '']]);

    var summary = 'შეკვეთა №' + no + '\n' + 'მიწოდების დღე: ' + body.date + '\n' + 'სახელი: ' + name + '\n' + 'ტელეფონი: ' + phone + '\n' +
      (email ? 'ელფოსტა: ' + email + '\n' : '') + 'სოფელი: ' + area[1] + ' (' + area[2] + ')' + '\n' + 'მისამართი: ' + address + '\n' +
      'პროდუქტები: ' + items.join(', ') + '\n' + 'პროდუქტი: ' + sum + ' ₾, მიწოდება: ' + fee + ' ₾, სულ: ' + total + ' ₾\n' + 'გადახდა: ' + payment;

    if (s.shopEmail) {
      MailApp.sendEmail({ to: s.shopEmail, subject: 'ახალი შეკვეთა №' + no + ': ' + body.date + ', ' + area[1],
        body: summary + '\n\nცხრილი: ' + ss_().getUrl(), name: 'მეგობარი თათი' });
    }
    if (email && s.customerEmails) {
      var subject = lang === 'en' ? 'Friendly Paw: order received' : 'მეგობარი თათი: შეკვეთა მიღებულია';
      var text = lang === 'en'
        ? 'Thank you, ' + name + '! We received your order #' + no + ' and will deliver it on ' + body.date + '.\n\n' + items.join(', ') + '\nTotal: ' + total + ' GEL (delivery ' + fee + ' GEL). Payment: cash or bank transfer to TBC Bank.\n\nTo cancel, use the "Cancel an order" form on our site with order number ' + no + ' and your phone, by ' + s.cutoffHour + ':00 the day before delivery.\n\nWith love, Friendly Paw'
        : 'გმადლობთ, ' + name + '! შეკვეთა №' + no + ' მივიღეთ და მოგიტანთ ' + body.date + '-ში.\n\n' + items.join(', ') + '\nსულ: ' + total + ' ₾ (მიწოდება ' + fee + ' ₾). გადახდა: ნაღდით ან გადარიცხვით თიბისი ბანკზე.\n\nგაუქმება შეგიძლია საიტზე, „შეკვეთის გაუქმების“ ფორმით: შეკვეთის ნომერი ' + no + ' და შენი ტელეფონი, მიწოდების წინა დღის ' + s.cutoffHour + ':00-მდე.\n\nსიყვარულით, მეგობარი თათი';
      var opts = { to: email, subject: subject, body: text, name: 'მეგობარი თათი' };
      if (s.shopEmail) opts.replyTo = s.shopEmail;
      MailApp.sendEmail(opts);
    }
    return json_({ ok: true, orderNo: no, date: body.date, total: total, fee: fee });
  } catch (err) {
    return json_({ ok: false, error: String(err.message) === 'stock' ? 'stock' : 'server' });
  } finally {
    lock.releaseLock();
  }
}

// ტელეფონის შედარება: მხოლოდ ციფრები, ბოლო 9 (ასე +995 და 0-ით დაწყებული ნომრებიც ემთხვევა).
function phoneKey_(v) { var d = String(v == null ? '' : v).replace(/\D/g, ''); return d.length > 9 ? d.slice(-9) : d; }

// მყიდველი აუქმებს შეკვეთას: შეკვეთის ნომერი + ტელეფონი, მიწოდების წინა დღის cutoff_hour საათამდე (თბილისის დროით).
function cancelOrder_(body, s) {
  var no = Number(String(body.orderNo || '').replace(/\D/g, ''));
  var phone = phoneKey_(body.phone);
  if (!no || phone.length < 6) return { ok: false, error: 'nomatch' };
  var sh = ss_().getSheetByName(SHEET_ORDERS);
  var last = sh.getLastRow();
  if (last < 2) return { ok: false, error: 'nomatch' };
  var vals = sh.getRange(2, 1, last - 1, 18).getValues();
  var idx = -1;
  for (var i = 0; i < vals.length; i++) if (Number(vals[i][0]) === no) { idx = i; break; }
  if (idx < 0 || phoneKey_(vals[idx][4]) !== phone) return { ok: false, error: 'nomatch' };
  var r = vals[idx], row = idx + 2, date = normDate_(r[2]);
  if (r[17] === STATUS_CANCELLED) return { ok: false, error: 'already', orderNo: no };
  if (r[17] === STATUS_DELIVERED || !date) return { ok: false, error: 'late', orderNo: no };
  var now = new Date();
  var today = dateKey_(now), hour = Number(Utilities.formatDate(now, TZ, 'H'));
  var p = date.split('-');
  var dayBefore = dateKey_(new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]) - 1, 8)));
  if (today > dayBefore || (today === dayBefore && hour >= s.cutoffHour)) return { ok: false, error: 'late', orderNo: no, date: date };

  sh.getRange(row, 18).setValue(STATUS_CANCELLED).setNote('მყიდველმა გააუქმა საიტიდან: ' + Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm'));
  if (s.shopEmail) {
    MailApp.sendEmail({ to: s.shopEmail, name: 'მეგობარი თათი',
      subject: 'შეკვეთა №' + no + ' გაუქმდა: ' + date + ', ' + r[6],
      body: 'მყიდველმა საიტიდან გააუქმა შეკვეთა №' + no + '.\n' + 'მიწოდების დღე: ' + date + '\n' + 'სახელი: ' + r[3] + '\n' +
        'ტელეფონი: ' + r[4] + '\n' + 'სოფელი: ' + r[6] + '\n' + 'პროდუქტები: ' + r[9] + '\n' + 'სულ: ' + r[13] + ' ₾\n\n' +
        'ცხრილში სტატუსი „' + STATUS_CANCELLED + '“ გახდა და ეს ადგილი იმ დღეზე ისევ თავისუფალია.\n\nცხრილი: ' + ss_().getUrl() });
  }
  return { ok: true, orderNo: no, date: date };
}

// ყოველდღიური შეხსენება: მიტანიდან 30 დღის შემდეგ, თუ მყიდველმა ელფოსტა დატოვა.
function sendReminders() {
  var s = readSettings_();
  if (!s.customerEmails) return;
  var sh = ss_().getSheetByName(SHEET_ORDERS);
  var last = sh.getLastRow();
  if (last < 2) return;
  var vals = sh.getRange(2, 1, last - 1, 20).getValues();
  var target = dateKey_(new Date(new Date().getTime() - 30 * 86400000));
  vals.forEach(function (r, i) {
    if (r[17] !== STATUS_DELIVERED || !r[5] || r[19]) return;
    if (normDate_(r[2]) !== target) return;
    var en = r[18] === 'en';
    var opts = { to: String(r[5]), name: 'მეგობარი თათი',
      subject: en ? 'Friendly Paw: time for a new bag?' : 'მეგობარი თათი: ახალი ტომრის დრო ხომ არ არის?',
      body: en ? 'Hi ' + r[3] + ', it has been a month since your last order. If the food is running low, you can order again on our site.\n\nWith love, Friendly Paw'
               : 'გამარჯობა, ' + r[3] + '! წინა შეკვეთიდან ერთი თვე გავიდა. თუ საკვები გელევა, ახალი შეკვეთა საიტიდან შეგიძლია.\n\nსიყვარულით, მეგობარი თათი' };
    if (s.shopEmail) opts.replyTo = s.shopEmail;
    MailApp.sendEmail(opts);
    sh.getRange(i + 2, 20).setValue(true);
  });
}

// ერთხელ გაუშვი: ყოველდღიური შეხსენების ჩართვა (დილის 10 საათზე).
function setupDailyReminder() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'sendReminders') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sendReminders').timeBased().everyDays(1).atHour(10).inTimezone(TZ).create();
}
