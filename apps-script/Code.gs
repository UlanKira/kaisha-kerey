/**
 * Қайша Керей — учёт прихода и ухода сотрудников по лицу.
 * Google Таблица + Telegram-бот + страница-терминал с камерой.
 *
 * Ничего в этом файле менять не нужно. Все настройки — в листе «Настройки»
 * и в меню «⚙️ Учёт» в самой таблице.
 */

var SHEET_SETTINGS = 'Баптаулар';
var SHEET_STAFF = 'Қызметкерлер';
var SHEET_LOG = 'Журнал';
var LOG_HEADERS = ['Күні', 'Қызметкер', 'Келген уақыты', 'Кешігу', 'Кешігу себебі', 'Кеткен уақыты', 'Ерте кету', 'Ерте кету себебі'];
var STAFF_HEADERS = ['Аты-жөні', 'Код', 'Telegram ID', 'Telegram байлау сілтемесі', 'Бет фотосы', 'Бет деректері (өзгертпеңіз)'];
var SETTINGS_LABELS = ['Баптау', 'Жұмыс басталуы', 'Жұмыс аяқталуы', 'Кешігуге рұқсат, мин', 'Әкімші PIN коды', 'Терминал сілтемесі', 'Демалыс күндері', 'Үстеме жұмыс, мин'];
var SETTINGS_DEFAULTS = { 7: 'Жексенбі', 8: 30 }; // строки 7–8 добавляются сами, если их нет
var DUR_FORMAT = '[h] "сағ" m "мин"';
var TIMEZONE = 'Asia/Almaty';
var PAGE_BASE = 'https://ulankira.github.io/kaisha-kerey/'; // страница с камерой (GitHub Pages)
var REPEAT_GUARD_MIN = 15; // повторное сканирование в течение 15 минут после прихода игнорируется

// Колонки журнала (1 = A)
var L_DATE = 1, L_NAME = 2, L_IN = 3, L_LATE = 4, L_LATE_WHY = 5, L_OUT = 6, L_EARLY = 7, L_EARLY_WHY = 8;
// Колонки сотрудников
var S_NAME = 1, S_CODE = 2, S_TG = 3, S_LINK = 4, S_PHOTOS = 5, S_FACES = 6;

/* ===================== МЕНЮ И НАСТРОЙКА ===================== */

function onOpen() {
  try { localize_(); } catch (e) { console.error(e); }
  SpreadsheetApp.getUi().createMenu('⚙️ Есеп')
    .addItem('1. Алғашқы баптау', 'setupSheets')
    .addItem('2. Ботты қосу', 'connectBot')
    .addSeparator()
    .addItem('Байланысты тексеру', 'checkBot')
    .addItem('Журналды тазалау', 'clearLog')
    .addSeparator()
    .addItem('Айлық кестені жаңарту', 'menuRebuildMonth')
    .addItem('Айлық есепті Telegram-ға жіберу', 'menuSendMonthReport')
    .addToUi();
}

function setupSheets() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TIMEZONE);

  var st = ss.getSheetByName(SHEET_SETTINGS) || ss.insertSheet(SHEET_SETTINGS);
  if (st.getLastRow() < 2) {
    st.getRange(1, 1, 6, 2).setValues([
      ['Баптау', 'Мәні'],
      ['Жұмыс басталуы', '09:00'],
      ['Жұмыс аяқталуы', '18:00'],
      ['Кешігуге рұқсат, мин', 5],
      ['Әкімші PIN коды', String(Math.floor(1000 + Math.random() * 9000))],
      ['Терминал сілтемесі', '(2-қадамнан кейін шығады)']
    ]);
    st.getRange('B2:B3').setNumberFormat('@');
    st.getRange('B2:B3').setValues([['09:00'], ['18:00']]);
    st.getRange('B5').setNumberFormat('@');
    st.getRange('A1:B1').setFontWeight('bold');
    st.setColumnWidth(1, 220); st.setColumnWidth(2, 320);
  }

  var sf = ss.getSheetByName(SHEET_STAFF) || ss.insertSheet(SHEET_STAFF);
  if (sf.getLastRow() < 1) {
    sf.getRange(1, 1, 1, 6).setValues([STAFF_HEADERS]);
    sf.getRange('A1:F1').setFontWeight('bold');
    sf.setFrozenRows(1);
    sf.setColumnWidth(1, 200); sf.setColumnWidth(4, 330); sf.setColumnWidth(6, 120);
  }

  var lg = ss.getSheetByName(SHEET_LOG) || ss.insertSheet(SHEET_LOG);
  if (lg.getLastRow() < 1) {
    lg.getRange(1, 1, 1, 8).setValues([LOG_HEADERS]);
    lg.getRange('A1:H1').setFontWeight('bold').setWrap(true);
    lg.setFrozenRows(1);
    lg.getRange('A:A').setNumberFormat('@');
    lg.getRange('C:C').setNumberFormat('@');
    lg.getRange('F:F').setNumberFormat('@');
    lg.getRange('D:D').setNumberFormat(DUR_FORMAT);
    lg.getRange('G:G').setNumberFormat(DUR_FORMAT);
    lg.setColumnWidth(2, 180); lg.setColumnWidth(5, 280); lg.setColumnWidth(8, 280);
    var rng = lg.getRange('A2:H');
    lg.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$D2>0')
        .setBackground('#f4c7c3').setFontColor('#a50e0e').setRanges([rng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$G2>0')
        .setBackground('#fce8b2').setRanges([rng]).build()
    ]);
  }

  var def = ss.getSheetByName('Лист1') || ss.getSheetByName('Парақ1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 3) ss.deleteSheet(def);

  SpreadsheetApp.getUi().alert('Дайын ✅\n\nПарақтар жасалды. Әкімші PIN коды — «Баптаулар» парағында.\nЕнді веб-қосымшаны жариялап, «2. Ботты қосу» қадамын орындаңыз.');
}

function connectBot() {
  var ui = SpreadsheetApp.getUi();
  var props = PropertiesService.getScriptProperties();

  var hasOld = !!props.getProperty('BOT_TOKEN');
  var r1 = ui.prompt('1-қадам (2-ден)', 'BotFather берген бот токенін қойыңыз (ол жасырын сақталады, кестеде көрінбейді):' + (hasOld ? '\n\nТокен сақталған — өрісті бос қалдыруға болады.' : ''), ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  var token = r1.getResponseText().trim() || props.getProperty('BOT_TOKEN') || '';
  if (!/^\d+:[\w-]{30,}$/.test(token)) { ui.alert('Бұл токенге ұқсамайды. Ол былай көрінеді: 123456789:AAH...'); return; }

  var oldUrl = props.getProperty('WEB_APP_URL');
  var r2 = ui.prompt('2-қадам (2-ден)', 'Веб-қосымша сілтемесін қойыңыз (/exec деп аяқталады):' + (oldUrl ? '\n\nСілтеме сақталған — өрісті бос қалдыруға болады.' : ''), ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  var url = r2.getResponseText().trim() || oldUrl || '';
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url)) { ui.alert('Сілтеме https://script.google.com/ деп басталып, /exec деп аяқталуы керек'); return; }

  props.setProperty('BOT_TOKEN', token);
  props.setProperty('WEB_APP_URL', url);

  var me = tg_('getMe', {});
  if (!me || !me.ok) { ui.alert('Telegram токенді қабылдамады. Тексеріп, қайталап көріңіз.'); return; }
  props.setProperty('BOT_USERNAME', me.result.username);

  // Google отвечает Telegram перенаправлением (302), из-за чего вебхук «застревает».
  // Поэтому бот сам забирает новые сообщения раз в минуту.
  var wh = tg_('deleteWebhook', { drop_pending_updates: false });
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'pollTelegram') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('pollTelegram').timeBased().everyMinutes(1).create();
  pollTelegram();
  tg_('setMyCommands', { commands: [
    { command: 'start', description: 'Бастау' },
    { command: 'today', description: 'Бүгін кім келді (әкімші үшін)' },
    { command: 'month', description: 'Осы айдың есебі (әкімші үшін)' }
  ]});
  ensureDailyTrigger_(true);
  tg_('setChatMenuButton', { menu_button: { type: 'web_app', text: '📷 Белгілену', web_app: { url: pageUrl_(false) } } });

  SpreadsheetApp.getActive().getSheetByName(SHEET_SETTINGS).getRange('B6').setValue(pageUrl_(false));
  refreshStaffLinks_();

  ui.alert((wh && wh.ok ? 'Бот қосылды ✅' : 'Бот табылды, бірақ толық қосылмады ⚠️') +
    '\n\nБот: @' + me.result.username +
    '\n\nХабарламалар алу үшін ботқа жазыңыз:\n/admin PIN_КОДЫҢЫЗ\n(PIN — «Баптаулар» парағында).');
}

function checkBot() {
  var info = tg_('getWebhookInfo', {});
  var me = tg_('getMe', {});
  var msg = me && me.ok ? 'Бот: @' + me.result.username + '\n' : 'Бот қосылмаған.\n';
  if (info && info.ok) {
    var hasTrigger = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'pollTelegram'; });
    msg += 'Хабарламаларды минут сайын тексеру: ' + (hasTrigger ? 'қосулы ✅' : 'өшірулі ❌ (2-қадамды орындаңыз)') + '\n';
    msg += 'Күтіп тұрған хабарламалар: ' + info.result.pending_update_count;
    if (info.result.last_error_message) msg += '\nСоңғы қате: ' + info.result.last_error_message;
  }
  var admin = PropertiesService.getScriptProperties().getProperty('ADMIN_CHAT_ID');
  msg += '\nTelegram-дағы әкімші: ' + (admin ? 'байланған ✅' : 'байланбаған (ботқа /admin PIN жазыңыз)');
  SpreadsheetApp.getUi().alert(msg);
}

/* ===================== ВЕБ-СТРАНИЦА ===================== */

function doGet(e) {
  // Страница с камерой теперь на GitHub Pages. Старая ссылка ведёт туда.
  var target = pageUrl_(!!(e && e.parameter && e.parameter.admin));
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;text-align:center;padding:40px 16px;background:#0f172a;color:#fff;min-height:100vh">' +
    '<h2>Қайша Керей</h2><p style="font-size:18px">Бет жаңа мекенжайға көшті. Батырманы басыңыз:</p>' +
    '<a href="' + target + '" target="_top" style="display:inline-block;background:#16a34a;color:#fff;font-size:22px;padding:18px 26px;border-radius:14px;text-decoration:none">Бетті ашу</a>' +
    '<script>try{window.top.location.href=' + JSON.stringify(target) + ';}catch(e){}</script></div>')
    .setTitle('Қайша Керей — Есеп')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doGetOld_(e) {
  var t = HtmlService.createTemplateFromFile('Index');
  t.isAdmin = !!(e && e.parameter && e.parameter.admin);
  return t.evaluate()
    .setTitle('Қайша Керей — Есеп')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Лица всех сотрудников для распознавания на терминале. */
function getFaces() {
  var sf = sheet_(SHEET_STAFF);
  var n = sf.getLastRow() - 1;
  if (n < 1) return [];
  var rows = sf.getRange(2, 1, n, S_FACES).getValues();
  var out = [];
  rows.forEach(function (r) {
    var name = String(r[S_NAME - 1]).trim();
    if (!name || !r[S_FACES - 1]) return;
    try { out.push({ name: name, d: JSON.parse(r[S_FACES - 1]) }); } catch (err) {}
  });
  return out;
}

/** Отметка сотрудника. kind: 'in' (приход) или 'out' (уход). Заодно обновляет лист месяца. */
function mark(name, kind) {
  var res = markLog_(name, kind);
  if (res && (res.action === 'in' || res.action === 'out')) {
    try { updateMonthRow_(name); } catch (err) { console.error(err); }
  }
  return res;
}

function markLog_(name, kind) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cfg = settings_();
    var now = new Date();
    var timeStr = Utilities.formatDate(now, TIMEZONE, 'HH:mm');
    var nowMin = toMin_(timeStr);
    var lg = sheet_(SHEET_LOG);
    var row = findToday_(lg, name);
    var staff = findStaff_(name);
    var res = { name: name, time: timeStr };
    var v = row ? lg.getRange(row, 1, 1, 8).getDisplayValues()[0] : null;

    if (!kind) kind = (!row || (!v[L_OUT - 1] && nowMin - toMin_(v[L_IN - 1]) < REPEAT_GUARD_MIN)) ? 'in' : 'out';

    if (kind === 'in') {
      if (row && v[L_IN - 1]) { res.action = 'repeat'; res.what = 'келу'; res.prev = v[L_IN - 1]; return res; }
      var late = nowMin - cfg.start;
      var lateMin = late > cfg.tolerance ? late : 0;
      if (!row) {
        row = newLogRow_(lg, name);
      }
      lg.getRange(row, L_IN).setNumberFormat('@').setValue(timeStr);
      setDur_(lg.getRange(row, L_LATE), lateMin);
      res.action = 'in'; res.row = row; res.lateMin = lateMin;
      notifyAdmin_('🟢 ' + name + ' — келді ' + timeStr + (lateMin ? ' (кешікті: ' + fmtMin_(lateMin) + ') 🔴' : ''));
      if (lateMin && staff && staff.tg) {
        setPending_(staff.tg, row, L_LATE_WHY);
        sendMsg_(staff.tg, 'Сіз ' + timeStr + ' келдіңіз, кешігу: ' + fmtMin_(lateMin) + '.\nКешігу себебін бір хабарламамен жазыңызшы.');
      }
      return res;
    }

    // Уход
    if (row && v[L_OUT - 1] && nowMin - toMin_(v[L_OUT - 1]) < 2) {
      res.action = 'repeat'; res.what = 'кету'; res.prev = v[L_OUT - 1]; return res;
    }
    if (!row) {
      row = newLogRow_(lg, name);
      res.noIn = true;
    }
    var early = cfg.end - nowMin;
    var earlyMin = early > 0 ? early : 0;
    lg.getRange(row, L_OUT).setNumberFormat('@').setValue(timeStr);
    setDur_(lg.getRange(row, L_EARLY), earlyMin);
    res.action = 'out'; res.row = row; res.earlyMin = earlyMin;
    notifyAdmin_('⚪️ ' + name + ' — кетті ' + timeStr + (earlyMin ? ' (' + fmtMin_(earlyMin) + ' ерте)' : '') + (res.noIn ? ' ❔ келгені белгіленбеген' : ''));
    if (earlyMin && staff && staff.tg && !(v && v[L_EARLY_WHY - 1])) {
      setPending_(staff.tg, row, L_EARLY_WHY);
      sendMsg_(staff.tg, 'Сіз ' + timeStr + ' кеттіңіз, жұмыс аяқталуынан ' + fmtMin_(earlyMin) + ' ерте.\nСебебін бір хабарламамен жазыңызшы.');
    }
    return res;
  } finally {
    lock.releaseLock();
  }
}

/** Причина опоздания/раннего ухода, введённая на терминале. kind: 'late' | 'early' */
function saveReason(row, kind, text) {
  text = String(text || '').trim().slice(0, 500);
  if (!text) return false;
  var col = kind === 'early' ? L_EARLY_WHY : L_LATE_WHY;
  var lg = sheet_(SHEET_LOG);
  row = Number(row);
  if (row < 2 || row > lg.getLastRow()) return false;
  lg.getRange(row, col).setValue(text);
  var name = lg.getRange(row, L_NAME).getValue();
  var staff = findStaff_(name);
  if (staff && staff.tg) clearPending_(staff.tg);
  notifyAdmin_('✏️ ' + name + ' — себебі: ' + text);
  return true;
}

/* ===================== АДМИНИСТРАТОР ===================== */

function checkPin_(pin) {
  var want = String(settings_().pin).replace(/\D/g, '');
  if (!want || String(pin).replace(/\D/g, '') !== want) throw new Error('PIN коды қате. «Баптаулар» парағындағы B5 ұяшығын тексеріңіз.');
}

function adminList(pin) {
  checkPin_(pin);
  var sf = sheet_(SHEET_STAFF);
  var n = sf.getLastRow() - 1;
  if (n < 1) return [];
  return sf.getRange(2, 1, n, S_FACES).getValues()
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) {
      var cnt = 0; try { cnt = r[S_FACES - 1] ? JSON.parse(r[S_FACES - 1]).length : 0; } catch (e) {}
      return { name: String(r[0]).trim(), photos: cnt, tg: !!r[S_TG - 1] };
    });
}

function adminAddEmployee(pin, name) {
  checkPin_(pin);
  name = String(name || '').trim().replace(/\s+/g, ' ');
  if (!name) throw new Error('Атын жазыңыз');
  if (findStaff_(name)) throw new Error('Мұндай қызметкер бар');
  var sf = sheet_(SHEET_STAFF);
  sf.appendRow([name, newCode_(), '', '', 0, '']);
  refreshStaffLinks_();
  return adminList(pin);
}

function adminAddFace(pin, name, descriptor) {
  checkPin_(pin);
  if (!descriptor || descriptor.length !== 128) throw new Error('Бет танылмады');
  var s = findStaff_(name);
  if (!s) throw new Error('Қызметкер табылмады');
  var sf = sheet_(SHEET_STAFF);
  var arr = [];
  try { arr = s.faces ? JSON.parse(s.faces) : []; } catch (e) {}
  arr.push(descriptor.map(function (x) { return Math.round(x * 10000) / 10000; }));
  if (arr.length > 5) arr = arr.slice(arr.length - 5);
  sf.getRange(s.row, S_FACES).setValue(JSON.stringify(arr));
  sf.getRange(s.row, S_PHOTOS).setValue(arr.length);
  return adminList(pin);
}

function adminClearFaces(pin, name) {
  checkPin_(pin);
  var s = findStaff_(name);
  if (!s) throw new Error('Қызметкер табылмады');
  var sf = sheet_(SHEET_STAFF);
  sf.getRange(s.row, S_FACES).setValue('');
  sf.getRange(s.row, S_PHOTOS).setValue(0);
  return adminList(pin);
}

function adminRemoveEmployee(pin, name) {
  checkPin_(pin);
  var s = findStaff_(name);
  if (!s) throw new Error('Қызметкер табылмады');
  sheet_(SHEET_STAFF).deleteRow(s.row);
  return adminList(pin);
}

/* ===================== TELEGRAM ===================== */

/** Забирает новые сообщения из Telegram. Запускается автоматически раз в минуту. */
function pollTelegram() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    var props = PropertiesService.getScriptProperties();
    var offset = Number(props.getProperty('TG_OFFSET') || 0);
    var res = tg_('getUpdates', { offset: offset, timeout: 0, limit: 50, allowed_updates: ['message'] });
    if (!res || !res.ok) return;
    try { ensureDailyTrigger_(false); } catch (err) { console.error(err); }
    res.result.forEach(function (upd) {
      props.setProperty('TG_OFFSET', String(upd.update_id + 1));
      try { if (upd.message) handleMessage_(upd.message); } catch (err) { console.error(err); }
    });
  } finally {
    lock.releaseLock();
  }
}

/** API для страницы с камерой (GitHub Pages). */
var API_FUNCS = {
  getFaces: getFaces, mark: mark, saveReason: saveReason,
  adminList: adminList, adminAddEmployee: adminAddEmployee, adminAddFace: adminAddFace,
  adminClearFaces: adminClearFaces, adminRemoveEmployee: adminRemoveEmployee
};

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    var fn = API_FUNCS[req.fn];
    if (!fn) throw new Error('Белгісіз команда');
    out = { ok: true, result: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Ссылка на страницу с камерой. admin=true — страница администратора. */
function pageUrl_(admin) {
  var url = PropertiesService.getScriptProperties().getProperty('WEB_APP_URL') || '';
  var m = url.match(/\/s\/([^/]+)\/exec/);
  return PAGE_BASE + '?k=' + (m ? m[1] : '') + (admin ? '&admin=1' : '');
}

function handleMessage_(m) {
  var chatId = String(m.chat.id);
  var text = String(m.text || '').trim();
  var props = PropertiesService.getScriptProperties();

  if (/^\/start/.test(text)) {
    var code = text.split(/\s+/)[1];
    if (code) {
      var s = findStaffByCode_(code);
      if (s) {
        sheet_(SHEET_STAFF).getRange(s.row, S_TG).setValue(chatId);
        sendMsg_(chatId, 'Сәлеметсіз бе, ' + s.name + '! ✅\nTelegram байланды. Кешіксеңіз, себебін осы жерде сұраймын.');
        notifyAdmin_('🔗 ' + s.name + ' Telegram-ды байлады.');
        return;
      }
      sendMsg_(chatId, 'Код табылмады. Әкімшіден жаңа сілтеме сұраңыз.');
      return;
    }
    sendMsg_(chatId, 'Сәлеметсіз бе! Бұл «Қайша Керей» келу-кету есебінің боты.\n\nҚызметкерлерге: Telegram-ды байлау үшін әкімші берген сілтемені ашыңыз.\nӘкімшіге: /admin PIN жіберіңіз.');
    return;
  }

  if (/^\/admin/.test(text)) {
    var pin = text.split(/\s+/)[1] || '';
    if (pin && pin.replace(/\D/g, '') === String(settings_().pin).replace(/\D/g, '')) {
      var oldAdmin = props.getProperty('ADMIN_CHAT_ID');
      if (oldAdmin && oldAdmin !== chatId) sendMsg_(oldAdmin, 'ℹ️ Бот әкімшісінің құқығы басқа адамға берілді. Хабарламалар енді мұнда келмейді.');
      props.setProperty('ADMIN_CHAT_ID', chatId);
      sendMsg_(chatId, 'Сіз әкімшісіз ✅\nКелу-кету туралы хабарламалар осында келеді.\n\nӘкімші беті (қызметкер қосу/өшіру):\n' + pageUrl_(true) +
        '\n\nКіреберістегі телефонға арналған терминал:\n' + pageUrl_(false) + '\n\n/today — бүгін кім келді.\n/month — осы айдың есебі.');
    } else {
      sendMsg_(chatId, 'PIN коды қате.');
    }
    return;
  }

  if (/^\/today/.test(text)) {
    if (chatId !== props.getProperty('ADMIN_CHAT_ID')) { sendMsg_(chatId, 'Бұл команда тек әкімшіге арналған.'); return; }
    sendMsg_(chatId, todayReport_());
    return;
  }

  if (/^\/month/.test(text)) {
    if (chatId !== props.getProperty('ADMIN_CHAT_ID')) { sendMsg_(chatId, 'Бұл команда тек әкімшіге арналған.'); return; }
    var t = today_();
    sendMsg_(chatId, monthReport_(buildMonth_(t.y, t.m)));
    return;
  }

  var p = props.getProperty('p_' + chatId);
  if (p && text) {
    var pend = JSON.parse(p);
    var lg = sheet_(SHEET_LOG);
    var cell = lg.getRange(pend.row, pend.col);
    var prev = String(cell.getValue() || '');
    cell.setValue(prev ? prev + ' / ' + text : text);
    clearPending_(chatId);
    sendMsg_(chatId, 'Рақмет, жазып алдым ✅');
    notifyAdmin_('✏️ ' + lg.getRange(pend.row, L_NAME).getValue() + ' — себебі: ' + text);
    return;
  }

  sendMsg_(chatId, 'Келуді белгілеу кіреберістегі телефонда жасалады 📷.\nҚажет болса, әкімшіге хабарласыңыз.');
}

function todayReport_() {
  var lg = sheet_(SHEET_LOG);
  var today = Utilities.formatDate(new Date(), TIMEZONE, 'dd.MM.yyyy');
  var n = lg.getLastRow() - 1;
  var rows = n > 0 ? lg.getRange(2, 1, n, 8).getDisplayValues() : [];
  var came = {};
  var lines = rows.filter(function (r) { return r[0] === today; }).map(function (r) {
    came[r[1]] = true;
    return (r[3] ? '🔴 ' : '🟢 ') + r[1] + ': ' + r[2] + (r[5] ? ' – ' + r[5] : '') +
      (r[3] ? ' (кешікті: ' + r[3] + (r[4] ? ', ' + r[4] : '') + ')' : '');
  });
  var absent = getFaces().map(function (f) { return f.name; }).filter(function (nm) { return !came[nm]; });
  return '📋 ' + today + '\n\n' + (lines.length ? lines.join('\n') : 'Әзірге ешкім белгіленбеді.') +
    (absent.length ? '\n\n❔ Белгіленбегендер: ' + absent.join(', ') : '');
}

/* ===================== ВСПОМОГАТЕЛЬНОЕ ===================== */

function ok_() { return ContentService.createTextOutput('ok'); }

/** Кешігу/ерте кету: сан ретінде (тәулік үлесі), «1 сағ 45 мин» болып көрінеді. */
function setDur_(range, min) {
  if (min > 0) range.setNumberFormat(DUR_FORMAT).setValue(min / 1440);
  else range.setValue('');
}

/** Ескі орысша парақтарды қазақшаға ауыстырады (бір рет, автоматты). */
function localize_() {
  var ss = SpreadsheetApp.getActive();
  [['Настройки', SHEET_SETTINGS], ['Сотрудники', SHEET_STAFF]].forEach(function (r) {
    var sh = ss.getSheetByName(r[0]);
    if (sh && !ss.getSheetByName(r[1])) sh.setName(r[1]);
  });
  var st = ss.getSheetByName(SHEET_SETTINGS);
  if (st && st.getLastRow() >= 6) {
    st.getRange(1, 1, 6, 1).setValues(SETTINGS_LABELS.slice(0, 6).map(function (x) { return [x]; }));
    st.getRange('B1').setValue('Мәні');
  }
  var sf = ss.getSheetByName(SHEET_STAFF);
  if (sf && sf.getLastRow() >= 1) sf.getRange(1, 1, 1, 6).setValues([STAFF_HEADERS]);
  var lg = ss.getSheetByName(SHEET_LOG);
  if (lg && lg.getLastRow() >= 1) {
    lg.getRange(1, 1, 1, 8).setValues([LOG_HEADERS]);
    var props = PropertiesService.getScriptProperties();
    if (!props.getProperty('DUR_V1')) {
      var n = lg.getLastRow();
      if (n > 1) [L_LATE, L_EARLY].forEach(function (col) {
        var rng = lg.getRange(2, col, n - 1, 1);
        var vals = rng.getValues().map(function (r) { return [typeof r[0] === 'number' && r[0] >= 1 ? r[0] / 1440 : r[0]]; });
        rng.setValues(vals);
      });
      lg.getRange('D:D').setNumberFormat(DUR_FORMAT);
      lg.getRange('G:G').setNumberFormat(DUR_FORMAT);
      props.setProperty('DUR_V1', '1');
    }
  }
}

function sheet_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) { localize_(); sh = SpreadsheetApp.getActive().getSheetByName(name); }
  if (!sh) throw new Error('«' + name + '» парағы жоқ. «⚙️ Есеп → 1. Алғашқы баптау» орындаңыз.');
  return sh;
}

function settings_() {
  var st = sheet_(SHEET_SETTINGS);
  if (st.getRange('A8').getValue() === '') {
    st.getRange('A7:B8').setValues([[SETTINGS_LABELS[6], SETTINGS_DEFAULTS[7]], [SETTINGS_LABELS[7], SETTINGS_DEFAULTS[8]]]);
  }
  var v = st.getRange('B2:B8').getDisplayValues();
  var ot = Number(v[6][0]);
  return {
    start: toMin_(v[0][0]), end: toMin_(v[1][0]), tolerance: Number(v[2][0]) || 0, pin: v[3][0],
    daysOff: parseDaysOff_(v[5][0]), overtime: isNaN(ot) || v[6][0] === '' ? SETTINGS_DEFAULTS[8] : ot
  };
}

function toMin_(s) {
  var m = String(s || '').match(/(\d{1,2})[:.](\d{2})/);
  return m ? Number(m[1]) * 60 + Number(m[2]) : 0;
}

function fmtMin_(m) {
  return m >= 60 ? Math.floor(m / 60) + ' сағ ' + (m % 60) + ' мин' : m + ' мин';
}

/** Новая строка журнала сразу после последней заполненной. Дата пишется текстом, по времени Алматы. */
function newLogRow_(lg, name) {
  var last = 1;
  var n = lg.getLastRow();
  if (n > 1) {
    var names = lg.getRange(2, L_NAME, n - 1, 1).getValues();
    for (var i = names.length - 1; i >= 0; i--) { if (String(names[i][0]).trim()) { last = i + 2; break; } }
  }
  var row = last + 1;
  if (row > lg.getMaxRows()) lg.insertRowsAfter(lg.getMaxRows(), 10);
  var today = Utilities.formatDate(new Date(), TIMEZONE, 'dd.MM.yyyy');
  lg.getRange(row, 1, 1, 8).clearContent();
  lg.getRange(row, L_DATE).setNumberFormat('@').setValue(today);
  lg.getRange(row, L_NAME).setValue(name);
  return row;
}

/** Меню: удалить все записи журнала (заголовок и форматирование остаются). */
function clearLog() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('Журналды тазалау керек пе?', 'Барлық келу-кету жазбалары өшіріледі. Мұны қайтару мүмкін емес.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  var lg = sheet_(SHEET_LOG);
  var n = lg.getMaxRows();
  if (n > 1) lg.getRange(2, 1, n - 1, 8).clearContent();
  lg.getRange('A:A').setNumberFormat('@');
  lg.getRange('C:C').setNumberFormat('@');
  lg.getRange('F:F').setNumberFormat('@');
  var props = PropertiesService.getScriptProperties();
  props.getKeys().forEach(function (k) { if (k.indexOf('p_') === 0) props.deleteProperty(k); });
  ui.alert('Журнал тазаланды ✅');
}

function findToday_(lg, name) {
  var n = lg.getLastRow() - 1;
  if (n < 1) return 0;
  var today = Utilities.formatDate(new Date(), TIMEZONE, 'dd.MM.yyyy');
  var from = Math.max(2, lg.getLastRow() - 200);
  var vals = lg.getRange(from, 1, lg.getLastRow() - from + 1, 2).getDisplayValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (vals[i][0] === today && vals[i][1] === name) return from + i;
  }
  return 0;
}

function findStaff_(name) {
  var sf = sheet_(SHEET_STAFF);
  var n = sf.getLastRow() - 1;
  if (n < 1) return null;
  var rows = sf.getRange(2, 1, n, S_FACES).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(name).trim()) {
      return { row: i + 2, name: String(rows[i][0]).trim(), code: rows[i][1], tg: String(rows[i][2] || ''), faces: rows[i][5] };
    }
  }
  return null;
}

function findStaffByCode_(code) {
  var sf = sheet_(SHEET_STAFF);
  var n = sf.getLastRow() - 1;
  if (n < 1) return null;
  var rows = sf.getRange(2, 1, n, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][1]) === String(code)) return { row: i + 2, name: String(rows[i][0]).trim() };
  }
  return null;
}

function newCode_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 10);
}

/** Проставляет коды и ссылки для привязки Telegram всем сотрудникам. */
function refreshStaffLinks_() {
  var sf = sheet_(SHEET_STAFF);
  var n = sf.getLastRow() - 1;
  if (n < 1) return;
  var bot = PropertiesService.getScriptProperties().getProperty('BOT_USERNAME');
  var rng = sf.getRange(2, 1, n, 4);
  var rows = rng.getValues();
  rows.forEach(function (r) {
    if (!String(r[0]).trim()) return;
    if (!r[1]) r[1] = newCode_();
    r[3] = bot ? 'https://t.me/' + bot + '?start=' + r[1] : '(ботты қосыңыз)';
  });
  rng.setValues(rows);
}

/** Если имя сотрудника вписали в таблицу вручную, код и ссылка появятся сами. */
function onEdit(e) {
  try {
    if (e && e.range.getSheet().getName() === SHEET_STAFF && e.range.getColumn() === S_NAME) refreshStaffLinks_();
  } catch (err) {}
}

function setPending_(chatId, row, col) {
  PropertiesService.getScriptProperties().setProperty('p_' + chatId, JSON.stringify({ row: row, col: col }));
}
function clearPending_(chatId) {
  PropertiesService.getScriptProperties().deleteProperty('p_' + chatId);
}

function notifyAdmin_(text) {
  var id = PropertiesService.getScriptProperties().getProperty('ADMIN_CHAT_ID');
  if (id) sendMsg_(id, text);
}

function sendMsg_(chatId, text) {
  return tg_('sendMessage', { chat_id: chatId, text: text, disable_web_page_preview: true });
}

function tg_(method, payload) {
  var token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!token) return null;
  try {
    var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
      method: 'post', contentType: 'application/json',
      payload: JSON.stringify(payload), muteHttpExceptions: true
    });
    return JSON.parse(r.getContentText());
  } catch (err) {
    console.error(err);
    return null;
  }
}

/* ===================== АЙЛЫҚ КЕСТЕ (лист месяца) ===================== */
/*
 * Каждый месяц — свой лист «2026.12». Строки — сотрудники, столбцы — дни.
 *   ✅ белый      — пришёл вовремя
 *   ✅ красный    — пришёл, но опоздал
 *   ✅ фиолетовый — ушёл позже конца работы на «Үстеме жұмыс, мин» и больше (переработка)
 *   красный пустой — не пришёл (рабочий день уже прошёл)
 *   серый         — выходной («Демалыс күндері» в настройках)
 * Опоздание + переработка в один день → красный (в итогах считается и то, и другое).
 * Лист создаётся сам: при первой отметке месяца и в последний день прошлого месяца.
 * Каждый вечер в 23:30 лист пересчитывается из журнала, в последний день месяца
 * администратору в Telegram уходит отчёт.
 */

var MONTH_SHEET_KZ = false; // true → лист называется «2026.Желтоқсан» вместо «2026.12»
var MONTHS_KZ = ['Қаңтар', 'Ақпан', 'Наурыз', 'Сәуір', 'Мамыр', 'Маусым', 'Шілде', 'Тамыз', 'Қыркүйек', 'Қазан', 'Қараша', 'Желтоқсан'];
var WD_KZ = ['Жс', 'Дс', 'Сс', 'Ср', 'Бс', 'Жм', 'Сб']; // 0 = жексенбі
var C_WHITE = '#ffffff', C_RED = '#ff0000', C_PURPLE = '#ff00ff', C_OFF = '#d9d9d9', C_HEAD = '#f3f3f3';
var MONTH_SUM_HEADERS = ['Жұмыс күндері', 'Уақытында', 'Кешікті', 'Үстеме', 'Келмеді', 'Кешігу барлығы', 'Үстеме барлығы'];
var DAILY_HANDLER = 'dailyMonthJob';

function monthSheetName_(y, m) {
  return y + '.' + (MONTH_SHEET_KZ ? MONTHS_KZ[m - 1] : (m < 10 ? '0' : '') + m);
}

function today_() {
  var p = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-M-d-HH:mm').split('-');
  return { y: Number(p[0]), m: Number(p[1]), d: Number(p[2]), min: toMin_(p[3]) };
}

function daysInMonth_(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
function weekday_(y, m, d) { return new Date(Date.UTC(y, m - 1, d)).getUTCDay(); }

/** «Жексенбі», «Сенбі, Жексенбі», «Сб, Жс», «вс» → [0, 6]. Пусто → без выходных. */
function parseDaysOff_(s) {
  var keys = [['жек', 'жс', 'вс', 'вос', 'sun'], ['дү', 'дс', 'пн', 'пон', 'mon'], ['сей', 'сс', 'вт', 'tue'],
    ['сә', 'ср', 'wed'], ['бей', 'бс', 'чт', 'чет', 'thu'], ['жұ', 'жм', 'пт', 'пят', 'fri'], ['сен', 'сб', 'суб', 'sat']];
  var out = [];
  String(s || '').toLowerCase().split(/[,;\s]+/).forEach(function (w) {
    if (!w) return;
    for (var i = 0; i < 7; i++) {
      if (keys[i].some(function (k) { return w.indexOf(k) === 0; }) && out.indexOf(i) < 0) { out.push(i); break; }
    }
  });
  return out;
}

/** Записи журнала за месяц: { имя: { день: {in, out, lateMin} } } + имена в порядке появления. */
function monthLog_(y, m) {
  var lg = sheet_(SHEET_LOG);
  var n = lg.getLastRow() - 1;
  var byName = {}, order = [];
  if (n < 1) return { byName: byName, order: order };
  var suffix = '.' + (m < 10 ? '0' : '') + m + '.' + y;
  var disp = lg.getRange(2, 1, n, L_OUT).getDisplayValues();
  var raw = lg.getRange(2, L_LATE, n, 1).getValues();
  for (var i = 0; i < n; i++) {
    var r = disp[i], date = String(r[L_DATE - 1]).trim(), name = String(r[L_NAME - 1]).trim();
    if (!name || date.slice(-suffix.length) !== suffix) continue;
    var d = Number(date.split('.')[0]);
    if (!d) continue;
    var lateMin = lateMinutes_(raw[i][0], r[L_LATE - 1], r[L_IN - 1]);
    if (!byName[name]) { byName[name] = {}; order.push(name); }
    var rec = byName[name][d] || (byName[name][d] = { in: '', out: '', lateMin: 0 });
    if (r[L_IN - 1]) rec.in = rec.in || r[L_IN - 1];
    if (r[L_OUT - 1]) rec.out = r[L_OUT - 1];
    if (lateMin > rec.lateMin) rec.lateMin = lateMin;
  }
  return { byName: byName, order: order };
}

/**
 * Минуты опоздания из ячейки «Кешігу». Google отдаёт ячейку с форматом длительности как дату,
 * поэтому сначала читаем то, что видно («5 сағ 29 мин»), потом число, и только потом
 * считаем по времени прихода и настройкам.
 */
function lateMinutes_(raw, shown, inTime) {
  shown = String(shown || '').trim();
  if (!shown && raw === '') return 0;
  var h = shown.match(/(\d+)\s*сағ/), mm = shown.match(/(\d+)\s*мин/);
  if (h || mm) return (h ? Number(h[1]) * 60 : 0) + (mm ? Number(mm[1]) : 0);
  if (typeof raw === 'number') return Math.round(raw * 1440);
  var hm = shown.match(/^(\d+):(\d{2})/);
  if (hm) return Number(hm[1]) * 60 + Number(hm[2]);
  if (/^\d+$/.test(shown)) return Number(shown);
  if (inTime) { var cfg = settings_(); var d = toMin_(inTime) - cfg.start; return d > cfg.tolerance ? d : 0; }
  return 0;
}

/** Одна строка листа месяца: значения, цвета, заметки и итоги. */
function monthRow_(name, recs, y, m, cfg, now) {
  var days = daysInMonth_(y, m);
  var vals = [name], bgs = [C_WHITE], notes = [''];
  var s = { worked: 0, onTime: 0, late: 0, overtime: 0, absent: 0, lateMin: 0, otMin: 0 };
  var isCur = now.y === y && now.m === m;
  var isPastMonth = y < now.y || (y === now.y && m < now.m);
  for (var d = 1; d <= days; d++) {
    var rec = recs && recs[d];
    var off = cfg.daysOff.indexOf(weekday_(y, m, d)) >= 0;
    var past = isPastMonth || (isCur && (d < now.d || (d === now.d && now.min >= cfg.end)));
    if (rec && (rec.in || rec.out)) {
      var otMin = rec.out ? toMin_(rec.out) - cfg.end : 0;
      var ot = rec.out && otMin >= cfg.overtime;
      s.worked++;
      if (rec.lateMin > 0) { s.late++; s.lateMin += rec.lateMin; } else s.onTime++;
      if (ot) { s.overtime++; s.otMin += otMin; }
      vals.push('✅');
      bgs.push(rec.lateMin > 0 ? C_RED : ot ? C_PURPLE : C_WHITE);
      notes.push((rec.in || '?') + ' – ' + (rec.out || '?') + (rec.lateMin > 0 ? '\nКешікті: ' + fmtMin_(rec.lateMin) : '') + (ot ? '\nҮстеме: ' + fmtMin_(otMin) : ''));
    } else if (off) {
      vals.push(''); bgs.push(C_OFF); notes.push('');
    } else if (past) {
      s.absent++;
      vals.push(''); bgs.push(C_RED); notes.push('Келмеді');
    } else {
      vals.push(''); bgs.push(C_WHITE); notes.push('');
    }
  }
  vals.push(s.worked, s.onTime, s.late, s.overtime, s.absent, s.lateMin ? s.lateMin / 1440 : '', s.otMin ? s.otMin / 1440 : '');
  for (var k = 0; k < MONTH_SUM_HEADERS.length; k++) { bgs.push(C_HEAD); notes.push(''); }
  return { vals: vals, bgs: bgs, notes: notes, sum: s, name: name };
}

/** Сотрудники для листа: все из «Қызметкерлер» + те, кто есть в журнале месяца (даже если уже уволен). */
function monthNames_(log) {
  var names = [];
  var sf = sheet_(SHEET_STAFF);
  var n = sf.getLastRow() - 1;
  if (n > 0) sf.getRange(2, 1, n, 1).getValues().forEach(function (r) {
    var nm = String(r[0]).trim();
    if (nm && names.indexOf(nm) < 0) names.push(nm);
  });
  log.order.forEach(function (nm) { if (names.indexOf(nm) < 0) names.push(nm); });
  return names;
}

/** Создаёт (если нужно) и полностью пересчитывает лист месяца. Возвращает строки для отчёта. */
function buildMonth_(y, m) {
  var ss = SpreadsheetApp.getActive();
  var cfg = settings_(), now = today_();
  var name = monthSheetName_(y, m);
  var sh = ss.getSheetByName(name);
  if (!sh) {
    var lg = ss.getSheetByName(SHEET_LOG);
    sh = ss.insertSheet(name, lg ? lg.getIndex() : ss.getSheets().length);
  }
  var log = monthLog_(y, m);
  var names = monthNames_(log);
  var days = daysInMonth_(y, m);
  var width = 1 + days + MONTH_SUM_HEADERS.length;

  var head = ['Қызметкер'], headBg = [C_HEAD], wd = [''];
  for (var d = 1; d <= days; d++) {
    var w = weekday_(y, m, d);
    head.push(d); wd.push(WD_KZ[w]);
    headBg.push(cfg.daysOff.indexOf(w) >= 0 ? C_OFF : C_HEAD);
  }
  MONTH_SUM_HEADERS.forEach(function (h) { head.push(h); wd.push(''); headBg.push(C_HEAD); });

  var rows = names.map(function (nm) { return monthRow_(nm, log.byName[nm], y, m, cfg, now); });

  sh.clear();
  sh.clearNotes();
  if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
  var needRows = 2 + rows.length + 8;
  if (sh.getMaxRows() < needRows) sh.insertRowsAfter(sh.getMaxRows(), needRows - sh.getMaxRows());

  sh.getRange(1, 1, 2, width).setValues([head, wd]).setBackgrounds([headBg, headBg])
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.getRange(2, 1, 1, width).setFontWeight('normal').setFontSize(8);
  if (rows.length) {
    var grid = sh.getRange(3, 1, rows.length, width);
    grid.setValues(rows.map(function (r) { return r.vals; }))
      .setBackgrounds(rows.map(function (r) { return r.bgs; }))
      .setNotes(rows.map(function (r) { return r.notes; }))
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange(3, 1, rows.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
    sh.getRange(3, width - 1, rows.length, 2).setNumberFormat(DUR_FORMAT);
    sh.getRange(3, width - MONTH_SUM_HEADERS.length + 1, rows.length, MONTH_SUM_HEADERS.length).setFontWeight('bold');
  }
  sh.getRange(1, 1, 2 + rows.length, width).setBorder(true, true, true, true, true, true, '#bdbdbd', SpreadsheetApp.BorderStyle.SOLID);

  // Легенда
  var lr = 2 + rows.length + 2;
  sh.getRange(lr, 1, 5, 2).setValues([
    ['✅', 'Уақытында келді'], ['✅', 'Кешігіп келді'], ['✅', 'Үстеме жұмыс (кеш кетті)'], ['', 'Келмеді'], ['', 'Демалыс']
  ]).setHorizontalAlignment('left');
  sh.getRange(lr, 1, 5, 1).setBackgrounds([[C_WHITE], [C_RED], [C_PURPLE], [C_RED], [C_OFF]]).setHorizontalAlignment('center');

  sh.setFrozenRows(2);
  sh.setFrozenColumns(1);
  sh.setColumnWidth(1, 170);
  sh.setColumnWidths(2, days, 34);
  sh.setColumnWidths(2 + days, MONTH_SUM_HEADERS.length, 90);
  sh.setRowHeight(1, 42);
  return { y: y, m: m, rows: rows, sheet: name };
}

/** После отметки: пересчитать строку одного сотрудника (лист создаётся, если его ещё нет). */
function updateMonthRow_(name) {
  var t = today_();
  var sh = SpreadsheetApp.getActive().getSheetByName(monthSheetName_(t.y, t.m));
  if (!sh || sh.getLastRow() < 3) { buildMonth_(t.y, t.m); return; }
  var names = sh.getRange(3, 1, sh.getLastRow() - 2, 1).getValues().map(function (r) { return String(r[0]).trim(); });
  var idx = names.indexOf(String(name).trim());
  if (idx < 0) { buildMonth_(t.y, t.m); return; }
  var log = monthLog_(t.y, t.m);
  var r = monthRow_(String(name).trim(), log.byName[String(name).trim()], t.y, t.m, settings_(), t);
  sh.getRange(3 + idx, 1, 1, r.vals.length).setValues([r.vals]).setBackgrounds([r.bgs]).setNotes([r.notes]);
}

/** Текст отчёта за месяц для Telegram. */
function monthReport_(b) {
  var lines = b.rows.map(function (r) {
    var s = r.sum;
    return '👤 ' + r.name + ' — ' + s.worked + ' күн жұмыс істеді\n' +
      '   ✅ уақытында: ' + s.onTime + '   🟥 кешікті: ' + s.late + (s.lateMin ? ' (' + fmtMin_(s.lateMin) + ')' : '') +
      '\n   🟪 үстеме: ' + s.overtime + (s.otMin ? ' (' + fmtMin_(s.otMin) + ')' : '') + '   ❌ келмеді: ' + s.absent;
  });
  return '📊 ' + MONTHS_KZ[b.m - 1] + ' ' + b.y + ' — айлық есеп\n(«' + b.sheet + '» парағы)\n\n' +
    (lines.length ? lines.join('\n\n') : 'Қызметкерлер жоқ.');
}

/** Каждый вечер (~23:30): пересчёт листа месяца; в последний день — отчёт и лист следующего месяца. */
function dailyMonthJob() {
  var t = today_();
  var b = buildMonth_(t.y, t.m);
  if (t.d === daysInMonth_(t.y, t.m)) {
    notifyAdmin_(monthReport_(b));
    var ny = t.m === 12 ? t.y + 1 : t.y, nm = t.m === 12 ? 1 : t.m + 1;
    buildMonth_(ny, nm);
  }
}

/** Ставит ежедневный запуск dailyMonthJob (один раз). Вызывается из pollTelegram и «2. Ботты қосу». */
function ensureDailyTrigger_(force) {
  var props = PropertiesService.getScriptProperties();
  if (!force && props.getProperty('DAILY_V1')) return;
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === DAILY_HANDLER; });
  if (!has) ScriptApp.newTrigger(DAILY_HANDLER).timeBased().atHour(23).nearMinute(30).everyDays(1).inTimezone(TIMEZONE).create();
  props.setProperty('DAILY_V1', '1');
  if (!force) { try { var t = today_(); buildMonth_(t.y, t.m); } catch (err) { console.error(err); } }
}

function menuRebuildMonth() {
  var t = today_();
  var b = buildMonth_(t.y, t.m);
  ensureDailyTrigger_(true);
  SpreadsheetApp.getActive().getSheetByName(b.sheet).activate();
  SpreadsheetApp.getUi().alert('«' + b.sheet + '» парағы жаңартылды ✅');
}

function menuSendMonthReport() {
  var t = today_();
  var b = buildMonth_(t.y, t.m);
  var ok = PropertiesService.getScriptProperties().getProperty('ADMIN_CHAT_ID');
  if (ok) notifyAdmin_(monthReport_(b));
  SpreadsheetApp.getUi().alert(ok ? 'Есеп Telegram-ға жіберілді ✅' : 'Telegram-да әкімші байланбаған (ботқа /admin PIN жазыңыз).');
}
