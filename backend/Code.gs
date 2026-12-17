/**
 * Бэкенд сайта ONLINETOUR.KG на Google Apps Script.
 *
 * Что делает:
 *  - принимает с сайта заявки, договоры и квитанции (doPost);
 *  - отдаёт клиенту статус договора по номеру и проверочному коду (doGet);
 *  - хранит всё в Google Таблице владельца и в закрытой папке на Google Диске.
 *
 * Безопасность:
 *  - документы и анкеты клиентов приходят уже ЗАШИФРОВАННЫМИ в браузере
 *    (файлы .otenc). Скрипт проверяет это и отказывается сохранять
 *    незашифрованные файлы. Расшифровать их можно только закрытым ключом
 *    владельца на его компьютере (tools/decrypt.html);
 *  - статус выдаётся только по паре «номер договора + 6-значный код»;
 *  - 5 неверных кодов подряд блокируют номер на 15 минут, есть общий лимит
 *    запросов в минуту;
 *  - в письмах владельцу нет персональных данных, только номер и ссылка;
 *  - настройки (почта, папка) лежат в «Свойствах скрипта», а не в коде.
 *
 * Установка: docs/dogovor-nastroika.md в репозитории сайта.
 */

/* ===================== НАСТРОЙКИ ===================== */

var SHEETS = {
  contracts: 'Договоры',
  payments: 'Оплаты',
  inbox: 'Поступления',
  leads: 'Заявки',
  log: 'Журнал'
};

// Колонки листа «Договоры» (порядок важен: менять только вместе с кодом ниже)
var C_HEAD = ['Номер договора', 'Код клиента', 'Клиент (для себя)', 'Телефон (для себя)', 'Статус',
  'Валюта', 'Стоимость тура', 'Страна / направление', 'Даты / ночей', 'Туроператор', 'Отель / категория',
  'Номер / размещение', 'Питание', 'Перелёт / трансфер', 'Страховка', 'Иные услуги', 'Туристов',
  'Сообщение клиенту', 'Папка с документами', 'Создан', 'Обновлён', 'График платежей'];
// «График платежей» (для рассрочки): по строке на платёж, «дата сумма», например
//   15.01.2027 300
//   15.02.2027 300
// Клиент видит в кабинете, какие платежи уже закрыты, какой следующий и не просрочен ли он.
var C = {}; C_HEAD.forEach(function (h, i) { C[h] = i; });

var P_HEAD = ['Дата оплаты', 'Номер договора', 'Сумма', 'Валюта', 'Статус', 'Откуда', 'Файл квитанции', 'Заметка (для себя)', 'Получено'];
var I_HEAD = ['Время', 'Тип', 'Номер договора', 'Файлы', 'Ключ шифрования', 'Обработано'];
var L_HEAD = ['Время', 'Телефон', 'Когда звонить', 'Сообщение', 'Язык', 'Страница'];
var G_HEAD = ['Время', 'Событие', 'Номер договора'];

// Те же шаги, что на сайте (const STEPS в js/site.js)
var STEPS = ['Заявка принята', 'Договор подписан', 'Предоплата получена', 'Тур подтверждён', 'Полная оплата', 'Документы готовы'];
var PAY_STATUSES = ['На проверке', 'Подтверждено', 'Отклонено'];
var CURRENCIES = ['USD', 'EUR', 'KGS'];

var LIMITS = {
  maxFiles: 12,                     // файлов за одну отправку
  maxFileBytes: 10 * 1024 * 1024,   // один файл (после шифрования)
  maxTotalBytes: 30 * 1024 * 1024,  // вся отправка
  maxFailsPerContract: 5,           // неверных кодов до блокировки
  lockSeconds: 15 * 60,             // блокировка номера
  maxGetPerMinute: 120,             // все запросы статуса за минуту
  maxPostPerMinute: 30              // все отправки за минуту
};

/* ===================== МЕНЮ В ТАБЛИЦЕ ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Onlinetour')
    .addItem('Новый договор', 'menuNewContract')
    .addItem('Ссылка для клиента (выделенная строка)', 'menuClientLink')
    .addSeparator()
    .addItem('Первая настройка', 'setup')
    .addToUi();
}

/** Создаёт листы, папку на Диске и проверяет настройки. Запускается один раз. */
function setup() {
  var ss = SpreadsheetApp.getActive();
  ensureSheet_(ss, SHEETS.contracts, C_HEAD);
  ensureSheet_(ss, SHEETS.payments, P_HEAD);
  ensureSheet_(ss, SHEETS.inbox, I_HEAD);
  ensureSheet_(ss, SHEETS.leads, L_HEAD);
  ensureSheet_(ss, SHEETS.log, G_HEAD);

  // Выпадающие списки, чтобы менеджер не опечатался
  var cs = ss.getSheetByName(SHEETS.contracts);
  cs.getRange(2, C['Статус'] + 1, 999, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STEPS, true).build());
  cs.getRange(2, C['Валюта'] + 1, 999, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(CURRENCIES, true).build());
  var ps = ss.getSheetByName(SHEETS.payments);
  ps.getRange(2, 5, 999, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(PAY_STATUSES, true).build());
  ps.getRange(2, 4, 999, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(CURRENCIES, true).build());

  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER_ID')) {
    var folder = DriveApp.createFolder('Onlinetour — документы клиентов (зашифрованы)');
    props.setProperty('FOLDER_ID', folder.getId());
  }
  if (!props.getProperty('OWNER_EMAIL')) {
    props.setProperty('OWNER_EMAIL', Session.getEffectiveUser().getEmail());
  }
  SpreadsheetApp.getUi().alert('Готово. Письма о новых договорах будут приходить на ' +
    props.getProperty('OWNER_EMAIL') + '. Поменять адрес: Расширения → Apps Script → Настройки проекта → Свойства скрипта → OWNER_EMAIL.');
}

/** Добавляет строку договора с неугадываемым номером и кодом. */
function menuNewContract() {
  var row = newContract_();
  var link = clientLink_(row.number, row.code);
  SpreadsheetApp.getUi().alert('Договор ' + row.number + '\nКод клиента: ' + row.code +
    '\n\nСсылка для клиента (отправьте её в WhatsApp):\n' + link +
    '\n\nЗаполните в строке стоимость, валюту и условия тура.');
}

function menuClientLink() {
  var sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== SHEETS.contracts) { SpreadsheetApp.getUi().alert('Откройте лист «Договоры» и выделите строку.'); return; }
  var r = sh.getActiveRange().getRow();
  if (r < 2) { SpreadsheetApp.getUi().alert('Выделите строку договора.'); return; }
  var v = sh.getRange(r, 1, 1, 2).getValues()[0];
  SpreadsheetApp.getUi().alert('Ссылка для клиента:\n' + clientLink_(v[0], v[1]));
}

function clientLink_(number, code) {
  var site = PropertiesService.getScriptProperties().getProperty('SITE_URL') || 'https://alinauxui.github.io/onlinetour/kabinet.html';
  return site + '?contract=' + encodeURIComponent(number) + '&code=' + encodeURIComponent(code) + '#summary';
}

function newContract_() {
  var sh = sheet_(SHEETS.contracts);
  var existing = {};
  sh.getDataRange().getValues().slice(1).forEach(function (r) { existing[normNumber_(r[0])] = true; });
  var number;
  do { number = 'OT-' + randomChars_('23456789ABCDEFGHJKLMNPQRSTUVWXYZ', 6); } while (existing[number]);
  var code = randomChars_('0123456789', 6);
  var row = C_HEAD.map(function () { return ''; });
  row[C['Номер договора']] = number;
  row[C['Код клиента']] = "'" + code;           // апостроф: чтобы таблица не съела ведущий ноль
  row[C['Статус']] = STEPS[0];
  row[C['Валюта']] = 'USD';
  row[C['Создан']] = new Date();
  sh.appendRow(row);
  return { number: number, code: code };
}

/* ===================== ПРИЁМ ДАННЫХ С САЙТА ===================== */

function doPost(e) {
  var data;
  try { data = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return json_({ ok: false, error: 'bad_json' }); }

  // Ловушка для ботов: это поле на сайте скрыто, человек его не заполняет
  if (data.hp) return json_({ ok: true });
  if (overLimit_('post', LIMITS.maxPostPerMinute)) return json_({ ok: false, error: 'busy' });

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (data.type === 'lead') return json_(saveLead_(data));
    if (data.type === 'contract' || data.type === 'signed_scan' || data.type === 'receipt') return json_(saveDocuments_(data));
    return json_({ ok: false, error: 'bad_type' });
  } catch (err) {
    log_('Ошибка: ' + String(err && err.message || err).slice(0, 200), '');
    return json_({ ok: false, error: 'server' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function saveLead_(d) {
  var phone = clean_(d.phone, 30);
  if (!/\d{9,}/.test(phone.replace(/\D/g, ''))) return { ok: false, error: 'bad_phone' };
  sheet_(SHEETS.leads).appendRow([new Date(), "'" + phone, clean_(d.time, 60), clean_(d.message, 1000), clean_(d.lang, 5), clean_(d.page, 300)]);
  notify_('Новая заявка с сайта', 'Новая заявка на обратный звонок.');
  return { ok: true };
}

function saveDocuments_(d) {
  var found = findContract_(d.contract, d.code);
  if (found.error) return { ok: false, error: found.error };
  if (!d.consent) return { ok: false, error: 'no_consent' };
  var amount = 0;
  if (d.type === 'receipt') {
    amount = parseAmount_(d.amount);
    if (!(amount > 0) || amount > 10000000) return { ok: false, error: 'bad_amount' };
  }

  // Проверяем файлы: количество, размер и то, что они зашифрованы
  var files = Array.isArray(d.files) ? d.files : [];
  if (!files.length) return { ok: false, error: 'no_files' };
  if (files.length > LIMITS.maxFiles) return { ok: false, error: 'too_many_files' };
  var total = 0, blobs = [];
  for (var i = 0; i < files.length; i++) {
    var f = files[i] || {};
    var bytes;
    try { bytes = Utilities.base64Decode(String(f.data || '')); } catch (err) { return { ok: false, error: 'bad_file' }; }
    if (bytes.length > LIMITS.maxFileBytes) return { ok: false, error: 'file_too_big' };
    total += bytes.length;
    if (total > LIMITS.maxTotalBytes) return { ok: false, error: 'too_big' };
    if (!isEncrypted_(bytes)) return { ok: false, error: 'not_encrypted' };
    var field = String(f.field || 'file').replace(/[^a-z0-9_-]/gi, '').slice(0, 30) || 'file';
    blobs.push({ field: field, bytes: bytes });
  }

  var number = found.number;
  var folder = contractFolder_(number, found);
  var stamp = Utilities.formatDate(new Date(), 'Asia/Bishkek', 'yyyy-MM-dd_HH-mm-ss');
  var urls = blobs.map(function (b, idx) {
    var name = stamp + '_' + d.type + '_' + (idx + 1) + '_' + b.field + '.otenc';
    return folder.createFile(Utilities.newBlob(b.bytes, 'application/octet-stream', name)).getUrl();
  });

  var keyId = clean_(d.keyId, 20);
  sheet_(SHEETS.inbox).appendRow([new Date(), typeLabel_(d.type), number, urls.join('\n'), keyId, false]);

  if (d.type === 'receipt') {
    var cur = CURRENCIES.indexOf(String(d.currency)) >= 0 ? String(d.currency) : found.currency;
    var payDate = /^\d{4}-\d{2}-\d{2}$/.test(String(d.payDate || '')) ? String(d.payDate) : Utilities.formatDate(new Date(), 'Asia/Bishkek', 'yyyy-MM-dd');
    sheet_(SHEETS.payments).appendRow([payDate, number, amount, cur, PAY_STATUSES[0], 'Квитанция с сайта', urls.join('\n'), '', new Date()]);
  } else if (STEPS.indexOf(found.status) < 1) {
    // Клиент прислал договор: двигаем статус на «Договор подписан»
    setContractCell_(found.row, 'Статус', STEPS[1]);
  }
  setContractCell_(found.row, 'Обновлён', new Date());
  log_(typeLabel_(d.type) + ': файлов ' + urls.length, number);
  notify_('Onlinetour: ' + typeLabel_(d.type).toLowerCase() + ' ' + number,
    typeLabel_(d.type) + ' по договору ' + number + ', файлов: ' + urls.length +
    '.\nФайлы зашифрованы. Откройте их страницей tools/decrypt.html вашим ключом.');
  return { ok: true, files: urls.length };
}

/* ===================== СТАТУС ДЛЯ КЛИЕНТА ===================== */

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (overLimit_('get', LIMITS.maxGetPerMinute)) return json_({ ok: false, error: 'busy' });
  var found = findContract_(p.contract, p.code);
  if (found.error) return json_({ ok: false, error: found.error });
  return json_(publicStatus_(found));
}

/** Минимум данных для клиента: без телефона, ФИО, ссылок на файлы и заметок. */
function publicStatus_(c) {
  var r = c.values;
  var payments = sheet_(SHEETS.payments).getDataRange().getValues().slice(1)
    .filter(function (p) { return normNumber_(p[1]) === c.number && p[4] !== PAY_STATUSES[2]; })
    .map(function (p) {
      return { date: dateStr_(p[0]), amount: parseAmount_(p[2]), cur: String(p[3] || c.currency), status: p[4] === PAY_STATUSES[1] ? 'confirmed' : 'pending' };
    })
    .sort(function (a, b) { return a.date < b.date ? -1 : 1; });
  var total = parseAmount_(r[C['Стоимость тура']]);
  var paid = 0, confirmed = 0, pending = 0;
  payments.forEach(function (p) {
    if (p.status === 'confirmed') { confirmed++; if (p.cur === c.currency) paid += p.amount; } else pending++;
  });
  paid = Math.round(paid * 100) / 100;
  return {
    ok: true,
    contract: c.number,
    status: c.status,
    step: STEPS.indexOf(c.status),
    updated: dateStr_(r[C['Обновлён']] || r[C['Создан']]),
    currency: c.currency,
    total: total,
    paid: paid,
    remaining: total ? Math.max(0, Math.round((total - paid) * 100) / 100) : null,
    receipts: { confirmed: confirmed, pending: pending },
    payments: payments,
    schedule: parseSchedule_(r[C['График платежей']]),
    comment: String(r[C['Сообщение клиенту']] || ''),
    tour: {
      country: str_(r[C['Страна / направление']]), dates: str_(r[C['Даты / ночей']]), operator: str_(r[C['Туроператор']]),
      hotel: str_(r[C['Отель / категория']]), room: str_(r[C['Номер / размещение']]), meal: str_(r[C['Питание']]),
      flight: str_(r[C['Перелёт / трансфер']]), insurance: str_(r[C['Страховка']]), extra: str_(r[C['Иные услуги']]),
      tourists: str_(r[C['Туристов']]), price: total ? (formatMoney_(total) + ' ' + c.currency) : ''
    }
  };
}

/* ===================== ПРОВЕРКА НОМЕРА И КОДА ===================== */

/**
 * Ищет договор по номеру и коду. На неверный номер и на неверный код
 * отвечает одинаково, чтобы по ответу нельзя было подобрать номер.
 */
function findContract_(rawNumber, rawCode) {
  var number = normNumber_(rawNumber);
  var code = String(rawCode || '').replace(/\D/g, '');
  if (!/^OT-[A-Z0-9]{4,12}$/.test(number) || !/^\d{6}$/.test(code)) return { error: 'not_found' };

  var cache = CacheService.getScriptCache();
  if (cache.get('lock:' + number)) return { error: 'locked' };

  var rows = sheet_(SHEETS.contracts).getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (normNumber_(rows[i][C['Номер договора']]) !== number) continue;
    var real = String(rows[i][C['Код клиента']] || '').replace(/\D/g, '');
    if (real && real === code) {
      cache.remove('fail:' + number);
      return {
        number: number, row: i + 1, values: rows[i],
        status: String(rows[i][C['Статус']] || STEPS[0]),
        currency: String(rows[i][C['Валюта']] || 'USD')
      };
    }
    break;
  }
  // Неверно: считаем попытки и блокируем номер после пяти
  var fails = Number(cache.get('fail:' + number) || 0) + 1;
  cache.put('fail:' + number, String(fails), LIMITS.lockSeconds);
  if (fails >= LIMITS.maxFailsPerContract) {
    cache.put('lock:' + number, '1', LIMITS.lockSeconds);
    log_('Номер заблокирован на 15 минут после ' + fails + ' неверных кодов', number);
  }
  return { error: 'not_found' };
}

/** Общий лимит запросов в минуту (защита от перебора и спама). */
function overLimit_(kind, max) {
  var cache = CacheService.getScriptCache();
  var key = 'rate:' + kind + ':' + Math.floor(Date.now() / 60000);
  var n = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(n), 120);
  return n > max;
}

/* ===================== ВСПОМОГАТЕЛЬНОЕ ===================== */

function isEncrypted_(bytes) {
  // Файл .otenc начинается с «OTENC1»
  var magic = [79, 84, 69, 78, 67, 49];
  if (bytes.length < 64) return false;
  for (var i = 0; i < magic.length; i++) if ((bytes[i] & 255) !== magic[i]) return false;
  return true;
}

function contractFolder_(number, found) {
  var url = String(found.values[C['Папка с документами']] || '');
  var m = url.match(/[-\w]{25,}/);
  if (m) { try { return DriveApp.getFolderById(m[0]); } catch (err) {} }
  var root = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  var folder = root.createFolder(number);
  setContractCell_(found.row, 'Папка с документами', folder.getUrl());
  return folder;
}

function notify_(subject, text) {
  var to = PropertiesService.getScriptProperties().getProperty('OWNER_EMAIL');
  if (!to) return;
  var body = text + '\n\nТаблица: ' + SpreadsheetApp.getActive().getUrl() +
    '\n\nВ письме нет персональных данных клиента: они только в зашифрованных файлах.';
  try { MailApp.sendEmail(to, subject, body); } catch (err) { log_('Письмо не отправлено: ' + err.message, ''); }
}

function setContractCell_(row, header, value) {
  sheet_(SHEETS.contracts).getRange(row, C[header] + 1).setValue(value);
}

function sheet_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Нет листа «' + name + '». Запустите «Onlinetour → Первая настройка».');
  return sh;
}

function ensureSheet_(ss, name, head) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
  } else {
    // новые колонки, добавленные в код позже, дописываем в шапку справа
    var have = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
    for (var i = have.length; i < head.length; i++) sh.getRange(1, i + 1).setValue(head[i]).setFontWeight('bold');
  }
  return sh;
}

function log_(event, number) {
  try { sheet_(SHEETS.log).appendRow([new Date(), event, number || '']); } catch (err) {}
}

function randomChars_(alphabet, n) {
  // Utilities.getUuid() даёт криптостойкие случайные значения
  var out = '';
  while (out.length < n) {
    var hex = Utilities.getUuid().replace(/-/g, '');
    for (var i = 0; i + 1 < hex.length && out.length < n; i += 2) {
      var v = parseInt(hex.substr(i, 2), 16);
      if (v < 256 - (256 % alphabet.length)) out += alphabet[v % alphabet.length];
    }
  }
  return out;
}

function normNumber_(s) { return String(s || '').toUpperCase().replace(/[\s№#]/g, '').replace(/^OT(?=[A-Z0-9])/, 'OT-'); }
function clean_(s, max) { return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); }
function str_(v) { return v == null ? '' : String(v); }
function parseAmount_(v) { var n = parseFloat(String(v == null ? '' : v).replace(/[\s ]/g, '').replace(',', '.')); return isNaN(n) ? 0 : Math.round(n * 100) / 100; }
/** «15.01.2027 300» по строкам → [{date:'2027-01-15', amount:300}] (не больше 36 строк) */
function parseSchedule_(v) {
  return String(v == null ? '' : v).split(/[\n;]+/).slice(0, 36).map(function (line) {
    var m = line.match(/(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{2,4})\D+([\d\s ]+(?:[.,]\d+)?)/);
    if (!m) return null;
    var y = m[3].length === 2 ? '20' + m[3] : m[3];
    return { date: y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2), amount: parseAmount_(m[4]) };
  }).filter(function (x) { return x && x.amount > 0; });
}
function formatMoney_(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ' '); }
function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Bishkek', 'yyyy-MM-dd');
  return String(v || '').slice(0, 10);
}
function typeLabel_(t) { return { contract: 'Договор (онлайн)', signed_scan: 'Скан договора', receipt: 'Квитанция' }[t] || t; }
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
