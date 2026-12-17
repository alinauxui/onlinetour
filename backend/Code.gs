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

var P_HEAD = ['Дата оплаты', 'Номер договора', 'Сумма', 'Валюта', 'Статус', 'Откуда', 'Файл квитанции', 'Заметка (для себя)', 'Получено', 'ID оплаты', 'За что'];
// «ID оплаты» — случайный код строки: по нему кнопки в Telegram находят нужную оплату,
// даже если строки в листе отсортировали или удалили.
var P_PURPOSE = P_HEAD.indexOf('За что');   // колонка «За что» (ищем по имени, чтобы не зависеть от порядка)
var I_HEAD = ['Время', 'Тип', 'Номер договора', 'Файлы', 'Ключ шифрования', 'Обработано'];
var L_HEAD = ['Время', 'Телефон', 'Когда звонить', 'Сообщение', 'Язык', 'Страница'];
var G_HEAD = ['Время', 'Событие', 'Номер договора'];

// Те же шаги, что на сайте (const STEPS в js/site.js)
var STEPS = ['Заявка принята', 'Договор подписан', 'Предоплата получена', 'Тур подтверждён', 'Полная оплата', 'Документы готовы'];
var PAY_STATUSES = ['На проверке', 'Подтверждено', 'Отклонено'];
var CURRENCIES = ['USD', 'EUR', 'KGS'];
// За что клиент платит (выбирает в кабинете); «Другое» — если ничего не подошло
var PAY_PURPOSES = ['Предоплата', 'Доплата', 'Полная оплата', 'Виза', 'Страховка', 'Другое'];

var LIMITS = {
  maxFiles: 12,                     // файлов за одну отправку
  maxFileBytes: 10 * 1024 * 1024,   // один файл (после шифрования)
  maxTotalBytes: 30 * 1024 * 1024,  // вся отправка
  maxFailsPerContract: 5,           // неверных кодов до блокировки
  lockSeconds: 15 * 60,             // блокировка номера
  maxGetPerMinute: 120,             // все запросы статуса за минуту
  maxLitePerMinute: 30,             // просмотры оплат по одному номеру за минуту (все клиенты вместе)
  maxPostPerMinute: 30,             // все отправки за минуту
  maxUploadsPerContract: 10,        // отправок документов по одному договору за 6 часов
  uploadWindowSeconds: 6 * 60 * 60
};

/* ===================== МЕНЮ В ТАБЛИЦЕ ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Onlinetour')
    .addItem('Новый договор', 'menuNewContract')
    .addItem('Ссылка для клиента (выделенная строка)', 'menuClientLink')
    .addSeparator()
    .addItem('Подключить Telegram', 'menuTelegram')
    .addItem('Отключить Telegram', 'menuTelegramOff')
    .addSeparator()
    .addItem('Еженедельный бэкап: включить', 'menuBackupOn')
    .addItem('Сделать бэкап сейчас', 'menuBackupNow')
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
  var ui = SpreadsheetApp.getUi();
  var ans = ui.prompt('Новый договор', 'Вставьте описание тура, как вы отправляете его клиенту (питание, направление, даты, отель, номер, цена). ' +
    'Условия и сумма сами впишутся в строку договора. Можно оставить пустым и заполнить строку вручную.', ui.ButtonSet.OK_CANCEL);
  if (ans.getSelectedButton() !== ui.Button.OK) return;
  var tour = parseTour_(ans.getResponseText());
  var row = newContract_(tour);
  ui.alert('Договор ' + row.number + '\nКод клиента: ' + row.code + '\n\n' + tourSummary_(tour) +
    '\n\nСсылка для клиента (отправьте её в WhatsApp):\n' + clientLink_(row.number, row.code) +
    (tourFilled_(tour) ? '\n\nПроверьте строку договора: при необходимости поправьте условия вручную.' : '\n\nЗаполните в строке стоимость, валюту и условия тура.'));
}

/**
 * Разбирает описание тура, которое менеджер отправляет клиенту, например:
 *   🍽 AI - Все включено
 *   ✈ из Бишкека → Вьетнам, Фукуок
 *   📅 17.12 на 🌙 7 ночей
 *   🌴 Wyndham Garden Grandworld Phu Quoc 4*
 *   🛌 superior garden view, 2 взрослых
 *   🔥 2 786 USD
 */
function parseTour_(text) {
  var t = {}, lines = String(text || '').split(/\r?\n/).map(function (l) { return l.trim(); }).filter(String);
  var clean = function (l) { return l.replace(/[\u2600-\u27BF\uFE0F\u200D]|[\uD83C-\uDBFF][\uDC00-\uDFFF]/g, ' ').replace(/\s+/g, ' ').trim(); };
  lines.forEach(function (raw) {
    var l = clean(raw);
    if (!l) return;
    if (/🍽|питани|все включено|all inclusive|завтрак|\b(AI|UAI|BB|HB|FB|RO)\b/i.test(raw) && !t.meal) { t.meal = l; return; }
    if (/✈|→|->|из [А-ЯЁ]/.test(raw) && !t.country) {
      var parts = l.split(/\s*(?:→|->)\s*/);
      if (parts.length > 1) { t.country = parts.slice(1).join(', '); t.flight = 'Перелёт ' + parts[0].replace(/^из/i, 'из'); }
      else t.country = l;
      return;
    }
    if (/📅|\d+\s*ноч|\d{1,2}\.\d{1,2}/i.test(raw) && !t.dates && !/(USD|EUR|KGS|сом|\$|€)/i.test(raw)) { t.dates = l.replace(/\s+на\s+/i, ', ').replace(/,\s*,/g, ','); return; }
    if (/🔥|💰|💵|USD|EUR|KGS|RUB|сом|\$|€/i.test(raw) && !t.total) {
      var m = l.replace(/[\s\u00A0]/g, '').match(/(\d+(?:[.,]\d+)?)/);
      if (m) t.total = Number(m[1].replace(',', '.'));
      t.currency = /EUR|€|евро/i.test(l) ? 'EUR' : /KGS|сом/i.test(l) ? 'KGS' : /RUB|руб/i.test(l) ? 'RUB' : 'USD';
      return;
    }
    if (/🌴|🏨|отель|hotel|\d\*|\*\s*$/i.test(raw) && !t.hotel) { t.hotel = l; return; }
    if (/🛌|🛏|взросл|реб[её]н|дет|номер|room|view|standard|superior|deluxe/i.test(raw) && !t.room) {
      t.room = l;
      var who = l.match(/\d+\s*взросл\S*(?:\s*\+?\s*,?\s*\d+\s*(?:реб|дет)\S*)?/i);
      if (who) t.tourists = who[0];
      return;
    }
  });
  return t;
}
function tourFilled_(t) { return Object.keys(t || {}).length > 0; }
function tourSummary_(t) {
  if (!tourFilled_(t)) return 'Условия тура не распознаны.';
  return [['Направление', t.country], ['Даты', t.dates], ['Отель', t.hotel], ['Номер', t.room], ['Питание', t.meal], ['Перелёт', t.flight], ['Туристов', t.tourists],
    ['Стоимость', t.total ? formatMoney_(t.total) + ' ' + t.currency : '']].filter(function (x) { return x[1]; }).map(function (x) { return x[0] + ': ' + x[1]; }).join('\n');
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

function newContract_(tour) {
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
  var t = tour || {}, put = function (col, v) { if (v !== undefined && v !== '') row[C[col]] = typeof v === 'string' ? cell_(v, 300) : v; };
  put('Страна / направление', t.country); put('Даты / ночей', t.dates); put('Отель / категория', t.hotel); put('Номер / размещение', t.room);
  put('Питание', t.meal); put('Перелёт / трансфер', t.flight); put('Туристов', t.tourists); put('Стоимость тура', t.total); put('Валюта', t.currency);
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
  sheet_(SHEETS.leads).appendRow([new Date(), "'" + phone, cell_(d.time, 60), cell_(d.message, 1000), cell_(d.lang, 5), cell_(d.page, 300)]);
  notify_('Новая заявка с сайта', 'Новая заявка на обратный звонок.');
  tgSend_('sendMessage', { text: '📞 <b>Заявка на звонок</b>\n' + esc_(phone) + (d.time ? '\nКогда: ' + esc_(clean_(d.time, 60)) : '') +
    (d.message ? '\n' + esc_(clean_(d.message, 600)) : '') + '\n#заявка' });
  return { ok: true };
}

function saveDocuments_(d) {
  var found = findContract_(d.contract, d.code);
  if (found.error) return { ok: false, error: found.error };
  if (!d.consent) return { ok: false, error: 'no_consent' };
  // Не больше 10 отправок по одному договору за 6 часов: защита Диска от засорения
  var cache = CacheService.getScriptCache(), upKey = 'up:' + found.number;
  var ups = Number(cache.get(upKey) || 0);
  if (ups >= LIMITS.maxUploadsPerContract) return { ok: false, error: 'busy' };
  cache.put(upKey, String(ups + 1), LIMITS.uploadWindowSeconds);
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
    // Квитанции агентство решило принимать без шифрования (фото уходит в Telegram).
    // Всё остальное (паспорт, договор, анкета) — только зашифрованное.
    var kind = isEncrypted_(bytes) ? { ext: 'otenc', mime: 'application/octet-stream' } : (d.type === 'receipt' ? plainKind_(bytes) : null);
    if (!kind) return { ok: false, error: 'not_encrypted' };
    var field = String(f.field || 'file').replace(/[^a-z0-9_-]/gi, '').slice(0, 30) || 'file';
    blobs.push({ field: field, bytes: bytes, kind: kind });
  }

  var number = found.number;
  var folder = contractFolder_(number, found);
  var stamp = Utilities.formatDate(new Date(), 'Asia/Bishkek', 'yyyy-MM-dd_HH-mm-ss');
  var saved = blobs.map(function (b, idx) {
    var name = stamp + '_' + d.type + '_' + (idx + 1) + '_' + b.field + '.' + b.kind.ext;
    var blob = Utilities.newBlob(b.bytes, b.kind.mime, name);
    return { url: folder.createFile(blob).getUrl(), blob: blob, kind: b.kind };
  });
  var urls = saved.map(function (x) { return x.url; });

  var keyId = String(d.keyId || '').toUpperCase().replace(/[^0-9A-F-]/g, '').slice(0, 20);
  sheet_(SHEETS.inbox).appendRow([new Date(), typeLabel_(d.type), number, urls.join('\n'), keyId, false]);

  if (d.type === 'receipt') {
    var cur = CURRENCIES.indexOf(String(d.currency)) >= 0 ? String(d.currency) : found.currency;
    var payDate = /^\d{4}-\d{2}-\d{2}$/.test(String(d.payDate || '')) ? String(d.payDate) : Utilities.formatDate(new Date(), 'Asia/Bishkek', 'yyyy-MM-dd');
    var purpose = PAY_PURPOSES.indexOf(String(d.purpose)) >= 0 ? String(d.purpose) : '';
    var psh = sheet_(SHEETS.payments);
    var payId = randomChars_('23456789ABCDEFGHJKLMNPQRSTUVWXYZ', 10);
    ensurePayIdHeader_(psh);
    if (!psh.getRange(1, P_PURPOSE + 1).getValue()) psh.getRange(1, P_PURPOSE + 1).setValue('За что').setFontWeight('bold');
    var prow = [payDate, number, amount, cur, PAY_STATUSES[0], 'Квитанция с сайта', urls.join('\n'), '', new Date(), payId];
    prow[P_PURPOSE] = purpose;
    psh.appendRow(prow);
    tgReceipt_(payId, number, amount, cur, payDate, saved, purpose);
  } else if (STEPS.indexOf(found.status) < 1) {
    // Клиент прислал договор: двигаем статус на «Договор подписан»
    setContractCell_(found.row, 'Статус', STEPS[1]);
  }
  setContractCell_(found.row, 'Обновлён', new Date());
  log_(typeLabel_(d.type) + ': файлов ' + urls.length, number);
  var enc = saved.some(function (x) { return x.kind.ext === 'otenc'; });
  notify_('Onlinetour: ' + typeLabel_(d.type).toLowerCase() + ' ' + number,
    typeLabel_(d.type) + ' по договору ' + number + ', файлов: ' + urls.length +
    (enc ? '.\nФайлы зашифрованы. Откройте их страницей tools/decrypt.html вашим ключом.' : '.\nФайлы в папке договора на Google Диске.'));
  if (d.type !== 'receipt') {
    tgSend_('sendMessage', { text: '📄 <b>' + esc_(typeLabel_(d.type)) + '</b> · ' + tag_(number) + '\nФайлов: ' + urls.length +
      ' (зашифрованы, открыть в tools/decrypt.html)\n<a href="' + folder.getUrl() + '">Папка договора</a>' });
  }
  return { ok: true, files: urls.length };
}

/* ===================== TELEGRAM ===================== */
/*
 * Бот присылает владельцу: заявки, договоры и квитанции (с фото) с тегом #OT…,
 * по которому их легко найти поиском в Telegram. Под квитанцией — кнопки
 * «Подтвердить» / «Отклонить»: статус меняется в листе «Оплаты», клиент видит это на сайте.
 * Напишите боту номер договора (OT-XXXXXX) — он ответит статусом и остатком.
 * Токен и чат хранятся в «Свойствах скрипта» (TG_TOKEN, TG_CHAT_ID), не в коде.
 * Бот отвечает только чату владельца.
 * Кнопки оплаты срабатывают только у администраторов группы (или в личном чате с владельцем).
 * Можно дополнительно перечислить разрешённых людей в свойстве TG_ADMINS: Telegram ID через запятую
 * (свой ID бот присылает на команду /myid).
 */

function menuTelegram() {
  var ui = SpreadsheetApp.getUi(), props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TG_TOKEN')) {
    var r = ui.prompt('Подключить Telegram',
      '1) В Telegram откройте @BotFather → /newbot, придумайте имя.\n2) Вставьте сюда токен, который он пришлёт:', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    var found = String(r.getResponseText() || '').replace(/\s+/g, '').match(/\d{6,}:[\w-]{30,}/);
    if (!found) { ui.alert('Это не похоже на токен бота. Скопируйте из последнего сообщения BotFather строку вида 123456789:AAE… и попробуйте ещё раз.'); return; }
    var token = found[0];
    var me = tgCall_(token, 'getMe', {});
    if (!me || !me.ok) { ui.alert('Telegram не принял токен' + (me && me.description ? ' (' + me.description + ')' : ' (нет связи с Telegram)') + '. Возможно, это старый токен: берите его из самого последнего сообщения BotFather.'); return; }
    props.setProperty('TG_TOKEN', token);
    tgCall_(token, 'deleteWebhook', {});
    ui.alert('Бот @' + me.result.username + ' подключён.\n\nТеперь в Telegram создайте закрытую группу (например «Onlinetour — договоры»), ' +
      'добавьте в неё бота и напишите в группе /start@' + me.result.username + '.\nМожно и без группы: откройте бота и нажмите «Start».\n' +
      'Затем снова выберите Onlinetour → «Подключить Telegram».');
    return;
  }
  if (!props.getProperty('TG_CHAT_ID')) {
    var up = tgCall_(props.getProperty('TG_TOKEN'), 'getUpdates', { timeout: 0 });
    var msgs = (up && up.ok ? up.result : []).filter(function (u) { return u.message && /^\/start/.test(u.message.text || ''); });
    if (!msgs.length) { ui.alert('Бот пока не получил /start. Откройте бота в Telegram, нажмите «Start» и повторите.'); return; }
    var chat = msgs[msgs.length - 1].message.chat;
    var who = chat.title ? 'Группа «' + chat.title + '»' : [chat.first_name, chat.last_name].filter(String).join(' ') + (chat.username ? ' (@' + chat.username + ')' : '');
    var ok = ui.alert('Подключить этот аккаунт Telegram?', who + '\n\nСообщения о договорах будут приходить только сюда.', ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) return;
    props.setProperty('TG_CHAT_ID', String(chat.id));
    props.setProperty('TG_OFFSET', String(up.result[up.result.length - 1].update_id + 1));
    ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'tgPoll') ScriptApp.deleteTrigger(t); });
    ScriptApp.newTrigger('tgPoll').timeBased().everyMinutes(1).create();
    tgSend_('sendMessage', { text: '✅ Бот Onlinetour подключён. Сюда будут приходить заявки, договоры и квитанции.\nПоиск по договору: #OT и номер без дефиса. Напишите номер договора, чтобы узнать статус.' });
    ui.alert('Готово! Проверьте Telegram: бот прислал приветствие.');
    return;
  }
  ui.alert('Telegram уже подключён. Чтобы подключить другой аккаунт, выберите «Отключить Telegram», затем подключите заново.');
}

function menuTelegramOff() {
  var props = PropertiesService.getScriptProperties();
  ['TG_TOKEN', 'TG_CHAT_ID', 'TG_OFFSET'].forEach(function (k) { props.deleteProperty(k); });
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'tgPoll') ScriptApp.deleteTrigger(t); });
  SpreadsheetApp.getUi().alert('Telegram отключён.');
}

function tgCall_(token, method, payload, blob) {
  try {
    var opt = { method: 'post', muteHttpExceptions: true };
    if (blob) { opt.payload = payload; } else { opt.contentType = 'application/json'; opt.payload = JSON.stringify(payload); }
    return JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, opt).getContentText());
  } catch (err) { return { ok: false, description: String(err && err.message || err).slice(0, 200) }; }
}

/** Отправка владельцу. Без настроенного Telegram ничего не делает; ошибки не мешают приёму документов. */
function tgSend_(method, payload, withFile) {
  var props = PropertiesService.getScriptProperties(), token = props.getProperty('TG_TOKEN'), chat = props.getProperty('TG_CHAT_ID');
  if (!token || !chat) return null;
  payload.chat_id = chat;
  if (!withFile) payload.parse_mode = 'HTML';
  return tgCall_(token, method, payload, withFile);
}

function tag_(number) { return '#' + String(number).replace(/-/g, ''); }
function esc_(t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function dmy_(iso) { var m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? m[3] + '.' + m[2] + '.' + m[1] : String(iso); }

function payButtons_(payId) {
  return JSON.stringify({ inline_keyboard: [[{ text: '✅ Подтвердить', callback_data: 'pay:' + payId + ':ok' }, { text: '❌ Отклонить', callback_data: 'pay:' + payId + ':no' }]] });
}

/** Может ли этот человек подтверждать оплаты: список TG_ADMINS, иначе администраторы группы. */
function tgCanConfirm_(token, chat, user) {
  if (!user || user.is_bot) return false;
  var list = String(PropertiesService.getScriptProperties().getProperty('TG_ADMINS') || '').split(/[\s,;]+/).filter(String);
  if (list.length) return list.indexOf(String(user.id)) >= 0;
  if (String(user.id) === chat) return true;                      // личный чат с владельцем
  var key = 'tgadm:' + user.id, cache = CacheService.getScriptCache(), hit = cache.get(key);
  if (hit) return hit === '1';
  var r = tgCall_(token, 'getChatMember', { chat_id: chat, user_id: user.id });
  var ok = !!(r && r.ok && (r.result.status === 'creator' || r.result.status === 'administrator'));
  cache.put(key, ok ? '1' : '0', 600);
  return ok;
}

/** Строка оплаты по ID (новые кнопки) или по номеру строки (кнопки, отправленные до обновления). */
function payRow_(sh, ref) {
  if (/^\d+$/.test(ref)) { var n = Number(ref); return n >= 2 && n <= sh.getLastRow() ? n : 0; }
  var col = P_HEAD.indexOf('ID оплаты') + 1, last = sh.getLastRow();
  if (last < 2 || sh.getLastColumn() < col) return 0;
  var ids = sh.getRange(2, col, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === ref) return i + 2;
  return 0;
}

function ensurePayIdHeader_(sh) {
  var col = P_HEAD.indexOf('ID оплаты') + 1;
  if (sh.getLastColumn() < col || !sh.getRange(1, col).getValue()) sh.getRange(1, col).setValue(P_HEAD[col - 1]).setFontWeight('bold');
}

function tgReceipt_(payId, number, amount, cur, payDate, saved, purpose) {
  var caption = '💳 <b>Квитанция</b> · ' + tag_(number) + '\n' + formatMoney_(amount) + ' ' + cur + (purpose ? ' · ' + esc_(purpose) : '') + ' · оплата ' + dmy_(payDate) + '\nСтатус: На проверке';
  var first = true;
  saved.forEach(function (x) {
    var isImg = /^image\//.test(x.kind.mime), isFile = x.kind.ext !== 'otenc';
    var p = { caption: first ? caption : tag_(number), parse_mode: 'HTML' };
    if (first) p.reply_markup = payButtons_(payId);
    if (isFile) { p[isImg ? 'photo' : 'document'] = x.blob; tgSend_(isImg ? 'sendPhoto' : 'sendDocument', p, true); }
    else if (first) { p.text = caption + '\n(файл зашифрован)'; delete p.caption; tgSend_('sendMessage', p); }
    first = false;
  });
}

/** Запускается каждую минуту: кнопки под квитанциями и вопросы о статусе. */
function tgPoll() {
  var props = PropertiesService.getScriptProperties(), token = props.getProperty('TG_TOKEN'), chat = props.getProperty('TG_CHAT_ID');
  if (!token || !chat) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    var up = tgCall_(token, 'getUpdates', { offset: Number(props.getProperty('TG_OFFSET') || 0), timeout: 0, allowed_updates: ['message', 'callback_query'] });
    if (!up || !up.ok || !up.result.length) return;
    up.result.forEach(function (u) {
      props.setProperty('TG_OFFSET', String(u.update_id + 1));
      try { tgHandle_(token, chat, u); } catch (err) { log_('Telegram: ' + String(err && err.message || err).slice(0, 150), ''); }
    });
  } finally { lock.releaseLock(); }
}

function tgHandle_(token, chat, u) {
  if (u.callback_query) {
    var q = u.callback_query;
    if (!q.message || String(q.message.chat.id) !== chat) { tgCall_(token, 'answerCallbackQuery', { callback_query_id: q.id }); return; }
    var m = String(q.data || '').match(/^pay:([0-9A-Z]{1,12}):(ok|no)$/);
    if (!m) { tgCall_(token, 'answerCallbackQuery', { callback_query_id: q.id }); return; }
    if (!tgCanConfirm_(token, chat, q.from)) {
      tgCall_(token, 'answerCallbackQuery', { callback_query_id: q.id, text: 'Подтверждать оплаты могут только администраторы группы', show_alert: true });
      log_('Telegram: попытка нажать кнопку оплаты без прав (id ' + (q.from && q.from.id) + ')', '');
      return;
    }
    var sh = sheet_(SHEETS.payments), row = payRow_(sh, m[1]);
    if (!row) { tgCall_(token, 'answerCallbackQuery', { callback_query_id: q.id, text: 'Оплата не найдена' }); return; }
    var v = sh.getRange(row, 1, 1, 5).getValues()[0], number = normNumber_(v[1]);
    var cap = String(q.message.caption || q.message.text || '');
    if (cap.indexOf(tag_(number)) < 0) { tgCall_(token, 'answerCallbackQuery', { callback_query_id: q.id, text: 'Не совпадает номер договора' }); return; }
    var st = m[2] === 'ok' ? PAY_STATUSES[1] : PAY_STATUSES[2];
    sh.getRange(row, 5).setValue(st);
    var c = findRow_(number);
    if (c) setContractCell_(c, 'Обновлён', new Date());
    log_('Telegram: оплата ' + st.toLowerCase() + ' (' + [q.from.first_name, q.from.username ? '@' + q.from.username : '', 'id ' + q.from.id].filter(String).join(' ') + ')', number);
    var newCap = cap.replace(/Статус: .*$/m, 'Статус: ' + (m[2] === 'ok' ? '✅ Подтверждено' : '❌ Отклонено'));
    var base = { chat_id: chat, message_id: q.message.message_id, reply_markup: JSON.stringify({ inline_keyboard: [] }) };
    if (q.message.caption != null) { base.caption = newCap; tgCall_(token, 'editMessageCaption', base); }
    else { base.text = newCap; tgCall_(token, 'editMessageText', base); }
    tgCall_(token, 'answerCallbackQuery', { callback_query_id: q.id, text: st });
    return;
  }
  var msg = u.message;
  if (!msg || String(msg.chat.id) !== chat) return;
  // группа стала «супергруппой» — у неё новый id
  if (msg.migrate_to_chat_id) { PropertiesService.getScriptProperties().setProperty('TG_CHAT_ID', String(msg.migrate_to_chat_id)); return; }
  if (/^\/myid(@\w+)?$/.test(String(msg.text || '').trim())) {
    tgCall_(token, 'sendMessage', { chat_id: chat, text: 'Ваш Telegram ID: ' + (msg.from && msg.from.id) + '\nЧтобы разрешить подтверждать оплаты только определённым людям, впишите ID через запятую в свойство скрипта TG_ADMINS.' });
    return;
  }
  var nm = String(msg.text || '').match(/^\/(new|новый|dogovor)(@\w+)?\s*([\s\S]*)$/i);
  if (nm) {
    if (!tgCanConfirm_(token, chat, msg.from)) { tgCall_(token, 'sendMessage', { chat_id: chat, text: 'Создавать договоры могут только администраторы группы.' }); return; }
    var src = nm[3] || (msg.reply_to_message && (msg.reply_to_message.text || msg.reply_to_message.caption)) || '';
    var tr = parseTour_(src), nr = newContract_(tr);
    log_('Telegram: создан договор (' + [msg.from.first_name, 'id ' + msg.from.id].join(' ') + ')', nr.number);
    tgCall_(token, 'sendMessage', { chat_id: chat, parse_mode: 'HTML', disable_web_page_preview: true, text: '🆕 Договор ' + tag_(nr.number) + ' <b>' + nr.number + '</b>\nКод клиента: <code>' + nr.code + '</code>\n\n' +
      esc_(tourSummary_(tr)) + '\n\nСсылка для клиента:\n' + esc_(clientLink_(nr.number, nr.code)) +
      (tourFilled_(tr) ? '' : '\n\nЧтобы условия вписались сами: /new и ниже описание тура, или ответьте /new на сообщение с туром.') });
    return;
  }
  if (!msg.text || (msg.chat.type !== 'private' && !/OT-?[A-Z0-9]{4,12}/i.test(msg.text) && !/^\/(status|start)/.test(msg.text))) return;
  var num = String(msg.text || '').toUpperCase().match(/OT-?[A-Z0-9]{4,12}/);
  if (!num) { tgCall_(token, 'sendMessage', { chat_id: chat, text: 'Напишите номер договора (в группе: /status OT-7U5TXH) — пришлю статус и остаток. Все сообщения по договору: поиск по #OT и номеру без дефиса.' }); return; }
  var n = normNumber_(num[0].replace(/^OT-?/, 'OT-'));
  var r = findRow_(n);
  if (!r) { tgCall_(token, 'sendMessage', { chat_id: chat, text: 'Договор ' + n + ' не найден.' }); return; }
  var vals = sheet_(SHEETS.contracts).getRange(r, 1, 1, C_HEAD.length).getValues()[0];
  var s = publicStatus_({ number: n, row: r, values: vals, status: String(vals[C['Статус']] || STEPS[0]), currency: String(vals[C['Валюта']] || 'USD') });
  tgCall_(token, 'sendMessage', { chat_id: chat, parse_mode: 'HTML', text: '📋 ' + tag_(n) + '\nСтатус: ' + esc_(s.status) +
    '\nСтоимость: ' + (s.total ? formatMoney_(s.total) + ' ' + s.currency : '—') + '\nОплачено: ' + formatMoney_(s.paid) + ' ' + s.currency +
    '\nОсталось: ' + (s.remaining == null ? '—' : formatMoney_(s.remaining) + ' ' + s.currency) +
    '\nКвитанции: ' + s.receipts.confirmed + ' ✓ · ' + s.receipts.pending + ' ⏳' });
}

function findRow_(number) {
  var vals = sheet_(SHEETS.contracts).getRange(1, 1, Math.max(1, sheet_(SHEETS.contracts).getLastRow()), 1).getValues();
  for (var i = 1; i < vals.length; i++) if (normNumber_(vals[i][0]) === number) return i + 1;
  return 0;
}

/** Тип открытого файла квитанции по первым байтам (а не по имени). */
function plainKind_(b) {
  var h = function (i) { return (b[i] + 256) % 256; };
  if (b.length < 8) return null;
  if (h(0) === 0xFF && h(1) === 0xD8 && h(2) === 0xFF) return { ext: 'jpg', mime: 'image/jpeg' };
  if (h(0) === 0x89 && h(1) === 0x50 && h(2) === 0x4E && h(3) === 0x47) return { ext: 'png', mime: 'image/png' };
  if (h(0) === 0x25 && h(1) === 0x50 && h(2) === 0x44 && h(3) === 0x46) return { ext: 'pdf', mime: 'application/pdf' };
  return null;
}

/* ===================== СТАТУС ДЛЯ КЛИЕНТА ===================== */

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (overLimit_('get', LIMITS.maxGetPerMinute)) return json_({ ok: false, error: 'busy' });
  try {
    // Без кода — только оплаты (даты, суммы, остаток, шаг): без имени, тура, сообщений и документов.
    if (!p.code && p.lite === '1') {
      if (overLimit_('lite', LIMITS.maxLitePerMinute)) return json_({ ok: false, error: 'busy' });
      var byNum = findByNumber_(p.contract);
      if (byNum.error) return json_({ ok: false, error: byNum.error });
      var full = publicStatus_(byNum), lite = { ok: true, lite: true };
      ['contract', 'status', 'step', 'currency', 'total', 'paid', 'remaining', 'receipts', 'payments', 'schedule'].forEach(function (k) { lite[k] = full[k]; });
      return json_(lite);
    }
    var found = findContract_(p.contract, p.code);
    if (found.error) return json_({ ok: false, error: found.error });
    return json_(publicStatus_(found));
  } catch (err) {
    // Не показываем наружу текст ошибки и номер строки кода
    log_('Ошибка статуса: ' + String(err && err.message || err).slice(0, 200), '');
    return json_({ ok: false, error: 'server' });
  }
}

/** Поиск только по номеру (для просмотра оплат без кода). Номер случайный, перебор ограничен LIMITS.maxLitePerMinute. */
function findByNumber_(rawNumber) {
  var number = normNumber_(rawNumber);
  if (!/^OT-[A-Z0-9]{4,12}$/.test(number)) return { error: 'not_found' };
  var rows = sheet_(SHEETS.contracts).getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (normNumber_(rows[i][C['Номер договора']]) !== number) continue;
    return { number: number, row: i + 1, values: rows[i], status: String(rows[i][C['Статус']] || STEPS[0]), currency: String(rows[i][C['Валюта']] || 'USD') };
  }
  return { error: 'not_found' };
}

/** Минимум данных для клиента: без телефона, ФИО, ссылок на файлы и заметок. */
function publicStatus_(c) {
  var r = c.values;
  var payments = sheet_(SHEETS.payments).getDataRange().getValues().slice(1)
    .filter(function (p) { return normNumber_(p[1]) === c.number && p[4] !== PAY_STATUSES[2]; })
    .map(function (p) {
      return { date: dateStr_(p[0]), amount: parseAmount_(p[2]), cur: String(p[3] || c.currency), status: p[4] === PAY_STATUSES[1] ? 'confirmed' : 'pending', purpose: PAY_PURPOSES.indexOf(String(p[P_PURPOSE] || '')) >= 0 ? String(p[P_PURPOSE]) : '' };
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
  try { sheet_(SHEETS.log).appendRow([new Date(), cell_(event, 300), number || '']); } catch (err) {}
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
/** Текст с сайта для ячейки Таблицы: начало с = + - @ превращаем в обычный текст, чтобы это не стало формулой. */
function cell_(s, max) { var t = clean_(s, max); return /^[=+\-@]/.test(t) ? "'" + t : t; }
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

/* ===================== БЭКАП ТАБЛИЦЫ ===================== */
// Раз в неделю копия всей Таблицы кладётся в папку «Onlinetour — бэкапы» на Диске владельца.
// Хранятся последние BACKUP_KEEP копий, старые уходят в корзину Диска (30 дней можно восстановить).
var BACKUP_KEEP = 12;

function backupFolder_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('BACKUP_FOLDER_ID');
  if (id) { try { var f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) {} }
  var folder = DriveApp.createFolder('Onlinetour — бэкапы Таблицы');
  props.setProperty('BACKUP_FOLDER_ID', folder.getId());
  return folder;
}

function weeklyBackup() {
  ensureBackupTrigger_();                       // первый запуск из редактора сам включает еженедельное расписание
  var ss = SpreadsheetApp.getActive(), folder = backupFolder_();
  var stamp = Utilities.formatDate(new Date(), 'Asia/Bishkek', 'yyyy-MM-dd HH-mm');
  var copy = DriveApp.getFileById(ss.getId()).makeCopy('Бэкап ' + stamp + ' — ' + ss.getName(), folder);
  var files = [], it = folder.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  files.slice(BACKUP_KEEP).forEach(function (f) { f.setTrashed(true); });
  log_('Бэкап Таблицы: ' + copy.getName(), '');
  return copy;
}

function ensureBackupTrigger_() {
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'weeklyBackup'; });
  if (!has) ScriptApp.newTrigger('weeklyBackup').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(3).inTimezone('Asia/Bishkek').create();
  return !has;
}

function menuBackupOn() {
  ensureBackupTrigger_();
  var copy = weeklyBackup();
  SpreadsheetApp.getUi().alert('Готово. Каждый понедельник около 3:00 копия Таблицы будет сохраняться в папку «Onlinetour — бэкапы Таблицы» на вашем Google Диске (хранятся последние ' + BACKUP_KEEP + ').\n\nПервая копия уже сделана: ' + copy.getName());
}

function menuBackupNow() {
  var copy = weeklyBackup();
  SpreadsheetApp.getUi().alert('Копия сохранена: ' + copy.getName());
}
