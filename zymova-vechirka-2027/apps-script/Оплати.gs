/**
 * Зимова вечірка ELSA Ukraine 2027 — автоматична звірка оплат.
 *
 * Живе всередині таблиці відповідей Tally (Розширення → Apps Script).
 * Раз на 10 хвилин читає виписку банки monobank скарбника через особистий
 * API monobank і позначає, хто з зареєстрованих уже оплатив.
 *
 * Властивості скрипта (Налаштування проєкту → Властивості скрипта), вносить скарбник сам:
 *   MONO_TOKEN   — особистий токен з https://api.monobank.ua/ (лише читання виписки)
 *   MONO_JAR     — id банки (функція listJars() покаже його в журналі)
 *   FEE          — внесок з проживанням, грн, напр. 1850
 *   FEE_NOSTAY   — внесок без проживання, грн
 *   TG_BOT_TOKEN — (необов'язково) токен бота для сповіщень
 *   TG_CHAT_ID   — (необов'язково) чат організаторів
 *   REPLY_TO     — (необов'язково) пошта, на яку учасники відповідатимуть на лист з оплатою
 *   MAIL_OFF     — (необов'язково) будь-яке значення вимикає обидва листи учасникам
 *   CONTACT      — (необов'язково) контакт для листа-підтвердження, напр. «Олена, @olena»
 * Токени не записуються ні в код, ні в таблицю.
 *
 * Крім звірки, скрипт кожні 10 хвилин надсилає новим учасникам лист із посиланням на їхню
 * сторінку оплати (Tally на безкоштовному тарифі сам такого листа не шле), а коли внесок оплачено
 * повністю — лист «Оплату отримали». Кожен лист — один раз на заявку.
 */

const SRC_SHEET = 'Аркуш1';          // сюди пише Tally
const PAY_SHEET = 'Оплати';          // сирі надходження в банку
const LIST_SHEET = 'Учасники';       // зведення: хто оплатив
const TZ = 'Europe/Kyiv';
const PAY_URL = 'https://elsa-ukraine-it.github.io/events/zymova-vechirka-2027/';

function props_() { return PropertiesService.getScriptProperties(); }

/** Разово: показати банки, щоб знайти MONO_JAR. */
function listJars() {
  const info = monoGet_('/personal/client-info');
  (info.jars || []).forEach(j => Logger.log(`${j.title} | id=${j.id} | sendId=${j.sendId} | баланс ${j.balance / 100} грн`));
}

/** Разово: створити тригер кожні 10 хвилин. */
function install() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sync').timeBased().everyMinutes(10).create();
  sync();
}

/** Головна функція: тягне виписку банки, звіряє з заявками, оновлює зведення. */
function sync() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const ss = SpreadsheetApp.getActive();
    try { sendPayLinks_(ss); } catch (e) { notify_('Листи з оплатою не надіслались: ' + e.message); }
    const payments = pullJarStatement_(ss);
    buildList_(ss, payments);
  } catch (e) {
    notify_('Звірка оплат зламалась: ' + e.message);
    throw e;
  } finally { lock.releaseLock(); }
}

// ---------- monobank ----------

function monoGet_(path) {
  const token = props_().getProperty('MONO_TOKEN');
  if (!token) throw new Error('Немає MONO_TOKEN у властивостях скрипта');
  const r = UrlFetchApp.fetch('https://api.monobank.ua' + path, { headers: { 'X-Token': token }, muteHttpExceptions: true });
  if (r.getResponseCode() === 429) return null; // ліміт 1 запит на 60 с — спробуємо наступного разу
  if (r.getResponseCode() !== 200) throw new Error('monobank ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
  return JSON.parse(r.getContentText());
}

/** Додає нові надходження в лист «Оплати», повертає всі надходження. */
function pullJarStatement_(ss) {
  const sh = ss.getSheetByName(PAY_SHEET) || ss.insertSheet(PAY_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['ID операції', 'Час', 'Сума, грн', 'Від кого', 'Коментар', 'Прив\'язано до заявки']);
    sh.setFrozenRows(1);
  }
  const jar = props_().getProperty('MONO_JAR');
  if (!jar) throw new Error('Немає MONO_JAR у властивостях скрипта (запустіть listJars)');
  const now = Math.floor(Date.now() / 1000);
  const from = now - 31 * 24 * 3600 + 3600; // API віддає максимум 31 добу + 1 год
  // API віддає до 500 операцій за раз, від новіших до старіших; якщо 500, догортаємо (не частіше разу на 60 с)
  let items = monoGet_(`/personal/statement/${jar}/${from}/${now}`);
  for (let page = 0; items && items.length && items.length % 500 === 0 && page < 3; page++) {
    Utilities.sleep(61000);
    const older = monoGet_(`/personal/statement/${jar}/${from}/${items[items.length - 1].time - 1}`);
    if (!older || !older.length) break;
    items = items.concat(older);
  }
  const seen = new Set(sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : []);
  if (items) {
    const fresh = items.filter(i => i.amount > 0 && !seen.has(String(i.id)))
      .sort((a, b) => a.time - b.time)
      .map(i => [String(i.id), Utilities.formatDate(new Date(i.time * 1000), TZ, 'yyyy-MM-dd HH:mm'), i.amount / 100,
                 i.counterName || i.description || '', i.comment || '', '']);
    if (fresh.length) {
      sh.getRange(sh.getLastRow() + 1, 1, fresh.length, fresh[0].length).setValues(fresh);
      fresh.forEach(f => notify_(`Надійшло ${f[2]} грн у банку: ${f[3]}${f[4] ? ' — «' + f[4] + '»' : ''}`));
    }
  }
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, 6).getValues() : [];
}

// ---------- листи з посиланням на оплату ----------

function payUrl_(q) {
  return PAY_URL + '?' + Object.keys(q).filter(k => q[k] !== '' && q[k] != null)
    .map(k => k + '=' + encodeURIComponent(String(q[k]))).join('&');
}

/** Новим заявкам — один лист із персональним посиланням на сторінку оплати. */
function sendPayLinks_(ss) {
  if (props_().getProperty('MAIL_OFF')) return;
  const src = ss.getSheetByName(SRC_SHEET);
  if (!src || src.getLastRow() < 2) return;
  const data = src.getDataRange().getValues();
  const head = data[0].map(String);
  const col = (...names) => head.findIndex(h => names.map(norm_).includes(norm_(h)));
  const C = { id: col('Submission ID'), first: col("Ім'я", 'Імʼя'), last: col('Прізвище'), email: col('Електронна пошта', 'Email'),
    stay: col('Ночуєте в готелі?'), x: col('Потрібна ще ніч у готелі?') };
  if (C.id < 0 || C.email < 0) return;
  const sent = new Set(JSON.parse(props_().getProperty('MAILED') || '[]'));
  let quota = Math.min(MailApp.getRemainingDailyQuota(), 50);
  const replyTo = props_().getProperty('REPLY_TO') || '';
  data.slice(1).forEach(r => {
    const id = String(r[C.id] || ''), to = String(r[C.email] || '').trim();
    if (!id || sent.has(id) || quota <= 0) return;
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to) || /@example\.(com|org)$/i.test(to)) { sent.add(id); return; }
    const url = payUrl_({ n: r[C.first], s: r[C.last], stay: C.stay >= 0 ? r[C.stay] : '', x: C.x >= 0 ? r[C.x] : '', sid: id });
    const text = ['Анкету на Зимову вечірку отримали.', '',
      'Лишилося оплатити внесок. Ось ваша сторінка з кнопками оплати й реквізитами:', url, '',
      'Коментар до платежу там уже вписано. Не змінюйте його: за ним ми знаходимо ваш платіж.', '',
      'До зустрічі в Тернополі!', 'ELSA Ternopil'].join('\n');
    const html = '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5;color:#000">' +
      '<p style="font-size:18px;font-weight:bold;color:#0A3087;margin:0 0 12px">Анкету на Зимову вечірку отримали</p>' +
      '<p>Лишилося оплатити внесок.</p>' +
      `<p><a href="${url}" style="display:inline-block;background:#0A3087;color:#fff;text-decoration:none;font-weight:bold;padding:12px 18px;border-radius:8px">Перейти до оплати</a></p>` +
      '<p>Коментар до платежу там уже вписано. Не змінюйте його: за ним ми знаходимо ваш платіж.</p>' +
      '<p>До зустрічі в Тернополі!<br>ELSA Ternopil</p></div>';
    const opt = { to, subject: 'Зимова вечірка: оплата внеску', body: text, htmlBody: html, name: 'ELSA Ternopil' };
    if (replyTo) opt.replyTo = replyTo;
    MailApp.sendEmail(opt);
    sent.add(id); quota--;
  });
  props_().setProperty('MAILED', JSON.stringify([...sent]));
}

/** Лист «Оплату отримали» — один раз, коли заявка вперше стала «Оплачено». */
function sendPaidConfirmations_(paidRows) {
  if (props_().getProperty('MAIL_OFF') || !paidRows.length) return;
  const done = new Set(JSON.parse(props_().getProperty('CONFIRMED') || '[]'));
  const contact = props_().getProperty('CONTACT') || '';
  const replyTo = props_().getProperty('REPLY_TO') || '';
  let quota = Math.min(MailApp.getRemainingDailyQuota(), 50);
  paidRows.forEach(({ id, to }) => {
    if (done.has(id) || quota <= 0) return;
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to) || /@example\.(com|org)$/i.test(to)) { done.add(id); return; }
    const lines = ['Добрий день!', '', 'Оплату за Зимову вечірку (Тернопіль, 16–17 січня 2027) отримали, місце ваше. ' +
      'За кілька днів до вечірки додамо вас до Telegram-чату учасників.', ''];
    if (contact) lines.push('Є питання — пишіть: ' + contact + '.', '');
    lines.push('ELSA Ternopil');
    const opt = { to, subject: 'Оплату отримали — Зимова вечірка ELSA Ukraine', body: lines.join('\n'), name: 'ELSA Ternopil' };
    if (replyTo) opt.replyTo = replyTo;
    MailApp.sendEmail(opt);
    done.add(id); quota--;
  });
  props_().setProperty('CONFIRMED', JSON.stringify([...done]));
}

// ---------- зведення ----------

// коментар міг бути набраний кирилицею (ЗВ27, К4F2): зводимо схожі літери до латиниці й шукаємо «27-КОД» або «27 КОД»
const LOOKALIKE_ = { 'А':'A','В':'B','Е':'E','К':'K','М':'M','Н':'H','О':'O','Р':'P','С':'C','Т':'T','Х':'X','І':'I','З':'3' };
const codeIn_ = (comment, code) => {
  const c = String(comment || '').toUpperCase().replace(/[АВЕКМНОРСТХІЗ]/g, ch => LOOKALIKE_[ch]).replace(/\s+/g, ' ');
  return new RegExp('27[- ]?' + code.replace(/[^A-Z0-9]/g, '') + '(?![A-Z0-9])').test(c);
};
const norm_ = s => String(s || '').toLowerCase().replace(/[ʼ'’`]/g, '').replace(/ё/g, 'е').replace(/\s+/g, ' ').trim();

function buildList_(ss, payments) {
  const src = ss.getSheetByName(SRC_SHEET);
  if (!src || src.getLastRow() < 2) return;
  const data = src.getDataRange().getValues();
  const head = data[0].map(String);
  // назви колонок Tally бере із запитань; приймаємо й старі, й нові формулювання
  const col = (...names) => head.findIndex(h => names.map(norm_).includes(norm_(h)));
  const C = { id: col('Submission ID'), at: col('Submitted at'), first: col("Ім'я", 'Імʼя'), last: col('Прізвище'),
    tg: col('Telegram'), lo: col('Ваш осередок', 'Ваш Локальний осередок'),
    stay: col('Ночуєте в готелі?', 'Чи потрібне Вам проживання?'), receipt: col('Квитанція про оплату'),
    email: col('Електронна пошта', 'Email') };
  const paidRows = [];
  const feeStay = Number(props_().getProperty('FEE') || 0), feeNoStay = Number(props_().getProperty('FEE_NOSTAY') || 0);

  const used = new Set(); const links = {};
  // платіж із чужим кодом не віддаємо нікому за прізвищем (сестра платить за брата з тим самим прізвищем)
  const allCodes = data.slice(1).map(r => String(r[C.id] || '').slice(-4).toUpperCase()).filter(c => c.length === 4);
  const rows = data.slice(1).filter(r => r[C.id]).map(r => {
    const last = norm_(r[C.last]), first = norm_(r[C.first]);
    // 1) код заявки з коментаря (ZV27-XXXX, де XXXX — останні 4 символи Submission ID); 2) якщо коду немає — прізвище й початок імені
    const code = String(r[C.id] || '').slice(-4).toUpperCase();
    const byCode = code.length === 4 ? payments.filter(p => !used.has(p[0]) && codeIn_(p[4], code)) : [];
    const hits = byCode.length ? byCode : payments.filter(p => !used.has(p[0]) && last.length > 2 &&
      !allCodes.some(c => c !== code && codeIn_(p[4], c)) &&
      (norm_(p[4]).includes(last) || norm_(p[3]).includes(last)) &&
      (first.length < 2 || norm_(p[4] + ' ' + p[3]).includes(first.slice(0, 3))));
    hits.forEach(h => { used.add(h[0]); links[h[0]] = `${r[C.last]} ${r[C.first]}`; });
    const hit = hits[hits.length - 1];
    const paid = hits.reduce((s, h) => s + Number(h[2]), 0);
    const fee = /^ні/i.test(String(r[C.stay] || '')) ? feeNoStay : feeStay;
    const receipt = C.receipt >= 0 ? r[C.receipt] : '';
    const status = !hit ? (receipt ? 'Чек є, у банці не знайдено' : 'Не оплачено')
      : (fee && paid < fee ? `Недоплата: ${paid} з ${fee}` : fee && paid > fee ? `Переплата: ${paid} з ${fee}, перевірити вручну` : 'Оплачено');
    if (status === 'Оплачено' && C.email >= 0) paidRows.push({ id: String(r[C.id]), to: String(r[C.email] || '').trim() });
    return [r[C.last], r[C.first], r[C.lo], r[C.tg], r[C.stay], status, paid || '', hit ? hit[1] : '', receipt || '', r[C.id]];
  });

  try { sendPaidConfirmations_(paidRows); } catch (e) { notify_('Листи-підтвердження не надіслались: ' + e.message); }

  const sh = ss.getSheetByName(LIST_SHEET) || ss.insertSheet(LIST_SHEET, 0);
  sh.clearContents();
  const header = ['Прізвище', "Ім'я", 'Осередок', 'Telegram', 'Проживання', 'Статус оплати', 'Сума, грн', 'Час оплати', 'Чек', 'ID заявки'];
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#0a3087').setFontColor('#ffffff');
  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, Math.max(rows.length + 1, 2), header.length).setFontFamily('Lato');

  // підсвітка статусів
  const rng = sh.getRange('F2:F');
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Оплачено').setBackground('#d9f2dd').setRanges([rng]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Недоплата').setBackground('#fff1e4').setRanges([rng]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Чек є').setBackground('#fff1e4').setRanges([rng]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Не оплачено').setBackground('#fde2e2').setRanges([rng]).build(),
  ]);

  // позначаємо в «Оплати», до якої заявки прив'язано надходження
  const pay = ss.getSheetByName(PAY_SHEET);
  if (pay && payments.length) {
    pay.getRange(2, 6, payments.length, 1).setValues(payments.map(p => [links[p[0]] || '— не впізнано']));
  }
}

// ---------- Telegram (необов'язково) ----------

function notify_(text) {
  const t = props_().getProperty('TG_BOT_TOKEN'), chat = props_().getProperty('TG_CHAT_ID');
  if (!t || !chat) return;
  UrlFetchApp.fetch(`https://api.telegram.org/bot${t}/sendMessage`, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ chat_id: chat, text, disable_web_page_preview: true }),
  });
}

// ---------- тест без банку ----------

/** Перевірка логіки звірки на вигаданих надходженнях (банк не чіпає). */
function selfTest() {
  const ss = SpreadsheetApp.getActive();
  const fake = [['t1', '2026-12-20 18:00', 1850, 'Тестовий Т.', 'Тестовий ТЕСТ', '']];
  buildList_(ss, fake);
  Logger.log(ss.getSheetByName(LIST_SHEET).getRange(1, 1, 3, 10).getValues());
}
