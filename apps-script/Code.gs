/**
 * СвітлоДім · мини-CRM: сайт + Telegram-бот → Google Таблица + уведомление продажам.
 * Секреты только в «Властивості сценарію»: BOT_TOKEN, ADMIN_CHAT_ID, TG_SECRET (любая длинная строка).
 * Таблица: скрипт привязан к ней (Розширення → Apps Script). Листы «Ліди» и «Сесії» создаются сами.
 */

const EXEC_URL = 'https://script.google.com/macros/s/AKfycbzYM2as658NNji5HJMs-tG_rRI4wsN-wDy5hAuRPqEYh0oPrf_3ZdFJ-hu97yGpbyTRWw/exec';
const LEADS = 'Ліди', SESS = 'Сесії', TZ = 'Europe/Kyiv';
const HEAD = ['Дата/час (Київ)', 'Lead ID', 'Канал', "Ім'я", 'Телефон', 'Спосіб звʼязку', 'Відповіді квізу', 'Розрахунок',
  'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term', 'fbclid', 'gclid', 'Статус'];
const UTM = ['utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term', 'fbclid', 'gclid'];

// Вопросы квиза (индексы ответов приходят с сайта и в start-параметре бота).
const Q = [
  ['Квартира', 'Приватний будинок', 'Офіс'],
  ['Базовий мінімум (Wi-Fi, світло, ноутбуки)', 'З холодильником і котлом', 'Повна автономія (бойлер, плита)'],
  ['До 4 год', '6–8 год', '12+ год'],
  ['Цього тижня', 'Цього місяця', 'Поки приціняюсь'],
];
const CONTACT = { call: 'Дзвінок', telegram: 'Telegram', viber: 'Viber' };

// Расчёт — та же формула и таблица, что на сайте (raschet.json).
const R = {                       // из raschet.json Гаммы (оценка цен 2025–2026)
  vt: [300, 750, 1800],
  god: [4, 7, 12],
  zhytlo: [1.0, 1.25, 1.15],
  glybyna: 0.8,
  yemnist: [2.5, 5, 10, 15, 20],
  klas: { 2.5: 'Базова 2,5 кВт·год + інвертор 3 кВт', 5: 'Комфорт 5 кВт·год + інвертор 5–6 кВт', 10: 'Оптимальна 10 кВт·год + інвертор 6 кВт', 15: 'Посилена 15 кВт·год + інвертор 8–10 кВт', 20: 'Максимальна 20 кВт·год + інвертор 10–12 кВт' },
  cina: { 2.5: [65000, 85000], 5: [88000, 115000], 10: [135000, 175000], 15: [195000, 250000], 20: [265000, 350000] },
};

function rozrahunok(a) {
  const potreba = R.vt[a[1]] * R.god[a[2]] * R.zhytlo[a[0]] / R.glybyna / 1000;
  const kwh = R.yemnist.find(x => x >= potreba) || R.yemnist[R.yemnist.length - 1];
  const c = R.cina[kwh];
  return { kwh, klas: R.klas[kwh], vid: c[0], do: c[1],
    tekst: `${R.klas[kwh]} · ${grn(c[0])}–${grn(c[1])} грн` };
}
const grn = n => String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ' ');

// Ответы: ровно 4 индекса 0..2, иначе null — мусор в таблицу не пишем.
function vidpovidi(x) {
  const a = (Array.isArray(x) ? x : String(x || '').split('')).map(Number);
  return a.length === 4 && a.every(n => n === 0 || n === 1 || n === 2) ? a : null;
}
const opysVidpovidej = a => a.map((n, i) => Q[i][n]).join(' / ');

/** Телефон Украины → +380XXXXXXXXX или null. Принимает 067 123-45-67, 380671234567, +38 (067) 123 45 67, 8067…, 67… */
function normTel(v) {
  let d = String(v || '').replace(/[^\d]/g, '');
  if (/[^\d\s()+\-.]/.test(String(v || ''))) return null;           // буквы и мусор — отказ
  if (d.length === 9) d = '380' + d;
  else if (d.length === 10 && d[0] === '0') d = '38' + d;
  else if (d.length === 11 && d.startsWith('80')) d = '3' + d;
  if (!/^380[1-9]\d{8}$/.test(d)) return null;                       // код оператора не с нуля
  if (/^(\d)\1{6}$/.test(d.slice(5))) return null;                   // 0000000, 1111111 — отказ
  return '+' + d;
}

// Защита таблицы от формул: значение, начинающееся с = + - @, пишется как текст.
const chysto = v => { const s = String(v == null ? '' : v).slice(0, 200); return /^[=+\-@]/.test(s) ? "'" + s : s; };

function list(name, head) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); sh.getRange(1, 1, 1, head.length).setFontWeight('bold'); }
  return sh;
}

function zapysatyLid(l) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    if (cache.get('lead:' + l.id)) return false;                       // повтор того же лида
    const r = rozrahunok(l.a);
    list(LEADS, HEAD).appendRow([
      Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm:ss'), l.id, l.kanal, chysto(l.imya), "'" + l.tel,
      chysto(l.zvyazok), opysVidpovidej(l.a), r.tekst, ...UTM.map(k => chysto((l.utm || {})[k])), 'Новий']);
    cache.put('lead:' + l.id, '1', 21600);
    povidomyty(l, r);
    return true;
  } finally { lock.releaseLock(); }
}

// ---------- Вход: сайт (JSON text/plain) и вебхук Telegram (?tg=TG_SECRET) ----------
function doPost(e) {
  const p = PropertiesService.getScriptProperties();
  let d; try { d = JSON.parse(e.postData.contents); } catch (err) { return ok({ ok: false }); }
  // Telegram: ответ ContentService уходит через 302, Telegram считает это ошибкой и повторяет апдейт,
  // а следующие сообщения стоят в очереди. HtmlService отвечает 200 без перенаправления.
  if (e.parameter.tg) {
    if (e.parameter.tg === p.getProperty('TG_SECRET')) { try { bot(d); } catch (err) { console.error(err); } }
    return HtmlService.createHtmlOutput('ok');
  }
  if (d.type === 'session') return ok(sesiya(d));
  if (d.type === 'lead') return ok(lidZSaytu(d));
  return ok({ ok: false });
}
function doGet() { return ok({ ok: true, service: 'svitlodim' }); }
const ok = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function lidZSaytu(d) {
  const a = vidpovidi(d.answers), tel = normTel(d.phone), id = String(d.leadId || '');
  if (!a || !tel || !/^W-[A-Za-z0-9]{6,20}$/.test(id) || !CONTACT[d.contact]) return { ok: false };
  const imya = String(d.name || '').trim();
  if (imya.length < 2) return { ok: false };
  zapysatyLid({ id, kanal: 'web', imya, tel, zvyazok: CONTACT[d.contact], a, utm: d.utm });
  return { ok: true };
}

// Сайт перед переходом в бота сохраняет сессию: ответы + метки под коротким ID (start-параметр ≤ 64 знаков).
function sesiya(d) {
  const sid = String(d.sid || ''), a = vidpovidi(d.answers);
  if (!/^[A-Za-z0-9]{6,20}$/.test(sid) || !a) return { ok: false };
  const utm = {}; UTM.forEach(k => { if (d.utm && d.utm[k]) utm[k] = String(d.utm[k]).slice(0, 200); });
  const s = JSON.stringify({ a, utm });
  CacheService.getScriptCache().put('s:' + sid, s, 21600);
  list(SESS, ['Дата', 'ID', 'Дані']).appendRow([Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm:ss'), sid, s]);
  return { ok: true };
}
function znaytySesiyu(sid) {
  const c = CacheService.getScriptCache().get('s:' + sid);
  if (c) return JSON.parse(c);
  const sh = SpreadsheetApp.getActive().getSheetByName(SESS); if (!sh) return null;
  const f = sh.getRange('B:B').createTextFinder(sid).matchEntireCell(true).findPrevious();
  return f ? JSON.parse(sh.getRange(f.getRow(), 3).getValue()) : null;
}

// ---------- Бот ----------
function bot(u) {
  const cache = CacheService.getScriptCache();
  if (cache.get('u:' + u.update_id)) return;                            // Telegram повторяет вебхук — второй раз не обрабатываем
  cache.put('u:' + u.update_id, '1', 21600);
  const m = u.message; if (!m || !m.chat || m.chat.type !== 'private') return;
  const chat = m.chat.id, st = cache.get('c:' + chat);

  if (m.text && m.text.startsWith('/start')) {
    const arg = (m.text.split(' ')[1] || '');                          // формат: <sid>_<4 цифры ответов>
    const [sid, kod] = arg.split('_');
    const s = (sid && znaytySesiyu(sid)) || null;
    const a = (s && s.a) || vidpovidi(kod);
    if (!a) { tg('sendMessage', { chat_id: chat, text: 'Вітаю! Це бот СвітлоДім. Пройдіть короткий розрахунок на сайті, щоб отримати кошторис.' }); return; }
    const r = rozrahunok(a);
    cache.put('c:' + chat, JSON.stringify({ sid: sid || ('x' + chat), a, utm: (s && s.utm) || {} }), 21600);
    tg('sendMessage', { chat_id: chat, parse_mode: 'HTML',
      text: `Вітаю, ${esc(m.from.first_name || '')}! Ваш розрахунок:\n\n<b>${esc(r.tekst)}</b>\n${esc(opysVidpovidej(a))}\n\nНадішліть номер телефону — інженер надішле детальний кошторис і проконсультує.`,
      reply_markup: { keyboard: [[{ text: '📱 Поділитися контактом', request_contact: true }]], resize_keyboard: true, one_time_keyboard: true } });
    return;
  }
  if (!st) { tg('sendMessage', { chat_id: chat, text: 'Щоб отримати кошторис, пройдіть розрахунок на сайті й натисніть «Отримати детальний кошторис у Telegram».' }); return; }

  const raw = m.contact ? m.contact.phone_number : m.text;
  if (m.contact && m.contact.user_id && m.contact.user_id !== m.from.id) { tg('sendMessage', { chat_id: chat, text: 'Будь ласка, надішліть свій номер.' }); return; }
  const tel = normTel(raw);
  if (!tel) { tg('sendMessage', { chat_id: chat, text: 'Перевірте номер: наприклад 067 123 45 67 або натисніть «Поділитися контактом».' }); return; }
  const s = JSON.parse(st);
  const imya = [m.from.first_name, m.from.last_name].filter(Boolean).join(' ') + (m.from.username ? ' (@' + m.from.username + ')' : '');
  zapysatyLid({ id: 'T-' + s.sid, kanal: 'telegram', imya, tel, zvyazok: 'Telegram', a: s.a, utm: s.utm });
  cache.remove('c:' + chat);
  tg('sendMessage', { chat_id: chat, text: 'Дякуємо! Інженер звʼяжеться з вами протягом 15 хвилин у робочий час.', reply_markup: { remove_keyboard: true } });
}

function povidomyty(l, r) {
  const u = l.utm || {};
  const text = `🔔 <b>Новий лід</b> · ${l.kanal === 'web' ? '🌐 сайт' : '✈️ Telegram'}\n` +
    `👤 ${esc(l.imya)}\n📞 ${l.tel}\n💬 ${esc(l.zvyazok)}\n\n` +
    `🏠 ${esc(opysVidpovidej(l.a))}\n⚡ <b>${esc(r.tekst)}</b>\n\n` +
    `📊 ${esc(u.utm_source || '—')} / ${esc(u.utm_medium || '—')} / ${esc(u.utm_campaign || '—')}` +
    (u.utm_content ? `\n🎬 креатив: ${esc(u.utm_content)}` : '') + `\n🆔 ${l.id}`;
  tg('sendMessage', { chat_id: PropertiesService.getScriptProperties().getProperty('ADMIN_CHAT_ID'), text, parse_mode: 'HTML' });
}

const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
function tg(method, body) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  return UrlFetchApp.fetch(`https://api.telegram.org/bot${token}/${method}`,
    { method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true });
}

// ---------- Запустить вручную один раз после «Нове розгортання» ----------
function ustanovytyVebhuk() {
  const p = PropertiesService.getScriptProperties();
  // Из редактора getService().getUrl() отдаёт адрес /dev (только для владельца → Telegram получает 401). Нужен рабочий /exec.
  const url = EXEC_URL + '?tg=' + encodeURIComponent(p.getProperty('TG_SECRET'));
  Logger.log(tg('setWebhook', { url, allowed_updates: ['message'], drop_pending_updates: true }).getContentText());
}
// Узнать ADMIN_CHAT_ID: добавить бота в группу, написать в группе что-нибудь, запустить ДО установки вебхука.
function uznatyChatId() { Logger.log(tg('getUpdates', {}).getContentText()); }
// Проверка нормализации номера (Виконати → в журнале должно быть «всё верно»).
function testTel() {
  const t = { '067 123-45-67': '+380671234567', '380671234567': '+380671234567', '+38 (067) 123 45 67': '+380671234567',
    '12345': null, '0000000000': null, 'abc0671234567': null, '+380 50 000 00 00': null, '80671234567': '+380671234567' };
  const bad = Object.keys(t).filter(k => normTel(k) !== t[k]);
  Logger.log(bad.length ? 'ошибки: ' + bad.join(' | ') : 'всё верно');
}
// Диагностика: что Telegram знает о вебхуке (адрес, последняя ошибка, очередь).
function infoVebhuk() { Logger.log(tg('getWebhookInfo', {}).getContentText()); }
