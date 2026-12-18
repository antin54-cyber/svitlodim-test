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
const R = {                       // из raschet.json (оценка цен 2025–2026)
  vt: [300, 750, 1800],
  god: [4, 7, 12],
  zhytlo: [1.0, 1.25, 1.15],
  glybyna: 0.8,
  yemnist: [2.5, 5, 10, 15, 20],
  klas: { 2.5: 'Базова 2,5 кВт·год + інвертор 3 кВт', 5: 'Комфорт 5 кВт·год + інвертор 5–6 кВт', 10: 'Оптимальна 10 кВт·год + інвертор 6 кВт', 15: 'Посилена 15 кВт·год + інвертор 8–10 кВт', 20: 'Максимальна 20 кВт·год + інвертор 10–12 кВт' },
  individ: 350000,                // от, грн — индивидуальная система больше 20 кВт·год
  cina: { 2.5: [65000, 85000], 5: [88000, 115000], 10: [135000, 175000], 15: [195000, 250000], 20: [265000, 350000] },
};

function rozrahunok(a) {
  const potreba = R.vt[a[1]] * R.god[a[2]] * R.zhytlo[a[0]] / R.glybyna / 1000;
  const kwh = R.yemnist.find(x => x >= potreba);
  if (!kwh) {                                   // больше самой большой системы каталога — не занижаем
    const k = Math.ceil(potreba);
    return { kwh: k, klas: `Індивідуальна система ~${k} кВт·год (кілька модулів АКБ)`, vid: R.individ, do: null,
      tekst: `Індивідуальна система ~${k} кВт·год · від ${grn(R.individ)} грн, точно — після виїзду інженера` };
  }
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
  // Номера из контактов iOS/Android приходят с невидимыми знаками направления текста и длинными тире — убираем.
  v = String(v || '').replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069\u00a0]/g, ' ').replace(/[\u2010-\u2015\u2212]/g, '-');
  let d = v.replace(/[^\d]/g, '');
  if (/[^\d\s()+\-.]/.test(v)) return null;           // буквы и мусор — отказ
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

/** Итог записи: 'zapysano' — новая строка; 'povtor' — та же заявка уже есть (не дублируем, клиенту «ок»);
 *  'inshyi' — под этим ID уже другой номер (сайт возьмёт новый ID); 'zanyato' — сервер занят, повторить. */
function zapysatyLid(l) {
  const cache = CacheService.getScriptCache();
  const bulo = cache.get('lead:' + l.id);
  if (bulo) return bulo === l.tel ? 'povtor' : 'inshyi';
  if (cache.get('tel:' + l.tel)) return 'povtor';                     // тот же номер (любой канал) за 24 часа
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return 'zanyato';
  let r;
  try {
    const sh = list(LEADS, HEAD);
    if (sh.getRange('B:B').createTextFinder(l.id).matchEntireCell(true).findNext()) return 'povtor'; // кеш истёк — проверка по таблице
    if (nedavnoTel(sh, l.tel)) return 'povtor';                       // тот же номер за 24 часа — с сайта или из бота
    r = rozrahunok(l.a);
    sh.appendRow([
      Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm:ss'), l.id, l.kanal, chysto(l.imya), "'" + l.tel,
      chysto(l.zvyazok), opysVidpovidej(l.a), r.tekst, ...UTM.map(k => chysto((l.utm || {})[k])), 'Новий']);
    SpreadsheetApp.flush();
    cache.put('lead:' + l.id, l.tel, 21600);
    cache.put('tel:' + l.tel, '1', 21600);
  } finally { lock.releaseLock(); }
  povidomyty(l, r);                                                    // Telegram — уже без блокировки
  return 'zapysano';
}

// Есть ли этот номер в таблице за последние 24 часа (дубль между каналами и после закрытия вкладки).
function nedavnoTel(sh, tel) {
  const za = Date.now() - 24 * 3600 * 1000;
  return sh.getRange('E:E').createTextFinder(tel).matchEntireCell(true).findAll().some(c => {
    const t = sh.getRange(c.getRow(), 1).getValue();
    const d = t instanceof Date ? t : Utilities.parseDate(String(t), TZ, 'dd.MM.yyyy HH:mm:ss');
    return d.getTime() >= za;
  });
}

// Ограничение частоты (защита от спама и квот): по источнику (номер / сессия) и мягкий общий потолок.
function limit(vyd, n) {
  const c = CacheService.getScriptCache(), k = 'rl:' + vyd + ':' + Math.floor(Date.now() / 60000);
  const v = Number(c.get(k) || 0) + 1; c.put(k, String(v), 120);
  return v <= n;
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
  if (!limit('tel' + tel, 3) || !limit('lead', 300)) return { ok: false, kod: 'zanyato' };
  const rez = zapysatyLid({ id, kanal: 'web', imya, tel, zvyazok: CONTACT[d.contact], a, utm: d.utm });
  return { ok: rez === 'zapysano' || rez === 'povtor', kod: rez };
}

// Сайт перед переходом в бота сохраняет сессию: ответы + метки под коротким ID (start-параметр ≤ 64 знаков).
function sesiya(d) {
  const sid = String(d.sid || ''), a = vidpovidi(d.answers);
  if (!/^[A-Za-z0-9]{6,20}$/.test(sid) || !a) return { ok: false };
  if (!limit('sess', 600)) return { ok: false, kod: 'zanyato' };
  const utm = {}; UTM.forEach(k => { if (d.utm && d.utm[k]) utm[k] = String(d.utm[k]).slice(0, 200); });
  const s = JSON.stringify({ a, utm });
  CacheService.getScriptCache().put('s:' + sid, s, 21600);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, kod: 'zanyato' };
  try { list(SESS, ['Дата', 'ID', 'Дані']).appendRow([Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm:ss'), sid, s]); }
  finally { lock.releaseLock(); }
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
    const utm = s ? s.utm : { utm_source: '(мітки втрачено: сесію не знайдено)' };
    cache.put('c:' + chat, JSON.stringify({ sid: sid || ('x' + Date.now()), a, utm }), 21600);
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
  const rez = zapysatyLid({ id: 'T-' + s.sid + '-' + chat, kanal: 'telegram', imya, tel, zvyazok: 'Telegram', a: s.a, utm: s.utm });
  if (rez === 'zapysano' || rez === 'povtor') {
    cache.remove('c:' + chat);
    tg('sendMessage', { chat_id: chat, text: 'Дякуємо! Інженер напише вам у Telegram протягом 15 хвилин у робочий час.', reply_markup: { remove_keyboard: true } });
  } else {
    tg('sendMessage', { chat_id: chat, text: 'Не вдалося зберегти заявку, надішліть номер ще раз за хвилину.' });
  }
}

function povidomyty(l, r) {
  const u = l.utm || {};
  const text = `🔔 <b>Новий лід</b> · ${l.kanal === 'web' ? '🌐 сайт' : '✈️ Telegram'}\n` +
    `👤 ${esc(l.imya)}\n📞 ${l.tel}\n💬 ${esc(l.zvyazok)}\n\n` +
    `🏠 ${esc(opysVidpovidej(l.a))}\n⚡ <b>${esc(r.tekst)}</b>\n\n` +
    `📊 ${esc(u.utm_source || '—')} / ${esc(u.utm_medium || '—')} / ${esc(u.utm_campaign || '—')}` +
    (u.utm_content ? `\n🎬 креатив: ${esc(u.utm_content)}` : '') + `\n🆔 ${l.id}`;
  const chat = PropertiesService.getScriptProperties().getProperty('ADMIN_CHAT_ID');
  let vidp = '';
  for (let i = 0; i < 3; i++) {
    const res = tg('sendMessage', { chat_id: chat, text, parse_mode: 'HTML' });
    if (res.getResponseCode() === 200) return true;
    vidp = res.getResponseCode() + ' ' + res.getContentText().slice(0, 200);
    Utilities.sleep(1000 * (i + 1));
  }
  // Не дошло — лид не теряется: строка в «Помилки» и жёлтая подсветка лида, менеджер увидит в таблице.
  list('Помилки', ['Дата', 'Lead ID', 'Що сталося']).appendRow([Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm:ss'), l.id, 'сповіщення не надіслано: ' + vidp]);
  const sh = SpreadsheetApp.getActive().getSheetByName(LEADS);
  const f = sh.getRange('B:B').createTextFinder(l.id).matchEntireCell(true).findNext();
  if (f) sh.getRange(f.getRow(), 1, 1, HEAD.length).setBackground('#fff2a8');
  return false;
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
