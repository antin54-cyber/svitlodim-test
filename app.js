// СвітлоДім · квиз-лендинг: квиз, расчёт, заявки (сайт и Telegram), события. Тексты и расчёт — data.js.
// Секретов здесь нет: только публичный адрес приёма (EXEC) и имя бота.
const EXEC = 'https://script.google.com/macros/s/AKfycbzYM2as658NNji5HJMs-tG_rRI4wsN-wDy5hAuRPqEYh0oPrf_3ZdFJ-hu97yGpbyTRWw/exec';         // адрес развёрнутого Apps Script (…/exec)
const BOT = 'SWETODOM_BOT';            // без @
const MARKS = ['utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term', 'fbclid', 'gclid'];
const $ = id => document.getElementById(id);

// ---------- Метки: снимаются с адреса при входе и живут до конца сессии ----------
const url = new URLSearchParams(location.search);
const DEBUG = url.get('debug') === '1';
const utm = (() => {
  let saved = {}; try { saved = JSON.parse(sessionStorage.getItem('sd_utm') || '{}'); } catch (e) {}
  const fresh = {}; MARKS.forEach(k => { const v = url.get(k); if (v) fresh[k] = v.slice(0, 200); });
  const res = Object.keys(fresh).length ? fresh : saved;       // новый переход по рекламе перезаписывает старые метки
  try { sessionStorage.setItem('sd_utm', JSON.stringify(res)); } catch (e) {}
  return res;
})();

// ---------- Единый модуль событий: dataLayer / Meta Pixel / GA4 + debug-панель ----------
const fired = new Set();
function track(name, params = {}, once = false) {
  if (once && fired.has(name)) return; fired.add(name);
  const data = { ...params, ...utm };
  (window.dataLayer = window.dataLayer || []).push({ event: name, ...data });
  if (typeof window.fbq === 'function') window.fbq(['ViewContent', 'Lead'].includes(name) ? 'track' : 'trackCustom', name, data);
  if (typeof window.gtag === 'function') window.gtag('event', name, data);
  if (DEBUG) {
    const t = new Date().toLocaleTimeString('uk-UA');
    const row = document.createElement('div');
    row.textContent = `${t} · ${name} ${JSON.stringify(params)}`;
    $('debug').appendChild(row);
  }
}
if (DEBUG) {
  $('debug').classList.remove('hidden'); $('debug').removeAttribute('aria-hidden');
  const h = document.createElement('div'); h.innerHTML = '<b>DEBUG</b> · мітки: ';
  h.append(Object.keys(utm).length ? JSON.stringify(utm) : 'немає'); $('debug').appendChild(h);
}

// ---------- Телефон Украины → +380XXXXXXXXX (то же правило, что на сервере) ----------
function normTel(v) {
  // Номера из контактов iOS/Android приходят с невидимыми знаками направления текста и длинными тире — убираем.
  v = String(v || '').replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069\u00a0]/g, ' ').replace(/[\u2010-\u2015\u2212]/g, '-');
  if (/[^\d\s()+\-.]/.test(v)) return null;
  let d = v.replace(/\D/g, '');
  if (d.length === 9) d = '380' + d;
  else if (d.length === 10 && d[0] === '0') d = '38' + d;
  else if (d.length === 11 && d.startsWith('80')) d = '3' + d;
  if (!/^380[1-9]\d{8}$/.test(d) || /^(\d)\1{6}$/.test(d.slice(5))) return null;
  return '+' + d;
}

// ---------- Запрос к серверу с таймаутом: кнопка никогда не зависает ----------
async function send(body, ms) {
  const ctl = new AbortController(), timer = setTimeout(() => ctl.abort(), ms);
  try {
    const r = await fetch(EXEC, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body), signal: ctl.signal });
    return await r.json();
  } finally { clearTimeout(timer); }
}
const rid = n => Array.from(crypto.getRandomValues(new Uint8Array(n)), b => 'abcdefghijkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789'[b % 56]).join('');

// ---------- Квиз ----------
let T, R, step = 0, answers = [];
function show() {
  $('bar').style.width = (step / 4 * 100) + '%';
  if (step < 4) {
    const q = T.quiz.pytannya[step];
    $('qTitle').textContent = q.title;
    $('qOpts').innerHTML = '';
    q.options.forEach((o, i) => {
      const b = document.createElement('button');
      b.type = 'button'; b.textContent = o.label; if (answers[step] === i) b.classList.add('selected');
      b.onclick = () => { answers[step] = i; step++; show(); };
      $('qOpts').appendChild(b);
    });
    return;
  }
  const r = calc(answers);
  $('quiz').classList.add('hidden'); $('result').classList.remove('hidden');
  $('resKwh').textContent = r.yemnist_tekst; $('resClass').textContent = r.klas; $('resPrice').textContent = r.tsina_tekst;
  track('QuizComplete', { answers: answers.join(''), kwh: r.yemnist_kvtg, value_from: r.tsina_vid_grn });
}
function calc(a) {
  const q = T.quiz.pytannya, id = (n) => q[n].options[a[n]].id;
  const raw = R.navantazhennya_vt[id(1)] * R.godyny[id(2)] * R.koef_zhytla[id(0)] / 1000 / R.dod;
  const s = R.systemy.find(x => x.yemnist_kvtg >= raw);
  if (s) return s;
  // Больше самой большой системы — не занижаем, показываем индивидуальный расчёт (то же правило на сервере).
  const k = Math.ceil(raw);
  return { yemnist_kvtg: k, yemnist_tekst: `~${k} кВт·год`, klas: 'Індивідуальна система (кілька модулів АКБ)',
    tsina_vid_grn: 350000, tsina_tekst: 'від 350 000 грн — точно після виїзду інженера' };
}

$('startBtn').onclick = () => {
  if (!T) return;
  $('hero').classList.add('hidden'); $('quiz').classList.remove('hidden');
  track('QuizStart', {}, true); show();
};
$('back').onclick = () => {
  if (step === 0) { $('quiz').classList.add('hidden'); $('hero').classList.remove('hidden'); return; }
  step--; show();
};

// ---------- Сценарий Б: в Telegram с расчётом и метками ----------
let tgBusy = false;
$('tgBtn').onclick = async e => {
  e.preventDefault(); if (tgBusy) return; tgBusy = true;
  const sid = rid(10), link = `https://t.me/${BOT}?start=${sid}_${answers.join('')}`;
  const tgText = $('tgBtn').textContent;
  $('tgBtn').classList.add('loading'); $('tgBtn').textContent = 'Готуємо кошторис…';
  // В бот уходим только когда сервер подтвердил сессию с метками — иначе источник лида потеряется.
  let saved = false;
  for (let i = 0; i < 2 && !saved; i++) {
    try { saved = !!(await send({ type: 'session', sid, answers, utm }, 8000)).ok; } catch (err) {}
  }
  $('tgBtn').classList.remove('loading'); $('tgBtn').textContent = tgText; tgBusy = false;
  if (!saved) {
    const m = $('sendMsg'); m.className = 'status-msg err';
    m.textContent = 'Не вдалося підготувати кошторис у Telegram. Спробуйте ще раз або залиште номер нижче.';
    return;
  }
  track('GoToTelegram', { sid });
  location.href = link;
};

// ---------- Сценарий А: заявка на сайте ----------
// ID заявки живёт в sessionStorage и привязан к номеру: повтор после обрыва или обновления страницы не задвоит лид,
// а исправленный номер получит новый ID.
let lead = {}; try { lead = JSON.parse(sessionStorage.getItem('sd_lead') || '{}'); } catch (e) {}
let sending = false;
const LEAD_DONE = () => { try { return JSON.parse(sessionStorage.getItem('sd_lead_done') || '[]'); } catch (e) { return []; } };
$('leadForm').addEventListener('submit', async e => {
  e.preventDefault(); if (sending) return;
  const msg = $('sendMsg'), say = (t, ok) => { msg.textContent = t; msg.className = 'status-msg ' + (ok ? 'ok' : 'err'); };
  const name = $('name').value.trim(), phone = normTel($('phone').value);
  if (name.length < 2) return say("Вкажіть, будь ласка, ім'я.", false);
  if (!phone) return say(T.forma.pomylkaNomera, false);
  if (!lead.id || lead.tel !== phone) lead = { id: 'W-' + rid(12), tel: phone };
  try { sessionStorage.setItem('sd_lead', JSON.stringify(lead)); } catch (e) {}
  sending = true; const leadId = lead.id;
  const btn = $('sendBtn'); btn.disabled = true; btn.classList.add('loading'); say(T.forma.nadsylayu, true);
  try {
    const r = await send({ type: 'lead', leadId, name, phone, contact: $('contact').value, answers, utm }, 15000);
    if (!r.ok) {
      if (r.kod === 'inshyi') lead = {};                            // ID занят другим номером — следующий раз новый
      say(r.kod === 'zanyato' ? 'Сервер зайнятий, спробуйте ще раз за хвилину.' : 'Перевірте імʼя та номер і спробуйте ще раз.', false);
      throw new Error('rejected');
    }
    const done = LEAD_DONE();
    if (r.kod !== 'zvernennya' && !done.includes(leadId)) {         // Lead — один раз на клиента: повторное обращение за 24 часа не считаем
      track('Lead', { lead_id: leadId, channel: 'web', value_from: calc(answers).tsina_vid_grn, currency: 'UAH' });
      try { sessionStorage.setItem('sd_lead_done', JSON.stringify(done.concat(leadId))); } catch (e) {}
    }
    const kanal = $('contact').value;
    say(kanal === 'call' ? T.forma.gotovo : `Готово! Інженер напише вам у ${kanal === 'viber' ? 'Viber' : 'Telegram'} протягом 15 хвилин у робочий час.`, true);
    $('leadForm').querySelectorAll('input,select,button').forEach(x => x.disabled = true);
    lead = {}; try { sessionStorage.removeItem('sd_lead'); } catch (e) {}
    btn.classList.remove('loading'); return;
  } catch (err) {
    if (err.message !== 'rejected') say(err.name === 'AbortError' ? 'Сервер відповідає повільно. Спробуйте ще раз — повторна заявка з тим самим номером не задвоїться.' : T.forma.pomylkaMerezhi, false);
  }
  btn.disabled = false; btn.classList.remove('loading'); sending = false;
});
$('phone').addEventListener('input', () => { if ($('sendMsg').classList.contains('err')) $('sendMsg').textContent = ''; });

// ---------- Старт ----------
// Тексты и таблица расчёта лежат в data.js — страница не ждёт лишних запросов.
if (window.SD_DATA) { T = window.SD_DATA.t; R = window.SD_DATA.r; track('ViewContent', { page: 'svitlodim' }, true); }
else { $('startBtn').textContent = 'Оновіть сторінку'; }
