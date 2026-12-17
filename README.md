# СвітлоДім · квіз-лендинг → мини-CRM + Telegram-бот

Тестовое задание Junior Tech Specialist («страницы и боты»).

- `index.html`, `style.css`, `app.js`, `data.js` — лендинг на GitHub Pages (квиз 4 шага, расчёт, форма, кнопка в Telegram, модуль событий, `?debug=1`).
- `teksty.json`, `raschet.json` — тексты и таблица расчёта (из них собран `data.js`).
- `apps-script/Code.gs` — копия Google Apps Script: приём заявок с сайта, вебхук бота, CRM в Google Таблице, уведомления продажам.

Секретов в репозитории нет: `BOT_TOKEN`, `TG_SECRET`, `ADMIN_CHAT_ID` хранятся только в «Властивості сценарію» Google Apps Script. Адрес `/exec` публичный по природе — это адрес приёма формы.
