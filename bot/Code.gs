/**
 * Задача 2. Телеграм-бот @iloyou…bot пишет присланные email в лист «Задача 2».
 * Google Apps Script, привязанный к той же таблице, где лежит «Задание №1».
 *
 * Свойства скрипта (Настройки проекта → Свойства скрипта):
 *   TOKEN       — токен бота от @BotFather
 *   WEBAPP_URL  — адрес веб-приложения после развёртывания (…/exec)
 */

const SHEET_NAME = 'Задача 2';
const HEADERS = ['Дата и время', 'Email', 'Username', 'Имя', 'Chat ID'];
const EMAIL_RE = /[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}/g;

function prop_(key) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  if (!v) throw new Error('Не задано свойство скрипта ' + key);
  return v;
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function send_(chatId, text) {
  UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('TOKEN') + '/sendMessage', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ chat_id: chatId, text: text }),
    muteHttpExceptions: true
  });
}

// Телеграм может прислать одно и то же обновление повторно, поэтому запоминаем update_id
function seen_(updateId) {
  const cache = CacheService.getScriptCache();
  const key = 'u' + updateId;
  if (cache.get(key)) return true;
  cache.put(key, '1', 21600);
  return false;
}

function handleUpdate_(update) {
  const msg = update.message || update.edited_message;
  if (!msg || !msg.chat) return;
  const chatId = msg.chat.id;
  const text = (msg.text || msg.caption || '').trim();

  if (text === '/start') {
    send_(chatId, 'Привет! Пришлите email, и я сохраню его в таблицу.');
    return;
  }

  const emails = Array.from(new Set((text.match(EMAIL_RE) || []).map(e => e.toLowerCase())));
  if (!emails.length) {
    send_(chatId, 'Не вижу email в сообщении. Пришлите адрес вида name@example.com');
    return;
  }

  const sh = sheet_();
  const from = msg.from || {};
  const name = [from.first_name, from.last_name].filter(Boolean).join(' ');
  const when = new Date((msg.date || Date.now() / 1000) * 1000);
  emails.forEach(email => {
    sh.appendRow([when, email, from.username ? '@' + from.username : '', name, chatId]);
  });
  send_(chatId, (emails.length === 1 ? 'Сохранил в таблицу: ' : 'Сохранил в таблицу адреса: ') + emails.join(', '));
}

// Сюда Телеграм шлёт обновления (вебхук).
// Ничего не возвращаем: ответ через ContentService Google отдаёт редиректом 302,
// Телеграм считает это ошибкой и бесконечно повторяет апдейт. Пустой ответ приходит как 200.
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const update = JSON.parse(e.postData.contents);
    if (update.update_id && seen_(update.update_id)) return;
    handleUpdate_(update);
  } catch (err) {
    console.error(err);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('Бот работает');
}

/** Запустить один раз после развёртывания веб-приложения */
function setWebhook() {
  const url = 'https://api.telegram.org/bot' + prop_('TOKEN') + '/setWebhook?drop_pending_updates=true&url=' +
    encodeURIComponent(prop_('WEBAPP_URL'));
  console.log(UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText());
  sheet_();
}

/**
 * Запустить один раз: заполнит лист «Задание №1», создаст «Задача 2»
 * и откроет таблицу для всех по ссылке (только просмотр).
 * Ссылки впиши в PAGE_URL и CODE_URL перед запуском или поправь потом в таблице.
 */
function setupSheets() {
  const PAGE_URL = 'https://kmerchalovdigital-crypto.github.io/novaskill-dashboard/';
  const CODE_URL = 'https://github.com/kmerchalovdigital-crypto/novaskill-dashboard';
  let BOT_URL = 'https://t.me/ВСТАВИТЬ_ИМЯ_БОТА';
  try {
    const me = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('TOKEN') + '/getMe').getContentText());
    if (me.ok) BOT_URL = 'https://t.me/' + me.result.username;
  } catch (err) { console.warn('Имя бота не получено: ' + err); }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let t1 = ss.getSheetByName('Задание №1');
  if (!t1) {
    t1 = ss.getSheets()[0];
    t1.setName('Задание №1');
  }
  t1.clear();
  const rows = [
    ['Пункт', 'Ответ'],
    ['Ссылка на страницу', PAGE_URL],
    ['Исходный код', CODE_URL],
    ['Вывод', 'Переходить на свой отдел, но поэтапно и не полностью. Людей у подрядчика хватает (9,2 в смене при потребности в 7 выходов в сутки), а заявки теряются из-за графика: 64% контактов приходит с 18:30 до 22:30, медиана первого ответа 8 ч 40 мин, за 15 минут отвечают только 6%. Нужен свой отдел из 12 человек (10 по графику 5/2 и 20% резерва), где из 7 выходов в сутки 5 вечерних, а горячие заявки получают ответ за 15 минут. Подрядчика оставить на 2 дня пиков запуска. Начинать с горячих заявок: они оплачиваются в 43% случаев против 7% у тёплых.'],
    ['Время работы', 'ВПИСАТЬ'],
    ['AI-инструменты', 'Claude Code (Claude Opus): расчёты, вёрстка, интерактивы, проверка на 360 px в браузере через Playwright; отдельный агент Claude проверял страницу на соответствие ТЗ и пересчитывал цифры. Google Apps Script для бота.'],
    ['Следующий шаг', 'Сценарий «день запуска» в слайдере, распределение потока по часам суток, привязка блока штата к выбранному месяцу.'],
    ['Чат-бот (задача 2)', BOT_URL]
  ];
  t1.getRange(1, 1, rows.length, 2).setValues(rows).setWrap(true).setVerticalAlignment('top');
  t1.getRange(1, 1, 1, 2).setFontWeight('bold');
  t1.setColumnWidth(1, 200);
  t1.setColumnWidth(2, 700);

  sheet_();

  DriveApp.getFileById(ss.getId()).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  console.log('Готово. Ссылка на таблицу: ' + ss.getUrl());
}

/** Проверка: что Телеграм думает про вебхук */
function webhookInfo() {
  console.log(UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('TOKEN') + '/getWebhookInfo').getContentText());
}
