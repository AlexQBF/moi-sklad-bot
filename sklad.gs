/**
 * Склад-бот Vektor Sigma: отвечает в Telegram на вопросы по данным МоегоСклада.
 * Только чтение: в МойСклад уходят одни GET-запросы (см. msFetch_), изменить там бот ничего не может.
 *
 * Telegram → воркер Cloudflare (пересыльщик) → этот скрипт → OpenAI + МойСклад.
 *
 * Обратная связь (/feedback, /dev, /askfeedback, /feedbacks) — по единому порядку ботов Vektor Sigma:
 * листы «Отзывы» и «Пользователи» в этой же таблице.
 *
 * Свойства скрипта: MS_TOKEN, OPENAI_KEY, BOT_TOKEN, RELAY_SECRET, WORKER_URL.
 */

var VERSION = '1.5 · 12';
var MS = 'https://api.moysklad.ru/api/remap/1.2/';
var TZ = 'Asia/Yerevan';
var MS_TZ = 'Europe/Moscow';
var STOCK_TTL = 600;          // сколько секунд помнить выгрузку товаров
var MAX_STEPS = 12;           // сколько раз подряд ИИ может сходить в МойСклад за один вопрос
var TOOL_LIMIT = 24000;       // знаков из одного ответа МоегоСклада, которые увидит ИИ
var TIME_LIMIT = 270000;      // мс на один вопрос (у Google потолок 6 минут)
// Предохранители расхода на один вопрос. Сработал любой — ИИ обязан ответить по тому, что уже собрал.
var MAX_CALLS = 30;           // всего обращений к инструментам за вопрос
var MAX_CALLS_STEP = 8;       // обращений к инструментам за один шаг
var CHAR_BUDGET = 400000;     // знаков данных из МоегоСклада, которые ИИ увидит за вопрос
var TOKEN_BUDGET = 800000;    // входных токенов на вопрос (каждый шаг ИИ перечитывает накопленное)
var MAX_OUTPUT_TOKENS = 16000;// потолок ответа и рассуждений ИИ за один шаг
var USAGE = { inp: 0, cached: 0, out: 0, calls: 0, chars: 0 }; // расход текущего вопроса
var EXTRA = [];              // сообщения, которые скрипт отправит сам после ответа ИИ (длинные списки)
var MODELS = [];             // модели, которые на этом вопросе реально ответили из OpenAI: идут в столбец «Модель» «Журнала»
var NOTES = [];              // расхождения в данных МоегоСклада, замеченные за вопрос: идут в «Журнал» и разработчику
var PRICE_CHECK_MAX = 12;    // у скольких товаров без цены за один запрос перечитывать карточку
var OWN_BRANDS = 'Deus, Хулиган, Spectrum, Kraken, Satyr, Original Virginia, Morpheus';

var SETTINGS = [
  ['Чаты бота', '', 'Личные номера людей (и, если нужно, номера чатов) через запятую. Человеку из списка бот отвечает в личке и в любом чате; чату из списка — всем его участникам. Номер показывает /sklad_id'],
  ['Личка для участников чатов', 'да', 'да — участник разрешённого рабочего чата может писать боту и в личку'],
  ['Модель ИИ', 'gpt-6.2-sol', 'Модель OpenAI, которая читает вопрос и ходит в МойСклад'],
  ['Скрывать себестоимость и прибыль', 'нет', 'нет — бот видит и называет закупочные цены, себестоимость, прибыль и маржу; да — эти данные от него скрыты'],
  ['Доп. инструкция', '', 'Свои правила для бота обычным языком (необязательно)'],
  ['Разработчик (ID в Telegram)', '', 'Кому бот пересылает отзывы. Заполняется само: разработчик пишет боту в личку /dev'],
  ['Дневной лимит токенов', '10000000', 'Сколько токенов ИИ бот может потратить за сутки на все вопросы. Исчерпан — бот до завтра отвечает, что лимит закончился. 0 — без лимита'],
  ['Цена за 1 млн токенов, вход / выход ($)', '2 / 10', 'Нужна только для оценки стоимости в «Журнале» и в /sklad_status. Поменяйте, если сменили модель']
];
var LOG_HEADER = ['Когда', 'Чат', 'Кто', 'Вопрос', 'Куда ходил', 'Секунд', 'Ответ', 'Токены: вход / выход', '≈ $', 'Модель'];
var FB_HEADER = ['Когда (Ереван)', 'Кто', 'Username', 'ID', 'Чат', 'Отзыв', 'Версия бота', 'Дошло разработчику', 'Статус (для разработчика)'];
var USERS_HEADER = ['ID', 'Имя', 'Username', 'Личка', 'Первый раз', 'Последний раз'];

/* ───────────────────────── Меню и настройка ───────────────────────── */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Склад-бот')
    .addItem('Настроить (листы, проверка)', 'nastroit')
    .addItem('Подключить к Telegram', 'podkluchitBota')
    .addItem('Проверить всю цепочку', 'proverit')
    .addToUi();
}

function nastroit() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var st = ss.getSheetByName('Настройки') || ss.insertSheet('Настройки');
  if (st.getLastRow() === 0) {
    st.appendRow(['Параметр', 'Значение', 'Пояснение']);
    st.getRange(1, 1, 1, 3).setFontWeight('bold');
    st.setColumnWidth(1, 260); st.setColumnWidth(2, 260); st.setColumnWidth(3, 620);
  }
  var have = {};
  st.getDataRange().getValues().forEach(function (r) { have[String(r[0]).trim()] = true; });
  SETTINGS.forEach(function (r) { if (!have[r[0]]) st.appendRow(r); });
  // Старая настройка заменена на «Скрывать себестоимость и прибыль».
  var vals = st.getDataRange().getValues();
  for (var i = vals.length - 1; i >= 1; i--) if (String(vals[i][0]).trim() === 'Показывать себестоимость и прибыль') st.deleteRow(i + 1);

  var lg = ss.getSheetByName('Журнал') || ss.insertSheet('Журнал');
  if (lg.getLastRow() === 0) {
    lg.appendRow(LOG_HEADER);
    lg.getRange(1, 1, 1, LOG_HEADER.length).setFontWeight('bold');
    lg.setFrozenRows(1);
  }
  lg.getRange(1, 1, 1, LOG_HEADER.length).setValues([LOG_HEADER]).setFontWeight('bold'); // новые столбцы: токены, стоимость, модель
  fbSheet_(); usersSheet_();

  var lines = ['Склад-бот ' + VERSION];
  ['MS_TOKEN', 'OPENAI_KEY', 'BOT_TOKEN', 'RELAY_SECRET', 'WORKER_URL'].forEach(function (k) {
    lines.push((prop_(k) ? '✅ ' : '❌ нет свойства ') + k);
  });
  if (prop_('MS_TOKEN')) {
    try {
      var stores = msGet_('entity/store', { limit: 100 }).rows || [];
      lines.push('✅ МойСклад отвечает, складов: ' + stores.length + ' (' + stores.map(function (s) { return s.name; }).join(', ') + ')');
    } catch (e) { lines.push('❌ МойСклад: ' + e.message); }
  }
  say_(lines.join('\n'));
}

function podkluchitBota() {
  var me = tg_('getMe', {});
  if (!me.ok) return say_('Telegram не принял BOT_TOKEN: ' + me.description);
  PropertiesService.getScriptProperties().setProperty('BOT_NAME', me.result.username);
  PropertiesService.getScriptProperties().setProperty('BOT_TITLE', me.result.first_name || '');
  var url = String(prop_('WORKER_URL')).replace(/\/+$/, '') + '/webhook';
  var r = tg_('setWebhook', { url: url, secret_token: prop_('RELAY_SECRET'), allowed_updates: ['message'] });
  tg_('setMyCommands', { commands: [
    { command: 'sklad', description: 'Вопрос по МоемуСкладу: /sklad сколько Deus малины' },
    { command: 'sklad_status', description: 'Склад-бот: версия и проверка связи' },
    { command: 'sklad_id', description: 'Склад-бот: номер этого чата' },
    { command: 'feedback', description: 'Пожелание или замечание разработчику' }
  ] });
  say_(r.ok ? 'Готово: бот @' + me.result.username + ' подключён к ' + url : 'Не получилось: ' + r.description);
}

/** Проверяет всю цепочку Telegram → воркер → этот скрипт и говорит, где обрыв. */
function proverit() {
  var L = ['Склад-бот ' + VERSION, ''];
  var missing = ['MS_TOKEN', 'OPENAI_KEY', 'BOT_TOKEN', 'RELAY_SECRET', 'WORKER_URL'].filter(function (k) { return !prop_(k); });
  if (missing.length) L.push('❌ Нет свойств скрипта: ' + missing.join(', '));
  if (!/^[A-Za-z0-9_-]{1,256}$/.test(prop_('RELAY_SECRET'))) L.push('❌ RELAY_SECRET: можно только латинские буквы, цифры, _ и - (без пробелов)');
  var worker = String(prop_('WORKER_URL')).trim().replace(/\/+$/, '');
  if (worker && !/^https:\/\//.test(worker)) L.push('❌ WORKER_URL должен начинаться с https://');

  var me = tg_('getMe', {});
  L.push(me.ok ? '✅ 1. Telegram принимает BOT_TOKEN: @' + me.result.username : '❌ 1. Telegram не принимает BOT_TOKEN: ' + me.description);

  if (me.ok) {
    var wi = tg_('getWebhookInfo', {}), w = wi.result || {};
    if (!w.url) L.push('❌ 2. Бот не подключён к воркеру → запусти функцию podkluchitBota');
    else if (w.url !== worker + '/webhook') L.push('❌ 2. Бот смотрит на другой адрес: ' + w.url + '\n   а в WORKER_URL: ' + worker + ' → исправь WORKER_URL и запусти podkluchitBota');
    else L.push('✅ 2. Telegram шлёт сообщения на воркер');
    if (w.pending_update_count) L.push('   в очереди сообщений: ' + w.pending_update_count);
    if (w.last_error_message) L.push('   последняя ошибка Telegram (' + Utilities.formatDate(new Date(w.last_error_date * 1000), TZ, 'dd.MM HH:mm') + '): ' + w.last_error_message);
  }

  if (worker) {
    try {
      var g = UrlFetchApp.fetch(worker, { muteHttpExceptions: true });
      var gt = g.getContentText().slice(0, 120);
      L.push(g.getResponseCode() === 200 && gt.indexOf('пересыльщик') >= 0 ? '✅ 3. Воркер на месте: ' + gt
        : '❌ 3. По адресу WORKER_URL не наш воркер (код ' + g.getResponseCode() + '): ' + gt.replace(/\s+/g, ' '));
      var c = UrlFetchApp.fetch(worker + '/check', { method: 'post', muteHttpExceptions: true, payload: '{}', contentType: 'application/json',
        headers: { 'X-Telegram-Bot-Api-Secret-Token': prop_('RELAY_SECRET') } });
      var code = c.getResponseCode(), body = c.getContentText();
      if (code === 403) L.push('❌ 4. RELAY_SECRET в Cloudflare не задан или не совпадает со свойством скрипта');
      else if (code !== 200 || body.charAt(0) !== '{') L.push('❌ 4. Воркер старой версии или не выложен (код ' + code + ') → выложи worker.js 1.0 · 2');
      else {
        var j = JSON.parse(body);
        L.push('✅ 4. Секрет в Cloudflare совпадает');
        if (!j.script_url) L.push('❌ 5. В Cloudflare не задан SCRIPT_URL');
        else {
          if (!j.ends_exec) L.push('❌ 5. SCRIPT_URL должен заканчиваться на /exec (это адрес веб-приложения из «Управление развертываниями»)');
          var gtxt = (j.get && j.get.text) || (j.get && j.get.error) || '';
          var ver = (gtxt.match(/версия (.+)$/) || [])[1];
          if (gtxt.indexOf('Склад-бот Vektor Sigma') < 0) L.push('❌ 5. Воркер не может открыть веб-приложение (код ' + (j.get && j.get.status) + '). Чаще всего: при развертывании доступ не «Все» или адрес в SCRIPT_URL не тот.');
          else if (ver && ver.trim() !== VERSION) L.push('⚠️ 5. Развёрнута старая версия скрипта (' + ver.trim() + ', а код ' + VERSION + ') → Управление развертываниями → карандаш → Новая версия');
          else L.push('✅ 5. Воркер видит веб-приложение скрипта');
          var ptxt = (j.post && j.post.text) || (j.post && j.post.error) || '';
          if (ptxt.trim() === 'ok') L.push('✅ 6. Скрипт принимает сообщения от воркера');
          else if (ptxt.indexOf('forbidden') >= 0) L.push('❌ 6. Скрипт не принял секрет: SCRIPT_URL ведёт на другой скрипт или развёрнута старая версия');
          else L.push('❌ 6. Скрипт не принял сообщение (код ' + (j.post && j.post.status) + '): ' + ptxt.replace(/\s+/g, ' ').slice(0, 150));
        }
      }
    } catch (e) { L.push('❌ 3. Воркер не открывается: ' + e.message); }
  }
  var bad = L.filter(function (x) { return x.indexOf('❌') === 0 || x.indexOf('⚠️') === 0; }).length;
  L.push('', bad ? 'Чини первый пункт с ❌ и запускай проверку снова.' : 'Всё на месте. Напиши боту /sklad_status.');
  say_(L.join('\n'));
}

function say_(text) {
  Logger.log(text);
  try { SpreadsheetApp.getUi().alert(text); } catch (e) { /* запуск не из таблицы */ }
}

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }

function config_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var st = ss.getSheetByName('Настройки');
  var m = {};
  if (st) st.getDataRange().getValues().forEach(function (r) { m[String(r[0]).trim()] = String(r[1] === null ? '' : r[1]).trim(); });
  var yes = function (v) { return /^(да|yes|true|1)$/i.test(v || ''); };
  return {
    chats: (m['Чаты бота'] || '').split(/[,;\s]+/).filter(String),
    dmForMembers: yes(m['Личка для участников чатов'] === undefined ? 'да' : m['Личка для участников чатов']),
    model: m['Модель ИИ'] || 'gpt-6.2-sol',
    showProfit: !yes(m['Скрывать себестоимость и прибыль']),
    extra: m['Доп. инструкция'] || '',
    dev: (m['Разработчик (ID в Telegram)'] || '').replace(/\D/g, ''),
    dayLimit: m['Дневной лимит токенов'] === undefined || m['Дневной лимит токенов'] === '' ? 10000000 : (parseInt(String(m['Дневной лимит токенов']).replace(/\D/g, ''), 10) || 0),
    price: (function (v) { var n = String(v || '2 / 10').replace(/,/g, '.').match(/[\d.]+/g) || []; return [parseFloat(n[0]) || 2, parseFloat(n[1]) || 10]; })(m['Цена за 1 млн токенов, вход / выход ($)'])
  };
}

/* ───────────────────────── Вход ───────────────────────── */

function doGet() {
  return ContentService.createTextOutput('Склад-бот Vektor Sigma, версия ' + VERSION);
}

function doPost(e) {
  var out = ContentService.createTextOutput('ok');
  try {
    var secret = prop_('RELAY_SECRET');
    if (!secret || !e || !e.parameter || e.parameter.key !== secret) return ContentService.createTextOutput('forbidden');
    var update = JSON.parse(e.postData.contents);
    var cache = CacheService.getScriptCache();
    var seen = 'u:' + update.update_id;
    if (cache.get(seen)) return out;
    cache.put(seen, '1', 21600);
    handleUpdate_(update);
  } catch (err) {
    Logger.log('doPost: ' + (err && err.stack || err));
  }
  return out;
}

function handleUpdate_(update) {
  var msg = update.message;
  if (!msg || !msg.from || msg.from.is_bot) return;
  var text = String(msg.text || msg.caption || '').trim();
  var isPrivate = msg.chat.type === 'private';
  var bot = prop_('BOT_NAME');
  var cache = CacheService.getScriptCache();
  var replyToBot = !!(msg.reply_to_message && msg.reply_to_message.from && bot &&
    String(msg.reply_to_message.from.username || '').toLowerCase() === bot.toLowerCase());

  // Обратная связь: ответ на просьбу написать отзыв, а в личке — и следующее сообщение (10 минут).
  var fbWaitKey = 'fbw:' + msg.chat.id + ':' + msg.from.id;
  var fbReply = replyToBot && String(msg.reply_to_message.text || '').indexOf(FB_ASK_MARK) === 0;
  var fbWaiting = isPrivate && !!cache.get(fbWaitKey);
  if (!text && !fbReply && !fbWaiting) return; // картинка или файл без подписи нужны только как отзыв

  var cfg = config_();
  var mention = bot ? new RegExp('@' + bot + '\\b', 'ig') : null;
  var cmd = (text.match(/^\/([a-z_]+)(@\w+)?/i) || [])[0] || '';
  var cmdName = cmd.replace(/^\//, '').replace(/@.*$/, '').toLowerCase();
  if (cmd && /@/.test(cmd) && bot && cmd.toLowerCase().indexOf('@' + bot.toLowerCase()) < 0) return; // команда другому боту
  var mentioned = !!(mention && mention.test(text));
  var ourCmd = ['sklad', 'sklad_status', 'sklad_id', 'start', 'help'].indexOf(cmdName) >= 0;
  var fbCmd = ['feedback', 'askfeedback', 'feedbacks', 'dev'].indexOf(cmdName) >= 0;
  var addressed = !!cmd && /@/.test(cmd); // команда с именем этого бота: /feedback@бот

  // В группе бот молчит, пока к нему не обратились. Команды обратной связи в группе — только с именем бота:
  // в общем чате несколько ботов с одинаковой командой /feedback.
  if (!isPrivate && !mentioned && !replyToBot && !(ourCmd && cmdName.indexOf('sklad') === 0) && !(fbCmd && addressed)) return;

  // Другая команда после «/feedback» без текста снимает ожидание отзыва.
  if (cmd && cmdName !== 'feedback' && fbWaiting) { cache.remove(fbWaitKey); fbWaiting = false; }

  if (cmdName === 'dev') return devCommand_(msg, cfg, isPrivate);

  if (cmdName === 'sklad_id') {
    return send_(msg, 'Номер этого чата: <code>' + msg.chat.id + '</code>' +
      (isPrivate ? '' : '\nВаш личный номер: <code>' + msg.from.id + '</code>'));
  }

  var isDev = !!cfg.dev && String(msg.from.id) === cfg.dev;
  if (!isDev && !allowed_(msg, cfg)) {
    var k = 'deny:' + msg.chat.id;
    if (!cache.get(k)) {
      cache.put(k, '1', 43200);
      send_(msg, 'Доступа к боту нет. ' + (isPrivate ? 'Ваш номер: <code>' + msg.from.id + '</code>' : 'Номер чата: <code>' + msg.chat.id + '</code>, ваш личный номер: <code>' + msg.from.id + '</code>') + ' — владелец бота добавляет номер в настройку «Чаты бота».');
    }
    return;
  }
  noteUser_(msg, isPrivate);

  var question = text.replace(/^\/[a-z_]+(@\w+)?/i, '');
  if (mention) question = question.replace(mention, '');
  question = question.trim();

  if (cmdName === 'askfeedback' || cmdName === 'feedbacks') {
    if (!isDev) return send_(msg, 'Эта команда — для разработчика бота.');
    return cmdName === 'askfeedback' ? askFeedback_(msg, cfg, question) : lastFeedbacks_(msg);
  }

  // Отзыв — не вопрос боту: ИИ и МойСклад на него не запускаются.
  var fbWord = cmd ? null : question.match(/^(отзыв|фидбек|пожелание|обратная связь)\s*:\s*/i);
  if (cmdName === 'feedback') return feedbackFlow_(msg, cfg, question, isPrivate);
  if (fbWord) return feedbackFlow_(msg, cfg, question.slice(fbWord[0].length).trim(), isPrivate);
  if (!cmd && (fbReply || fbWaiting)) return feedbackFlow_(msg, cfg, question, isPrivate);
  if (!text) return;

  if (cmdName === 'sklad_status') return send_(msg, status_(cfg));

  if (cmdName === 'start' || cmdName === 'help' || !question) {
    if (!isPrivate && !question && msg.reply_to_message && !replyToBot) {
      question = 'Посмотри сообщение и ответь по нему.';
    } else {
      return send_(msg, help_(isPrivate, bot));
    }
  }
  if (question.length > 3000) question = question.slice(0, 3000);

  // Ответ на чужое сообщение с упоминанием бота — то сообщение идёт как контекст.
  var quoted = '';
  if (msg.reply_to_message && !replyToBot) {
    quoted = String(msg.reply_to_message.text || msg.reply_to_message.caption || '').slice(0, 3000);
  }

  if (cfg.dayLimit && dayUsage_().tok >= cfg.dayLimit) {
    return send_(msg, 'Дневной лимит бота исчерпан (' + fmtNum_(cfg.dayLimit) + ' токенов). Завтра снова отвечу. Лимит меняется в настройке «Дневной лимит токенов».');
  }
  EXTRA = [];
  NOTES = [];
  MODELS = [];
  USAGE = { inp: 0, cached: 0, out: 0, calls: 0, chars: 0 };
  var started = Date.now();
  var who = [msg.from.first_name, msg.from.last_name].filter(Boolean).join(' ') || msg.from.username || String(msg.from.id);
  var wait = tg_('sendMessage', { chat_id: msg.chat.id, text: '⏳ Смотрю в МойСклад…', reply_to_message_id: msg.message_id, allow_sending_without_reply: true });
  var waitId = wait.ok ? wait.result.message_id : null;

  var hKey = 'h:' + msg.chat.id + ':' + msg.from.id;
  var history = [];
  try { history = JSON.parse(CacheService.getScriptCache().get(hKey) || '[]'); } catch (e) { history = []; }

  var used = [], answer;
  try {
    var userText = quoted ? 'Сообщение, на которое отвечают:\n«' + quoted + '»\n\nВопрос: ' + question : question;
    answer = ask_(userText, history, cfg, who, used, started);
    history.push({ role: 'user', content: userText.slice(0, 1500) });
    history.push({ role: 'assistant', content: String(answer).slice(0, 2500) });
    CacheService.getScriptCache().put(hKey, JSON.stringify(history.slice(-8)), 1800);
  } catch (err) {
    Logger.log(err && err.stack || err);
    answer = '⚠️ Не получилось ответить: ' + esc_(String(err && err.message || err).slice(0, 400));
  }

  deliver_(msg, waitId, answer);
  EXTRA.forEach(function (text) {
    chunks_(text, 3800).forEach(function (p) { tg_('sendMessage', { chat_id: msg.chat.id, text: p, disable_web_page_preview: true }); });
  });
  if (NOTES.length) {
    used = used.concat(NOTES);
    // Разработчику — сразу, но не чаще раза в полчаса: это улика, по которой видно, на чьей стороне сбой.
    var noteCache = CacheService.getScriptCache();
    if (cfg.dev && !noteCache.get('note_dm')) {
      noteCache.put('note_dm', '1', 1800);
      tg_('sendMessage', { chat_id: cfg.dev, disable_web_page_preview: true,
        text: ('⚠️ ' + botTitle_() + ': данные МоегоСклада разошлись, бот исправил ответ сам.\nВопрос (' + who + '): ' + question.slice(0, 200) + '\n\n' + NOTES.join('\n')).slice(0, 3900) });
    }
  }
  var usd = costUsd_(cfg);
  var before = dayUsage_().tok;
  dayAdd_(USAGE.inp + USAGE.out, usd);
  var after = before + USAGE.inp + USAGE.out;
  if (cfg.dev && cfg.dayLimit && before < cfg.dayLimit * 0.7 && after >= cfg.dayLimit * 0.7) { // один раз в день
    tg_('sendMessage', { chat_id: cfg.dev, text: '⚠️ ' + botTitle_() + ': израсходовано 70 % дневного лимита токенов (' + fmtNum_(after) + ' из ' + fmtNum_(cfg.dayLimit) + ', ≈ $' + dayUsage_().usd.toFixed(2) + '). Когда лимит закончится, бот до завтра перестанет отвечать на вопросы. Лимит — в настройке «Дневной лимит токенов».' });
  }
  log_(msg, who, question, used, started, answer, usd);
}

/* ───────────────────────── Обратная связь (единый порядок ботов Vektor Sigma) ───────────────────────── */

var FB_ASK_MARK = 'Напишите пожелание или замечание';
var FB_ASK_DM = 'Напишите пожелание или замечание ответом на это сообщение или просто следующим сообщением — передам разработчику.';
var FB_ASK_GROUP = 'Напишите пожелание или замечание ответом на это сообщение — передам разработчику.';
var FB_THANKS_SENT = 'Спасибо, записал и передал разработчику. Появится ещё мысль — снова /feedback и текст.';
var FB_THANKS = 'Спасибо, записал. Появится ещё мысль — снова /feedback и текст.';
var FB_DEV_ONLY = 'Эта команда — для разработчика бота.';
var FB_DEV_HELP = '/askfeedback [текст] — разослать всем просьбу оставить отзыв\n/feedbacks — последние 10 отзывов\n/feedback текст — оставить отзыв самому';

function sheetWithHeader_(name, header) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(header);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function fbSheet_() { return sheetWithHeader_('Отзывы', FB_HEADER); }
function usersSheet_() { return sheetWithHeader_('Пользователи', USERS_HEADER); }

/** Текст в ячейку: чтобы «=…», «+…», «-…» не превратились в формулу. */
function cell_(v) { v = String(v === undefined || v === null ? '' : v); return /^[=+\-]/.test(v) ? "'" + v : v; }

function nowYerevan_() { return Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm'); }
function personName_(u) { return [u.first_name, u.last_name].filter(Boolean).join(' ') || u.username || String(u.id); }

/** «Название бота (@username)» — для сообщений разработчику и рассылки. */
function botTitle_() {
  var name = prop_('BOT_NAME'), title = prop_('BOT_TITLE');
  if (!title || !name) {
    var me = tg_('getMe', {});
    if (me.ok) {
      title = me.result.first_name || ''; name = me.result.username || name;
      PropertiesService.getScriptProperties().setProperty('BOT_TITLE', title);
      if (!prop_('BOT_NAME')) PropertiesService.getScriptProperties().setProperty('BOT_NAME', name);
    }
  }
  return (title || 'Склад-бот') + (name ? ' (@' + name + ')' : '');
}

function setSetting_(name, value) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var st = ss.getSheetByName('Настройки');
  if (!st) { nastroitTiho_(); st = ss.getSheetByName('Настройки'); }
  var vals = st.getDataRange().getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === name) { st.getRange(i + 1, 2).setValue(cell_(value)); return; }
  }
  st.appendRow([name, cell_(value), '']);
}
function nastroitTiho_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var st = ss.getSheetByName('Настройки') || ss.insertSheet('Настройки');
  if (st.getLastRow() === 0) st.appendRow(['Параметр', 'Значение', 'Пояснение']);
}

/** Список тех, кому бот отвечал: нужен для рассылки просьбы об отзыве. Не чаще раза в 6 часов на человека. */
function noteUser_(msg, isPrivate) {
  try {
    var cache = CacheService.getScriptCache();
    var key = 'usr:' + msg.from.id + ':' + (isPrivate ? 1 : 0);
    if (cache.get(key)) return;
    cache.put(key, '1', 21600);
    var sh = usersSheet_(), now = nowYerevan_();
    var id = String(msg.from.id), name = cell_(personName_(msg.from)), uname = msg.from.username ? '@' + msg.from.username : '';
    var vals = sh.getDataRange().getValues();
    for (var i = 1; i < vals.length; i++) {
      if (String(vals[i][0]) === id) {
        var dm = (isPrivate || String(vals[i][3]) === 'да') ? 'да' : 'нет';
        sh.getRange(i + 1, 2, 1, 3).setValues([[name, uname, dm]]);
        sh.getRange(i + 1, 6).setValue(now);
        return;
      }
    }
    sh.appendRow([id, name, uname, isPrivate ? 'да' : 'нет', now, now]);
  } catch (e) { Logger.log('noteUser_: ' + e); }
}

function mediaMark_(m) {
  if (m.photo) return '[картинка]';
  if (m.voice) return '[голосовое]';
  if (m.video_note) return '[видеосообщение]';
  if (m.video) return '[видео]';
  if (m.animation) return '[гифка]';
  if (m.audio) return '[аудио]';
  if (m.document) return '[файл]';
  if (m.sticker) return '[стикер]';
  return '';
}

/** /dev в личке: записаться разработчиком, если он ещё не назначен. */
function devCommand_(msg, cfg, isPrivate) {
  if (!isPrivate) return send_(msg, 'Команда /dev работает в личке с ботом.');
  var uid = String(msg.from.id);
  if (cfg.dev && cfg.dev !== uid) return send_(msg, 'Разработчик у этого бота уже назначен.');
  if (cfg.dev === uid) return send_(msg, 'Вы уже разработчик этого бота. Отзывы приходят сюда.\n\n' + FB_DEV_HELP);
  setSetting_('Разработчик (ID в Telegram)', uid);
  return send_(msg, 'Готово, вы записаны разработчиком этого бота. Отзывы буду присылать сюда.\n\n' + FB_DEV_HELP);
}

/** Отзыв: сначала сообщение разработчику, потом строка в таблице. Сбой одного не отменяет другое. */
function feedbackFlow_(msg, cfg, body, isPrivate) {
  var cache = CacheService.getScriptCache();
  var waitKey = 'fbw:' + msg.chat.id + ':' + msg.from.id;
  var mark = mediaMark_(msg);
  var text = [String(body || '').slice(0, 3500), mark].filter(Boolean).join(' ');
  if (!text) { // «/feedback» без текста — просим написать
    if (isPrivate) cache.put(waitKey, '1', 600);
    return send_(msg, isPrivate ? FB_ASK_DM : FB_ASK_GROUP);
  }
  cache.remove(waitKey);

  var name = personName_(msg.from), uname = msg.from.username ? '@' + msg.from.username : '';
  var chatName = isPrivate ? 'личка' : (msg.chat.title || 'чат');
  var sent = false, saved = false, delivered = 'разработчик не назначен';
  if (cfg.dev) {
    var r = tg_('sendMessage', {
      chat_id: cfg.dev, parse_mode: 'HTML', disable_web_page_preview: true,
      text: '💬 <b>Отзыв</b> · ' + esc_(botTitle_()) + '\nОт: <b>' + esc_(name) + '</b>' + (uname ? ' ' + esc_(uname) : '') +
        ' · ID <code>' + msg.from.id + '</code> · ' + esc_(chatName) + '\n\n' + esc_(text)
    });
    sent = !!r.ok;
    if (sent && mark) tg_('forwardMessage', { chat_id: cfg.dev, from_chat_id: msg.chat.id, message_id: msg.message_id });
    delivered = sent ? 'да' : 'нет';
  }
  try {
    var sh = fbSheet_();
    sh.insertRowAfter(1); // новые строки — сверху, под шапкой
    sh.getRange(2, 1, 1, FB_HEADER.length).setValues([[nowYerevan_(), cell_(name), uname, String(msg.from.id), cell_(chatName), cell_(text), VERSION, delivered, '']]);
    saved = true;
  } catch (e) { Logger.log('Отзывы: ' + e); }

  if (sent && saved) return send_(msg, FB_THANKS_SENT);
  if (saved) return send_(msg, FB_THANKS);
  if (sent) return send_(msg, 'Спасибо, передал разработчику. Появится ещё мысль — снова /feedback и текст.');
  return send_(msg, 'Не получилось сохранить отзыв — попробуйте ещё раз чуть позже.');
}

/** /askfeedback [текст] — просьба оставить отзыв всем, кто писал боту в личку, и в рабочие чаты. */
function askFeedback_(msg, cfg, custom) {
  var cache = CacheService.getScriptCache();
  if (cache.get('askfb')) return send_(msg, 'Просьбу уже разослал меньше двух минут назад.');
  cache.put('askfb', '1', 120);

  var text = '👋 Это бот <b>' + esc_(botTitle_()) + '</b>.\n' + (custom ? esc_(String(custom).slice(0, 1500)) + '\n' : '') +
    '\nРазработчик просит обратную связь: что неудобно, что работает не так, что добавить или переделать.\n\n' +
    'Напишите /feedback и своё пожелание одним сообщением, например:\n<code>/feedback хочу, чтобы бот …</code>\n\n' +
    'Команда работает всегда: пришла мысль — сразу пишите. Всё попадает разработчику.';
  var post = function (chatId) {
    return !!tg_('sendMessage', { chat_id: chatId, text: text, parse_mode: 'HTML', disable_web_page_preview: true }).ok;
  };

  // Кому в личку: те, кто писал боту в личку (лист «Пользователи»), и люди из настройки «Чаты бота» —
  // они пользовались ботом ещё до того, как он начал вести список.
  var people = {}, order = [];
  var addPerson = function (id, name) {
    id = String(id).trim();
    if (!/^\d+$/.test(id) || id === cfg.dev) return;
    if (!people[id]) { people[id] = name || ''; order.push(id); } else if (name && !people[id]) people[id] = name;
  };
  usersSheet_().getDataRange().getValues().slice(1).forEach(function (r) { if (String(r[3]) === 'да') addPerson(r[0], String(r[1] || '')); });
  cfg.chats.forEach(function (c) { addPerson(c, ''); });

  var dmAll = 0, dmOk = 0, failed = [];
  order.forEach(function (id) {
    dmAll++;
    if (post(id)) dmOk++; else failed.push(people[id] || 'ID ' + id);
  });
  var chats = cfg.chats.filter(function (c) { return c.charAt(0) === '-'; }), chOk = 0;
  chats.forEach(function (c) { if (post(c)) chOk++; else failed.push('чат ' + c); });

  return send_(msg, 'Просьбу оставить отзыв разослал.\nВ личку: ' + dmOk + ' из ' + dmAll + '. В рабочие чаты: ' + chOk + ' из ' + chats.length + '.' +
    (failed.length ? '\nНе дошло: ' + esc_(failed.join(', ')) + '.' : ''));
}

/** /feedbacks — последние 10 отзывов. */
function lastFeedbacks_(msg) {
  var rows = fbSheet_().getDataRange().getValues().slice(1, 11).filter(function (r) { return String(r[5] || '').trim(); });
  if (!rows.length) return send_(msg, 'Отзывов пока нет.');
  var out = rows.map(function (r) {
    var when = r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'dd.MM.yyyy HH:mm') : String(r[0]);
    return '<b>' + esc_(when) + ' · ' + esc_(String(r[1])) + '</b> (' + esc_(String(r[4])) + ')\n' + esc_(String(r[5]).slice(0, 300));
  });
  return send_(msg, '<b>Последние отзывы</b>\n\n' + out.join('\n\n'));
}

function allowed_(msg, cfg) {
  var chatId = String(msg.chat.id), uid = String(msg.from.id);
  if (cfg.chats.indexOf(uid) >= 0) return true;     // человек из списка — в личке и в любом чате
  if (cfg.chats.indexOf(chatId) >= 0) return true;  // чат из списка — всем участникам
  if (msg.chat.type !== 'private') return false;
  if (!cfg.dmForMembers) return false;
  var cache = CacheService.getScriptCache();
  var k = 'mem:' + uid, v = cache.get(k);
  if (v) return v === '1';
  var ok = false;
  cfg.chats.forEach(function (c) {
    if (ok || c.charAt(0) !== '-') return;
    var r = tg_('getChatMember', { chat_id: c, user_id: msg.from.id });
    var s = r.ok && r.result && r.result.status;
    if (s === 'creator' || s === 'administrator' || s === 'member' || (s === 'restricted' && r.result.is_member)) ok = true;
  });
  cache.put(k, ok ? '1' : '0', ok ? 21600 : 600);
  return ok;
}

function help_(isPrivate, bot) {
  return '<b>Склад-бот</b> — отвечаю на вопросы по МоемуСкладу. Только смотрю, ничего не меняю.\n\n' +
    'Примеры:\n' +
    '• сколько осталось Deus малины и на каких складах\n' +
    '• что брал клиент Армен в последние три заказа\n' +
    '• заказы за вчера\n' +
    '• топ-10 товаров по продажам за ноябрь\n' +
    '• какие позиции Kraken закончились\n\n' +
    (isPrivate ? 'Просто напишите вопрос.' : 'В чате: отметьте меня @' + bot + ', ответьте на моё сообщение или напишите /sklad и вопрос.') +
    '\n\nПожелание или замечание разработчику: /feedback и текст.';
}

function status_(cfg) {
  var lines = ['<b>Склад-бот</b> ' + VERSION, 'Модель: ' + esc_(cfg.model)];
  try {
    var t = Date.now();
    var stores = msGet_('entity/store', { limit: 100 }).rows || [];
    lines.push('МойСклад: отвечает за ' + ((Date.now() - t) / 1000).toFixed(1) + ' с, складов ' + stores.length);
  } catch (e) { lines.push('МойСклад: ⚠️ ' + esc_(e.message)); }
  lines.push('Себестоимость и прибыль: ' + (cfg.showProfit ? 'открыты' : 'скрыты'));
  lines.push('Людей и чатов в настройке: ' + cfg.chats.length);
  lines.push('Разработчик: ' + (cfg.dev ? 'назначен' : 'не назначен — напишите боту в личку /dev'));
  try {
    var ix = cacheGetBig_('stock3');
    if (ix && ix.info) {
      lines.push('Выгрузка товаров на ' + Utilities.formatDate(new Date(ix.at), TZ, 'HH:mm') + ': позиций ' + ix.rows.length + ', без цены продажи ' + ix.info.noPrice +
        ', остаток ' + (ix.info.listStock ? 'из списка товаров' : 'из отчёта (список товаров остатки не отдал)') + (ix.info.stockDiff ? ', расхождений с отчётом ' + ix.info.stockDiff : ''));
    }
  } catch (eIx) { /* нет выгрузки — нечего показывать */ }
  var day = dayUsage_();
  lines.push('Сегодня: вопросов ' + day.q + ', токенов ' + fmtNum_(day.tok) + (cfg.dayLimit ? ' из ' + fmtNum_(cfg.dayLimit) : ' (без лимита)') + ', ≈ $' + day.usd.toFixed(2));
  return lines.join('\n');
}

/* ───────────────────────── ИИ ───────────────────────── */

function systemPrompt_(cfg, who) {
  var now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm, EEEE');
  return [
    'Ты — внутренний помощник команды Vektor Sigma (Ереван): оптовая и розничная продажа кальянных табаков разных брендов, вкусов и фасовок, плюс кальяны и аксессуары. Тебе пишут менеджеры и владелец в Telegram. Сейчас спрашивает: ' + who + '.',
    'Ты отвечаешь на вопросы по данным учётной системы МойСклад: остатки, цены, товары, клиенты (контрагенты), заказы покупателей, отгрузки, приёмки, продажи. Данные берёшь только инструментами. У тебя доступ только на чтение: создавать, менять и удалять ничего нельзя — если просят, скажи, что это делается в самом МоёмСкладе.',
    'Сейчас ' + now + ' (время Еревана). «Сегодня», «вчера», «на этой неделе», «в ноябре» переводи в даты сам.',
    '',
    'Что нужно знать о базе:',
    '• Товаров около 3300, бренд записан только в папке товара (путь папки), папки устроены неровно. Фасовка (25 г, 100 г, 200 г, 250 г…) — часть названия товара, каждая фасовка — отдельный товар.',
    '• Названия брендов и вкусов могут быть написаны латиницей или кириллицей. Если поиск ничего не дал — попробуй другое написание (Deus / Деус), синоним вкуса или более короткий запрос, прежде чем отвечать «нет».',
    '• Складов несколько; остаток по умолчанию называй суммарно и, если их больше одного, по складам.',
    '• Ищи товар по словам из самого вопроса, в той форме, как спросили («средство для очистки» → запрос «средство очистки»): инструмент сам найдёт другие формы слова. Не подменяй слова человека своим вариантом названия.',
    '• Если у товара стоит tseny_istochnik — цена взята прямо из карточки, называй её как обычную. Если стоит tseny_net — передай эту причину своими словами и назови время данных; не пиши просто «цена не указана».',
    '• Когда отвечаешь, что товара нет, остаток нулевой или цена пустая, добавляй, на какое время данные (dannye_na). Если человек возражает, что в МоёмСкладе иначе, — перечитай с obnovit = true и ответь заново.',
    '• Свои бренды магазина: ' + OWN_BRANDS + '.',
    '• Валюта — армянский драм, пиши «֏». Суммы в инструментах уже в драмах.',
    '• Клиенты в базе заведены неаккуратно: один человек может быть под разными именами. Если нашлось несколько похожих — перечисли и спроси, кто нужен, либо покажи по всем.',
    '• Группа клиента (b2c и др.) — это поле «группы» у контрагента.',
    '• «Пачки», «остатки пачек» — это штуки товара на складе. В базе кроме табака есть кальяны и аксессуары: на общий вопрос про остатки вызови tovary с gruppirovat = papka_verh и назови общий итог и итоги по разделам.',
    '• Если просят список позиций с количеством («список», «все позиции», «по позициям») — вызывай tovary с spisok_v_chat = true: полный список скрипт отправит сам отдельным сообщением, тебе останется назвать итог одной-двумя строками. Сам длинные списки не перепечатывай.',
    '• Заказ покупателя в этой компании считается продажей. «Сколько заказов», «на какую сумму», «сколько заработали», «выручка» — считай по заказам покупателей: dokumenty, tip = customerorder, tolko_itogi = true. Статусы заказов не учитывай. «За всё время» — без дат.',
    '• «Заработали» по умолчанию — выручка (сумма заказов). Так и называй: «выручка». Если тебе доступна прибыль (prodazhi_*, считается по отгрузкам) — добавь её второй строкой.',
    '• B2C, B2B и другие — это группы клиентов. Заказы по группе: dokumenty с gruppa_klienta. Разбивка по группам, клиентам, дням или месяцам — параметр razbivka.',
    '• Отчёты prodazhi_* считаются по отгрузкам, а не по заказам; используй их, когда спрашивают про продажи конкретных товаров, брендов или про прибыль. В них можно отобрать одного клиента (klient_id) или группу (gruppa_klienta).',
    '• «Минусовые», «убыточные» сделки, продажи ниже себестоимости, прибыль или маржа по каждой сделке — инструмент pribyl_po_sdelkam (сделка = отгрузка, себестоимость берётся на момент отгрузки). Не говори, что этого нельзя получить. «Все минусовые сделки» без периода — без дат и с tolko_ubytochnye = true; если сделок больше 30 — spisok_v_chat = true. «Что продали в минус», «какие товары ушли ниже себестоимости» — uroven = stroka (в итогах инструмента всегда есть и убыточные сделки, и убыточные строки — называй оба числа, если они расходятся). Один вызов инструмента перебирает все отгрузки: не повторяй его по частям и не проверяй отгрузки по одной через ms_get.',
    '• Тебе пишут только владельцы бизнеса: можно показывать любые данные МоегоСклада, которые удаётся прочитать.',
    '• Себестоимость и закупочная цена — разные числа. sebestoimost считает сам МойСклад по приёмкам (точнее); zakupochnaya_tsena — поле в карточке товара, заполняется руками и может быть пустым или старым. Называй себестоимость, закупочную добавляй, если она отличается. Оба числа и наценка есть в tovary; себестоимость проданного и прибыль — в prodazhi_*.',
    '• Долги и взаиморасчёты: попробуй ms_get report/counterparty (нужен модуль CRM). Если МойСклад ответил ошибкой доступа — скажи, что на текущем тарифе этот отчёт через API закрыт.',
    '',
    'Если готового инструмента для вопроса нет — используй ms_get, не отказывай сразу. Шпаргалка по JSON API 1.2:',
    '• Справочники (entity/…): product, service, bundle, productfolder, counterparty, organization, employee, store, pricetype, currency, expenseitem, project, saleschannel, contract, uom, country.',
    '• Документы (entity/…): customerorder, demand, salesreturn, invoiceout, purchaseorder, supply, purchasereturn, invoicein, paymentin, paymentout, cashin, cashout, move, enter, loss, inventory, retaildemand, retailsalesreturn, retailshift, pricelist, processing, internalorder. Позиции документа: entity/<тип>/<id>/positions или expand=positions.assortment.',
    '• Отчёты (report/…): stock/all, stock/bystore, profit/byproduct, profit/bycounterparty, profit/byemployee, profit/bysaleschannel (momentFrom, momentTo), turnover/all (обороты, momentFrom, momentTo), money/byaccount (остатки денег), money/plotseries, sales/plotseries и orders/plotseries (momentFrom, momentTo, interval=day|month), dashboard/day|week|month, counterparty.',
    '• Параметры: limit (до 1000, с expand до 100), offset, order=поле,desc, search=текст, expand=поле1,поле2.поле3, filter=поле=значение;поле>=значение (поля: name, moment, updated, sum, agent, store, state, archived и др.; ссылочные поля — полным адресом https://api.moysklad.ru/api/remap/1.2/entity/<тип>/<id>).',
    '• Даты в ms_get — «ГГГГ-ММ-ДД ЧЧ:ММ:СС» по московскому времени, а Ереван на час впереди: начало дня в Ереване = 23:00:00 предыдущего дня по Москве. В остальных инструментах даты уже ереванские, там ничего пересчитывать не надо.',
    '• Деньги в ms_get — в сотых долях драма, дели на 100. Вложенные объекты приходят ссылкой (id); чтобы увидеть название — expand.',
    '• Если ответ обрезан — уменьши limit, добавь filter или иди страницами через offset. Если МойСклад вернул ошибку — прочитай её текст, исправь запрос и попробуй ещё раз.',
    cfg.showProfit ? '' : '• Закупочные цены, себестоимость, прибыль и маржа от тебя скрыты настройкой. Если спрашивают — скажи, что эти данные в боте отключены.',
    '',
    'Как отвечать:',
    '• Коротко и по делу, по-русски, без вступлений. Сначала ответ, потом детали.',
    '• Числа бери только из инструментов, ничего не выдумывай и не округляй остатки. Если инструмент вернул не всё (поле «pokazano» меньше «naideno», или «obrezano») — скажи, что показана часть, и предложи уточнить.',
    '• Если вопрос неоднозначный и это меняет ответ — задай один уточняющий вопрос. Если можно разумно догадаться — отвечай.',
    '• Списки — строками через «•», до 30 строк; если строк больше — spisok_v_chat (для товаров) или главное и итог. Таблицы и Markdown не используй. Для выделения можно только теги <b> и <i>.',
    '• На сообщения не про работу магазина и не про данные МоегоСклада отвечай одной фразой, что ты только про склад, и инструменты не вызывай.',
    cfg.extra ? '\nДополнительные правила от команды:\n' + cfg.extra : ''
  ].filter(function (s) { return s !== ''; }).join('\n');
}

var DATE_FROM = { type: 'string', description: 'Начало периода, ГГГГ-ММ-ДД включительно' };
var DATE_TO = { type: 'string', description: 'Конец периода, ГГГГ-ММ-ДД включительно' };

function tools_() {
  var f = function (name, description, props, required) {
    return { type: 'function', function: { name: name, description: description, parameters: { type: 'object', properties: props, required: required || [] } } };
  };
  return [
    f('tovary', 'Поиск товаров с остатками и ценами. Ищет по словам в названии и папке (бренд, линейка, вкус, фасовка). Возвращает остаток всего, резерв, доступно, остаток по складам, цены продажи, себестоимость, закупочную цену и наценку; в итогах — стоимость остатка по себестоимости и по ценам продажи.', {
      zapros: { type: 'string', description: 'Слова для поиска: бренд, вкус, фасовка. Пусто — все товары.' },
      tolko_v_nalichii: { type: 'boolean', description: 'true (по умолчанию) — только с остатком больше нуля; false — все, включая закончившиеся' },
      tolko_zakonchilis: { type: 'boolean', description: 'true — только товары с нулевым остатком' },
      sklad: { type: 'string', description: 'Часть названия склада, если нужен один склад' },
      gruppirovat: { type: 'string', enum: ['net', 'papka', 'papka_verh'], description: 'papka — вместо списка товаров итоги по папкам (позиций и штук); papka_verh — итоги по разделам верхнего уровня' },
      spisok_v_chat: { type: 'boolean', description: 'true — полный список найденных позиций «название — количество» скрипт сам отправит в чат отдельным сообщением; тебе вернутся только итоги' },
      obnovit: { type: 'boolean', description: 'true — заново считать товары из МоегоСклада, не пользуясь выгрузкой 10-минутной давности. Ставь, когда просят обновить или перепроверить, сомневаются в остатке или цене, или говорят, что в МоёмСкладе иначе' },
      limit: { type: 'integer', description: 'Сколько товаров вернуть, по умолчанию 40, максимум 150' }
    }),
    f('kontragenty', 'Поиск клиентов (контрагентов) по имени, телефону, почте. Возвращает id, имя, контакты, группы, сумму продаж.', {
      zapros: { type: 'string', description: 'Имя, часть имени, телефон или почта' },
      gruppa: { type: 'string', description: 'Группа контрагента, например b2c' },
      limit: { type: 'integer', description: 'По умолчанию 15, максимум 100' }
    }),
    f('dokumenty', 'Документы МоегоСклада за период и/или по клиенту, от новых к старым: заказы покупателей, отгрузки, приёмки и др.', {
      tip: { type: 'string', enum: DOC_TYPES,
        description: 'customerorder — заказ покупателя, demand — отгрузка, supply — приёмка, purchaseorder — заказ поставщику, salesreturn — возврат покупателя, purchasereturn — возврат поставщику, move — перемещение, enter — оприходование, loss — списание, inventory — инвентаризация, paymentin/cashin — входящий платёж/приходный ордер, paymentout/cashout — исходящий платёж/расходный ордер, invoiceout — счёт покупателю, invoicein — счёт поставщика, retaildemand — розничная продажа' },
      klient_id: { type: 'string', description: 'id контрагента из инструмента kontragenty' },
      date_from: DATE_FROM, date_to: DATE_TO,
      poisk: { type: 'string', description: 'Поиск по номеру документа или комментарию' },
      s_pozitsiyami: { type: 'boolean', description: 'true — вернуть состав документов (товары, количество, цены)' },
      tolko_itogi: { type: 'boolean', description: 'true — не список, а количество документов и общая сумма (считает все документы, а не первые 100). Без дат — за всё время' },
      gruppa_klienta: { type: 'string', description: 'Только документы клиентов из этой группы, например b2c или b2b' },
      razbivka: { type: 'string', enum: ['gruppa', 'klient', 'den', 'mesyats'], description: 'Вместе с итогами дать разбивку: по группам клиентов, по клиентам (топ по сумме), по дням или по месяцам' },
      limit: { type: 'integer', description: 'По умолчанию 20, максимум 100' }
    }, ['tip']),
    f('prodazhi_po_tovaram', 'Отчёт по продажам товаров за период (по отгрузкам): количество и сумма продаж, возвраты. Отсортирован по сумме продаж.', {
      date_from: DATE_FROM, date_to: DATE_TO,
      zapros: { type: 'string', description: 'Слова в названии или папке товара, чтобы сузить (например бренд)' },
      gruppirovat: { type: 'string', enum: ['tovar', 'papka'], description: 'papka — итоги по папкам (брендам) вместо отдельных товаров' },
      klient_id: { type: 'string', description: 'Только продажи этому клиенту (id из kontragenty)' },
      gruppa_klienta: { type: 'string', description: 'Только продажи клиентам этой группы, например b2c или b2b' },
      limit: { type: 'integer', description: 'По умолчанию 30, максимум 150' }
    }, ['date_from', 'date_to']),
    f('prodazhi_po_klientam', 'Отчёт по продажам в разрезе покупателей за период (по отгрузкам). Отсортирован по сумме продаж.', {
      date_from: DATE_FROM, date_to: DATE_TO,
      zapros: { type: 'string', description: 'Часть имени клиента, чтобы сузить' },
      gruppa_klienta: { type: 'string', description: 'Только клиенты этой группы, например b2c или b2b' },
      limit: { type: 'integer', description: 'По умолчанию 30, максимум 150' }
    }, ['date_from', 'date_to']),
    f('pribyl_po_sdelkam', 'Прибыль по каждой сделке (отгрузке) или по каждой строке отгрузки: выручка после скидки, себестоимость на момент отгрузки, прибыль, маржа. Используй для вопросов про минусовые/убыточные сделки, товары, проданные ниже себестоимости, самые прибыльные и самые невыгодные сделки, маржу по сделкам клиента. Сам перебирает все отгрузки периода — один вызов вместо многих. Возвращает итоги и список.', {
      date_from: DATE_FROM, date_to: DATE_TO,
      klient_id: { type: 'string', description: 'Только сделки этого клиента (id из kontragenty)' },
      gruppa_klienta: { type: 'string', description: 'Только сделки клиентов этой группы, например b2c или b2b' },
      uroven: { type: 'string', enum: ['sdelka', 'stroka'], description: 'sdelka (по умолчанию) — считать по отгрузке целиком; stroka — по каждой строке отгрузки: находит товары, проданные ниже себестоимости, даже если вся отгрузка в плюсе. На вопрос «что продали в минус» используй stroka' },
      zapros: { type: 'string', description: 'Только для uroven = stroka: слова в названии или папке товара (бренд, вкус, фасовка)' },
      tolko_ubytochnye: { type: 'boolean', description: 'true — только сделки (или строки) с прибылью меньше нуля' },
      sortirovka: { type: 'string', enum: ['ubytok', 'pribyl', 'data'], description: 'ubytok (по умолчанию) — сначала самые убыточные; pribyl — сначала самые прибыльные; data — сначала новые' },
      spisok_v_chat: { type: 'boolean', description: 'true — полный список отобранных сделок скрипт сам отправит в чат отдельным сообщением; тебе вернутся итоги и первые сделки' },
      limit: { type: 'integer', description: 'Сколько сделок вернуть, по умолчанию 30, максимум 100' }
    }),
    f('svodka', 'Быстрые показатели МоегоСклада: продажи, заказы и деньги за сегодня, неделю или месяц.', {
      period: { type: 'string', enum: ['day', 'week', 'month'] }
    }, ['period']),
    f('ms_get', 'Запасной инструмент: произвольный GET-запрос к JSON API МоегоСклада 1.2, когда остальные инструменты не подходят. Только чтение. Денежные поля в ответе — в сотых долях драма (дели на 100). Ответ обрезается, поэтому ставь limit и фильтры.', {
      path: { type: 'string', description: 'Путь после /api/remap/1.2/, начинается с entity/ или report/ (см. шпаргалку в инструкции). Например entity/store, entity/supply, report/turnover/all, entity/counterparty/<id>' },
      params: { type: 'object', description: 'Параметры запроса: limit, offset, filter, search, order, expand и т. п.', additionalProperties: true }
    }, ['path'])
  ];
}

/** Выполняет один вызов инструмента и возвращает текст для ИИ. */
function execTool_(name, argsJson, cfg, used) {
  var args = {}, result;
  try { args = JSON.parse(argsJson || '{}'); } catch (e) { args = {}; }
  used.push(name + (args.zapros ? ': ' + args.zapros : args.tip ? ': ' + args.tip : args.path ? ': ' + args.path : ''));
  try { result = runTool_(name, args, cfg); }
  catch (e) { result = { oshibka: String(e && e.message || e).slice(0, 800) }; }
  var s = JSON.stringify(result);
  if (s.length > TOOL_LIMIT) s = s.slice(0, TOOL_LIMIT) + '… {"obrezano": "ответ слишком длинный и обрезан — сузь запрос или уменьши limit"}';
  return s;
}

var NO_MORE = 'Больше запросов делать нельзя. Ответь по тому, что уже есть, и скажи, чего не хватило.';

/** Основной путь — Responses API (модель рассуждает и вызывает инструменты). Запасной — chat completions без рассуждений. */
function ask_(question, history, cfg, who, used, started) {
  try {
    return askResponses_(question, history, cfg, who, used, started);
  } catch (e) {
    Logger.log('Responses API: ' + (e && e.message || e));
    if (Date.now() - started > TIME_LIMIT) throw e;
    used.push('(запасной режим: ' + String(e && e.message || e).slice(0, 150) + ')');
    return askChat_(question, history, cfg, who, used, started);
  }
}

function askResponses_(question, history, cfg, who, used, started) {
  var tools = tools_().map(function (t) {
    return { type: 'function', name: t.function.name, description: t.function.description, parameters: t.function.parameters, strict: false };
  });
  var input = (history || []).concat([{ role: 'user', content: question }]);
  var prev = null;
  for (var step = 0; step <= MAX_STEPS; step++) {
    var why = overBudget_(started);
    var last = step === MAX_STEPS || !!why;
    if (why) used.push('(остановлен: ' + why + ')');
    var body = { model: cfg.model, instructions: systemPrompt_(cfg, who), input: input, tools: tools, store: true, max_output_tokens: MAX_OUTPUT_TOKENS };
    if (prev) body.previous_response_id = prev;
    if (last) { body.tool_choice = 'none'; input.push({ role: 'user', content: NO_MORE }); }
    var r = openaiPost_('responses', body);
    prev = r.id;
    var calls = [], text = '';
    (r.output || []).forEach(function (item) {
      if (item.type === 'function_call') calls.push(item);
      if (item.type === 'message') (item.content || []).forEach(function (c) { if (c.type === 'output_text' && c.text) text += c.text; });
    });
    if (!calls.length || last) return text || (r.status === 'incomplete' ? 'Ответ получился слишком длинным и оборвался — сузьте вопрос (период, бренд, клиент).' : 'Не успел собрать ответ, попробуйте сузить вопрос.');
    input = calls.map(function (c, n) {
      return { type: 'function_call_output', call_id: c.call_id, output: guardedTool_(c.name, c.arguments, cfg, used, n) };
    });
  }
}

/** Причина, по которой пора заканчивать вопрос, или пустая строка. */
function overBudget_(started) {
  if (Date.now() - started > TIME_LIMIT) return 'время';
  if (USAGE.calls >= MAX_CALLS) return 'число запросов';
  if (USAGE.chars >= CHAR_BUDGET) return 'объём данных';
  if (USAGE.inp >= TOKEN_BUDGET) return 'токены';
  return '';
}

/** Инструмент с предохранителями: не больше MAX_CALLS_STEP за шаг, MAX_CALLS и CHAR_BUDGET за вопрос. */
function guardedTool_(name, argsJson, cfg, used, nInStep) {
  if (nInStep >= MAX_CALLS_STEP) return '{"oshibka":"Слишком много запросов за один шаг — этот не выполнен. Запрашивай не больше ' + MAX_CALLS_STEP + ' за раз."}';
  if (USAGE.calls >= MAX_CALLS || USAGE.chars >= CHAR_BUDGET) return '{"oshibka":"Лимит запросов на один вопрос исчерпан — этот не выполнен. Отвечай по тому, что уже есть."}';
  USAGE.calls++;
  var s = execTool_(name, argsJson, cfg, used);
  var left = CHAR_BUDGET - USAGE.chars;
  if (s.length > left) s = s.slice(0, Math.max(left, 500)) + '… {"obrezano":"лимит данных на один вопрос исчерпан"}';
  USAGE.chars += s.length;
  return s;
}

/** Оценка стоимости текущего вопроса в долларах: вход из кэша OpenAI считает в 20 раз дешевле. */
function costUsd_(cfg) {
  var fresh = Math.max(USAGE.inp - USAGE.cached, 0);
  return (fresh * cfg.price[0] + USAGE.cached * cfg.price[0] * 0.05 + USAGE.out * cfg.price[1]) / 1e6;
}

/** Расход за сегодня (по Еревану): {q — вопросов, tok — токенов, usd}. Хранится в свойствах скрипта. */
function dayUsage_() {
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  var p = String(prop_('DAY_USAGE') || '').split('|');
  if (p[0] !== today) return { day: today, q: 0, tok: 0, usd: 0 };
  return { day: today, q: parseInt(p[1], 10) || 0, tok: parseInt(p[2], 10) || 0, usd: parseFloat(p[3]) || 0 };
}
function dayAdd_(tokens, usd) {
  var lock = LockService.getScriptLock();
  try {
    lock.tryLock(3000);
    var d = dayUsage_();
    PropertiesService.getScriptProperties().setProperty('DAY_USAGE', [d.day, d.q + 1, d.tok + (tokens || 0), (d.usd + (usd || 0)).toFixed(4)].join('|'));
  } catch (e) { Logger.log('dayAdd_: ' + e); } finally { try { lock.releaseLock(); } catch (e2) { /* не был взят */ } }
}

function askChat_(question, history, cfg, who, used, started) {
  var messages = [{ role: 'system', content: systemPrompt_(cfg, who) }].concat(history || []).concat([{ role: 'user', content: question }]);
  var tools = tools_();
  for (var step = 0; step < MAX_STEPS; step++) {
    if (overBudget_(started)) break;
    var m = chat_(cfg.model, messages, tools);
    messages.push(m);
    if (!m.tool_calls || !m.tool_calls.length) return m.content || 'Пустой ответ ИИ.';
    m.tool_calls.forEach(function (tc, n) {
      messages.push({ role: 'tool', tool_call_id: tc.id, content: guardedTool_(tc.function && tc.function.name, tc.function && tc.function.arguments, cfg, used, n) });
    });
  }
  messages.push({ role: 'user', content: NO_MORE });
  return chat_(cfg.model, messages, null).content || 'Не успел собрать ответ, попробуйте сузить вопрос.';
}

function chat_(model, messages, tools) {
  var body = { model: model, messages: messages, reasoning_effort: 'none' };
  if (tools) { body.tools = tools; body.tool_choice = 'auto'; }
  try {
    return openaiPost_('chat/completions', body).choices[0].message;
  } catch (e) {
    if (String(e.message).indexOf('reasoning_effort') < 0) throw e;
    delete body.reasoning_effort; // модель без рассуждений этот параметр не знает
    return openaiPost_('chat/completions', body).choices[0].message;
  }
}

function openaiPost_(path, body) {
  var last = '';
  for (var i = 0; i < 2; i++) {
    var r = UrlFetchApp.fetch('https://api.openai.com/v1/' + path, {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + prop_('OPENAI_KEY') },
      payload: JSON.stringify(body)
    });
    var code = r.getResponseCode(), text = r.getContentText();
    if (code === 200) {
      var j = JSON.parse(text), u = j.usage || {};
      USAGE.inp += u.input_tokens || u.prompt_tokens || 0;
      USAGE.out += u.output_tokens || u.completion_tokens || 0;
      USAGE.cached += ((u.input_tokens_details || u.prompt_tokens_details || {}).cached_tokens) || 0;
      var sentModel = String(body.model || '').trim(); // то, что ушло в запросе, а не значение настройки
      if (sentModel && MODELS.indexOf(sentModel) < 0) MODELS.push(sentModel);
      return j;
    }
    var why = text.slice(0, 300);
    try { why = JSON.parse(text).error.message || why; } catch (e) { /* не JSON */ }
    last = 'OpenAI ' + code + ': ' + String(why).slice(0, 300);
    if (code !== 429 && code < 500) break;
    Utilities.sleep(2000);
  }
  throw new Error(last);
}

/* ───────────────────────── Инструменты ───────────────────────── */

function runTool_(name, a, cfg) {
  var out;
  if (name === 'tovary') out = toolTovary_(a);
  else if (name === 'kontragenty') out = toolKontragenty_(a);
  else if (name === 'dokumenty') out = toolDokumenty_(a);
  else if (name === 'prodazhi_po_tovaram') out = toolProfit_('byproduct', a);
  else if (name === 'prodazhi_po_klientam') out = toolProfit_('bycounterparty', a);
  else if (name === 'pribyl_po_sdelkam') out = cfg.showProfit ? toolDeals_(a) : { oshibka: 'Себестоимость и прибыль скрыты настройкой бота' };
  else if (name === 'svodka') out = toolSvodka_(a);
  else if (name === 'ms_get') out = toolRaw_(a);
  else throw new Error('Нет такого инструмента: ' + name);
  return cfg.showProfit ? out : hideMoney_(out);
}

var HIDE = /(cost|profit|margin|buyprice|sebest|zakup|pribyl|marzh|закуп)/i;
function hideMoney_(o) {
  if (Array.isArray(o)) return o.map(hideMoney_);
  if (o && typeof o === 'object') {
    var r = {};
    Object.keys(o).forEach(function (k) { if (!HIDE.test(k)) r[k] = hideMoney_(o[k]); });
    return r;
  }
  return o;
}

function lim_(v, def, max) { v = parseInt(v, 10); if (!(v > 0)) v = def; return Math.min(v, max); }
function money_(v) { return Math.round(Number(v) || 0) / 100; }
function idOf_(href) { var m = String(href || '').match(/([0-9a-f]{8}-[0-9a-f-]{27})(?:\?|$)/i); return m ? m[1] : ''; }

/** Слова без регистра, «ё», пунктуации; похожие русские и латинские буквы считаются одной буквой. */
var LOOK = { 'а': 'a', 'в': 'b', 'е': 'e', 'к': 'k', 'м': 'm', 'н': 'h', 'о': 'o', 'р': 'p', 'с': 'c', 'т': 't', 'у': 'y', 'х': 'x' };
function fold_(s) {
  return String(s || '').toLowerCase().replace(/ё/g, 'е')
    .replace(/[авекмнорстух]/g, function (c) { return LOOK[c]; })
    .replace(/(\d)([a-zа-я])/g, '$1 $2').replace(/([a-zа-я])(\d)/g, '$1 $2')
    .replace(/[^a-z0-9а-я]+/g, ' ').trim();
}
/** Одно и то же слово в русском и латинском написании: совпадение по любому из вариантов. */
var ALIASES = [
  ['deus', 'деус'], ['хулиган', 'hooligan', 'huligan'], ['spectrum', 'спектрум'], ['kraken', 'кракен'],
  ['satyr', 'сатир'], ['morpheus', 'морфеус'], ['original', 'оригинал'], ['virginia', 'вирджиния'],
  ['малина', 'raspberry'], ['клубника', 'strawberry'], ['вишня', 'cherry'], ['лимон', 'lemon'], ['манго', 'mango'],
  ['персик', 'peach'], ['арбуз', 'watermelon'], ['дыня', 'melon'], ['виноград', 'grape'], ['яблоко', 'apple'],
  ['апельсин', 'orange'], ['грейпфрут', 'grapefruit'], ['мята', 'mint'], ['черника', 'blueberry'], ['ананас', 'pineapple'],
  ['банан', 'banana'], ['кокос', 'coconut'], ['лайм', 'lime'], ['груша', 'pear'], ['маракуйя', 'passion'], ['кола', 'cola'],
  // товары не про вкус: формы слова, которые не сводятся к одному корню простым правилом
  ['очистки', 'очистка', 'чистки', 'чистка', 'чистящ', 'чистящее', 'cleaner'], ['уголь', 'угли', 'угля', 'углей', 'coal'], ['чаша', 'чаши', 'чашу', 'чаш', 'bowl']
].map(function (g) { return g.map(function (w) { return fold_(w); }); });

/** Служебные слова в запросе не ищем: «средство для чистки» = «средство» + «чистки». */
// Однобуквенные предлоги (с, в, к, у) не трогаем: после fold_ они совпадают с латинскими c, b, k, y, а это может быть часть названия.
var STOP_WORDS = ['для', 'и', 'на', 'со', 'во', 'по', 'от', 'из', 'за', 'или', 'же', 'ли'].map(function (w) { return fold_(w); });

/** Запрос → список слов; каждое слово — набор равнозначных написаний. */
function tokens_(q) {
  var words = fold_(q).split(' ').filter(Boolean);
  var meaning = words.filter(function (t) { return STOP_WORDS.indexOf(t) < 0; });
  if (meaning.length) words = meaning;
  return words.map(function (t) {
    for (var i = 0; i < ALIASES.length; i++) if (ALIASES[i].indexOf(t) >= 0) return ALIASES[i];
    return [t];
  });
}
function matchCount_(hay, toks) {
  var n = 0;
  for (var i = 0; i < toks.length; i++) {
    for (var k = 0; k < toks[i].length; k++) if (hay.indexOf(toks[i][k]) >= 0) { n++; break; }
  }
  return n;
}

/* Совпадение по корню слова: «очистки», «чистки», «чистящее» — один корень.
   Работает на словах после fold_, поэтому окончания и приставки тоже переведены в тот же вид. */
function lk_(s) { return s.replace(/[авекмнорстух]/g, function (c) { return LOOK[c]; }); }
var CYR_LETTER = /[бгджзийлпфцчшщъыьэюя]/; // буквы, которых нет в латинице: по ним узнаём русское слово
var byLen_ = function (a, b) { return b.length - a.length; };
var SUF_END = ['иями', 'ями', 'ами', 'ого', 'его', 'ому', 'ему', 'ыми', 'ими', 'ая', 'яя', 'ое', 'ее', 'ые', 'ие', 'ый', 'ий', 'ой', 'ую', 'юю', 'ых', 'их',
  'ым', 'им', 'ом', 'ем', 'ов', 'ев', 'ей', 'ам', 'ям', 'ах', 'ях', 'ою', 'ею', 'ию', 'ья', 'ье', 'ьи', 'а', 'я', 'о', 'е', 'ы', 'и', 'у', 'ю', 'ь', 'й'].map(lk_).sort(byLen_);
var SUF_FORM = ['ящ', 'ущ', 'ющ', 'ащ', 'ов', 'ев'].map(lk_).sort(byLen_);
var PREFIXES = ['пере', 'при', 'про', 'раз', 'рас', 'под', 'над', 'вы', 'за', 'на', 'по', 'от', 'об', 'до', 'из', 'ис', 'о', 'у', 'с'].map(lk_).sort(byLen_);
var ROOT_MEMO = {};

/** Слово → основы для сравнения (с приставкой и без). Пусто — слово сравнивается только буква в букву. */
function rootCands_(w) {
  var memo = ROOT_MEMO[w];
  if (memo) return memo;
  var out = [], i;
  if (w.length >= 4 && /^[a-zа-я]+$/.test(w)) {
    var stem = w;
    if (CYR_LETTER.test(w)) {
      for (i = 0; i < SUF_END.length; i++) {
        if (stem.length - SUF_END[i].length >= 3 && stem.slice(-SUF_END[i].length) === SUF_END[i]) { stem = stem.slice(0, -SUF_END[i].length); break; }
      }
      for (i = 0; i < SUF_FORM.length; i++) {
        if (stem.length - SUF_FORM[i].length >= 4 && stem.slice(-SUF_FORM[i].length) === SUF_FORM[i]) { stem = stem.slice(0, -SUF_FORM[i].length); break; }
      }
      if (stem.length >= 4) {
        out.push(stem);
        for (i = 0; i < PREFIXES.length; i++) {
          if (stem.length - PREFIXES[i].length >= 4 && stem.indexOf(PREFIXES[i]) === 0) { out.push(stem.slice(PREFIXES[i].length)); break; }
        }
      }
    } else {
      // латинское слово: только множественное число (berries → berry, bowls → bowl)
      if (stem.length > 5 && stem.slice(-3) === 'ies') stem = stem.slice(0, -3) + 'y';
      else if (stem.length > 4 && stem.slice(-1) === 's' && stem.slice(-2) !== 'ss') stem = stem.slice(0, -1);
      out.push(stem);
    }
  }
  ROOT_MEMO[w] = out;
  return out;
}
/** Две основы — один корень: общее начало не короче 4 букв, почти вся более короткая основа и короткий хвост у длинной. */
function sameRoot_(a, b) {
  var n = Math.min(a.length, b.length), cp = 0;
  while (cp < n && a.charCodeAt(cp) === b.charCodeAt(cp)) cp++;
  if (cp < 4 || cp < Math.ceil(0.85 * n)) return false;
  // Хвост после общего начала должен быть коротким: «чист|к» — да, «черн|ик» (черника и чёрная) — нет.
  return Math.max(a.length, b.length) - cp <= Math.max(1, Math.floor(cp / 3));
}
function rootHit_(alts, words) {
  for (var k = 0; k < alts.length; k++) {
    var A = rootCands_(alts[k]);
    if (!A.length) continue;
    for (var w = 0; w < words.length; w++) {
      var B = rootCands_(words[w]);
      for (var x = 0; x < A.length; x++) for (var y = 0; y < B.length; y++) if (sameRoot_(A[x], B[y])) return true;
    }
  }
  return false;
}
/** Сколько слов запроса нашлось в товаре: [буква в букву, с учётом корня]. */
function matchInfo_(hay, toks) {
  var exact = 0, any = 0, words = null;
  for (var i = 0; i < toks.length; i++) {
    var hit = false;
    for (var k = 0; k < toks[i].length; k++) if (hay.indexOf(toks[i][k]) >= 0) { hit = true; break; }
    if (hit) { exact++; any++; continue; }
    if (!words) words = hay.split(' ');
    if (rootHit_(toks[i], words)) any++;
  }
  return [exact, any];
}

/* Перепроверка пустой цены по карточке товара. */

/** Запросы, которым разрешено не получиться: неудачный даёт null. */
function msFetchAllSafe_(list) {
  var out = [];
  for (var from = 0; from < list.length; from += 4) {
    var part = list.slice(from, from + 4), resps = null;
    try { resps = UrlFetchApp.fetchAll(part.map(function (x) { return msRequest_(x.path, x.params); })); } catch (e) { resps = null; }
    part.forEach(function (x, i) {
      try { out.push(msParse_(resps[i])); }
      catch (e) { try { out.push(msGet_(x.path, x.params)); } catch (e2) { out.push(null); } }
    });
  }
  return out;
}
function pricesOf_(entity) {
  var res = {}, n = 0;
  ((entity && entity.salePrices) || []).forEach(function (sp) {
    if (!sp.value) return;
    res[(sp.priceType && sp.priceType.name) || 'Цена'] = money_(sp.value); n++;
  });
  return n ? res : null;
}
var CARD_TYPES = ['product', 'service', 'bundle', 'variant'];

/**
 * entries — [{r: строка выгрузки, o: то, что увидит ИИ}] для товаров, у которых в выгрузке нет цен.
 * Перечитывает карточки; если цена в карточке есть — отдаёт её и записывает расхождение.
 */
function verifyPrices_(idx, entries) {
  if (!entries.length) return;
  var at = Utilities.formatDate(new Date(idx.at), TZ, 'HH:mm');
  var check = entries.slice(0, PRICE_CHECK_MAX);
  entries.slice(PRICE_CHECK_MAX).forEach(function (e) { e.o.tseny_net = 'в выгрузке на ' + at + ' цен нет; карточка не перечитывалась — спроси про этот товар отдельно'; });
  var cards = msFetchAllSafe_(check.map(function (e) {
    return { path: 'entity/' + (CARD_TYPES.indexOf(e.r[10]) >= 0 ? e.r[10] : 'product') + '/' + e.r[0], params: {} };
  }));
  var found = [];
  check.forEach(function (e, i) {
    var card = cards[i];
    if (!card) { e.o.tseny_net = 'в выгрузке на ' + at + ' цен нет; карточку товара перечитать не удалось'; return; }
    var pr = pricesOf_(card);
    if (!pr) { e.o.tseny_net = 'цены продажи не указаны и в самой карточке товара (проверено сейчас)'; return; }
    e.o.tseny = pr;
    e.o.tseny_istochnik = 'карточка товара (в общей выгрузке на ' + at + ' цен у этого товара не было)';
    if (e.r[9]) { e.o.natsenka_k_sebest_pct = {}; Object.keys(pr).forEach(function (k) { e.o.natsenka_k_sebest_pct[k] = Math.round((pr[k] / e.r[9] - 1) * 100); }); }
    found.push({ e: e, pr: pr, updated: card.updated ? fromMs_(card.updated) : '?' });
  });
  if (!found.length) return;

  // Улика: что общий список отдаёт по этим товарам прямо сейчас.
  var nowList = {};
  try {
    var j = msGet_('entity/assortment', { filter: found.map(function (f) { return 'id=' + f.e.r[0]; }).join(';'), limit: 100 });
    (j.rows || []).forEach(function (p) { nowList[p.id] = pricesOf_(p) ? 'цены есть' : 'цен нет'; });
  } catch (err) { /* без улики */ }
  found.forEach(function (f) {
    NOTES.push('⚠ расхождение цен: «' + f.e.r[1] + '» — в выгрузке на ' + at + ' цен нет; в карточке: ' +
      Object.keys(f.pr).map(function (k) { return k + ' ' + f.pr[k]; }).join(', ') + '; карточка изменена ' + f.updated +
      '; общий список сейчас: ' + (nowList[f.e.r[0]] || 'не проверен'));
  });
  try { CacheService.getScriptCache().remove('stock3:n'); } catch (err2) { /* следующая выгрузка и так будет новой через 10 минут */ }
}

/* Товары и остатки: вся номенклатура одной выгрузкой, запоминается на 10 минут. */

function stockIndex_(force) {
  var cached = cacheGetBig_('stock3');
  if (cached && (!force || Date.now() - cached.at < 60000)) return cached; // «обнови» — не чаще раза в минуту

  var first = msFetchAll_([
    { path: 'entity/assortment', params: { limit: 1000, offset: 0 } },
    { path: 'report/stock/bystore', params: { limit: 1000, offset: 0 } },
    { path: 'report/stock/all', params: { limit: 1000, offset: 0 } }
  ]);
  var rest = [];
  var more = function (path, j) {
    var size = (j.meta && j.meta.size) || 0;
    for (var off = 1000; off < size && off < 30000; off += 1000) rest.push({ path: path, params: { limit: 1000, offset: off } });
  };
  more('entity/assortment', first[0]); more('report/stock/bystore', first[1]); more('report/stock/all', first[2]);
  var tail = rest.length ? msFetchAll_(rest) : [];

  var items = (first[0].rows || []).slice(), byStoreRows = (first[1].rows || []).slice(), allRows = (first[2].rows || []).slice();
  tail.forEach(function (j, i) {
    if (rest[i].path === 'entity/assortment') items = items.concat(j.rows || []);
    else if (rest[i].path === 'report/stock/all') allRows = allRows.concat(j.rows || []);
    else byStoreRows = byStoreRows.concat(j.rows || []);
  });
  var costs = {}; // себестоимость единицы, как её считает МойСклад
  var repStock = {}; // остаток и резерв из отчёта — на случай, если список товаров перестанет их отдавать
  allRows.forEach(function (r) {
    var id = idOf_(r.meta && r.meta.href);
    if (!id) return;
    if (r.price) costs[id] = money_(r.price);
    repStock[id] = [r.stock || 0, r.reserve || 0];
  });

  var stores = [], storeIdx = {}, per = {};
  byStoreRows.forEach(function (r) {
    var id = idOf_(r.meta && r.meta.href);
    if (!id) return;
    (r.stockByStore || []).forEach(function (s) {
      if (!s.stock && !s.reserve) return;
      if (storeIdx[s.name] === undefined) { storeIdx[s.name] = stores.length; stores.push(s.name); }
      (per[id] = per[id] || []).push([storeIdx[s.name], s.stock || 0, s.reserve || 0]);
    });
  });

  var prices = [], priceIdx = {}, noPrice = 0, stockDiff = 0, listStockSeen = false;
  var rows = items.map(function (p) {
    var pr = [];
    (p.salePrices || []).forEach(function (sp) {
      var n = (sp.priceType && sp.priceType.name) || 'Цена';
      if (priceIdx[n] === undefined) { priceIdx[n] = prices.length; prices.push(n); }
      if (sp.value) pr.push([priceIdx[n], money_(sp.value)]);
    });
    var listHasStock = p.stock !== undefined && p.stock !== null, rep = repStock[p.id];
    if (listHasStock) listStockSeen = true;
    if (listHasStock && rep && rep[0] !== p.stock) stockDiff++;
    var stock = listHasStock ? p.stock : (rep ? rep[0] : 0), reserve = listHasStock ? (p.reserve || 0) : (rep ? rep[1] : 0);
    if (!pr.length) noPrice++;
    // [id, название, папка, код/артикул, остаток, резерв, цены, по складам, закупочная, себестоимость, тип]
    return [p.id, p.name || '', p.pathName || '', [p.code, p.article].filter(Boolean).join(' '), stock || 0, reserve || 0, pr, per[p.id] || [],
      (p.buyPrice && p.buyPrice.value) ? money_(p.buyPrice.value) : 0, costs[p.id] || 0, (p.meta && p.meta.type) || 'product'];
  });

  var idx = { at: Date.now(), stores: stores, prices: prices, rows: rows, info: { noPrice: noPrice, stockDiff: stockDiff, listStock: listStockSeen } };
  cachePutBig_('stock3', idx, STOCK_TTL);
  return idx;
}

function toolTovary_(a) {
  var idx = stockIndex_(!!a.obnovit);
  var toks = tokens_(a.zapros), T = toks.length;
  var onlyStock = a.tolko_v_nalichii !== false && !a.tolko_zakonchilis;
  var storeNo = -1;
  if (a.sklad) {
    var want = fold_(a.sklad);
    idx.stores.forEach(function (s, i) { if (storeNo < 0 && fold_(s).indexOf(want) >= 0) storeNo = i; });
    if (storeNo < 0) return { oshibka: 'Склад не найден', sklady: idx.stores };
  }

  // Для каждого товара: сколько слов запроса совпало буква в букву и сколько — с учётом корня слова.
  var scored = [], bestExact = 0, bestAny = 0;
  idx.rows.forEach(function (r) {
    var m = T ? matchInfo_(fold_(r[1] + ' ' + r[2] + ' ' + r[3]), toks) : [0, 0];
    if (T && m[1] === 0) return;
    if (m[0] > bestExact) bestExact = m[0];
    if (m[1] > bestAny) bestAny = m[1];
    scored.push([m[0], m[1], r]);
  });
  // exact — есть товары со всеми словами буква в букву (как раньше); root — все слова совпали только по корню;
  // partial — совпала часть слов, берём товары, где совпало больше всего.
  var mode = !T ? 'all' : bestExact === T ? 'exact' : bestAny === T ? 'root' : 'partial';
  var hits = [], similar = [];
  scored.forEach(function (x) {
    var main = mode === 'all' || (mode === 'exact' ? x[0] === T : mode === 'root' ? x[1] === T : x[1] >= Math.max(1, bestAny));
    var extra = !main && mode === 'exact' && x[1] === T; // те же слова, но в другой форме: «чистящ» → «для чистки»
    if (!main && !extra) return;
    var r = x[2], stock = r[4], reserve = r[5];
    if (storeNo >= 0) {
      stock = 0; reserve = 0;
      r[7].forEach(function (s) { if (s[0] === storeNo) { stock = s[1]; reserve = s[2]; } });
    }
    if (onlyStock && !(stock > 0)) return;
    if (a.tolko_zakonchilis && stock > 0) return;
    (main ? hits : similar).push({ n: x[1], e: x[0], r: r, stock: stock, reserve: reserve });
  });
  var byScore = function (x, y) { return (y.n - x.n) || (y.e - x.e) || (y.stock - x.stock); };
  hits.sort(byScore); similar.sort(byScore);
  similar = similar.slice(0, 8);

  var units = 0, costSum = 0, saleSum = {};
  hits.forEach(function (h) {
    units += h.stock;
    costSum += h.stock * (h.r[9] || 0);
    h.r[6].forEach(function (p) { var n = idx.prices[p[0]]; saleSum[n] = (saleSum[n] || 0) + h.stock * p[1]; });
  });
  var out = {
    dannye_na: Utilities.formatDate(new Date(idx.at), TZ, 'HH:mm'),
    naideno: hits.length, vsego_shtuk: units,
    sebest_ostatka: Math.round(costSum), stoimost_ostatka_po_tsenam: {}
  };
  Object.keys(saleSum).forEach(function (n) { out.stoimost_ostatka_po_tsenam[n] = Math.round(saleSum[n]); });
  if (mode === 'root' && hits.length) out.netochno = 'Буква в букву таких слов в названиях нет. Показаны товары, где слова запроса совпали по корню (например «очистки» — «чистки», «чистящее»). Проверь по смыслу, что это то, о чём спрашивают';
  if (mode === 'partial' && hits.length) out.netochno = 'Точного совпадения по всем словам нет, показаны похожие';
  if (storeNo >= 0) out.sklad = idx.stores[storeNo];

  if (a.spisok_v_chat && hits.length) {
    var lines = hits.slice().sort(function (x, y) { return x.r[1] < y.r[1] ? -1 : x.r[1] > y.r[1] ? 1 : 0; })
      .map(function (h) { return '• ' + h.r[1] + ' — ' + h.stock; });
    var title = (a.zapros ? 'Запрос: ' + a.zapros : 'Все товары') + (storeNo >= 0 ? ' · ' + idx.stores[storeNo] : '') +
      '\nПозиций: ' + hits.length + ', штук: ' + units + ' (на ' + out.dannye_na + ')\n\n';
    EXTRA.push(title + lines.slice(0, 400).join('\n') + (lines.length > 400 ? '\n… и ещё ' + (lines.length - 400) + ' поз. — сузьте запрос (бренд, линейка, фасовка)' : ''));
    out.spisok = 'Полный список (' + hits.length + ' позиций: название — количество) будет отправлен в чат отдельным сообщением сразу после твоего ответа. Не перечисляй позиции, назови только итог.';
    out.primery = hits.slice(0, 5).map(function (h) { return h.r[1] + ' — ' + h.stock; });
    if (similar.length) {
      out.pohozhie_po_kornyu = similar.map(function (h) { return h.r[1] + ' — ' + h.stock; });
      out.pohozhie_poyasnenie = 'Этих товаров в отправляемом списке нет: в их названии те же слова в другой форме. Если по смыслу это то же, о чём спрашивают, — назови их в своём ответе сам';
    }
    return out;
  }

  if (a.gruppirovat === 'papka' || a.gruppirovat === 'papka_verh') {
    var g = {};
    hits.forEach(function (h) {
      var k = h.r[2] || '(без папки)';
      if (a.gruppirovat === 'papka_verh') k = k.split('/')[0];
      g[k] = g[k] || { papka: k, pozitsiy: 0, shtuk: 0, sebest_ostatka: 0 };
      g[k].pozitsiy++; g[k].shtuk += h.stock; g[k].sebest_ostatka += Math.round(h.stock * (h.r[9] || 0));
    });
    var list = Object.keys(g).map(function (k) { return g[k]; }).sort(function (x, y) { return y.shtuk - x.shtuk; });
    out.papok = list.length; out.papki = list.slice(0, 80);
    return out;
  }

  var noPrices = [];
  var describe = function (h) {
    var r = h.r, o = { nazvanie: r[1], papka: r[2], ostatok: h.stock, rezerv: h.reserve, dostupno: h.stock - h.reserve };
    if (r[6].length) { o.tseny = {}; r[6].forEach(function (p) { o.tseny[idx.prices[p[0]]] = p[1]; }); }
    else noPrices.push({ r: r, o: o });
    if (r[9]) {
      o.sebestoimost = r[9];
      if (r[6].length) { o.natsenka_k_sebest_pct = {}; r[6].forEach(function (p) { o.natsenka_k_sebest_pct[idx.prices[p[0]]] = Math.round((p[1] / r[9] - 1) * 100); }); }
    }
    if (r[8]) o.zakupochnaya_tsena = r[8];
    if (storeNo < 0 && r[7].length > 0) { o.po_skladam = {}; r[7].forEach(function (s) { if (s[1]) o.po_skladam[idx.stores[s[0]]] = s[1]; }); }
    return o;
  };
  var limit = lim_(a.limit, 40, 150);
  out.pokazano = Math.min(limit, hits.length);
  out.tovary = hits.slice(0, limit).map(describe);
  if (similar.length) {
    out.pohozhie_po_kornyu = similar.map(describe);
    out.pohozhie_poyasnenie = 'Товары, в названии которых те же слова в другой форме. Если по смыслу это то же, о чём спрашивают, — включи их в ответ наравне с основными; если другое — не упоминай';
  }
  verifyPrices_(idx, noPrices); // пустую цену не принимаем на веру: перечитываем карточку товара
  return out;
}

function toolKontragenty_(a) {
  var limit = lim_(a.limit, 15, 100);
  var params = { limit: limit, order: 'name,asc' };
  if (a.zapros) params.search = a.zapros;
  if (a.gruppa) params.filter = 'tags=' + a.gruppa;
  var j = msGet_('entity/counterparty', params);
  return {
    naideno: (j.meta && j.meta.size) || (j.rows || []).length,
    pokazano: (j.rows || []).length,
    klienty: (j.rows || []).map(function (c) {
      var o = { id: c.id, imya: c.name };
      if (c.phone) o.telefon = c.phone;
      if (c.email) o.pochta = c.email;
      if (c.tags && c.tags.length) o.gruppy = c.tags;
      if (c.actualAddress) o.adres = c.actualAddress;
      if (c.description) o.kommentariy = String(c.description).slice(0, 300);
      if (c.salesAmount) o.summa_prodazh = money_(c.salesAmount);
      if (c.created) o.sozdan = fromMs_(c.created);
      if (c.archived) o.v_arhive = true;
      return o;
    })
  };
}

var DOC_TYPES = ['customerorder', 'demand', 'supply', 'purchaseorder', 'salesreturn', 'purchasereturn', 'move', 'enter', 'loss', 'inventory', 'paymentin', 'paymentout', 'cashin', 'cashout', 'invoiceout', 'invoicein', 'retaildemand'];

function toolDokumenty_(a) {
  if (DOC_TYPES.indexOf(a.tip) < 0) throw new Error('Неизвестный тип документа: ' + a.tip);
  var filter = [];
  if (a.klient_id) filter.push('agent=' + MS + 'entity/counterparty/' + a.klient_id);
  if (a.date_from) filter.push('moment>=' + toMs_(a.date_from, false));
  if (a.date_to) filter.push('moment<=' + toMs_(a.date_to, true));
  var base = { order: 'moment,desc' };
  if (filter.length) base.filter = filter.join(';');
  if (a.poisk) base.search = a.poisk;

  if (a.tolko_itogi || a.razbivka) {
    var needAgents = a.gruppa_klienta || a.razbivka === 'klient' || a.razbivka === 'gruppa';
    var agents = needAgents ? agentIndex_() : null;
    var wantTag = a.gruppa_klienta ? fold_(a.gruppa_klienta) : '';
    var count = 0, sum = 0, seen = 0, total = 0, off = 0, groups = {};
    while (off < 30000) {
      base.limit = 1000; base.offset = off;
      var page = msGet_('entity/' + a.tip, base);
      total = (page.meta && page.meta.size) || 0;
      (page.rows || []).forEach(function (d) {
        seen++;
        var ag = agents && agents[idOf_(d.agent && d.agent.meta && d.agent.meta.href)];
        var tags = (ag && ag[1]) || [];
        if (wantTag && !tags.some(function (t) { return fold_(t) === wantTag; })) return;
        count++; sum += d.sum || 0;
        if (!a.razbivka) return;
        var keys = a.razbivka === 'gruppa' ? (tags.length ? tags : ['(без группы)'])
          : a.razbivka === 'klient' ? [(ag && ag[0]) || '(неизвестный клиент)']
          : [localDay_(d.moment).slice(0, a.razbivka === 'mesyats' ? 7 : 10)];
        keys.forEach(function (k) {
          var g = groups[k] = groups[k] || { nazvanie: k, dokumentov: 0, summa: 0 };
          g.dokumentov++; g.summa += d.sum || 0;
        });
      });
      off += 1000;
      if ((page.rows || []).length < 1000) break;
    }
    var res = { tip: a.tip, dokumentov: count, summa: money_(sum), sredniy_chek: count ? Math.round(sum / count) / 100 : 0 };
    res.period = (a.date_from || 'с начала') + ' — ' + (a.date_to || 'по сейчас');
    if (a.gruppa_klienta) res.gruppa_klienta = a.gruppa_klienta;
    if (a.razbivka) {
      var gl = Object.keys(groups).map(function (k) { groups[k].summa = money_(groups[k].summa); return groups[k]; });
      if (a.razbivka === 'den' || a.razbivka === 'mesyats') gl.sort(function (x, y) { return x.nazvanie < y.nazvanie ? 1 : -1; });
      else gl.sort(function (x, y) { return y.summa - x.summa; });
      res.strok_razbivki = gl.length;
      res.razbivka = gl.slice(0, 62);
      if (a.razbivka === 'gruppa') res.poyasnenie = 'Клиент может состоять в нескольких группах — тогда его заказ посчитан в каждой';
    }
    if (total > seen) res.obrezano = 'Всего документов ' + total + ', просмотрены первые ' + seen;
    return res;
  }

  var MONEY_DOCS = ['paymentin', 'paymentout', 'cashin', 'cashout'];
  var withPos = !!a.s_pozitsiyami && MONEY_DOCS.indexOf(a.tip) < 0;
  base.limit = lim_(a.limit, 20, withPos ? 50 : 100);
  var exp = ['agent', 'state'];
  if (['move'].concat(MONEY_DOCS).indexOf(a.tip) < 0) exp.push('store');
  if (withPos) exp.push('positions.assortment');
  base.expand = exp.join(',');
  if (a.gruppa_klienta) base.limit = 100;
  var j = msGet_('entity/' + a.tip, base);
  var rows = j.rows || [], sumAll = 0, note = '';
  if (a.gruppa_klienta) {
    var wt = fold_(a.gruppa_klienta);
    rows = rows.filter(function (d) { return d.agent && (d.agent.tags || []).some(function (t) { return fold_(t) === wt; }); });
    note = 'Группа отобрана среди последних 100 документов; для точного количества используй tolko_itogi';
    rows = rows.slice(0, lim_(a.limit, 20, 100));
  }
  var docs = rows.map(function (d) {
    sumAll += d.sum || 0;
    var o = { nomer: d.name, data: fromMs_(d.moment), summa: money_(d.sum) };
    if (d.agent && d.agent.name) { o.klient = d.agent.name; o.klient_id = d.agent.id; }
    if (d.state && d.state.name) o.status = d.state.name;
    if (d.store && d.store.name) o.sklad = d.store.name;
    if (d.payedSum !== undefined) o.oplacheno = money_(d.payedSum);
    if (d.shippedSum !== undefined) o.otgruzheno = money_(d.shippedSum);
    if (d.description) o.kommentariy = String(d.description).slice(0, 300);
    if (withPos && d.positions && d.positions.rows) {
      o.pozitsii = d.positions.rows.map(function (p) {
        var x = { tovar: (p.assortment && p.assortment.name) || '?', kol: p.quantity, tsena: money_(p.price) };
        if (p.discount) x.skidka_pct = p.discount;
        return x;
      });
      var size = d.positions.meta && d.positions.meta.size;
      if (size > o.pozitsii.length) o.pozitsiy_vsego = size;
    }
    return o;
  });
  var res2 = { tip: a.tip, naideno: (j.meta && j.meta.size) || docs.length, pokazano: docs.length, summa_pokazannyh: money_(sumAll), dokumenty: docs };
  if (note) { res2.primechanie = note; delete res2.naideno; }
  return res2;
}

/** Все клиенты: id → [имя, группы]. Запоминается на 10 минут. */
function agentIndex_() {
  var cached = cacheGetBig_('agents');
  if (cached) return cached;
  var map = {}, off = 0;
  while (off < 50000) {
    var j = msGet_('entity/counterparty', { limit: 1000, offset: off });
    (j.rows || []).forEach(function (c) { map[c.id] = [c.name || '', c.tags || []]; });
    off += 1000;
    if ((j.rows || []).length < 1000) break;
  }
  cachePutBig_('agents', map, STOCK_TTL);
  return map;
}

/** Время МоегоСклада (Москва) → дата по Еревану, ГГГГ-ММ-ДД. Ереван всегда на час впереди Москвы. */
function localDay_(moment) {
  var m = String(moment || '').match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})/);
  if (!m) return String(moment || '').slice(0, 10);
  return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4] + 1, +m[5])).toISOString().slice(0, 10);
}

function toolProfit_(kind, a) {
  if (!a.date_from || !a.date_to) throw new Error('Нужны date_from и date_to');
  var params = { momentFrom: toMs_(a.date_from, false), momentTo: toMs_(a.date_to, true), limit: 1000, offset: 0 };
  var flt = [];
  if (a.klient_id) flt.push('counterparty=' + MS + 'entity/counterparty/' + a.klient_id);
  if (a.gruppa_klienta) flt.push('agentTag=' + a.gruppa_klienta);
  if (flt.length) params.filter = flt.join(';');
  var rows = [];
  while (params.offset < 20000) {
    var j = msGet_('report/profit/' + kind, params);
    rows = rows.concat(j.rows || []);
    if ((j.rows || []).length < 1000) break;
    params.offset += 1000;
  }
  var byProduct = kind === 'byproduct';
  var paths = {};
  if (byProduct) { try { stockIndex_().rows.forEach(function (r) { paths[r[0]] = r[2]; }); } catch (e) { /* без папок */ } }
  var toks = tokens_(a.zapros);

  var list = [];
  rows.forEach(function (r) {
    var ent = byProduct ? r.assortment : r.counterparty;
    var o = { nazvanie: (ent && ent.name) || '?' };
    if (byProduct) o.papka = paths[idOf_(ent && ent.meta && ent.meta.href)] || '';
    else o.klient_id = idOf_(ent && ent.meta && ent.meta.href);
    if (toks.length && matchCount_(fold_(o.nazvanie + ' ' + (o.papka || '')), toks) < toks.length) return;
    Object.keys(r).forEach(function (k) {
      if (typeof r[k] !== 'number') return;
      o[k] = /(sum|price|cost|profit|check)$/i.test(k) ? money_(r[k]) : Math.round(r[k] * 1000) / 1000;
    });
    list.push(o);
  });

  var total = { sellQuantity: 0, sellSum: 0, returnSum: 0 };
  list.forEach(function (o) { total.sellQuantity += o.sellQuantity || 0; total.sellSum += o.sellSum || 0; total.returnSum += o.returnSum || 0; });
  var out = {
    period: a.date_from + ' — ' + a.date_to, poyasnenie: 'sell* — продажи, return* — возвраты; Sum — сумма в драмах, Quantity — штуки',
    strok: list.length, itogo: { prodano_shtuk: Math.round(total.sellQuantity * 1000) / 1000, summa_prodazh: Math.round(total.sellSum * 100) / 100, summa_vozvratov: Math.round(total.returnSum * 100) / 100 }
  };

  if (byProduct && a.gruppirovat === 'papka') {
    var g = {};
    list.forEach(function (o) {
      var k = o.papka || '(без папки)';
      g[k] = g[k] || { papka: k, tovarov: 0, sellQuantity: 0, sellSum: 0 };
      g[k].tovarov++; g[k].sellQuantity += o.sellQuantity || 0; g[k].sellSum += o.sellSum || 0;
    });
    var gl = Object.keys(g).map(function (k) { g[k].sellSum = Math.round(g[k].sellSum * 100) / 100; return g[k]; })
      .sort(function (x, y) { return y.sellSum - x.sellSum; });
    out.papok = gl.length; out.papki = gl.slice(0, 80);
    return out;
  }

  list.sort(function (x, y) { return (y.sellSum || 0) - (x.sellSum || 0); });
  var limit = lim_(a.limit, 30, 150);
  out.pokazano = Math.min(limit, list.length);
  out.stroki = list.slice(0, limit);
  return out;
}

/* Прибыль по сделкам: отгрузки с себестоимостью позиций на момент отгрузки (fields=stock). */

function fmtNum_(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ' '); }

function toolDeals_(a) {
  var started = Date.now();
  var filter = [];
  if (a.klient_id) filter.push('agent=' + MS + 'entity/counterparty/' + a.klient_id);
  if (a.date_from) filter.push('moment>=' + toMs_(a.date_from, false));
  if (a.date_to) filter.push('moment<=' + toMs_(a.date_to, true));
  var page = function (off) {
    var p = { fields: 'stock', expand: 'positions,agent', limit: 100, offset: off, order: 'moment,desc' };
    if (filter.length) p.filter = filter.join(';');
    return p;
  };

  var MAX_DOCS = 3000;
  var first = msGet_('entity/demand', page(0));
  var total = (first.meta && first.meta.size) || 0;
  var docs = (first.rows || []).slice(), offs = [], stopped = false;
  for (var off = 100; off < total && off < MAX_DOCS; off += 100) offs.push(off);
  for (var i = 0; i < offs.length; i += 4) {
    if (Date.now() - started > 150000) { stopped = true; break; }
    msFetchAll_(offs.slice(i, i + 4).map(function (o) { return { path: 'entity/demand', params: page(o) }; }))
      .forEach(function (j) { docs = docs.concat(j.rows || []); });
  }

  // Названия товаров и их нынешняя себестоимость — из выгрузки номенклатуры.
  var names = {}, paths = {}, curCost = {};
  try { stockIndex_().rows.forEach(function (r) { names[r[0]] = r[1]; paths[r[0]] = r[2]; curCost[r[0]] = r[9] || 0; }); } catch (e) { /* без названий */ }

  // В API не сказано, себестоимость в позиции — за единицу или за всю позицию. Определяем по данным:
  // сравниваем с нынешней себестоимостью товара там, где в позиции больше одной штуки.
  var voteUnit = 0, voteTotal = 0;
  docs.forEach(function (d) {
    ((d.positions && d.positions.rows) || []).forEach(function (p) {
      var c = p.stock && p.stock.cost, q = p.quantity || 0;
      var c0 = (curCost[idOf_(p.assortment && p.assortment.meta && p.assortment.meta.href)] || 0) * 100;
      if (!(c > 0) || !(c0 > 0) || q < 2) return;
      if (Math.abs(c - c0) <= Math.abs(c - c0 * q)) voteUnit++; else voteTotal++;
    });
  });
  var perUnit = voteTotal <= voteUnit;

  var wantTag = a.gruppa_klienta ? fold_(a.gruppa_klienta) : '';
  var deals = [], lines = [], sumRev = 0, sumCost = 0, noCost = 0, lossCount = 0, lossSum = 0, lineLossCount = 0, lineLossSum = 0;
  var toks = tokens_(a.zapros);
  docs.forEach(function (d) {
    var tags = (d.agent && d.agent.tags) || [];
    if (wantTag && !tags.some(function (t) { return fold_(t) === wantTag; })) return;
    var rows = (d.positions && d.positions.rows) || [], cost = 0, pos = [];
    rows.forEach(function (p) {
      var q = p.quantity || 0, c = p.stock && p.stock.cost;
      var rev = q * (p.price || 0) * (1 - (p.discount || 0) / 100);
      if (!(c > 0)) { noCost++; c = 0; }
      var pc = perUnit ? c * q : c;
      cost += pc;
      var pid = idOf_(p.assortment && p.assortment.meta && p.assortment.meta.href);
      pos.push({ id: pid, q: q, rev: rev, cost: pc });
      if (rev - pc < 0) { lineLossCount++; lineLossSum += rev - pc; }
      if (!toks.length || matchCount_(fold_((names[pid] || '') + ' ' + (paths[pid] || '')), toks) === toks.length) {
        lines.push({ nomer: d.name, moment: d.moment, klient: (d.agent && d.agent.name) || '', id: pid, q: q, rev: rev, cost: pc, profit: rev - pc });
      }
    });
    var rev = d.sum || 0, profit = rev - cost;
    var size = d.positions && d.positions.meta && d.positions.meta.size;
    var deal = { nomer: d.name, moment: d.moment, klient: (d.agent && d.agent.name) || '', rev: rev, cost: cost, profit: profit, pos: pos, partial: size > rows.length };
    sumRev += rev; sumCost += cost;
    if (profit < 0) { lossCount++; lossSum += profit; }
    deals.push(deal);
  });

  var byLine = a.uroven === 'stroka';
  var picked = (byLine ? lines : deals).filter(function (x) { return !a.tolko_ubytochnye || x.profit < 0; });
  if (a.sortirovka === 'pribyl') picked.sort(function (x, y) { return y.profit - x.profit; });
  else if (a.sortirovka === 'data') picked.sort(function (x, y) { return x.moment < y.moment ? 1 : -1; });
  else picked.sort(function (x, y) { return x.profit - y.profit; });

  var out = {
    period: (a.date_from || 'с начала') + ' — ' + (a.date_to || 'по сейчас'),
    poyasnenie: 'Сделка = отгрузка. Выручка — сумма отгрузки, себестоимость — на момент отгрузки, всё в драмах',
    sdelok: deals.length, vyruchka: money_(sumRev), sebestoimost: money_(sumCost), pribyl: money_(sumRev - sumCost),
    marzha_pct: sumRev ? Math.round((sumRev - sumCost) / sumRev * 1000) / 10 : 0,
    ubytochnyh_sdelok: lossCount, summa_ubytka_po_sdelkam: money_(-lossSum),
    strok_nizhe_sebest: lineLossCount, summa_ubytka_po_strokam: money_(-lineLossSum),
    sebest_v_dannyh: (voteUnit + voteTotal) ? (perUnit ? 'за единицу' : 'за всю позицию') + ' (определено по ' + (voteUnit + voteTotal) + ' позициям)' : 'не удалось проверить, принято «за единицу»'
  };
  if (a.gruppa_klienta) out.gruppa_klienta = a.gruppa_klienta;
  if (noCost) out.pozitsiy_bez_sebest = noCost + ' — у них себестоимость в МоёмСкладе нулевая или не указана, в расчёте они идут с нулевой себестоимостью';
  if (total > docs.length) out.obrezano = 'Всего отгрузок ' + total + ', просмотрены последние ' + docs.length + (stopped ? ' (не хватило времени)' : '') + ' — сузь период';

  var viewLine = function (x) {
    var o = { nomer: x.nomer, data: fromMs_(x.moment), klient: x.klient, tovar: names[x.id] || '?', kol: x.q,
      tsena_prodazhi: x.q ? money_(x.rev / x.q) : 0, sebest_ed: x.q ? money_(x.cost / x.q) : 0, pribyl: money_(x.profit) };
    return o;
  };
  var view = function (x) {
    if (byLine) return viewLine(x);
    var o = { nomer: x.nomer, data: fromMs_(x.moment), klient: x.klient, vyruchka: money_(x.rev), sebestoimost: money_(x.cost), pribyl: money_(x.profit) };
    if (x.rev) o.marzha_pct = Math.round(x.profit / x.rev * 1000) / 10;
    if (x.partial) o.nepolnyi = 'в отгрузке больше 100 позиций, посчитаны первые 100';
    var worst = x.pos.filter(function (p) { return p.rev - p.cost < 0; }).sort(function (p, q) { return (p.rev - p.cost) - (q.rev - q.cost); }).slice(0, 3);
    if (worst.length) o.pozitsii_v_minus = worst.map(function (p) {
      return { tovar: names[p.id] || '?', kol: p.q, tsena_prodazhi: p.q ? money_(p.rev / p.q) : 0, sebest_ed: p.q ? money_(p.cost / p.q) : 0, pribyl: money_(p.rev - p.cost) };
    });
    return o;
  };

  if (a.spisok_v_chat && picked.length) {
    var out_lines = picked.slice(0, 300).map(function (x) {
      if (byLine) {
        return '• №' + x.nomer + ' · ' + fromMs_(x.moment).slice(0, 10) + ' · ' + (names[x.id] || '?') + ' — ' + x.q + ' шт по ' + fmtNum_(x.q ? x.rev / x.q / 100 : 0) +
          ', себест. ' + fmtNum_(x.q ? x.cost / x.q / 100 : 0) + ', ' + (x.profit < 0 ? 'убыток ' : 'прибыль ') + fmtNum_(Math.abs(x.profit) / 100) + ' ֏';
      }
      return '• №' + x.nomer + ' · ' + fromMs_(x.moment).slice(0, 10) + ' · ' + (x.klient || 'без клиента') + ' — выручка ' + fmtNum_(x.rev / 100) +
        ', себест. ' + fmtNum_(x.cost / 100) + ', ' + (x.profit < 0 ? 'убыток ' : 'прибыль ') + fmtNum_(Math.abs(x.profit) / 100) + ' ֏';
    });
    EXTRA.push((byLine ? (a.tolko_ubytochnye ? 'Строки ниже себестоимости' : 'Строки отгрузок') : (a.tolko_ubytochnye ? 'Убыточные сделки' : 'Сделки')) + ' · ' + out.period + (a.zapros ? ' · ' + a.zapros : '') + '\nВсего в списке: ' + picked.length + '\n\n' + out_lines.join('\n') +
      (picked.length > 300 ? '\n… и ещё ' + (picked.length - 300) + ' — сузьте период' : ''));
    out.spisok = 'Полный список (' + picked.length + (byLine ? ' строк' : ' сделок') + ') будет отправлен в чат отдельным сообщением сразу после твоего ответа. Не перечисляй его целиком: назови итоги и 3–5 самых заметных сделок.';
  }
  var limit = lim_(a.limit, a.spisok_v_chat ? 10 : 30, 100);
  out.otobrano = picked.length; out.pokazano = Math.min(limit, picked.length);
  out[byLine ? 'stroki' : 'sdelki'] = picked.slice(0, limit).map(view);
  return out;
}

function toolSvodka_(a) {
  if (['day', 'week', 'month'].indexOf(a.period) < 0) throw new Error('period: day, week или month');
  var j = msGet_('report/dashboard/' + a.period, {});
  var walk = function (o) {
    if (Array.isArray(o)) return o.map(walk);
    if (o && typeof o === 'object') {
      var r = {};
      Object.keys(o).forEach(function (k) {
        if (k === 'meta' || k === 'context') return;
        r[k] = (typeof o[k] === 'number' && !/count/i.test(k)) ? money_(o[k]) : walk(o[k]);
      });
      return r;
    }
    return o;
  };
  var out = walk(j);
  out.poyasnenie = 'sales — продажи, orders — заказы, money — деньги; amount, income, outcome, balance — в драмах; movementAmount — изменение к прошлому периоду';
  return out;
}

function toolRaw_(a) {
  var path = String(a.path || '').replace(/^\/+/, '').replace(/^api\/remap\/1\.2\//, '');
  if (!/^(entity|report|audit|context)\/[\w\-\/]+$/.test(path)) throw new Error('path должен начинаться с entity/, report/, audit/ или context/');
  var params = {};
  Object.keys(a.params || {}).forEach(function (k) { params[k] = a.params[k]; });
  if (!params.limit && !/[0-9a-f]{8}-[0-9a-f-]{27}/i.test(path)) params.limit = 50;
  var slim = function (o, depth) {
    if (Array.isArray(o)) return o.map(function (x) { return slim(x, depth + 1); });
    if (o && typeof o === 'object') {
      var r = {};
      Object.keys(o).forEach(function (k) {
        if (k === 'context' || k === 'group' || k === 'accountId' || k === 'shared' || k === 'files' || k === 'images') return;
        if (k === 'meta') {
          if (depth === 0) r.vsego = o.meta.size;
          else if (Object.keys(o).length === 1) r.id = idOf_(o.meta.href);
          return;
        }
        r[k] = slim(o[k], depth + 1);
      });
      return r;
    }
    return o;
  };
  return slim(msGet_(path, params), 0);
}

/* ───────────────────────── МойСклад: только чтение ───────────────────────── */

function msUrl_(path, params) {
  var q = [];
  Object.keys(params || {}).forEach(function (k) {
    var v = params[k];
    if (v === undefined || v === null || v === '') return;
    q.push(encodeURIComponent(k) + '=' + encodeURIComponent(v));
  });
  return MS + path + (q.length ? '?' + q.join('&') : '');
}

/** Единственное место, где скрипт обращается к МоемуСкладу. Метод всегда GET. */
function msRequest_(path, params) {
  return {
    url: msUrl_(path, params), method: 'get', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + prop_('MS_TOKEN'), 'Accept-Encoding': 'gzip' }
  };
}

function msParse_(resp) {
  var code = resp.getResponseCode(), text;
  try { text = resp.getContentText(); JSON.parse(text); }
  catch (e) { try { text = Utilities.ungzip(resp.getBlob().setContentType('application/x-gzip')).getDataAsString(); } catch (e2) { text = text || ''; } }
  var j = null;
  try { j = JSON.parse(text); } catch (e) { /* не JSON */ }
  if (code >= 400 || !j) {
    var why = j && j.errors ? j.errors.map(function (x) { return x.error; }).join('; ') : String(text).slice(0, 200);
    var err = new Error('МойСклад ' + code + ': ' + why);
    err.code = code;
    throw err;
  }
  return j;
}

function msGet_(path, params) {
  var lastErr;
  for (var i = 0; i < 3; i++) {
    try {
      var req = msRequest_(path, params);
      return msParse_(UrlFetchApp.fetch(req.url, req));
    } catch (e) {
      lastErr = e;
      if (e.code && e.code !== 429 && e.code < 500) break;
      Utilities.sleep(1500 * (i + 1));
    }
  }
  throw lastErr;
}

/** Несколько запросов одновременно; неудачные повторяются по одному. */
function msFetchAll_(list) {
  var out = [];
  for (var from = 0; from < list.length; from += 4) { // МойСклад разрешает не больше 5 запросов одновременно
    var part = list.slice(from, from + 4);
    var resps = UrlFetchApp.fetchAll(part.map(function (x) { return msRequest_(x.path, x.params); }));
    resps.forEach(function (r, i) {
      try { out.push(msParse_(r)); } catch (e) { out.push(msGet_(part[i].path, part[i].params)); }
    });
  }
  return out;
}

/** Дата Еревана → время МоегоСклада (московское). */
function toMs_(date, end) {
  var m = String(date || '').match(/^(\d{4}-\d{2}-\d{2})/);
  if (!m) throw new Error('Дата должна быть в виде ГГГГ-ММ-ДД: ' + date);
  var d = Utilities.parseDate(m[1] + (end ? ' 23:59:59' : ' 00:00:00'), TZ, 'yyyy-MM-dd HH:mm:ss');
  return Utilities.formatDate(d, MS_TZ, 'yyyy-MM-dd HH:mm:ss');
}
function fromMs_(moment) {
  try {
    var d = Utilities.parseDate(String(moment).slice(0, 19), MS_TZ, 'yyyy-MM-dd HH:mm:ss');
    return Utilities.formatDate(d, TZ, 'dd.MM.yyyy HH:mm');
  } catch (e) { return String(moment || ''); }
}

/* ───────────────────────── Память на время ───────────────────────── */

function cachePutBig_(key, obj, ttl) {
  try {
    var cache = CacheService.getScriptCache();
    var s = JSON.stringify(obj), size = 30000, n = Math.ceil(s.length / size);
    for (var i = 0; i < n; i += 4) {
      var part = {};
      for (var k = i; k < Math.min(i + 4, n); k++) part[key + ':' + k] = s.substr(k * size, size);
      cache.putAll(part, ttl);
    }
    cache.put(key + ':n', String(n), ttl);
  } catch (e) { Logger.log('cachePutBig_: ' + e); }
}
function cacheGetBig_(key) {
  try {
    var cache = CacheService.getScriptCache();
    var n = parseInt(cache.get(key + ':n'), 10);
    if (!(n > 0)) return null;
    var keys = [];
    for (var i = 0; i < n; i++) keys.push(key + ':' + i);
    var got = cache.getAll(keys), s = '';
    for (var k = 0; k < n; k++) { if (got[keys[k]] === undefined || got[keys[k]] === null) return null; s += got[keys[k]]; }
    return JSON.parse(s);
  } catch (e) { return null; }
}

/* ───────────────────────── Telegram ───────────────────────── */

function tg_(method, payload) {
  try {
    var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('BOT_TOKEN') + '/' + method, {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify(payload)
    });
    return JSON.parse(r.getContentText());
  } catch (e) { return { ok: false, description: String(e) }; }
}

function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

/** Ответ ИИ → безопасный HTML для Telegram: остаются только <b>, <i>, <code>. */
function html_(s) {
  s = String(s || '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
  s = s.replace(/\*\*([^*\n]+)\*\*/g, '<b>$1</b>').replace(/^#{1,4}\s*(.+)$/gm, '<b>$1</b>').replace(/^\s*[-*]\s+/gm, '• ');
  s = esc_(s).replace(/&lt;(\/?)(b|i|code)&gt;/gi, '<$1$2>').replace(/&lt;(\/?)strong&gt;/gi, '<$1b>').replace(/&lt;(\/?)em&gt;/gi, '<$1i>');
  return s;
}
function plain_(s) { return String(s).replace(/<\/?(b|i|code)>/gi, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&'); }

function chunks_(s, size) {
  var out = [];
  while (s.length > size) {
    var cut = s.lastIndexOf('\n', size);
    if (cut < size * 0.5) cut = size;
    out.push(s.slice(0, cut)); s = s.slice(cut).replace(/^\n+/, '');
  }
  if (s) out.push(s);
  return out;
}

function send_(msg, html) {
  return tg_('sendMessage', { chat_id: msg.chat.id, text: html, parse_mode: 'HTML', disable_web_page_preview: true,
    reply_to_message_id: msg.message_id, allow_sending_without_reply: true });
}

function deliver_(msg, waitId, answer) {
  var parts = chunks_(html_(answer), 3800);
  if (!parts.length) parts = ['Пустой ответ.'];
  parts.forEach(function (p, i) {
    var r;
    if (i === 0 && waitId) {
      r = tg_('editMessageText', { chat_id: msg.chat.id, message_id: waitId, text: p, parse_mode: 'HTML', disable_web_page_preview: true });
      if (!r.ok) r = tg_('editMessageText', { chat_id: msg.chat.id, message_id: waitId, text: plain_(p), disable_web_page_preview: true });
      if (r.ok) return;
    }
    var base = { chat_id: msg.chat.id, disable_web_page_preview: true };
    if (i === 0) { base.reply_to_message_id = msg.message_id; base.allow_sending_without_reply = true; }
    base.text = p; base.parse_mode = 'HTML';
    r = tg_('sendMessage', base);
    if (!r.ok) { delete base.parse_mode; base.text = plain_(p); tg_('sendMessage', base); }
  });
}

function log_(msg, who, question, used, started, answer, usd) {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Журнал');
    if (!sh) return;
    logHeader_(sh);
    sh.appendRow([
      Utilities.formatDate(new Date(), TZ, 'dd.MM.yyyy HH:mm:ss'),
      msg.chat.title || 'личка', who, String(question).slice(0, 1000),
      used.join('\n').slice(0, 3000), Math.round((Date.now() - started) / 1000), plain_(String(answer)).slice(0, 1500),
      USAGE.inp + ' / ' + USAGE.out, Math.round((usd || 0) * 10000) / 10000,
      MODELS.join(' + ')
    ]);
  } catch (e) { Logger.log('log_: ' + e); }
}

/** Дописывает в шапку «Журнала» недостающие столбцы в конце (если nastroit после обновления не запускали). Занятые ячейки не трогает. */
function logHeader_(sh) {
  try {
    var from = 8, n = LOG_HEADER.length - from + 1; // «Токены», «≈ $», «Модель»
    var rng = sh.getRange(1, from, 1, n), have = rng.getValues()[0], changed = false;
    for (var i = 0; i < n; i++) if (!String(have[i] || '').trim()) { have[i] = LOG_HEADER[from - 1 + i]; changed = true; }
    if (changed) rng.setValues([have]).setFontWeight('bold');
  } catch (e) { Logger.log('logHeader_: ' + e); }
}
