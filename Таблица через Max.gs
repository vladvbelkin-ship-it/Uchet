/**
 * Отправляет в группу MAX ровную таблицу моноширинным шрифтом (<pre>).
 * tableData: массив массивов, первая строка - заголовок.
 * Числовые колонки (правый столбец-индексы с 0) выравниваются вправо.
 */
function testTableToGroup() {
  const tableData = [
    ['Дата',       'Услуга',    'Сумма',  'Баланс'],
    ['17.04.2026', 'НейроМасс', '-2900',  '-2900'],
    ['17.04.2026', 'Опл.',      '+14500', '11600'],
    ['20.04.2026', 'НейроМасс', '-2900',  '8700'],
    ['16.05.2026', 'СМК',       '-2900',  '2900']
  ];
  const rightCols = [2, 3]; // колонки "Сумма" и "Баланс" - вправо

  // 1) ширина каждой колонки = длина самой длинной ячейки
  const widths = tableData[0].map((_, c) =>
    Math.max(...tableData.map(r => String(r[c] || '').length))
  );

  // 2) собираем строки: текст влево, числа вправо
  const lines = tableData.map((row, r) => {
    const cells = row.map((cell, c) => {
      const s = String(cell || '');
      const right = rightCols.indexOf(c) !== -1 && r > 0;
      return right ? s.padStart(widths[c]) : s.padEnd(widths[c]);
    });
    return cells.join('  ').replace(/\s+$/, '');
  });

  const body = lines.join('\n');

  // 3) экранируем спецсимволы HTML и оборачиваем в <pre>
  const html = '<pre>' + body
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    + '</pre>';

  // 4) отправка через вашу РАБОТАЮЩУЮ функцию
  sendMessageToMAXGroup(html, ACCESS_MAX_TOKEN, MAX_CHAT_ID, { format: 'html' });
}

/**
 * Диагностика 404: проверяем чат и разные варианты форматирования подряд.
 * Результат смотрите в логе — покажите его целиком.
 */
function diagnoseTable404() {
  const BASE = 'https://platform-api.max.ru';
  const send = (label, text, format) => {
    const res = UrlFetchApp.fetch(
      `${BASE}/messages?chat_id=${encodeURIComponent(MAX_CHAT_ID)}`,
      {
        method: 'post',
        headers: { Authorization: ACCESS_MAX_TOKEN, 'Content-Type': 'application/json' },
        payload: JSON.stringify({ text: text, format: format }),
        muteHttpExceptions: true
      }
    );
    Logger.log(`${label} → ${res.getResponseCode()} ${res.getContentText().slice(0, 150)}`);
    Utilities.sleep(700); // лимит отправки — не чаще 2 сообщений в секунду
  };

  // 0) Жив ли чат для бота вообще
  const chat = UrlFetchApp.fetch(`${BASE}/chats/${MAX_CHAT_ID}`, {
    headers: { Authorization: ACCESS_MAX_TOKEN },
    muteHttpExceptions: true
  });
  Logger.log(`GET /chats/${MAX_CHAT_ID} → ${chat.getResponseCode()} ${chat.getContentText().slice(0, 200)}`);

  // 1) Простой текст — ваш «известно рабочий» сценарий
  send('1 plain', 'Тест связи ' + new Date().toLocaleTimeString(), 'html');

  // 2) Простой html-тег (как в напоминании — <a> работает)
  send('2 html bold', '<b>жирный тест</b>', 'html');

  // 3) <pre> одной строкой
  send('3 pre single', '<pre>одна строка</pre>', 'html');

  // 4) <pre> с переносами строк (как в таблице)
  send('4 pre multi', '<pre>строка 1\nстрока 2\n   выровнено</pre>', 'html');

  // 5) Моноширинный через markdown
  send('5 markdown code', '`код`', 'markdown');

  // 6) Мини-таблица html
  send('6 table html', '<pre>Дата  Услуга  Сумма\n17.04  Масс  -2900\n17.04  Опл.  +14500</pre>', 'html');
}

/**
 * Отправляет МНЕ (по user_id) компактную таблицу в <pre>.
 * Оптимизирована под узкий экран: зазор 1 пробел, короткие даты, узкие колонки.
 */
/**
 * Отправляет МНЕ (по user_id) компактную таблицу в <pre>.
 * Самодостаточная: строит таблицу и отправляет сама.
 */
function testTableToMe() {
  const USER_ID = '154905233'; // ваш личный user_id в MAX

  const tableData = [
    ['Дата',     'Услуга',    'Сумма',  'Баланс'],
    ['17.04', 'НТМ', '-2900',  '-2900'],
    ['17.04', 'Опл.',      '+14500', '11600'],
    ['20.04', 'НТМ', '-2900',  '8700'],
    ['16.05', 'СМК',       '-2900',  '2900']
  ];
  const rightCols = [2, 3]; // Сумма и Баланс - вправо

  // 1) ширина каждой колонки = длина самой длинной ячейки
  const widths = tableData[0].map((_, c) =>
    Math.max(...tableData.map(r => String(r[c] || '').length))
  );

  // 2) собираем строки: текст влево, числа вправо, зазор 1 пробел
  const lines = tableData.map((row, r) => {
    const cells = row.map((cell, c) => {
      const s = String(cell || '');
      const right = rightCols.indexOf(c) !== -1 && r > 0;
      return right ? s.padStart(widths[c]) : s.padEnd(widths[c]);
    });
    return cells.join(' ').replace(/\s+$/, '');
  });

  // 3) экранируем HTML и оборачиваем в <pre>
  const html = '<pre>' + lines.join('\n')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    + '</pre>';

  // 4) отправка в личку по user_id (по образцу вашего рабочего sendMessageToMAXGroup)
  const url = `https://platform-api.max.ru/messages?user_id=${encodeURIComponent(USER_ID)}`;
  const options = {
    method: 'post',
    headers: {
      'Authorization': ACCESS_MAX_TOKEN,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify({ text: html, format: 'html' }),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);
  const statusCode = response.getResponseCode();
  Logger.log(`Ответ API: ${statusCode} ${response.getContentText()}`);

  if (statusCode !== 200 && statusCode !== 201) {
    throw new Error(`Не удалось отправить: ${statusCode} - ${response.getContentText()}`);
  }
  Logger.log('✅ Таблица отправлена пользователю ' + USER_ID);
}

function diagnoseMaxId() {
  // 1) Чей токен: кто бот
  const me = UrlFetchApp.fetch('https://platform-api.max.ru/me', {
    headers: { Authorization: ACCESS_MAX_TOKEN }, muteHttpExceptions: true
  });
  Logger.log('ME → ' + me.getResponseCode() + ' ' + me.getContentText());

  // 2) Какие диалоги реально видит этот бот
  const chats = UrlFetchApp.fetch('https://platform-api.max.ru/chats', {
    headers: { Authorization: ACCESS_MAX_TOKEN }, muteHttpExceptions: true
  });
  Logger.log('CHATS → ' + chats.getResponseCode() + ' ' + chats.getContentText().slice(0, 1500));
}

function getMyMaxUserId() {
  const res = UrlFetchApp.fetch('https://platform-api.max.ru/updates', {
    headers: { Authorization: ACCESS_MAX_TOKEN }, muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  const body = res.getContentText();
  Logger.log('UPDATES → ' + code);

  if (code !== 200) { Logger.log(body.slice(0, 500)); return; }

  const updates = JSON.parse(body).updates || [];
  if (updates.length === 0) {
    Logger.log('Событий нет — напишите боту «Перемена» в MAX и запустите ещё раз.');
    return;
  }

  updates.forEach(u => {
    const msg = u.message || {};
    const sender = msg.sender || {};
    if (sender.user_id) {
      Logger.log(`[msg] от user_id=${sender.user_id} (${sender.name || 'без имени'})`);
    }
  });
}

function detachWebhook() {
  const BASE = 'https://platform-api.max.ru';
  const auth = { Authorization: ACCESS_MAX_TOKEN, 'Content-Type': 'application/json' };

  const sub = UrlFetchApp.fetch(BASE + '/subscriptions', { headers: auth, muteHttpExceptions: true });
  Logger.log('SUBS → ' + sub.getResponseCode() + ' ' + sub.getContentText());

  if (sub.getResponseCode() === 200) {
    const data = JSON.parse(sub.getContentText());
    const subs = data.subscriptions || [];
    if (subs.length === 0) {
      Logger.log('Вебхука нет — тогда просто напишите боту «Перемена» и запустите /updates ещё раз.');
      return;
    }
    // сохраняем конфиг подписки, чтобы вернуть всё как было
    PropertiesService.getScriptProperties().setProperty('MAX_SUB_BACKUP', JSON.stringify(subs[0]));
    const del = UrlFetchApp.fetch(
      BASE + '/subscriptions?url=' + encodeURIComponent(subs[0].url),
      { method: 'delete', headers: auth, muteHttpExceptions: true }
    );
    Logger.log('DELETE → ' + del.getResponseCode() + ' ' + del.getContentText());
    Logger.log('Вебхук снят. СЕЙЧАС напишите боту «Перемена» любое сообщение в MAX, затем запустите catchMyUserId.');
  }
}
function catchMyUserId() {
  const BASE = 'https://platform-api.max.ru';
  const auth = { Authorization: ACCESS_MAX_TOKEN, 'Content-Type': 'application/json' };

  const res = UrlFetchApp.fetch(BASE + '/updates', { headers: auth, muteHttpExceptions: true });
  Logger.log('UPDATES → ' + res.getResponseCode());
  if (res.getResponseCode() !== 200) { Logger.log(res.getContentText()); return; }

  const updates = JSON.parse(res.getContentText()).updates || [];
  if (updates.length === 0) { Logger.log('Пусто — напишите боту сообщение и запустите заново.'); return; }

  let myId = null;
  updates.forEach(u => {
    const msg = u.message || {};
    const sender = msg.sender || {};
    if (sender.user_id) {
      Logger.log(`[msg] от user_id=${sender.user_id} (${sender.name || 'без имени'})`);
      myId = sender.user_id;
    } else {
      Logger.log(`[${u.update_type}]`);
    }
  });

  // возвращаем вебхук на место
  const backup = PropertiesService.getScriptProperties().getProperty('MAX_SUB_BACKUP');
  if (backup) {
    const cfg = JSON.parse(backup);
    const restore = UrlFetchApp.fetch(BASE + '/subscriptions', {
      method: 'post', headers: auth,
      payload: JSON.stringify({ url: cfg.url, chat_types: cfg.chat_types || ['dialog', 'group', 'channel'] })
    });
    Logger.log('RESTORE → ' + restore.getResponseCode() + ' ' + restore.getContentText());
    Logger.log('✅ Вебхук возвращён, бот снова работает как раньше.');
  }
}
