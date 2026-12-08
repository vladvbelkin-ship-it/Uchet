// ===== НАСТРОЙКИ =====
const MAX_TOKEN = PropertiesService.getScriptProperties().getProperty('ACCESS_MAX_TOKEN_PLATEZH');
const SHEET_ID = PropertiesService.getScriptProperties().getProperty('SHEET_ID_MAIN'); // твой существующий ID
const LOG_SHEET_NAME = 'Логи';
const SESSION_TTL = 3600; // 1 час


function testDriveScope() {
  const token = ScriptApp.getOAuthToken();
  const resp = UrlFetchApp.fetch('https://www.googleapis.com/drive/v2/files?maxResults=1', {
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });
  Logger.log('Код: ' + resp.getResponseCode());
  Logger.log(resp.getContentText().slice(0, 300));
}


// ===== ЛОГИРОВАНИЕ В ТАБЛИЦУ =====
function log_(msg) {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sheet = ss.getSheetByName(LOG_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(LOG_SHEET_NAME);
      sheet.appendRow(['Время', 'Событие']);
    }
    sheet.appendRow([new Date(), String(msg)]);
  } catch (err) {}
}


// ===== СЕССИИ =====
function getSession_(chatId) {
  try {
    const raw = CacheService.getScriptCache().get('sess_' + chatId);
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

function saveSession_(chatId, session) {
  try {
    CacheService.getScriptCache().put('sess_' + chatId, JSON.stringify(session), SESSION_TTL);
  } catch (e) {
    log_('Ошибка сохранения сессии: ' + e);
  }
}

function clearSession_(chatId) {
  try { CacheService.getScriptCache().remove('sess_' + chatId); } catch (e) {}
}


// ===== ПРИЁМ ЗАПРОСОВ ОТ MAX =====
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      log_('Пустой запрос');
      return ContentService.createTextOutput('OK');
    }

    const raw = e.postData.contents;
    log_('Входящие данные от MAX: ' + raw);

    const event = JSON.parse(raw);
    if (event.update_type !== 'message_created') {
      return ContentService.createTextOutput('OK');
    }

    const message = event.message;
    if (!message) {
      log_('message не найден');
      return ContentService.createTextOutput('OK');
    }

    const chatId = message.recipient && message.recipient.chat_id;
    if (!chatId) {
      log_('chatId не найден');
      return ContentService.createTextOutput('OK');
    }

    let body = message.body || {};
    let text = body.text || '';
    let attachments = body.attachments || [];

    // Пересланное сообщение
    const fwd = message.link && message.link.message;
    if (fwd) {
      const fwdSource = fwd.body || fwd;
      const fwdAttachments = (fwdSource.body && fwdSource.body.attachments) || fwdSource.attachments || [];
      if (fwdAttachments.length > 0) {
        attachments = fwdAttachments;
        const fwdSender = fwd.sender || {};
        const sourceName = (fwdSender.name ||
          ((fwdSender.first_name || '') + ' ' + (fwdSender.last_name || ''))).trim() || 'неизвестный отправитель';
        log_('Получена пересылка от: ' + sourceName + ' (вложений: ' + fwdAttachments.length + ')');
      }
      if (!text) text = fwdSource.text || '';
    }

    // 1. Вложение — распознаём и обрабатываем как платёж
    if (attachments.length > 0) {
      const att = attachments.find(function (a) {
        return a.type === 'image' || a.type === 'file';
      });
      if (!att) {
        sendMaxMessage(chatId, 'Пока умею распознавать фото и файлы. Пришли скан картинкой или файлом 🙂');
        return ContentService.createTextOutput('OK');
      }

      const p = att.payload || {};
      const url = p.url;
      if (!url) {
        log_('URL вложения не найден. Структура: ' + JSON.stringify(att));
        sendMaxMessage(chatId, 'Не удалось получить ссылку на файл 🤔');
        return ContentService.createTextOutput('OK');
      }

      log_('Скачиваю вложение (' + att.type + '): ' + url);
      const fileResp = UrlFetchApp.fetch(url, {
        validateHttpsCertificates: false,
        muteHttpExceptions: true
      });
      log_('Код скачивания: ' + fileResp.getResponseCode());

      let blob = fileResp.getBlob();
      log_('Скачано, размер: ' + blob.getBytes().length + ' байт, тип: ' + blob.getContentType());

      if (blob.getContentType() === 'application/octet-stream') {
        const fname = (p.filename || '').toLowerCase();
        if (fname.indexOf('.jpg') !== -1 || fname.indexOf('.jpeg') !== -1) {
          blob = blob.setContentType('image/jpeg');
        } else if (fname.indexOf('.png') !== -1) {
          blob = blob.setContentType('image/png');
        } else if (fname.indexOf('.pdf') !== -1) {
          blob = blob.setContentType('application/pdf');
        }
        log_('Тип подставлен по расширению: ' + blob.getContentType());
      }

      if (blob.getContentType() === 'image/webp') {
        log_('Внимание: MAX прислал webp. Drive OCR его может не взять.');
      }

      let recognized;
      try {
        recognized = ocrImage_(blob);
      } catch (ocrErr) {
        const ocrMsg = String(ocrErr);
        log_('Ошибка OCR: ' + ocrMsg);
        if (ocrMsg.indexOf('userRateLimitExceeded') !== -1) {
          sendMaxMessage(chatId, 'Google ограничил частоту распознавания 😔 Подожди примерно минуту и пришли скан ещё раз.');
        } else if (ocrMsg.indexOf('image/tiff') !== -1) {
          sendMaxMessage(chatId, 'TIFF-файлы пока не умею. Пересохрани в JPG, PNG или PDF и пришли снова.');
        } else {
          sendMaxMessage(chatId, 'Не смог распознать текст на этом изображении 😕 Попробуй прислать скан «как файл».');
        }
        return ContentService.createTextOutput('OK');
      }

      if (recognized && recognized.trim()) {
        processPayment_(chatId, recognized, false);
      } else {
        sendMaxMessage(chatId, 'Текст на изображении не найден.');
      }
      return ContentService.createTextOutput('OK');
    }

    // 2. Только текст — команда / число из сессии / новый ввод
    if (text) {
      const trimmed = String(text).trim();

      // /start — начало новой сессии
      if (trimmed === '/start') {
        saveSession_(chatId, { stage: 'idle', ts: Date.now() });
        sendMaxMessage(chatId,
          'Здравствуйте! Отправьте скан квитанции (файлом или фото) — я распознаю и проведу платёж.\n' +
          'Или пришлите текст квитанции. Если по платежу будет несколько вариантов, пришлю нумерованный список — ответьте номером.'
        );
        return ContentService.createTextOutput('OK');
      }

      // Активная сессия выбора + пользователь прислал номер
      const sess = getSession_(chatId);
      if (sess && sess.stage === 'choose' && /^\d+$/.test(trimmed)) {
        handleChoice_(chatId, sess, parseInt(trimmed, 10));
        return ContentService.createTextOutput('OK');
      }

      // Иначе — обрабатываем текст как распознанный
      processPayment_(chatId, text, true);
      return ContentService.createTextOutput('OK');
    }

    log_('Нет ни текста, ни вложений');
    return ContentService.createTextOutput('OK');
  } catch (err) {
    log_('Ошибка в doPost: ' + err);
    return ContentService.createTextOutput('OK');
  }
}


// ===== OCR =====
function ocrImage_(blob) {
  const token = ScriptApp.getOAuthToken();
  const boundary = 'GAS_OCR_' + Date.now();
  const name = 'ocr_temp_' + Date.now();

  const metadata = JSON.stringify({
    name: name,
    mimeType: 'application/vnd.google-apps.document'
  });

  const preBody =
    '--' + boundary + '\r\n' +
    'Content-Type: application/json; charset=UTF-8\r\n\r\n' + metadata + '\r\n' +
    '--' + boundary + '\r\n' +
    'Content-Type: ' + blob.getContentType() + '\r\n\r\n';
  const postBody = '\r\n--' + boundary + '--\r\n';

  const payload = Utilities.newBlob(
    Utilities.newBlob(preBody).getBytes()
      .concat(blob.getBytes())
      .concat(Utilities.newBlob(postBody).getBytes()),
    'multipart/related; boundary=' + boundary
  );

  const uploadUrl = 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id';

  let resp = null;
  for (let attempt = 1; attempt <= 3; attempt++) {
    resp = UrlFetchApp.fetch(uploadUrl, {
      method: 'post',
      headers: { Authorization: 'Bearer ' + token },
      payload: payload,
      muteHttpExceptions: true
    });
    log_('Код ответа Drive (upload): ' + resp.getResponseCode() + ', попытка ' + attempt);
    if (resp.getResponseCode() === 200) break;
    const errText = resp.getContentText();
    log_('Drive вернул ошибку: ' + errText.slice(0, 300));
    if (errText.indexOf('userRateLimitExceeded') !== -1 && attempt < 3) {
      Utilities.sleep(attempt * 15000);
      continue;
    }
    throw new Error('Ошибка загрузки на Drive: ' + resp.getResponseCode() + ' ' + errText);
  }

  const file = JSON.parse(resp.getContentText());

  const textResp = UrlFetchApp.fetch(
    'https://www.googleapis.com/drive/v3/files/' + file.id + '/export?mimeType=text/plain',
    { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
  );
  if (textResp.getResponseCode() !== 200) {
    throw new Error('Ошибка экспорта текста: ' + textResp.getResponseCode() + ' ' + textResp.getContentText());
  }
  const text = textResp.getContentText();

  UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + file.id, {
    method: 'delete',
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });

  return text;
}


// ===== ОТПРАВКА В MAX =====
function sendMaxMessage(chatId, text) {
  const url = 'https://platform-api.max.ru/messages?chat_id=' + chatId;
  const options = {
    method: 'post',
    headers: { Authorization: MAX_TOKEN },
    contentType: 'application/json',
    payload: JSON.stringify({ text: text }),
    muteHttpExceptions: true,
    validateHttpsCertificates: false
  };
  try {
    const response = UrlFetchApp.fetch(url, options);
    log_('Код ответа MAX: ' + response.getResponseCode());
    log_('Ответ MAX: ' + response.getContentText());
  } catch (err) {
    log_('Ошибка при отправке: ' + err);
  }
}


// ===== КОНФИГ =====
function CFG_() {
  return {
    model: 'deepseek-chat',
    clientsSheet: 'Клиенты',
    paymentsSheet: 'Оплаты',
    cl: { name: 1, parent: 2, phone: 3, req: 8 },
    op: { date: 1, child: 2, parent: 3, amount: 4, bank: 5, note: 6 },
    books: [
      { title: 'Учет Вольная', prop: 'SHEET_ID_MAIN' },
      { title: 'Учет Удальцова', prop: 'SHEET_ID_SECOND' }
    ]
  };
}


function normalize_(s) {
  return String(s || '').toLowerCase().replace(/ё/g, 'е').replace(/[^a-zа-я0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();
}

function digits_(s) {
  return String(s || '').replace(/\D/g, '');
}

// Разбор имени плательщика. Поддерживает:
// «Имя Отчество Ф.», «Фамилия Имя Отчество», «Имя Отчество Фамилия», «Имя Ф.»
function parseParentName_(name) {
  const res = { first: '', patronymic: '', surnameLetter: '', surname: '' };
  const parts = normalize_(name).split(' ').filter(Boolean);
  if (!parts.length) return res;

  const isPatronymic = function (w) {
    return w.length > 3 && /(ич|вна|ична|евна|овна)$/.test(w);
  };

  // Находим отчество
  let patIdx = -1;
  for (let i = 0; i < parts.length; i++) {
    if (isPatronymic(parts[i])) { patIdx = i; break; }
  }

  if (patIdx > 0) {
    res.patronymic = parts[patIdx];
    res.first = parts[patIdx - 1];
    if (patIdx >= 2) {
      // «Ковалева Алина Олеговна» — фамилия перед именем
      res.surname = parts[patIdx - 2];
    } else if (parts.length > patIdx + 1) {
      // «Алина Олеговна Ковалева» — фамилия после отчества
      res.surname = parts[patIdx + 1];
    }
  } else {
    res.first = parts[0];
    if (parts.length > 1) {
      const last = parts[parts.length - 1];
      if (last.length <= 2) {
        res.surnameLetter = last.charAt(0);
      } else {
        res.surname = last;
      }
    }
  }

  if (!res.surnameLetter && res.surname) res.surnameLetter = res.surname.charAt(0);
  return res;
}


function resolveBank_(data) {
  const last4 = String(data.recipient_last4 || '').replace(/\D/g, '').slice(-4);
  if (last4 === '9110' || last4 === '4031'|| last4 === '0384') return 'Сбербанк';
  if (last4 === '7556') return 'Альфа';
  return String(data.bank || '');
}

function manualLine_(data, bank) {
  return [data.date, data.child_name || '-', data.payer_name || '-', data.amount, bank || '-'].join(';');
}


// ===== DEEPSEEK =====
function parseWithDeepSeek_(ocrText) {
  const key = PropertiesService.getScriptProperties().getProperty('DEEPSEEK_KEY');
  if (!key) {
    log_('DEEPSEEK_KEY не задан');
    return null;
  }
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const year = today.slice(0, 4);

  const prompt =
    'Ты — точный парсер банковских квитанций. Это финансовые данные: не выдумывай ничего, чего нет в тексте. ' +
    'Сегодня ' + today + '.\n' +
    'Из текста квитанции (результат OCR) извлеки данные и верни СТРОГО один JSON-объект без пояснений, по схеме:\n' +
    '{"date":"dd.mm.yy","amount":число,"payer_name":"...","payer_phone":"...","payer_last4":"...","recipient_last4":"...","child_name":"...","bank":"..."}\n' +
    'Правила:\n' +
    '- В квитанции два ФИО: ПЛАТЕЛЬЩИК (списание) и ПОЛУЧАТЕЛЬ (зачисление). Не путай их.\n' +
    '- ПОЛУЧАТЕЛЬ — тот, на чей счёт/карту пришли деньги. Его счёт указан в полях «Счёт получателя», «Получатель», «Зачисление», «На счёт». Обычно ФИО с отчеством и фамилией полностью, например «Ирина Валентиновна Белкина».Реквизиты получателя: телефон +79162931104, последние цифры счета или карты: 9110, 4031, 0384, 7556 - это все реквизиты получателя.\n' +
    '- payer_name: ФИО ПЛАТЕЛЬЩИКА (кто переводит, списание), обычно «Имя Отчество + первая буква фамилии». Если в квитанции есть только получатель и нет отдельного плательщика — payer_name оставь ПУСТЫМ. НИКОГДА не записывай получателя в payer_name.\n' +
    '- payer_phone: телефон плательщика цифрами, или пусто. Не бери телефон получателя.\n' +
    '- payer_last4: 4 последние цифры счёта/карты СПИСАНИЯ плательщика (поля «Откуда», «Карта списания», «Счёт списания»), или пусто.\n' +
    '- recipient_last4: 4 последние цифры счёта ЗАЧИСЛЕНИЯ (получателя), или пусто.\n' +
    '- child_name: имя ребёнка, ЗА КОГО платёж, из «Назначение платежа»/«Детали платежа»/«Сообщение получателю». Приведи к именительному падежу и полной форме. Если имени ребёнка нет — пусто.\n' +
    '- date: дата операции в формате dd.mm.yy. Если даты в квитанции нет вообще — верни пустую строку. НЕ придумывай и не подставляй сегодняшнюю дату.\n'+
    '- amount: сумма только цифрами, без пробелов и символа рубля.\n' +
    '- bank: если счёт зачисления оканчивается на 9110, 0384 или 4031 — «Сбербанк», если на 7556 — «Альфа», иначе пусто.\n\n' + ocrText;

  const payload = {
    model: CFG_().model,
    messages: [{ role: 'user', content: prompt }],
    response_format: { type: 'json_object' },
    temperature: 0
  };

  const resp = UrlFetchApp.fetch('https://api.deepseek.com/chat/completions', {
    method: 'post',
    headers: { Authorization: 'Bearer ' + key, 'Content-Type': 'application/json' },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  log_('Код ответа DeepSeek: ' + resp.getResponseCode());
  if (resp.getResponseCode() !== 200) {
    log_('Ошибка DeepSeek: ' + resp.getContentText().slice(0, 500));
    return null;
  }

  try {
    const content = JSON.parse(resp.getContentText()).choices[0].message.content;
    return JSON.parse(content.replace(/```json|```/g, '').trim());
  } catch (err) {
    log_('Не разобрал JSON от DeepSeek: ' + err);
    return null;
  }
}


// ===== ПОИСК КЛИЕНТА =====
function identifyClient_(book, data, ocrText) {
  const cfg = CFG_();
  const out = [];
  let ss;
  try {
    ss = SpreadsheetApp.openById(book.id);
  } catch (e) {
    log_('Не открыл книгу ' + book.title + ': ' + e);
    return out;
  }
  const sh = ss.getSheetByName(cfg.clientsSheet);
  if (!sh) {
    log_('В книге ' + book.title + ' нет листа ' + cfg.clientsSheet);
    return out;
  }
  const last = sh.getLastRow();
  if (last < 2) return out;
  const vals = sh.getRange(2, 1, last - 1, 8).getValues();

  const parsedParent = parseParentName_(data.payer_name || '');
  const childTokens = normalize_(data.child_name || '').split(' ').filter(Boolean);
  const phoneDigits = digits_(data.payer_phone || '');
  const last4 = String(data.payer_last4 || '').replace(/\D/g, '').slice(-4);
  const ocrNorm = ' ' + normalize_(ocrText || '') + ' ';

  for (let i = 0; i < vals.length; i++) {
    const r = {
      row: i + 2,
      name: String(vals[i][cfg.cl.name - 1] || ''),
      parent: String(vals[i][cfg.cl.parent - 1] || ''),
      phone: String(vals[i][cfg.cl.phone - 1] || ''),
      req: String(vals[i][cfg.cl.req - 1] || '')
    };
    let score = 0, crit = '';

    const clPhone = digits_(r.phone);
    if (phoneDigits && clPhone) {
      const fullMatch = clPhone === phoneDigits;
      const tailMatch = clPhone.length >= 8 && phoneDigits.length >= 8 &&
        (clPhone.slice(-phoneDigits.length) === phoneDigits || phoneDigits.slice(-clPhone.length) === clPhone);
      if (fullMatch || tailMatch) { score = 100; crit = 'телефон плательщика'; }
    }

    if (!score && last4.length === 4 && r.req && r.req.indexOf(last4) !== -1) {
      score = 100; crit = '4 цифры счёта/карты плательщика';
    }

    if (!score && parsedParent.first) {
      const rp = normalize_(r.parent);
      const rpWords = rp.split(' ').filter(Boolean);
      const hasPatronymic = parsedParent.patronymic && rp.indexOf(parsedParent.patronymic) !== -1;
      const firstNameIn = rpWords.some(function (w) {
        return w === parsedParent.first || w.indexOf(parsedParent.first) === 0;
      });
      const surnameWordIn = parsedParent.surname && parsedParent.surname.length > 2 &&
        rpWords.some(function (w) {
          return w === parsedParent.surname || w.indexOf(parsedParent.surname) === 0;
        });
      const letterOk = parsedParent.surnameLetter &&
        rpWords.some(function (w) { return w.charAt(0) === parsedParent.surnameLetter && w.length > 1; });

      if (hasPatronymic && firstNameIn) {
        if (letterOk || surnameWordIn) {
          score = 100; crit = 'имя+отчество+фамилия родителя';
        } else {
          score = 95; crit = 'имя+отчество родителя';
        }
      } else if (hasPatronymic && surnameWordIn) {
        score = 95; crit = 'отчество+фамилия родителя';
      } else if (firstNameIn && letterOk) {
        score = 95; crit = 'имя+буква фамилии родителя';
      } else if (firstNameIn) {
        score = 80; crit = 'имя родителя';
      }
    }


    if (!score && childTokens.length) {
      const rcWords = normalize_(r.name).split(' ').filter(Boolean);
      if (childTokens.every(function (t) {
        return rcWords.some(function (w) { return w === t || w.indexOf(t) === 0; });
      })) {
        score = childTokens.length > 1 ? 95 : 80;
        crit = 'имя ребенка';
      }
    }

    if (score > 0) {
      const nmWords = normalize_(r.name).split(' ').filter(function (w) { return w.length > 2 && !/^\d+$/.test(w); });
      let hint = false;
      if (nmWords.length > 1) {
        const surname = nmWords[nmWords.length - 1];
        if (ocrNorm.indexOf(surname) !== -1) {
          hint = true;
          if (score < 100) { score = Math.min(100, score + 40); crit += ' + фамилия в назначении платежа (+40%)'; }
        }
      }
      out.push({
        score: score, crit: crit, hint: hint,
        client: r.name.trim(), parent: r.parent.trim(), row: r.row,
        phone: clPhone, parentNorm: normalize_(r.parent),
        tempName: /\d{4}/.test(r.name)
      });
    }
  }

  out.sort(function (a, b) { return b.score - a.score; });
  const finalOut = out.filter(function (c) {
    if (!c.tempName) return true;
    return !out.some(function (o) {
      return o !== c && !o.tempName && o.score >= 100 &&
        (o.phone === c.phone || (c.parentNorm && o.parentNorm === c.parentNorm));
    });
  });
  return finalOut;
}

// Проверка, что дата реально упомянута в тексте квитанции:
// «30.11.26», «30.11» или «30 ноября»
function dateConfirmedInText_(ocrText, dateStr) {
  const m = String(dateStr || '').match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-]\d{2,4}$/);
  if (!m) return false;
  const day = String(Number(m[1]));
  const mon = Number(m[2]);

  // Формат «30.11» / «30.11.26» (пробелы убираем, т.к. OCR рвёт строки)
  const compact = String(ocrText || '').replace(/[\s\u00A0]+/g, '');
  if (new RegExp('(^|\\D)' + day + '[.,\\/-]' + mon + '(\\D|$)').test(compact)) return true;

  // Формат «30 ноября», «1 декабря»
  const months = ['', 'январ', 'феврал', 'март', 'апрел', 'ма[ей]', 'июн', 'июл', 'август', 'сентябр', 'октябр', 'ноябр', 'декабр'];
  const re = new RegExp('(^|\\D)' + day + '\\s*' + months[mon], 'i');
  return re.test(normalize_(ocrText));
}

// Проверка, что сумма реально упомянута в тексте («21 600» встречается как «21600»)
function amountInText_(ocrText, amount) {
  const compact = String(ocrText || '').replace(/[\s\u00A0]+/g, '');
  return compact.indexOf(String(amount)) !== -1;
}


function normDateStr_(d) {
  const s = String(d || '').trim();
  const m = s.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{2,4})/);
  if (!m) return s;
  let y = m[3];
  if (y.length === 4) y = y.slice(2);
  return (m[1].length === 1 ? '0' + m[1] : m[1]) + '.' +
    (m[2].length === 1 ? '0' + m[2] : m[2]) + '.' + y;
}


function findPaymentRow_(sh, childName, dateStr, amount, bank, payerName) {
  const cfg = CFG_();
  const last = sh.getLastRow();
  if (last < 2) return null;
  const vals = sh.getRange(1, 1, last, 5).getValues();
  const target = normalize_(childName);
  const payerNorm = normalize_(payerName || '');
  const payerFirst = payerNorm.split(' ').filter(Boolean)[0] || '';
  const wantDate = normDateStr_(dateStr);

  for (let i = 0; i < last; i++) {
    if (normalize_(vals[i][cfg.op.child - 1]) !== target) continue;
    const d = vals[i][cfg.op.date - 1];
    const dStr = (d instanceof Date)
      ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd.MM.yy')
      : normDateStr_(d);
    if (dStr !== wantDate) continue;
    const a = Number(String(vals[i][cfg.op.amount - 1]).replace(/[^0-9]/g, ''));
    if (a !== amount) continue;
    if (payerFirst) {
      const rowParent = normalize_(String(vals[i][cfg.op.parent - 1] || ''));
      if (rowParent && rowParent.indexOf(payerFirst) === -1) continue;
    }
    return i + 1;
  }
  return null;
}


// ===== ГЛАВНЫЙ КОНВЕЙЕР СВЕРКИ =====
function processPayment_(chatId, ocrText) {
  const cfg = CFG_();

  // 1. Сначала показываем пользователю распознанный текст
  sendMaxMessage(chatId, 'Распознанный текст:\n' + ocrText);

  const data = parseWithDeepSeek_(ocrText);
  if (!data) {
    sendMaxMessage(chatId, 'Не удалось разобрать реквизиты платежа автоматически 🤔 Внеси платёж вручную из текста выше.');
    return;
  }
  log_('Данные от DeepSeek: ' + JSON.stringify(data));

  const bank = resolveBank_(data);
  const amount = Number(String(data.amount).replace(/[^0-9]/g, '')) || 0;

  const dateConfirmed = data.date && dateConfirmedInText_(ocrText, data.date);
  const amountConfirmed = amount > 0 && amountInText_(ocrText, amount);
  log_('Подтверждение по тексту: дата ' + (data.date || '-') + ' → ' + (dateConfirmed ? 'да' : 'НЕТ') +
    ', сумма ' + amount + ' → ' + (amountConfirmed ? 'да' : 'НЕТ'));


  // 2. Поиск клиента по всем книгам (дата и сумма для этого не нужны)
  const results = [];
  for (let i = 0; i < cfg.books.length; i++) {
    const book = cfg.books[i];
    book.id = PropertiesService.getScriptProperties().getProperty(book.prop);
    if (!book.id) continue;
    const cands = identifyClient_(book, data, ocrText);
    for (let j = 0; j < cands.length; j++) {
      results.push({ book: book, cand: cands[j] });
    }
  }

  results.sort(function (a, b) {
    if (b.cand.hint !== a.cand.hint) return (b.cand.hint ? 1 : 0) - (a.cand.hint ? 1 : 0);
    return b.cand.score - a.cand.score;
  });

  const perfect = results.filter(function (r) { return r.cand.score >= 100; });

  // Дубли стопроцентных строк одного ребёнка (разные услуги) — берём первого
  const perfectDedup = [];
  for (let i = 0; i < perfect.length; i++) {
    const c = perfect[i].cand;
    const dup = perfectDedup.some(function (r) {
      return normalize_(r.cand.client) === normalize_(c.client) &&
        ((c.phone && r.cand.phone === c.phone) || (c.parentNorm && r.cand.parentNorm === c.parentNorm));
    });
    if (dup) {
      log_('Дубль строки клиента пропущен: «' + perfect[i].book.title + '», Клиенты, строка ' + c.row);
      continue;
    }
    perfectDedup.push(perfect[i]);
  }
  perfect.length = 0;
  for (let i = 0; i < perfectDedup.length; i++) perfect.push(perfectDedup[i]);

  // 3. Даты или суммы нет — сообщаем вердикт по клиенту и выдаём ручной ввод
    if (!dateConfirmed || !amountConfirmed) {
    let clientMsg = 'Клиент не найден.\n';
    if (perfect.length === 1) {
      const r = perfect[0];
      clientMsg = 'Клиент найден: «' + r.book.title + '», ' + r.cand.client + ', точность ' + r.cand.score + '% (' + r.cand.crit + ').\n';
    } else if (perfect.length > 1) {
      const lines = perfect.map(function (r) {
        return 'Клиент найден: «' + r.book.title + '», ' + r.cand.client + ', точность ' + r.cand.score + '% (' + r.cand.crit + ')';
      }).join('\n');
      clientMsg = lines + '\n';
    }
    log_('Дата или сумма не подтверждены текстом: дата=' + (dateConfirmed ? data.date : '-') + ', сумма=' + (amountConfirmed ? amount : '-'));
    sendMaxMessage(chatId, clientMsg + 'В квитанции не нашёл дату или сумму 🤔 Данные для ручного ввода:\n' +
      manualLine_(data, bank));
    return;
  }

  const manualStr = data.date + ';' + (data.child_name || '-') + ';' + (data.payer_name || '-') + ';' + amount + ';' + (bank || '-');

  if (perfect.length > 0) {
    // 4. Проверяем платёж в «Оплатах» каждого кандидата
    const foundRows = [];
    for (let i = 0; i < perfect.length; i++) {
      const r = perfect[i];
      const sh = SpreadsheetApp.openById(r.book.id).getSheetByName(cfg.paymentsSheet);
      const existing = findPaymentRow_(sh, r.cand.client, data.date, amount, bank, data.payer_name);
      if (existing) foundRows.push({ r: r, row: existing });
    }

    if (foundRows.length === 1) {
      const fr = foundRows[0];
      log_('Платёж найден: ' + fr.r.book.title + ', строка ' + fr.row);
      sendMaxMessage(chatId,
        'Клиент найден: «' + fr.r.book.title + '», ' + fr.r.cand.client + ', точность ' + fr.r.cand.score + '% (' + fr.r.cand.crit + ').\n' +
        'Платеж найден, был введен ранее в «' + fr.r.book.title + '», Оплаты, строка ' + fr.row + '.\n' +
        data.date + ';' + fr.r.cand.client + ';' + (fr.r.cand.parent || data.payer_name || '-') + ';' + amount + ';' + bank);
      return;
    }
    if (foundRows.length > 1) {
      const lines = foundRows.map(function (fr) {
        return 'Клиент найден: «' + fr.r.book.title + '», ' + fr.r.cand.client + ', точность ' + fr.r.cand.score + '% (' + fr.r.cand.crit + ')\n' +
          'Платеж найден, был введен ранее: «' + fr.r.book.title + '», Оплаты, строка ' + fr.row;
      }).join('\n');
      log_('Платёж найден у нескольких кандидатов');
      sendMaxMessage(chatId, lines + '\n\nТакой платёж есть у нескольких клиентов — проверь, который верный.');
      return;
    }

    // 5. Платежа нет ни у кого. Один ребёнок — записываем сразу.
    if (perfect.length === 1) {
      const target = perfect[0];
      const sh = SpreadsheetApp.openById(target.book.id).getSheetByName(cfg.paymentsSheet);
      const note = 'заведен автоматически, точность ' + target.cand.score + '%, проверить';
      sh.appendRow([data.date, target.cand.client, target.cand.parent || data.payer_name || '', amount, bank, note]);
      const newRow = sh.getLastRow();
      log_('Добавлена строка ' + newRow + ' в ' + target.book.title + ': ' + note);
      sendMaxMessage(chatId,
        'Клиент найден: «' + target.book.title + '», ' + target.cand.client + ', точность ' + target.cand.score + '% (' + target.cand.crit + ').\n' +
        'Платеж не найден — добавил строку ' + newRow + ' в «' + target.book.title + '», Оплаты.\n' +
        data.date + ';' + target.cand.client + ';' + (target.cand.parent || data.payer_name || '-') + ';' + amount + ';' + bank);
      return;
    }

    // 6. Несколько детей одной семьи — ключ это ребёнок, решает назначение платежа
    const hinted = perfect.filter(function (r) { return r.cand.hint; });
    if (hinted.length === 1) {
      const target = hinted[0];
      const sh = SpreadsheetApp.openById(target.book.id).getSheetByName(cfg.paymentsSheet);
      const note = 'заведен автоматически, точность ' + target.cand.score + '%, проверить';
      sh.appendRow([data.date, target.cand.client, target.cand.parent || data.payer_name || '', amount, bank, note]);
      const newRow = sh.getLastRow();
      log_('Добавлена строка ' + newRow + ' в ' + target.book.title + ' (по назначению платежа): ' + note);
      sendMaxMessage(chatId,
        'Семья найдена, ребёнка определил по назначению платежа: «' + target.book.title + '», ' + target.cand.client + ', точность ' + target.cand.score + '% (' + target.cand.crit + ').\n' +
        'Платеж не найден — добавил строку ' + newRow + ' в «' + target.book.title + '», Оплаты.\n' +
        data.date + ';' + target.cand.client + ';' + (target.cand.parent || data.payer_name || '-') + ';' + amount + ';' + bank);
      return;
    }

    // 7. Назначение платежа не помогло однозначно — предлагаем завести вручную
    const lines = perfect.map(function (r) {
      return 'Клиент найден: «' + r.book.title + '», ' + r.cand.client + ', точность ' + r.cand.score + '% (' + r.cand.crit + ')';
    }).join('\n');
    log_('Несколько детей семьи, назначение платежа не разрешило выбор');
    sendMaxMessage(chatId, lines + '\n\nПлатеж не найден — за кого из детей платить, не определил. Заведи вручную.\n' +
      'Для ручного ввода:\n' + manualStr);
    return;
  }

  // 8. Клиента на 100% нет — в таблицы не пишем, показываем похожих
  if (results.length === 0) {
    log_('Совпадений в «Клиентах» не нашлось');
    sendMaxMessage(chatId, 'Клиент не найден.\nДанные для ручного ввода:\n' + manualStr);
    return;
  }

  const shown = results.filter(function (r) { return r.cand.score >= 80; });
  const lines = (shown.length ? shown : results).map(function (r) {
    return 'Возможно: «' + r.book.title + '», ' + r.cand.client + ', Клиенты, строка ' + r.cand.row +
      ' | Точность ' + r.cand.score + '%, критерии: ' + r.cand.crit;
  }).join('\n');
  log_('Показываю похожих кандидатов: ' + (shown.length ? shown.length : results.length));
  sendMaxMessage(chatId, 'Клиент не найден на 100%, в таблицы не записывал.\n' + lines +
    '\nДля ручного ввода:\n' + manualStr);
}



// ===== ВЫБОР ПОЛЬЗОВАТЕЛЯ =====
function handleChoice_(chatId, sess, n) {
  const list = (sess && sess.candidates) || [];
  if (list.length === 0) {
    sendMaxMessage(chatId, 'Нет активного выбора. Отправь /start или новый файл.');
    clearSession_(chatId);
    return;
  }
  if (n < 1 || n > list.length) {
    sendMaxMessage(chatId, 'Нет варианта №' + n + '. Отправь число от 1 до ' + list.length + '.');
    return; // сессию не сбрасываем — пусть попробует еще
  }

  const c = list[n - 1];
  const bookId = PropertiesService.getScriptProperties().getProperty(c.bookProp);
  if (!bookId) {
    sendMaxMessage(chatId, 'Не удалось открыть таблицу «' + c.bookTitle + '». Попробуй ещё раз.');
    return;
  }
  const ss = SpreadsheetApp.openById(bookId);
  const sh = ss.getSheetByName(CFG_().paymentsSheet);
  if (!sh) {
    sendMaxMessage(chatId, 'В таблице «' + c.bookTitle + '» нет листа «Оплаты».');
    return;
  }

  // Защита от дубля
  const existing = findPaymentRow_(sh, c.client, sess.data.date, sess.amount, sess.bank, sess.data.payer_name);
  if (existing) {
    log_('Повторная попытка провести дубль: ' + c.bookTitle + ', строка ' + existing);
    sendMaxMessage(chatId,
      'Этот платёж уже был заведён ранее: «' + c.bookTitle + '», Оплаты, строка ' + existing + '.');
    clearSession_(chatId);
    return;
  }

  const note = 'заведен по выбору пользователя (вариант ' + n + '), точность ' + c.score + '%, критерии: ' + c.crit;
  sh.appendRow([sess.data.date, c.client, c.parent || sess.data.payer_name || '', sess.amount, sess.bank, note]);
  const newRow = sh.getLastRow();
  log_('Добавлена строка ' + newRow + ' в ' + c.bookTitle + ' (выбор ' + n + '): ' + note);

  sendMaxMessage(chatId,
    'Заведено: «' + c.bookTitle + '», Оплаты, строка ' + newRow + '.\n' +
    sess.data.date + ';' + c.client + ';' + (c.parent || sess.data.payer_name || '-') + ';' + sess.amount + ';' + sess.bank + '\n' +
    'Точность ' + c.score + '%, критерии: ' + c.crit);
  clearSession_(chatId);
}
