/**
 * @OnlyCurrentDoc
 * 
 * ВАЖНОЕ ЗАМЕЧАНИЕ: При сбоях в первую очередь перейти в "Управление развертываниями",
 * выбрать текущее развертывание, нажать "Изменить", выбрать "Новая версия" и развернуть.
 * Затем проверить триггеры, чтобы они использовали новую версию.
 * 
 * ОПТИМИЗАЦИЯ:
 * - Сокращено количество вызовов API Google Sheets путем чтения данных в массивы (batch reading).
 * - Использование современных практик JavaScript (const, let, стрелочные функции).
 * - Улучшена структура и добавлены JSDoc-комментарии для упрощения поддержки.
 * - Логика работы полностью сохранена.
 */

// =================================== ГЛОБАЛЬНЫЕ КОНСТАНТЫ И НАСТРОЙКИ ===================================

const SPREADSHEET = SpreadsheetApp.getActiveSpreadsheet();
const SOURCE_SPREADSHEET_ID = CENTER_CONFIG.SOURCE_SPREADSHEET_ID;
const SCHEDULE_FILE_ID = CENTER_CONFIG.SCHEDULE_FILE_ID;

const USER_PROPERTIES = PropertiesService.getUserProperties();

const ACCESS_MAX_TOKEN = PropertiesService.getScriptProperties().getProperty('ACCESS_MAX_TOKEN');
if (!ACCESS_MAX_TOKEN) {
  throw new Error('В Script Properties не задан ключ ACCESS_MAX_TOKEN. ' +
    'Файл → Свойства проекта → Script Properties → Добавить ACCESS_MAX_TOKEN = <токен>.');
}

const MY_MAX_PROFILE = "https://max.ru/u/f9LHodD0cOLOupsQxMVgG7276sIdejZLZHugF9gL_ijUtpBJOaS3yHI-gPU"; //куда сотрудники отвечают в личку, что проверили неделю.
const MAX_CHAT_ID = '-73421113446545'; // ID чата группы Перемена Москва

/**
 * Ленивый доступ к getUI().
 * Вызывать ТОЛЬКО внутри функций, которые запускаются пользователем
 * (из меню, кнопки, редактора). В триггерах по времени — НЕ ВЫЗЫВАТЬ.
 */
function getUI() {
  return SpreadsheetApp.getUi();
}

// Конфигурация мессенджеров: все используют копирование в буфер + открытие чата
// JSON-совместимая конфигурация мессенджеров (без функций!)
const MESSENGERS_CONFIG = {
  TELEGRAM: { 
    name: 'Telegram', 
    baseUrl: 'https://t.me/+', 
    color: '#0088cc', 
    icon: '✈️',
    fallbackUrl: 'https://web.telegram.org/'
  },
  WHATSAPP: { 
    name: 'WhatsApp', 
    baseUrl: 'https://wa.me/', 
    color: '#25D366', 
    icon: '💬',
    fallbackUrl: 'https://web.whatsapp.com/'
  },
  MAX: { 
    name: 'Max', 
    baseUrl: 'https://web.max.ru/', 
    color: '#007AFF', 
    icon: '🔷',
    fallbackUrl: 'https://web.max.ru/'
  }
};

const MESSENGER_BASE_URL = 'https://t.me/+'; // для Telegram
// ИЛИ const MESSENGER_BASE_URL = 'https://wa.me/'; // для WhatsApp. Но WA перестал работать 17.01.2026

const CONSTANTS = {
  // Цвета и ячейки
  COLOR_ATTENDED_KID: '#EEF4FF', // Цвет ячейки, если ребенок присутствовал
  TARGET_CELL_FOR_NAME: 'B1', // Ячейка для записи имени выбранного ребенка/сотрудника
  TARGET_CELL_FOR_DAY: 'A1', //  Ячейка для записи дня недели
  TARGET_CELL_FOR_COUNT_LESSONS: 'A1', //  Ячейка для вывода количества занятий за текущую неделю на листе Клиенты
  TARGET_CELL_FOR_COUNT_CHILDREN: 'C1', //  Ячейка для вывода количества детей за текущую неделю на листе Клиенты
  TARGET_CELL_FOR_COUNT_ABSENCES: 'E1', //  Ячейка для вывода количества детей, пропустивших занятия

  // Имена листов
  SHEET_NAMES: {
    SCHEDULE: 'Расписание',
    BALANCE: 'Баланс',
    STAFF: 'Сотрудники',
    CLIENTS: 'Клиенты',
    PAYMENTS: 'Оплаты',
    ATTENDANCE: 'Посещения'
  },

  // Банковские реквизиты и адрес центра
  get BANK_REQUISITES() { return CENTER_CONFIG.BANK_REQUISITES; },
  get ADDRESS()         { return CENTER_CONFIG.ADDRESS; }
};
const __CHILDREN_CACHE__ = { sheetName: null,set: null,lastRow: 0 };
const __PARENTS_CACHE__ = { lastRow: 0, byChild: null };
const __STAFF_CACHE__   = { lastRow: 0, byName: null, byService: null };
const __BALANCE_CACHE__ = { lastRow: 0, debtors: null };

// ID ТАБЛИЦЫ 2 (ИСТОЧНИК ДАННЫХ) - укажите свой!

/**
 * Возвращает объект таблицы 2 (источник данных)
 */
function getSourceSpreadsheet() {
  return SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
}


/**
 * Создает меню "Опции" при открытии таблицы.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Опции')
    .addItem('Отчет для отправки через TG', 'runExportProcess')
    .addItem('Архивировать Расписание', 'copyScheduleSheetWithDateRange')
    .addItem('Архивирование и проводка за неделю', 'archiveAndProcessWeek')
    .addItem('Статистика недели', 'calculateWeeklyStats')
    .addItem('Выбрать файл выписки/квитанции…', 'showUploadDialog')
    .addSeparator()
    .addItem('Показать лог', 'showLog')
    .addToUi();
}

// Пример 1: Базовый вызов с HTML форматированием
function testTableMax () {
const htmlTable = `
<pre>
Дата    Услуга  Сумма  Баланс
-----------------------------    
09.09.25  СМК  -2700  -2700
12.09.25  СМК  -2700  -5400
12.09.25  Опл +21600  16200
15.09.25  СМК  -2700  13500
16.09.25  СМК  -2700  10800
19.09.25  СМК  =2700   8100
22.09.25  СМК  -2700   5400
24.09.25  СМК  -2700   2700
</pre>
`;

const result = sendMessageToMAXGroup(
  htmlTable,
  ACCESS_MAX_TOKEN,
  MAX_CHAT_ID,
  { format: "html" }
);
}

/** Отправляет напоминание специалистам еженедельно в группу Max "Перемена Москва". Через триггер App Script ****************/
function sendWeeklyReminderMax() {
  // Получаем текущую дату
  const now = new Date();
  
  // Вычисляем дату понедельника ПРОШЛОЙ недели
  const currentDay = now.getDay(); // 0 - воскресенье, 1 - понедельник, ...
  const daysToMonday = (currentDay === 0) ? 6 : currentDay - 1; // сколько дней до понедельника этой недели
  const lastMonday = new Date(now);
  lastMonday.setDate(now.getDate() - daysToMonday - 7); // отнимаем до понедельника этой недели + еще 7 дней
  
  // Вычисляем дату субботы ПРОШЛОЙ недели (понедельник + 5 дней)
  const lastSaturday = new Date(lastMonday);
  lastSaturday.setDate(lastMonday.getDate() + 5);
  
  // Форматируем даты в формате ДД.ММ.ГГ
  const formatDate = (date) => {
    const day = String(date.getDate()).padStart(2, '0');
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const year = String(date.getFullYear()).slice(-2); // берем последние 2 цифры года
    return `${day}.${month}.${year}`;
  };
  
  const date1 = formatDate(lastMonday);
  const date2 = formatDate(lastSaturday);
  
  // Формируем сообщение
  const message = `Здравствуйте, Коллеги.\nПроверьте, пожалуйста, расписание с ${date1} по ${date2}\n\nКак проверите, сообщите в <a href="${MY_MAX_PROFILE}">личку</a>`;
  
  // Отправка сообщения в чат
  sendMessageToMAXGroup(message, ACCESS_MAX_TOKEN, MAX_CHAT_ID, {});
}

/** Отправляет сообщение в группу MAX через API
 @param {string} message - Текст сообщения (обязательно, не более 4000 символов)
 @param {string} ACCESS_MAX_TOKEN - Токен авторизации API
 @param {number|string} chatId - ID группы (отрицательное число)
 @param {Object} extraOptions - Дополнительные параметры для payload (опционально)
 @returns {Object} Результат ответа API
 @throws {Error} Если сообщение пустое, превышает лимит или возникла ошибка API
 */
function sendMessageToMAXGroup(message, max_token, max_chatId,  extraOptions = {}) { 
  // Проверка обязательных параметров
  if (!message || typeof message !== 'string') {
    throw new Error('❌ Сообщение не может быть пустым');
  }
  
  if (message.length > 4000) {
    throw new Error('❌ Сообщение превышает лимит в 4000 символов');
  }
  
  // ID группы (отрицательное число)
  
  // ✅ Формируем запрос с параметром chat_id
  const url = `https://platform-api.max.ru/messages?chat_id=${encodeURIComponent(max_chatId)}`;
  
  const payload = {
    text: message,
    format: "html",
    ...extraOptions
  };
  
  const options = {
    method: 'post',
    headers: {
      'Authorization': max_token,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };
  
  try {
    const response = UrlFetchApp.fetch(url, options);
    const statusCode = response.getResponseCode();
    const responseText = response.getContentText();
    const result = JSON.parse(responseText);
    
    if (statusCode !== 200 && statusCode !== 201) {
      Logger.log(`⚠️ API вернул код ${statusCode}: ${responseText}`);
      throw new Error(`Ошибка API: ${statusCode} - ${result.error || result.message || responseText}`);
    }
    
    Logger.log(`✅ Сообщение отправлено в группу ${max_chatId}`);
    return result;
    
  } catch (error) {
    Logger.log(`❌ Ошибка при отправке сообщения: ${error.toString()}`);
    throw new Error(`Не удалось отправить сообщение: ${error.message}`);
  }
}

/**
 * Получает user_ID Max по имени ребёнка
 * @param {string} childName - Имя ребёнка
 * @returns {string|null} user_ID или null
 */
function getMaxUserIdByChildName(childName) {
  if (!childName || typeof childName !== 'string') return null;
  
  const trimmedName = childName.trim();
  if (!trimmedName) return null;
  
  const chatId = findUniversal(
    CONSTANTS.SHEET_NAMES.CLIENTS,
    { "Имя": trimmedName },
    'Max' // столбец с user_ID Max
  );
  
  if (!chatId) return null;
  
  // Убираем лишние символы: пробелы, плюсы в начале
  return String(chatId).trim().replace(/^[\s\+]+/, '');
}


/**
 * Отправляет сообщение пользователю в max.ru через API
 * @param {string} childName - Имя ребёнка (для получения user_Id)
 * @param {string} message - Текст сообщения (до 4000 символов)
 * @param {Object} [extraOptions] - Дополнительные параметры (необязательно)
 * @returns {Object} Ответ от API
 * @throws {Error} Если не удалось отправить сообщение
 */
function sendMessageToMAX(childName, message, extraOptions = {}) {
  // Проверка обязательных параметров
  if (!childName) {
    throw new Error('❌ Не указано имя ребёнка');
  }
  
  if (!message || typeof message !== 'string') {
    throw new Error('❌ Сообщение не может быть пустым');
  }
  
  if (message.length > 4000) {
    throw new Error('❌ Сообщение превышает лимит в 4000 символов');
  }
  
  // Получаем ID пользователя
  const userId = getMaxUserIdByChildName(childName);
  
  if (!userId) {
    throw new Error(`❌ Не найден user_Id для родителя ребёнка: ${childName}`);
  }
  
  // Формируем запрос (токен ТОЛЬКО в заголовке, НЕ в URL)
  const url = `https://platform-api.max.ru/messages?user_id=${encodeURIComponent(userId)}`;
  
  // ✅ ИСПРАВЛЕНО: объединяем базовые параметры с extraOptions
  const payload = {
    text: message,
    format: "html",  // ← базовый параметр
    ...extraOptions      // ← дополнительные параметры (могут переопределить format)
  };
  
  const options = {
    method: 'post',
    headers: {
      'Authorization': ACCESS_MAX_TOKEN,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify(payload),  // ← используем payload
    muteHttpExceptions: true
  };
  
  try {
    const response = UrlFetchApp.fetch(url, options);
    const statusCode = response.getResponseCode();
    const responseText = response.getContentText();
    const result = JSON.parse(responseText);
    
    if (statusCode !== 200 && statusCode !== 201) {
      Logger.log(`⚠️ API вернул код ${statusCode}: ${responseText}`);
      throw new Error(`Ошибка API: ${statusCode} - ${result.error || result.message || responseText}`);
    }
    
    Logger.log(`✅ Сообщение отправлено пользователю ${userId}`);
    return result;
    
  } catch (error) {
    Logger.log(`❌ Ошибка при отправке сообщения: ${error.toString()}`);
    throw new Error(`Не удалось отправить сообщение для ${childName}: ${error.message}`);
  }
}

function sendAlignedTableToMAX(childName, tableData) {
  const lines = [];
  for (const row of tableData) {
    // Используем табуляцию вместо пробелов
    const line = row.join('\t');
    lines.push(line);
  }
  
  const message = lines.join('\n');
  sendMessageToMAX(childName, message);
}

// Пример использования:
function testSendToMAX() {
  /**const tableData = '[
    ['Дата',         'Услуга', 'Сумма', 'Баланс'],
    ['-----------------------------------------'],
    ['17.04.2026', 'НейроМасс', '-2900', '-2900'],
    ['17.04.2026', 'Опл.',     '+14500', '11600'],
    ['20.04.2026', 'НейроМасс',  '-2900', '8700'],
    ['21.04.2026', 'НейроМасс',  '-2900', '5800'],
    ['22.04.2026', 'НейроМасс',  '-2900', '2900'],
    ['23.04.2026', 'НейроМасс', '-2900',     '0'],
    ['24.04.2026', 'НейроМасс', '-2900', '-2900'],
    ['27.04.2026', 'НейроМасс', '-2900', '-5800'],
    ['27.04.2026', 'Опл.',      '+14500', '8700'],
    ['28.04.2026', 'НейроМасс',  '-2900', '5800'],
    ['30.04.2026', 'НейроМасс',  '-2900', '2900'],
    ['01.05.2026', 'НейроМасс',  '-2900',    '0'],
    ['05.05.2026', 'СМК',        '-2900','-2900'],
    ['14.05.2026', 'Опл.',       '+8700', '5800'],
    ['16.05.2026', 'СМК',        '-2900', '2900']
  ]';*/
  

const tableData = 'Дата     Услуга    Сумма   Баланс\n-----------------------------------------\n17.04.2026 НейроМасс    -2900    -2900\n17.04.2026      Опл.   +14500    11600\n20.04.2026 НейроМасс    -2900     8700\n';

/**21.04.2026 НейроМасс    -2900     5800
22.04.2026 НейроМасс    -2900     2900
23.04.2026 НейроМасс    -2900        0
24.04.2026 НейроМасс    -2900    -2900
27.04.2026 НейроМасс    -2900    -5800
27.04.2026      Опл.   +14500     8700
28.04.2026 НейроМасс    -2900     5800
30.04.2026 НейроМасс    -2900     2900
01.05.2026 НейроМасс    -2900        0
05.05.2026       СМК    -2900    -2900
14.05.2026      Опл.    +8700     5800
16.05.2026       СМК    -2900     2900';*/


  // sendAsJSONToMAX('Влад Белкин', tableData);
  sendMessageToMAX('Влад Белкин', tableData);
}

function sendAsJSONToMAX(childName, tableData) {
  const headers = tableData[0];
  const data = tableData.slice(1);
  
  const result = data.map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
  
  const message = JSON.stringify(result, null, 2);
  
  // Отправляем как обычный текст (не HTML)
  sendMessageToMAX(childName, message);
}


// ============================================ ТРИГГЕРЫ И МЕНЮ ============================================
/**
 * ВРЕМЕННАЯ ФУНКЦИЯ ДЛЯ ПРИНУДИТЕЛЬНОЙ ПЕРЕАВТОРИЗАЦИИ
 * Запускается ОДИН РАЗ вручную из редактора.
 */
function forceReAuthorization() {
  // Затрагиваем сервисы, чтобы Google запросил разрешения
  SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getUserProperties();
  SpreadsheetApp.getUi();
  Logger.log('Все сервисы затронуты. Авторизация должна быть запрошена.');
}

function saveProperty() {
  const range = SPREADSHEET.getActiveRange(); // 1. Получаем активный диапазон ОДИН РАЗ и сохраняем в переменную
  
  const address = range.getA1Notation(); // 2. Получаем адрес и сохраняем его
  USER_PROPERTIES.setProperty('savedCellAddress', address);
  
  const cellValue = range.getValue(); // 3. Получаем значение из той же ячейки
  
  range.getSheet().getRange('B1').setValue(cellValue);  // 4. Записываем значение в B1 текущего листа. Используем range.getSheet(), чтобы получить лист, на котором находится range
}

function readProperty() {
  const savedAddress = USER_PROPERTIES.getProperty('savedCellAddress');
  getUI().alert(`Из 'памяти' вручную прочитано: [${savedAddress}]`);
}

/**
 *копирует лист Расписание, дает ему имя в соответствие диапазона дат текущец недели в расписании
 */
function copyScheduleSheetWithDateRange() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Расписание");
  if (!sheet) {
    throw new Error("Лист 'Расписание' не найден.");
  }

  const maxRows = 30;
  const maxCols = 12; // Столбец L — это 12-й
  const data = sheet.getRange(1, 1, maxRows, maxCols).getValues();

  const dates = [];

  for (let row = 0; row < data.length; row++) {
    for (let col = 0; col < data[row].length - 1; col++) {
      const cellValue = data[row][col];
      if (typeof cellValue === 'string' && cellValue.trim() === 'Дата') {
        const dateCell = data[row][col + 1];
        if (dateCell instanceof Date && !isNaN(dateCell.getTime())) {
          dates.push(dateCell);
        }
      }
    }
  }

  if (dates.length === 0) {
    throw new Error("Не найдены даты рядом с ячейками, содержащими 'Дата'.");
  }

  // Найдем минимальную и максимальную дату
  const minDate = new Date(Math.min(...dates));
  const maxDate = new Date(Math.max(...dates));

  // Форматирование дат
  const formatDate = (d) => formatDateSafe_(d, "dd.MM.yy");
  const newSheetName = `${formatDate(minDate)}-${formatDate(maxDate)}`;

  // Проверка, существует ли уже лист с таким именем
  if (ss.getSheetByName(newSheetName)) {
    throw new Error(`Лист с именем '${newSheetName}' уже существует.`);
  }

  // Копируем лист и переименовываем
  const copiedSheet = sheet.copyTo(ss).setName(newSheetName);

// Вставить новый лист сразу после оригинального листа "Расписание"
const allSheets = ss.getSheets();
const scheduleIndex = allSheets.findIndex(s => s.getName() === "Расписание");
ss.setActiveSheet(copiedSheet);
ss.moveActiveSheet(scheduleIndex + 2);  // +2, потому что индексация с 1

  Logger.log(`Создана копия листа 'Расписание' с именем '${newSheetName}'.`);
}



/**
 * Функция, которая будет вызываться при нажатии на кнопку-рисунок.
 * Она определяет текущую выделенную ячейку, записывает значение из нее в B1
 * и запускает соответствующее меню.
 */
function processSelectedCell() {
  const t0 = Date.now();
  const activeRange = SPREADSHEET.getActiveRange();
  
  if (SPREADSHEET.getActiveSheet()?.getName() === 'Отчет ЗП') {
    processSalaryReport(); return;
  }
  if (!activeRange) return getUI().alert('Ошибка', 'Сначала выберите ячейку с ФИО.', getUI().ButtonSet.OK);
  
  const personName = activeRange.getValue();
  if (!personName) return getUI().alert('Ошибка', 'В выбранной ячейке нет ФИО.', getUI().ButtonSet.OK);
  
  const sheet = activeRange.getSheet();
  const t1 = Date.now(); Logger.log(`⏱ getValue: ${t1-t0} мс`);

  // 1. Запись в B1
  try { sheet.getRange(CONSTANTS.TARGET_CELL_FOR_NAME).setValue(personName); } catch(e) {}
  const t2 = Date.now(); Logger.log(`⏱ setValue B1: ${t2-t1} мс`);

  // 2. Определение дня недели (главный подозреваемый в задержке)
  let dayOfWeek = null;
  if (sheet.getName() === CONSTANTS.SHEET_NAMES.SCHEDULE) {
    try {
      const classDate = findClassDate(activeRange.getA1Notation(), sheet);
      if (classDate instanceof Date && !isNaN(classDate)) {
        dayOfWeek = ['Вс','Пн','Вт','Ср','Чт','Пт','Сб'][classDate.getDay()];
      } else if (typeof classDate === 'string' && classDate.includes('.')) {
        const [d,m,y] = classDate.split('.');
        const dt = new Date(y.length===2?`20${y}`:y, parseInt(m)-1, d);
        if (!isNaN(dt)) dayOfWeek = ['Вс','Пн','Вт','Ср','Чт','Пт','Сб'][dt.getDay()];
      }
    } catch(e) { Logger.log(`⚠️ findClassDate ошибка: ${e.message}`); }
  }
  const t3 = Date.now(); Logger.log(`⏱ findClassDate + parse: ${t3-t2} мс`);

  // 3. Запись в A1
  try { sheet.getRange('A1').setValue(dayOfWeek || ''); } catch(e) {}
  const t4 = Date.now(); Logger.log(`⏱ setValue A1: ${t4-t3} мс`);
  Logger.log(`🏁 ИТОГО: ${Date.now()-t0} мс`);

  // 4. Запуск меню
  const addr = activeRange.getCell(1, 1).getA1Notation();
  const sName = sheet.getName();
  switch(sName) {
    case CONSTANTS.SHEET_NAMES.STAFF: showMenuStaff(addr); break;
    case CONSTANTS.SHEET_NAMES.SCHEDULE: showMenuRaspisanie(addr); break;
    case CONSTANTS.SHEET_NAMES.BALANCE: showMenuBalance(addr); break;
    default: getUI().alert('Информация', 'Действия для этого листа не настроены.', getUI().ButtonSet.OK);
  }
}

/**
 * Определяет день недели для выбранной ячейки на листе "Расписание".
 * Использует существующие функции для определения даты и преобразует ее в день недели.
 * @param {GoogleAppsScript.Spreadsheet.Range} range - Выбранная ячейка
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - Активный лист
 * @returns {string|null} День недели (например, "Пн", "Вт") или null если не удалось определить
 */
function getDayOfWeekForSelectedCell(range, sheet) {
  const sheetName = sheet.getName();
  
  // Эта функция актуальна только для листа "Расписание"
  if (sheetName !== CONSTANTS.SHEET_NAMES.SCHEDULE) {
    return null;
  }
  
  const cellAddress = range.getCell(1, 1).getA1Notation();
  
  try {
    // Используем существующую функцию для определения даты
    const classDate = findClassDate(cellAddress, sheet);
    
    if (!classDate) {
      Logger.log('Не удалось определить дату занятия');
      return null;
    }
    
    // Преобразуем дату в день недели
    let dateObject;
    
    if (classDate instanceof Date) {
      dateObject = classDate;
    } else if (typeof classDate === 'string' && classDate.includes('.')) {
      // Парсим строку формата "дд.мм.гггг" или "дд.мм.гг"
      const [day, month, year] = classDate.split('.');
      const fullYear = year.length === 2 ? `20${year}` : year;
      dateObject = new Date(fullYear, parseInt(month) - 1, day);
    } else {
      Logger.log(`Некорректный формат даты: ${classDate}`);
      return null;
    }
    
    if (isNaN(dateObject.getTime())) {
      Logger.log(`Не удалось преобразовать дату: ${classDate}`);
      return null;
    }
    
    // Определяем день недели
    const daysOfWeek = ['Вс', 'Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб'];
    const dayIndex = dateObject.getDay();
    
    return daysOfWeek[dayIndex];
    
  } catch (e) {
    Logger.log(`Ошибка при определении дня недели: ${e.message}`);
    return null;
  }
}

/**
 * Запускает процесс сбора, форматирования и отображения данных.
 */
function runExportProcess() {
  const SPREADSHEET = SpreadsheetApp.getActiveSpreadsheet();
  const UI = SpreadsheetApp.getUi();

  const sheet = SPREADSHEET.getActiveSheet();
  const selection = sheet.getSelection();

  if (!selection) {
    getUI().alert('❌ Сначала выделите ячейки для экспорта.');
    return;
  }

  const rangeList = selection.getActiveRangeList();
  if (!rangeList || rangeList.getRanges().length === 0) {
    getUI().alert('❌ Выделите хотя бы один диапазон ячеек!');
    return;
  }

  let allRows = [];
  for (const range of rangeList.getRanges()) {
    const visibleData = getVisibleValuesFromRange(range);
    if (visibleData.length > 0) {
      allRows = allRows.concat(visibleData);
    }
  }

  if (allRows.length === 0) {
    getUI().alert('В выделенных диапазонах нет видимых данных для экспорта.');
    return;
  }
  
  // 1. Создаем визуальную таблицу для Telegram
  const visualTable = createVisualTelegramTable(allRows);
  
  // 2. Создаем CSV-текст для Excel
  const excelCsv = createSemicolonCsv(allRows);
  
  // Показываем диалоговое окно с одной кнопкой копирования
  showExportDialog(visualTable, excelCsv);
}

/**
 * Создает визуально ровную таблицу для Telegram.
 * @param {Array<Array<string>>} rows Двумерный массив с данными.
 * @returns {string} Отформатированная строка для вставки в Telegram.
 */
function createVisualTelegramTable(rows) {
  const cleanRows = rows.map(row =>
    row.map(cell => {
      // ВАЖНО: 0 должен оставаться "0", иначе его съест (cell || '')
      const cellStr = (cell === 0) ? '0' : String(cell ?? '').trim();
      return cellStr.replace(/\n/g, ' ');
    })
  );

  let totalSum = 0;
  const lastColIndex = cleanRows[0].length - 1;
  for (let i = 1; i < cleanRows.length; i++) {
    if (cleanRows[i].length > lastColIndex) {
      const num = parseNumber(cleanRows[i][lastColIndex]);
      if (!isNaN(num)) {
        totalSum += num;
      }
    }
  }
  const totalText = `Итого: ${formatNumber(totalSum)}`;

  const columnWidths = new Array(lastColIndex + 1).fill(0);
  for (const row of cleanRows) {
    for (let i = 0; i < row.length; i++) {
      if (row[i].length > columnWidths[i]) {
        columnWidths[i] = row[i].length;
      }
    }
  }

  const resultRows = [];
  const separator = '  ';
  const rowFormatter = (row) => row.map((cell, i) => {
  // последний столбец (Сумма) — вправо
    if (i === columnWidths.length - 1) {
      return ' '.repeat(columnWidths[i] - cell.length) + cell;
    }
    // остальные — влево
    return cell + ' '.repeat(columnWidths[i] - cell.length);
  }).join(separator);

  resultRows.push(rowFormatter(cleanRows[0]));
  resultRows.push(columnWidths.map(width => '-'.repeat(width)).join(separator));

  for (let i = 1; i < cleanRows.length; i++) {
    resultRows.push(rowFormatter(cleanRows[i]));
  }
  
  if (totalSum > 0) {
    const totalWidth = columnWidths.reduce((a, b) => a + b, 0) + (separator.length * (columnWidths.length - 1));
    resultRows.push(' '.repeat(Math.max(0, totalWidth - totalText.length)) + totalText);
  }

  return '```\n' + resultRows.join('\n') + '\n```';
}

/**
 * Извлекает значения только из видимых строк и столбцов.
 */
function getVisibleValuesFromRange(range) {
  const sheet = range.getSheet();
  const startRow = range.getRow(), startCol = range.getColumn();
  const numRows = range.getNumRows(), numCols = range.getNumColumns();
  const allDisplayValues = range.getDisplayValues();

  const visibleColumnIndexes = [];
  for (let c = 0; c < numCols; c++) {
    if (!sheet.isColumnHiddenByUser(startCol + c)) {
      visibleColumnIndexes.push(c);
    }
  }
  if (visibleColumnIndexes.length === 0) return [];

  const visibleRows = [];
  for (let r = 0; r < numRows; r++) {
    const absoluteRowIndex = startRow + r;
    if (!sheet.isRowHiddenByFilter(absoluteRowIndex) && !sheet.isRowHiddenByUser(absoluteRowIndex)) {
      visibleRows.push(visibleColumnIndexes.map(colIndex => allDisplayValues[r][colIndex]));
    }
  }
  return visibleRows;
}

/**
 * Отображает диалоговое окно с флажком для добавления Excel-отчета и одной кнопкой копирования.
 */
function showExportDialog(visualText, excelText) {

  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head><base target="_top">
        <style>
          body { 
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; 
            padding: 15px; 
            margin: 0; 
            background-color: #f8f9fa; 
            color: #3c4043; 
          }
          .container { 
            background-color: white; 
            border-radius: 8px; 
            padding: 15px; 
            box-shadow: 0 4px 12px rgba(0,0,0,0.1); 
            max-width: 100%; 
          }
          h3 { 
            margin-top: 0; 
            color: #202124; 
            font-size: 18px; 
          }
          .checkbox-container {
            margin: 10px 0;
            display: flex;
            align-items: center;
          }
          .checkbox-label {
            margin-left: 10px;
            font-size: 14px;
          }
          textarea { 
            width: 100%; 
            height: 385px; 
            font-family: "SF Mono", "Menlo", "Courier New", monospace; 
            font-size: 12px; 
            padding: 10px; 
            border: 1px solid #dadce0; 
            border-radius: 4px; 
            resize: vertical; 
            box-sizing: border-box; 
            white-space: pre; 
            word-wrap: normal; 
            overflow-x: auto; 
          }
          button { 
            padding: 10px 20px; 
            border-radius: 6px; 
            cursor: pointer; 
            font-size: 14px; 
            font-weight: 500; 
            border: 1px solid transparent; 
            transition: background-color 0.2s; 
            width: 100%; 
            margin-top: 15px; 
            box-sizing: border-box; 
            background-color: #1a73e8; 
            color: white; 
          }
          button:hover {
            background-color: #0d62d9;
          }
          button.success { 
            background-color: #34a853 !important; 
          }
        </style>
      </head>
      <body>
        <div class="container">
          <div class="checkbox-container">
            <input type="checkbox" id="add-excel-report">
            <label class="checkbox-label" for="add-excel-report">Добавить отчет для Excel</label>
          </div>

          <textarea id="output-text" readonly></textarea>
          
          <button id="copy-btn">📋 Копировать в буфер обмена</button>
        </div>

        <script>
          const visualData = ${JSON.stringify(visualText)};
          const excelData = ${JSON.stringify(excelText)};
          const outputTextarea = document.getElementById('output-text');
          const checkbox = document.getElementById('add-excel-report');
          const copyBtn = document.getElementById('copy-btn');
          
          // Функция обновления текста в textarea
          function updateOutputText() {
            if (checkbox.checked) {
              outputTextarea.value = visualData + '\\n\\n' + 
                'Этот вид отчета повторяет табличный, \\nно его удобно использовать в Excel.\\nПросто перенесите его через буфер обмена в Excel.' + 
                '\\n\\n' + excelData;
            } else {
              outputTextarea.value = visualData;
            }
          }
          
          // Инициализация текста
          updateOutputText();
          
          // Обработчик изменения флажка
          checkbox.addEventListener('change', updateOutputText);
          
          // Обработчик кнопки копирования
          copyBtn.addEventListener('click', function() {
            const textToCopy = outputTextarea.value;
            navigator.clipboard.writeText(textToCopy).then(() => {
              const originalText = this.textContent;
              this.textContent = '✓ Скопировано!';
              this.classList.add('success');
              setTimeout(() => { 
                this.textContent = originalText; 
                this.classList.remove('success'); 
              }, 2000);
            }).catch(err => {
              console.error('Ошибка копирования: ', err);
              alert('Не удалось скопировать текст');
            });
          });
        </script>
      </body>
    </html>
  `).setWidth(700).setHeight(550);
  
  SpreadsheetApp.getUi().showModalDialog(html, 'Отчет для отправки');
}

// --- Вспомогательные утилиты ---
function parseNumber(str) { 
  if (!str) return NaN; 
  const clean = String(str).replace(/[^0-9.,-]/g, '').replace(',', '.'); 
  return parseFloat(clean); 
}

function parseDMY_(v) {
  if (v instanceof Date && !isNaN(v)) return v;

  const s = String(v ?? '').trim();
  if (!s) return null;

  // dd.MM.yy / dd.MM.yyyy
  const m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2}|\d{4})$/);
  if (m) {
    const day = Number(m[1]);
    const month = Number(m[2]);
    let year = Number(m[3]);
    if (m[3].length === 2) year = 2000 + year; // <- КЛЮЧЕВОЕ
    const d = new Date(year, month - 1, day);
    return isNaN(d) ? null : d;
  }

  // yyyy-mm-dd (из input type="date")
  const m2 = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m2) {
    const d = new Date(Number(m2[1]), Number(m2[2]) - 1, Number(m2[3]));
    return isNaN(d) ? null : d;
  }

  return null;
}

function toDateAny_(v) {
  // приоритет DMY/ISO, а не new Date(string)
  const d = parseDMY_(v);
  if (d) return d;

  if (v instanceof Date && !isNaN(v)) return v;

  // если это число (serial date) — редко, но бывает
  if (typeof v === 'number' && isFinite(v)) {
    // Google Sheets date serial -> Date (если вдруг прилетит)
    // 25569 = дни между 1899-12-30 и 1970-01-01
    const ms = (v - 25569) * 86400 * 1000;
    const dt = new Date(ms);
    if (!isNaN(dt)) return dt;
  }

  return null;
}

function formatDateSafe_(d, pattern) {
  pattern = pattern || 'dd.MM.yy';
  if (!(d instanceof Date) || isNaN(d.getTime())) {
    Logger.log('formatDateSafe_: получено не Date: %s (%s)',
      d, Object.prototype.toString.call(d));
    return '';
  }
  return Utilities.formatDate(d, Session.getScriptTimeZone(), pattern);
}

function startOfDayMs_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
}

// =================================== ОСНОВНАЯ ЛОГИКА И МЕНЮ ДЕЙСТВИЙ ===================================

/**
 * Меню для листа "Расписание"
 */
function showMenuRaspisanie(savedCellAddress) {
  const activeSheet = SPREADSHEET.getActiveSheet();
  const personName = activeSheet.getRange(savedCellAddress).getValue();
  const cellType = getCellType(savedCellAddress, activeSheet);

  let message, response;
  if (cellType === "Child") {
    message = `Выберите действие для "${personName}":\n\n` +
      `1 - Сообщение родителям\n` +
      `2 - Добавить посещение занятия\n` +
      `3 - Добавить посещения ВСЕМ ДЕТЯМ ЗА ДЕНЬ\n` +
      `4 - Добавить посещения ВСЕМ ДЕТЯМ ЗА НЕДЕЛЮ\n` +
      `5 - Добавить оплату\n` +
      `6 - Добавить событие в Google Календарь\n` +
      `7 - Задачи на дату\n` +
      `8 - Проверка целостности данных`;
    
    response = getUI().prompt(personName, message, getUI().ButtonSet.OK_CANCEL);
    
    if (response.getSelectedButton() === getUI().Button.OK) {
      const action = response.getResponseText().trim();
      
      if (action === '7') {
        showTasksForChildDate(savedCellAddress, activeSheet);
      } else if (action === '8') {
        runIntegrityCheck();
      } else {
        handleChildAction(action, savedCellAddress, activeSheet);
      }
    }
  } else if (cellType === "Pedagogue") {
    // ИСПРАВЛЕННОЕ МЕНЮ ДЛЯ ПЕДАГОГА С 3 ОПЦИЯМИ
    message = `Выберите действие для "${personName}":\n\n` +
      `1 - Уведомить специалиста "клиент не придет"\n` +
      `2 - Уведомить всех сотрудников "занятий сегодня не будет"\n` +
      `3 - Отправить расписание в Max\n` +
      `4 - Проверка целостности данных`;
    
    response = getUI().prompt(personName, message, getUI().ButtonSet.OK_CANCEL);
    if (response.getSelectedButton() === getUI().Button.OK) {
      const action = response.getResponseText().trim();
      
      // Обрабатываем действия для педагога
      switch (action) {
        case '1': {
          // Уведомить специалиста "клиент не придет"
          const rightCellAddress = activeSheet.getRange(savedCellAddress).offset(0, 1).getA1Notation();
          const rawDate = findClassDate(rightCellAddress, activeSheet);
          const dateObj = toDateAny_(rawDate);
          const currentDateStr = dateObj
            ? formatDateSafe_(dateObj, 'dd.MM.yyyy')
            : String(rawDate ?? '').trim();
          const classTime = findClassTime(rightCellAddress, activeSheet);
          const childName = activeSheet.getRange(rightCellAddress).getValue();
          const pedagoguesInfo = findPedagogue(rightCellAddress, activeSheet);
          
          if (pedagoguesInfo.length === 0) {
            logAndAlert('Ошибка', 'Педагог не найден', 'Не удалось найти данные педагога.');
            return;
          }
          const messageText = `Хочу уведомить, что занятия ${currentDateStr} в ${classTime} с ${childName} не будет.`;
          sendShortMessage(pedagoguesInfo, messageText);
          break;
        }
        
        case '2': {
          // Уведомить всех сотрудников "занятий сегодня не будет"
          const rightCellAddress = activeSheet.getRange(savedCellAddress).offset(0, 1).getA1Notation();
          const rawDate = findClassDate(rightCellAddress, activeSheet);
          const dateObj = toDateAny_(rawDate);
          const currentDateStr = dateObj
            ? formatDateSafe_(dateObj, 'dd.MM.yyyy')
            : String(rawDate ?? '').trim();
          const pedagogues = getPedagoguesByDate(savedCellAddress, activeSheet);
          const messageAll = `Хочу уведомить, что занятий ${currentDateStr} не будет.`;
          sendShortMessage(pedagogues, messageAll);
          break;
        }
        
        case '3': {
          // ОТПРАВИТЬ РАСПИСАНИЕ В MAX
          try {
            sendWeekSchedule(personName);
          } catch (error) {
            logAndAlert('Ошибка', 'Не удалось отправить расписание', error.toString());
          }
          break;
        }
        
        case '4': {
          // ПРОВЕРКА ЦЕЛОСТНОСТИ ДАННЫХ
          runIntegrityCheck();
          break;
        }

        default:
          logAndAlert('Ошибка', 'Неверный выбор', 'Выбрано некорректное действие.');
          break;
      }
    }
  }
}

// --- Меню для листа "Баланс" ---
function showMenuBalance(savedCellAddress) {
  const activeSheet = SPREADSHEET.getActiveSheet();
  const childName = activeSheet.getRange(savedCellAddress).getValue();
  const message = `Выберите действие для "${childName}":\n\n` +
    `1 - Напомнить об оплате\n` +
    `2 - Отправить родителю отчет\n` +
    `3 - Уведомить всех должников`;

  const response = SpreadsheetApp.getUi().prompt(childName, message, SpreadsheetApp.getUi().ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== SpreadsheetApp.getUi().Button.OK) return;

  const action = response.getResponseText().trim();
  switch (action) {
    case '1':
      const parentData = findParentNamesByKidName(savedCellAddress, activeSheet);
      if (parentData.length === 0) {
        logAndAlert('Ошибка', 'Родитель не найден', 
          `Имя родителя для ребенка "${childName}" не найдено в листе "Клиенты".`);
        return;
      }
      const paymentMessage = `Хотим напомнить Вам, что у Вас закончился абонемент.\nПроверьте, пожалуйста, если все правильно, то оплатите занятия в ближайшее время.`;
      sendShortMessage(parentData, paymentMessage);
      break;
    case '2':
      sendReportToParent(savedCellAddress);
      break;
    case '3':
      // Новая опция: показать всех должников
      showAllDebtorsDialog();
      break;
    default:
      logAndAlert('В разработке', 'Функция не реализована', 'Эта функция будет доступна в будущем.');
      break;
  }
}

/**
 * Меню для листа "Сотрудники"
 */
function showMenuStaff(savedCellAddress) {
  const activeSheet = SPREADSHEET.getActiveSheet();
  const pedagogueName = activeSheet.getRange(savedCellAddress).getValue();
  const message = `Обратите внимание, что специалиста нужно выбирать в столбце Имя.
Выберите действие для "${pedagogueName}":
` +
  `1 - Уведомить о зарплате
` +
  `2 - Отправить отчет по зарплате (скоро)`;
  
  const response = getUI().prompt(pedagogueName, message, getUI().ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== getUI().Button.OK) return;
  
  const action = response.getResponseText().trim();
  switch (action) {
    case '1':
      const salary = findUniversal(CONSTANTS.SHEET_NAMES.STAFF, { 'Имя': pedagogueName }, 'ЗП за текущий месяц');
      const phone = findUniversal(CONSTANTS.SHEET_NAMES.STAFF, { 'Имя': pedagogueName }, 'Телефон');
      
      if (!salary) {
        logAndAlert('Ошибка', 'Зарплата не найдена', `Сумма в столбце "ЗП за текущий месяц" для сотрудника "${pedagogueName}" не найдена.`);
        return;
      }
      if (!phone) {
        logAndAlert('Ошибка', 'Телефон не найден', `Телефон для сотрудника "${pedagogueName}" не найден в листе "Сотрудники".`);
        return;
      }
      
      const salaryMessage = `Ваша ЗП за половину месяца (Академическая) составила: ${Math.round(salary)} руб.
Проверьте, пожалуйста. Спасибо за вашу
работу! 🙏❤️😘`;
      
      // ДОБАВЛЯЕМ MAX ID ДЛЯ СОТРУДНИКА
      const staffMaxId = findUniversal(CONSTANTS.SHEET_NAMES.STAFF, { 'Имя': pedagogueName }, 'Max');
      
      const contactData = [{
        name: pedagogueName,
        phone: phone,
        maxId: staffMaxId || null
      }];
      
      // Используем новое окно с поддержкой Max
      sendMessageNew(contactData, salaryMessage);
      break;
      
    default:
      logAndAlert('В разработке', 'Функция не реализована', 'Эта функция будет доступна в будущем.');
      break;
  }
}


// =================================== ОБРАБОТЧИКИ ДЕЙСТВИЙ (HANDLERS) ===================================

/**
 * Обрабатывает действия, выбранные для ребенка.
 * @param {string} action - Номер выбранного действия.
 * @param {string} savedCellAddress - Адрес ячейки с именем ребенка.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} activeSheet - Активный лист.
 */
function handleChildAction(action, savedCellAddress, activeSheet) {
  let personName, parentData, currentDate, classTime, message, data, formattedDate, onlyPersonName;
  switch (action) {
    case '1': // Сообщение родителям (бывший кейс '3')
      personName = activeSheet.getRange(savedCellAddress).getValue();
      onlyPersonName = personName.split(' ')[0];
      
      // Получаем базовые данные родителей
      parentData = findParentNamesByKidName(savedCellAddress, activeSheet);
      if (parentData.length === 0) {
        logAndAlert('Ошибка', 'Родитель не найден', `Данные родителя для ребенка "${personName}" не найдены в листе "Клиенты".`);
        return;
      }

      // ДОБАВЛЯЕМ MAX ID К КАЖДОМУ РОДИТЕЛЮ
      // Ищем Max ID в листе Клиенты по имени ребенка
      const childMaxId = findUniversal(CONSTANTS.SHEET_NAMES.CLIENTS, { "Имя": personName }, 'Max');
      
      // Обогащаем массив контактов данными Max
      parentData = parentData.map(p => ({
        name: p.name,
        phone: p.phone,
        maxId: childMaxId || null // Если ID не найден, будет null
      }));

      const sessionTypeValue = sessionType(savedCellAddress, activeSheet);
      currentDate = formatDateSafe_(findClassDate(savedCellAddress, activeSheet), "dd.MM.yy");
      classTime = findClassTime(savedCellAddress, activeSheet);
      
      if (sessionTypeValue !== 'НПД') {
        // Новое подменю для обычных занятий
        message = `Выберите действие:
1 - Напомнить о текущем занятии
2 - Напомнить всем родителям о занятиях (за день)
3 - Уведомить о записи на занятия
4 - Сообщить о первом занятии
5 - Сообщить родителю "занятия не будет"
6 - Ответить родителю "Заморозка" (болезнь)
7 - Уведомить всех родителей, что занятий не будет`;
        
        const response = getUI().prompt(`${personName}`, message, getUI().ButtonSet.OK_CANCEL);
        if (response.getSelectedButton() === getUI().Button.OK) {
          const subAction = response.getResponseText().trim();
          switch (subAction) {
            case '1': // Напомнить о текущем занятии
              message = `Хочу напомнить, что у вас ${currentDate} занятие в ${classTime}.
Сообщите, пожалуйста, придете ли Вы?`;
              break;
            case '2': // Напомнить всем родителям о занятиях (за день)
              data = getChildrenByDate(savedCellAddress, activeSheet);
              sendWhatsAppRemindAttendanceDate(data);
              return; 
            case '3': // Уведомить о записи на занятия
              const schedule = findChildScheduleForWeek(savedCellAddress);
              if (schedule.length === 0) {
                message = "Ваш ребенок записан на занятия. Расписание уточняется.";
              } else {
                message = "\nВаш ребенок записан на занятия по:\n";
                schedule.forEach(item => {
                  const fullServiceName = findUniversal(
                    CONSTANTS.SHEET_NAMES.STAFF,
                    { 'Услуга сокращ.': item.service },
                    'Услуга'
                  );
                  const serviceDisplay = fullServiceName || item.service;
                  message += `${item.dayOfWeek} в ${item.time}     Специалист: ${item.specialist}.     Услуга: ${serviceDisplay}\n`;
                });
              }
              break;
            case '4': // Сообщить о первом занятии
              if (parentData.length === 0) return;
              message = `
${currentDate} в ${classTime} ${onlyPersonName} посетит своё первое занятие.
Принесите, пожалуйста, спортивные штаны и футболку с длинным рукавом. Колени и локти должны быть прикрыты. Сменная обувь не нужна, детки занимаются в носочках.
Вы можете присутствовать на первом занятии, познакомиться с педагогом и программой, задать вопросы.
В следующие занятия ребенок будет занимается с педагогом самостоятельно.`;
              sendMessageNew(parentData, message);
              return;
            case '5': // Сообщить родителю "занятия не будет"
              if (parentData.length === 0) return;
              message = `
К сожалению, наш сотрудник заболел.
${currentDate} в ${classTime} занятия не будет.
Приносим свои извинения!`;
              break;
            case '6': // Ответить родителю "Заморозка" (болезнь)
              if (parentData.length === 0) return;
              message = `спасибо за информацию.
Занятие ${currentDate} ставим на паузу.
Пусть ${personName.split(' ')[0]} скорее поправляется!`;
              break;
            case '7': // Уведомить всех родителей, что занятий не будет
              data = getChildrenByDate(savedCellAddress, activeSheet);
              message = `
Cообщаем, что, к сожалению, ${currentDate} занятия не будет.
Приносим свои извинения!`;
              sendShortMessageForRange(data, message);
              return; 
            default:
              logAndAlert('Ошибка: Неверный выбор. Введено: ' + subAction, 'Ошибка', 'Проверьте правильность выбора.');
              return;
          }
        } else {
          Logger.log('Пользователь отменил выбор');
          return;
        }
      } else {
        // Старое подменю для НПД
        message = `Выберите действие:
1 - Уведомить о записи на НПД
2 - Напомнить о предстоящей НПД`;
        
        const response = getUI().prompt(`${personName}`, message, getUI().ButtonSet.OK_CANCEL);
        if (response.getSelectedButton() === getUI().Button.OK) {
          const subAction = response.getResponseText().trim();
          switch (subAction) {
            case '1':
              message = `
Ваш ребенок ${personName} записан на нейропсихологическую диагностику на ${currentDate} в ${classTime},
по адресу: ${CONSTANTS.ADDRESS}.
На диагностику желательно принести:
- медицинскую карту (если она на руках);
- заключения других специалистов (невролога/психиатра, логопеда/дефектолога);
- результаты обследований (ЭЭГ, УЗДГ сосудов шеи и головы, МРТ головного мозга);
- тетради по русскому языку и математике (если школьник).
Длительность диагностики около 2-х часов.
Стоимость - 6500 р.

Накануне диагностики мы свяжемся с Вами и напомним о визите.`;
              sendMessageNew(parentData, message);
              return;
            case '2':
              message = `
Хотим напомнить, что у вас ${currentDate} в ${classTime} запланирована нейропсихологическая диагностика.
Также хотим напомнить, что на диагностику желательно принести:
- медицинскую карту (если она на руках);
- заключения других специалистов (невролога/психиатра, логопеда/дефектолога);
- результаты обследований (ЭЭГ, УЗДГ сосудов шеи и головы, МРТ головного мозга);
- тетради по русскому языку и математике (если школьник).
Длительность диагностики около 2-х часов.
Стоимость - 6500 р.
Наш адрес: ${CONSTANTS.ADDRESS}.
Сообщите, пожалуйста, придете ли Вы?`;
              sendMessageNew(parentData, message);
              return;
            default:
              logAndAlert('Ошибка: Неверный выбор. Введено: ' + subAction, 'Ошибка', 'Проверьте правильность выбора.');
              return;
          }
        } else {
          Logger.log('Пользователь отменил выбор');
          return;
        }
      }
      
      // Отправляем сообщение через новое окно с Max
      sendMessageNew(parentData, message);
      break;

    case '2': // Добавить посещение занятия
      if (!isChildInDatabase(savedCellAddress, activeSheet)) {
        const response = getUI().alert('Новый ребенок?', `Похоже, "${activeSheet.getRange(savedCellAddress).getValue()}" - новый ребенок.
Добавить его в базу "Клиенты"?`, getUI().ButtonSet.YES_NO);
        if (response === getUI().Button.YES) {
          addChildToDatabase(savedCellAddress, activeSheet);
          getUI().alert('Готово', 'Ребенок добавлен. Не забудьте указать данные родителя, чтобы отправлять уведомления.', getUI().ButtonSet.OK);
        }
      }
      addAttendance(savedCellAddress, 'Вывести сообщение', null, activeSheet);
      break;
    case '3': // Добавить посещения ВСЕМ ДЕТЯМ ЗА ДЕНЬ
      processDateAttendance(savedCellAddress, activeSheet);
      break;
    case '4': // Добавить посещения ВСЕМ ДЕТЯМ ЗА НЕДЕЛЮ
      processAllDaysInSchedule();
      break;
    case '5': // Добавить оплату
      addPayment(savedCellAddress, activeSheet);
      break;
    case '6': // Добавить событие в Google Календарь
      addGoogleCalendarEvent(savedCellAddress, activeSheet);
      break;
    default:
      logAndAlert('Ошибка', 'Неверный выбор', 'Выбрано некорректное действие.');
      break;
  }
}

/**
 * Добавляет событие в Google Календарь для специалиста Белкина И.
 * @param {string} savedCellAddress - Адрес ячейки с именем ребенка.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} activeSheet - Активный лист.
 */

function addGoogleCalendarEvent(savedCellAddress, activeSheet) {
  const childName = activeSheet.getRange(savedCellAddress).getValue();
  if (!childName) {
    getUI().alert('Ошибка', 'Не удалось определить имя ребенка.', getUI().ButtonSet.OK);
    return;
  }

  // Получаем специалиста из ячейки слева
  const range = activeSheet.getRange(savedCellAddress);
  const specialistCell = range.offset(0, -1); // ячейка слева (Специалист)
  const specialistName = specialistCell.getValue();
  
  // Проверяем, что специалист - Белкина И (содержит "Белкин")
  if (!specialistName || !String(specialistName).toLowerCase().includes('белкин')) {
    getUI().alert('Действие недоступно', 
      `Функция добавления события в календарь доступна только для специалиста Белкина И.\nТекущий специалист: ${specialistName || 'не указан'}`, 
      getUI().ButtonSet.OK);
    return;
  }

  // Получаем дату и время занятия
  const classDateRaw = findClassDate(savedCellAddress, activeSheet);
  const dateObj = toDateAny_(classDateRaw);
  if (!dateObj) {
    getUI().alert('Ошибка', 'Не удалось определить дату занятия.', getUI().ButtonSet.OK);
    return;
  }
  const classTime = findClassTime(savedCellAddress, activeSheet);
  if (!classTime) {
    getUI().alert('Ошибка', 'Не удалось определить время занятия.', getUI().ButtonSet.OK);
    return;
  }

  // Парсим время (ожидается формат "ЧЧ:ММ" или "Ч:ММ")
  let hours = 0, minutes = 0;
  const timeMatch = String(classTime).match(/(\d{1,2}):(\d{2})/);
  if (timeMatch) {
    hours = parseInt(timeMatch[1], 10);
    minutes = parseInt(timeMatch[2], 10);
  } else {
    getUI().alert('Ошибка', `Не удалось распознать время "${classTime}". Используйте формат "ЧЧ:ММ".`, getUI().ButtonSet.OK);
    return;
  }

  // Формируем объект даты и времени начала
  const startDateTime = new Date(dateObj);
  startDateTime.setHours(hours, minutes, 0, 0);

  // ПАРСИМ ВРЕМЯ ОКОНЧАНИЯ из той же ячейки "Время"
  // Предполагается формат "10:00-12:00" или "10:00 – 12:00" или "10:00 - 12:00"
  let endHours = hours, endMinutes = minutes;
  const timeRangeMatch = String(classTime).match(/(\d{1,2}):(\d{2})\s*[-–—]\s*(\d{1,2}):(\d{2})/);
  if (timeRangeMatch) {
    endHours = parseInt(timeRangeMatch[3], 10);
    endMinutes = parseInt(timeRangeMatch[4], 10);
  } else {
    // Если формат не распознан, по умолчанию +1 час
    endHours = hours + 1;
    endMinutes = minutes;
  }

  const endDateTime = new Date(dateObj);
  endDateTime.setHours(endHours, endMinutes, 0, 0);

  // Если время окончания раньше времени начала (переход через полночь), добавляем день
  if (endDateTime < startDateTime) {
    endDateTime.setDate(endDateTime.getDate() + 1);
  }

  // Получаем услугу
  const service = sessionType(savedCellAddress, activeSheet) || 'не указана';
  
  // Получаем примечание к ячейке ребенка
  const cellNote = activeSheet.getRange(savedCellAddress).getNote() || '';
  
  // Извлекаем телефон из примечания
  let phone = '';
  const phoneMatch = cellNote.match(/[\+\d][\d\s\-\(\)]{5,}/);
  if (phoneMatch) phone = phoneMatch[0].trim();
  
  // Описание мероприятия - всё примечание целиком
  const descriptionNote = cellNote;
  
  // ФОРМИРУЕМ НАЗВАНИЕ СОБЫТИЯ в зависимости от наличия телефона
  let eventTitle;
  if (phone) {
    // Если телефон есть - включаем его в название
    eventTitle = `Перемена, Услуга: ${service}, Клиент: ${childName}, Телефон: ${phone}`;
  } else {
    // Если телефона нет - название без телефона
    eventTitle = `Перемена, Услуга: ${service}, Клиент: ${childName}`;
  }
  
  // Берем Центр из файла config
  const location = CENTER_CONFIG.CALENDAR_LOCATION || 'Не указано';

  // ID календаря для Белкиной И.
  const calendarId = CENTER_CONFIG.CALENDAR_ID;
  
  try {
    const calendar = CalendarApp.getCalendarById(calendarId);
    if (!calendar) {
      getUI().alert('Ошибка', `Календарь с ID "${calendarId}" не найден. Проверьте доступность.`, getUI().ButtonSet.OK);
      return;
    }
    
    const event = calendar.createEvent(
      eventTitle,
      startDateTime,
      endDateTime,
      {
        description: descriptionNote,
        location: location
      }
    );
    
  if (event) {
    // Добавляем поп-ап напоминание (всплывающее) за 1 день (24 часа * 60 минут = 1440 минут)
    event.addPopupReminder(24 * 60); // 1440 минут = 24 часа
      getUI().alert('Успех', `Событие добавлено в календарь:\nДата: ${formatDateSafe_(dateObj, 'dd.MM.yyyy')}\nВремя: ${classTime}\nМесто: ${location}\nКлиент: ${childName}\nУслуга: ${service}`, getUI().ButtonSet.OK);
    } else {
      getUI().alert('Ошибка', 'Не удалось создать событие.', getUI().ButtonSet.OK);
    }
  } catch (error) {
    getUI().alert('Ошибка', `При создании события произошла ошибка:\n${error.toString()}`, getUI().ButtonSet.OK);
    Logger.log(`Calendar error: ${error.toString()}`);
  }
}

/**
* Обрабатывает ВСЕ дни (все блоки "Дата ... / Время ...") на листе "Расписание"
* и добавляет посещения всем детям за неделю.
*
* ОПТИМИЗАЦИЯ: все строки собираются в памяти и записываются ОДНИМ вызовом setValues.
*/
function processAllDaysInSchedule() {
  const scheduleSheet = SPREADSHEET.getSheetByName(CONSTANTS.SHEET_NAMES.SCHEDULE);
  if (!scheduleSheet) {
    getUI().alert('Ошибка', 'Лист "Расписание" не найден.', getUI().ButtonSet.OK);
    return;
  }
  try {
    checkSheetExists(CONSTANTS.SHEET_NAMES.ATTENDANCE);
  } catch (e) {
    return;
  }

  const lastRow = scheduleSheet.getLastRow();
  const lastCol = scheduleSheet.getLastColumn();
  if (lastRow < 2 || lastCol < 4) {
    getUI().alert('Информация', 'Лист "Расписание" пустой или структура слишком маленькая.', getUI().ButtonSet.OK);
    return;
  }

  const allData = scheduleSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const warnings = [];
  const missingCosts = [];
  const added = [];
  let blocksFound = 0;
  let lessonsWithCost = 0;   // занятия с ненулевой стоимостью
  let weeklyRevenue = 0;     // выручка за неделю
  let weeklySalary = 0;   // ЗП за неделю

  // Прогреваем кэш базы детей ОДИН раз на всю неделю
  const childrenSet = getChildrenNameSet_();

  // === СБОРЩИК: все строки для пакетной записи ===
  const allDataToInsert = [];
  // Ячейки для пакетной подсветки (чтобы не дёргать setBackground на каждой)
  const cellsToHighlight = [];

  // Ищем все "Дата" по всему листу
  for (let r = 0; r < allData.length; r++) {
    for (let c = 0; c < allData[r].length; c++) {
      if (String(allData[r][c]).trim() !== 'Дата') continue;

      const rawDateValue = (c + 1 < lastCol) ? allData[r][c + 1] : null;
      const rawDateStr = String(rawDateValue ?? '').trim();
      if (!rawDateStr) continue;

      const dateObj = toDateAny_(rawDateValue);
      if (!dateObj) {
        warnings.push({
          dateStr: '(дата не распознана)',
          child: '(блок)',
          reason: `Нераспознанная дата справа от "Дата": "${rawDateStr}"`
        });
        continue;
      }

      const dateStr = formatDateSafe_(dateObj, 'dd.MM.yyyy');

      const timeHeaderRow = findTimeHeaderRow_(allData, r, c);
      if (timeHeaderRow === -1) {
        warnings.push({ dateStr, child: '(блок)', reason: 'Не найдена строка "Время" под блоком "Дата"' });
        continue;
      }

      const childCol = c + 2;
      const serviceCol = c + 3;
      if (serviceCol >= lastCol) {
        warnings.push({
          dateStr, child: '(блок)',
          reason: 'Недостаточно колонок для блока (ожидались 4 колонки: Время, Специалист, С кем занятие, Услуга)'
        });
        continue;
      }

      blocksFound++;

      const startRow = timeHeaderRow + 1;
      const endRowExclusive = findNextDateRowInColumn_(allData, c, timeHeaderRow + 1);

      for (let rr = startRow; rr < endRowExclusive; rr++) {
        const childName = safeCellStr_(allData, rr, childCol);
        if (!childName) continue;
        if (/перерыв|пауза|отмена/i.test(childName)) continue;

        const childCellA1 = scheduleSheet.getRange(rr + 1, childCol + 1).getA1Notation();

        try {
          if (!childrenSet.has(String(childName).trim())) {
            warnings.push({
              dateStr, child: childName,
              reason: 'Ребенок не найден в базе "Клиенты" (в недельном режиме автодобавление отключено)'
            });
            continue;
          }

          // ⚡ Режим 'collect' — данные собираются, но НЕ пишутся в лист
          const result = addAttendance(childCellA1, null, dateObj, scheduleSheet, 'collect');

          if (result && result.success) {
            if (Array.isArray(result.dataToInsert) && result.dataToInsert.length > 0) {
              allDataToInsert.push(...result.dataToInsert);
              cellsToHighlight.push(childCellA1);

              // Стоимость занятия одинакова для всех строк одного занятия
              // (при нескольких педагогах finalCost повторяется в каждой строке),
              // поэтому берём row[4] ТОЛЬКО из первой строки, чтобы не удвоить выручку.
              const lessonCost = Number(result.dataToInsert[0][4]) || 0;
              if (lessonCost > 0) {
                lessonsWithCost++;
                weeklyRevenue += lessonCost;
              }
            }

            added.push({ dateStr, child: childName });

            if (result.costWasMissing) {
              missingCosts.push({
                dateStr,
                child: result.childName || childName,
                service: result.service || '(услуга не определена)'
              });
            }
          } else {
            warnings.push({
              dateStr, child: childName,
              reason: (result && result.reason) ? result.reason
                : 'Не удалось добавить посещение (проверьте структуру, педагога, услугу, время/стоимость)'
            });
          }
        } catch (e) {
          warnings.push({
            dateStr, child: childName,
            reason: `Исключение при добавлении: ${e && e.message ? e.message : String(e)}`
          });
        }
      }
    }
  }

  // === ОДИН вызов setValues для всех собранных строк ===
  if (allDataToInsert.length > 0) {
    try {
      const sheet = checkSheetExists(CONSTANTS.SHEET_NAMES.ATTENDANCE);
      const targetRow = sheet.getLastRow() + 1;
      const numCols = allDataToInsert[0].length;
      sheet.getRange(targetRow, 1, allDataToInsert.length, numCols).setValues(allDataToInsert);
      Logger.log(`Пакетно записано ${allDataToInsert.length} строк посещений.`);
    } catch (e) {
      warnings.push({
        dateStr: '(запись)', child: '(все)',
        reason: `Ошибка пакетной записи: ${e && e.message ? e.message : String(e)}`
      });
    }
  }

  // === Пакетная подсветка ячеек ===
  if (cellsToHighlight.length > 0) {
    try {
      const rangeList = scheduleSheet.getRangeList(cellsToHighlight);
      rangeList.setBackground(CONSTANTS.COLOR_ATTENDED_KID);
    } catch (e) {
      Logger.log(`Не удалось подсветить ячейки: ${e.message}`);
    }
  }

  // === Итоговое окно ===
  const addedCount = added.length;
  const warnCount = warnings.length;
  const missingCostCount = missingCosts.length;
  const lessonsWithoutCost = addedCount - lessonsWithCost;

  let message = '';
  message += 'Готово.\n';
  message += `Найдено блоков (Дата/Время): ${blocksFound}\n`;
  message += `Добавлено посещений: ${addedCount}\n`;
  message += `Состоялось занятий (стоимость > 0): ${lessonsWithCost}\n`;
  if (lessonsWithoutCost > 0) {
    message += `Без стоимости (0 руб.): ${lessonsWithoutCost}\n`;
  }
  message += `Стоимость оказанных услуг: ${formatNumber(weeklyRevenue)}\n`;
  message += `ЗП сотрудникам: ${formatNumber(weeklySalary)}\n`;
  message += `Выручка (услуги − ЗП): ${formatNumber(weeklyRevenue - weeklySalary)}\n`;

  if (allDataToInsert.length > 0) {
    message += `(строк в листе "Посещения": ${allDataToInsert.length})\n`;
  }

  if (missingCostCount > 0) {
    message += `\nВНИМАНИЕ: добавлено с 0 руб. (не найдена стоимость): ${missingCostCount}\n`;
    missingCosts.slice(0, 25).forEach(x => {
      message += `- ${x.dateStr}: ${x.child} (${x.service})\n`;
    });
    if (missingCostCount > 25) message += `... и еще ${missingCostCount - 25}\n`;
  }
  if (warnCount > 0) {
    message += `\nПредупреждения (не добавлено / неполные данные): ${warnCount}\n`;
    warnings.slice(0, 25).forEach(w => {
      message += `- ${w.dateStr}: ${w.child} — ${w.reason}\n`;
    });
    if (warnCount > 25) message += `... и еще ${warnCount - 25}\n`;
  }
  getUI().alert('Посещения за неделю', message, getUI().ButtonSet.OK);
}

/** Ищет строку "Время" ниже найденной ячейки "Дата" в том же столбце. */
function findTimeHeaderRow_(allData, dateRow, dateCol) {
  const maxLookAhead = 8;

  for (let rr = dateRow + 1; rr < allData.length && rr <= dateRow + maxLookAhead; rr++) {
    if (String(allData[rr][dateCol]).trim() === 'Время') return rr;
  }

  // fallback до следующей "Дата"
  for (let rr = dateRow + 1; rr < allData.length; rr++) {
    const v = String(allData[rr][dateCol]).trim();
    if (v === 'Время') return rr;
    if (v === 'Дата') break;
  }

  return -1;
}

/** Ищет следующую строку "Дата" в заданном столбце, начиная с fromRow (0-based). */
function findNextDateRowInColumn_(allData, col, fromRow) {
  for (let rr = fromRow; rr < allData.length; rr++) {
    if (String(allData[rr][col]).trim() === 'Дата') return rr;
  }
  return allData.length;
}

/** Безопасно берет строку из массива как trimmed string. */
function safeCellStr_(allData, r, c) {
  if (r < 0 || c < 0) return '';
  if (!allData[r] || typeof allData[r][c] === 'undefined') return '';
  return String(allData[r][c] || '').trim();
}

/**
 * Обрабатывает действия, выбранные для педагога (расширенная версия).
 * @param {string} action - Номер выбранного действия.
 * @param {string} savedCellAddress - Адрес ячейки с именем педагога.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} activeSheet - Активный лист.
 */
function handlePedagogueAction(action, savedCellAddress, activeSheet) {
  const range = activeSheet.getRange(savedCellAddress);
  const rightCellAddress = range.offset(0, 1).getA1Notation(); // Ячейка с ребенком

  // было: const currentDate = findClassDate(...)
  const rawDate = findClassDate(rightCellAddress, activeSheet);
  const dateObj = toDateAny_(rawDate);
  const currentDateStr = dateObj
    ? formatDateSafe_(dateObj, 'dd.MM.yyyy')
    : String(rawDate ?? '').trim(); // fallback, если дата не распознана

  switch (action) {
    case '1': {
      const classTime = findClassTime(rightCellAddress, activeSheet);
      const personName = activeSheet.getRange(rightCellAddress).getValue();
      const pedagoguesInfo = findPedagogue(rightCellAddress, activeSheet);
      if (pedagoguesInfo.length === 0) {
        logAndAlert('Ошибка', 'Педагог не найден', 'Не удалось найти данные педагога.');
        return;
      }
      const message = `Хочу уведомить, что занятия ${currentDateStr} в ${classTime} с ${personName} не будет.`;
      sendShortMessage(pedagoguesInfo, message);
      break;
    }

    case '2': {
      const pedagogues = getPedagoguesByDate(savedCellAddress, activeSheet);
      const messageAll = `Хочу уведомить, что занятий ${currentDateStr} не будет.`;
      sendShortMessage(pedagogues, messageAll);
      break;
    }

    case '3': {
      // НОВАЯ ОПЦИЯ: Отправить в Max расписание сотрудника
      const pedagogueName = activeSheet.getRange(savedCellAddress).getValue();
      if (!pedagogueName) {
        logAndAlert('Ошибка', 'Имя сотрудника не найдено', 'Не удалось определить имя сотрудника.');
        return;
      }
      sendWeekSchedule(pedagogueName);
      break;
    }

    default:
      logAndAlert('Ошибка', 'Неверный выбор', 'Выбрано некорректное действие.');
      break;
  }
}


// =================================== КЛЮЧЕВЫЕ ОПЕРАЦИИ (ДОБАВЛЕНИЕ ДАННЫХ) ===================================

/**
* Добавляет запись о посещении. Работает в трёх режимах:
*  - 'interactive' - с диалогами для пользователя (для одиночного добавления).
*  - 'batch'       - без диалогов, с записью в лист (массовая обработка).
*  - 'collect'     - без диалогов, БЕЗ записи в лист. Возвращает dataToInsert
*                    в результате — вызывающая функция сама сделает пакетную запись.
*
* @param {string} savedCellAddress - Адрес ячейки с именем ребёнка.
* @param {string|null} flagMessage - Если задана, показывает итоговое сообщение (только в interactive).
* @param {Date|string|null} inputDate - Явно заданная дата занятия (опционально).
* @param {GoogleAppsScript.Spreadsheet.Sheet} activeSheet - Лист "Расписание".
* @param {string} mode - Режим работы: 'interactive' | 'batch' | 'collect'.
* @returns {object} { success, costWasMissing, childName, service, dataToInsert?, reason? }
*/
function addAttendance(savedCellAddress, flagMessage, inputDate, activeSheet, mode = 'interactive') {
  const isCollect = (mode === 'collect');
  const isInteractive = (mode === 'interactive');

  const childName = activeSheet.getRange(savedCellAddress).getValue();

  let classDate;
  if (inputDate) {
    classDate = toDateAny_(inputDate);
  } else {
    const dateFromSheet = findClassDate(savedCellAddress, activeSheet);
    classDate = toDateAny_(dateFromSheet);
  }
  if (!classDate) {
    if (isInteractive) {
      logAndAlert('Ошибка', 'Дата занятия не найдена', 'Не удалось определить дату занятия. Проверьте блок "Дата".');
    }
    return { success: false, reason: 'Дата занятия не распознана' };
  }

  const formattedDate = formatDateSafe_(classDate, "dd.MM.yy");
  const dayOfWeek = ['Вс', 'Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб'][classDate.getDay()];

  const pedagoguesInfo = findPedagogue(savedCellAddress, activeSheet);
  if (pedagoguesInfo.length === 0) {
    if (isInteractive) logAndAlert('Ошибка', 'Педагог не найден', 'Проверьте расписание и лист "Сотрудники".');
    return { success: false, reason: 'Педагог не найден' };
  }

  const countChildren = countChildrenInGroup(savedCellAddress, activeSheet);
  const sessionTypeValue = sessionType(savedCellAddress, activeSheet);
  if (!sessionTypeValue) {
    if (isInteractive) logAndAlert('Ошибка', 'Услуга не найдена', `Услуга для ребенка "${childName}" не указана в расписании.`);
    return { success: false, reason: 'Услуга не указана' };
  }

  const classTime = findClassTime(savedCellAddress, activeSheet);

  // === Расчёт стоимости занятия ===
  const isGroup = countChildren > 1;
  const groupType = isGroup ? "Группа" : "Индив";

  const packetCost = findUniversal(
    CONSTANTS.SHEET_NAMES.CLIENTS,
    { "Имя": childName, "Услуга": sessionTypeValue, "Группа/Индива": groupType },
    'Стоимость абонемента'
  );
  const singleCost = findUniversal(
    CONSTANTS.SHEET_NAMES.CLIENTS,
    { "Имя": childName, "Услуга": sessionTypeValue, "Группа/Индива": groupType },
    'Стоимость разового'
  );

  let finalCost = 0;
  let costWasMissing = false;
  if (packetCost && packetCost > 0) {
    finalCost = packetCost / 8;
  } else if (singleCost && singleCost > 0) {
    finalCost = singleCost;
  } else {
    finalCost = 0;
    costWasMissing = true;
    if (isInteractive) {
      const groupText = isGroup ? `Групповое (${countChildren} чел.)` : "Индивидуальное";
      const response = getUI().alert(
        'Внимание!',
        `Стоимость услуги "${sessionTypeValue}" (${groupText}) для ребенка "${childName}" не найдена в листе "Клиенты".\nДобавить посещение с нулевой стоимостью?`,
        getUI().ButtonSet.YES_NO
      );
      if (response !== getUI().Button.YES) {
        Logger.log(`Пользователь отменил добавление занятия для ${childName} из-за нулевой стоимости.`);
        return { success: false, costWasMissing: true, childName, service: sessionTypeValue, reason: 'Отменено пользователем' };
      }
    }
  }

  Logger.log(`Ребенок: ${childName}, Услуга: ${sessionTypeValue}, Тип: ${groupType}, Детей в группе: ${countChildren}, Стоимость: ${finalCost}`);

  // === Формируем строки для вставки ===
  const dataToInsert = pedagoguesInfo.map(pedagogue => {
    const salaryRaw = findUniversal(
      CONSTANTS.SHEET_NAMES.STAFF,
      { 'Имя': pedagogue.name, 'Услуга сокращ.': sessionTypeValue },
      `ЗП ${countChildren} чел`
    );
    const salaryNum = (typeof salaryRaw === 'number') ? salaryRaw : parseNumber(String(salaryRaw ?? ''));
    const pedagogueSalary = (isFinite(salaryNum) && countChildren > 0) ? (salaryNum / countChildren) : 0;
    return [
      formattedDate,
      dayOfWeek,
      classTime,
      childName,
      finalCost,
      pedagogue.name,
      pedagoguesInfo.length,
      sessionTypeValue,
      countChildren,
      pedagogueSalary || 0,
      1 / pedagoguesInfo.length
    ];
  });

  // === В режиме 'collect' — НЕ пишем в лист, возвращаем данные ===
  if (isCollect) {
    // Подсветку ячейки тоже пропускаем — это массовый режим
    return {
      success: true,
      costWasMissing,
      childName,
      service: sessionTypeValue,
      dataToInsert
    };
  }

  // === Обычная запись в лист (interactive / batch) ===
  if (dataToInsert.length > 0) {
    const sheet = checkSheetExists(CONSTANTS.SHEET_NAMES.ATTENDANCE);
    sheet.getRange(sheet.getLastRow() + 1, 1, dataToInsert.length, dataToInsert[0].length).setValues(dataToInsert);
    Logger.log(`Добавлено ${dataToInsert.length} строк о посещении для ${childName}.`);
  }

  if (flagMessage) {
    const message = dataToInsert.map(row =>
      `Ребенок: ${row[3]}\nДата: ${row[0]}, Время: ${row[2]}\nУслуга: ${row[7]}, Стоимость: ${row[4]}\n` +
      `Педагог: ${row[5]}, Начислено: ${row[9]}`
    ).join('\n');
    logAndAlert(`Занятие добавлено: ${childName}`, 'Добавлено занятие', message);
  }

  activeSheet.getRange(savedCellAddress).setBackground(CONSTANTS.COLOR_ATTENDED_KID);

  return { success: true, costWasMissing, childName, service: sessionTypeValue };
}

/**
 * Добавляет запись об оплате в лист "Оплаты".
 * @param {string} savedCellAddress - Адрес ячейки с именем ребенка.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} activeSheet - Активный лист.
 */
function addPayment(savedCellAddress, activeSheet) {
  const childName = activeSheet.getRange(savedCellAddress).getValue();
  
  const amountResponse = getUI().prompt('Сумма оплаты:', `Введите сумму для "${childName}"`, getUI().ButtonSet.OK_CANCEL);
  if (amountResponse.getSelectedButton() !== getUI().Button.OK) return;
  const amount = parseFloat(amountResponse.getResponseText().replace(',', '.'));
  if (isNaN(amount) || amount <= 0) {
    logAndAlert('Ошибка', 'Некорректная сумма', 'Введите положительное число.');
    return;
  }

  const dateResponse = getUI().prompt('Дата оплаты (ДД.ММ.ГГГГ):', 'Оставьте пустым для сегодняшней даты.', getUI().ButtonSet.OK_CANCEL);
  if (dateResponse.getSelectedButton() !== getUI().Button.OK) return;
  
  let paymentDate;
  const dateInput = dateResponse.getResponseText().trim();
  if (dateInput) {
    const [day, month, year] = dateInput.split('.');
    paymentDate = new Date(year, month - 1, day);
    if (isNaN(paymentDate.getTime())) {
      logAndAlert('Ошибка', 'Некорректная дата', 'Введите дату в формате ДД.ММ.ГГГГ.');
      return;
    }
  } else {
    paymentDate = new Date();
  }

  const parentName = findUniversal(CONSTANTS.SHEET_NAMES.CLIENTS, {"Имя": childName}, 'Имя родителя');
  const sheet = checkSheetExists(CONSTANTS.SHEET_NAMES.PAYMENTS);
  const formattedDate = formatDateSafe_(paymentDate, 'dd.MM.yy');
  sheet.appendRow([formattedDate, childName, parentName || '', amount]);

  logAndAlert('Оплата добавлена', 'Успех', `Добавлена оплата для "${childName}" на сумму ${amount} руб. от ${formattedDate}.`);
}

// =================================== УНИВЕРСАЛЬНЫЕ И ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ===================================

/**
 * Универсальная функция поиска значения в листе по нескольким критериям.
 * @param {string} sheetName - Имя листа для поиска.
 * @param {Object.<string, any>} criteria - Объект, где ключ - имя столбца, значение - искомое значение.
 * @param {string} targetColumnName - Имя столбца, из которого нужно вернуть значение.
 * @returns {any|null} Найденное значение или null.
 */
/**
 * Универсальный поиск по листу: находит строку по набору критериев и возвращает значение из целевой колонки.
 *
 * КЛЮЧЕВЫЕ ИДЕИ:
 * 1) Кэшируем заголовки и индексы колонок на уровне выполнения скрипта (в памяти).
 * 2) Кэшируем "индекс" значений (Map) для частых запросов вида: (sheetName, criteria, targetColumnName).
 *    Это ускоряет повторные findUniversal в циклах (batch).
 * 3) Нормализуем заголовки (учёт \n, <br>, слешей).
 *
 * ВАЖНО:
 * - Это кэш в пределах одного запуска скрипта. Между запусками он не сохраняется.
 * - Для "массовых" операций лучше строить отдельный индекс заранее, но этот вариант уже ощутимо ускорит.
 */

// ---- ВНУТРЕННИЕ КЭШИ (на время выполнения) ----
const __FU_CACHE__ = {
  headersBySheet: new Map(),
  colIndexBySheet: new Map(),
  dataBySheet: new Map(),
  findResultCache: new Map(),
  sourceId: null  // ← ДОБАВИТЬ ЭТУ СТРОКУ
};

/** Нормализует заголовок: переносы/BR -> '/', двойные слеши схлопнуть, trim */
function __fuNormalizeHeader_(s) {
  return String(s ?? '')
    .replace(/<br\s*\/?>/gi, '/')
    .replace(/\n/g, '/')
    .replace(/\/\//g, '/')
    .trim();
}

/** Нормализует значение для сравнения в findUniversal: trim, без лишних пробелов */
function __fuNormValue_(v) {
  return String(v ?? '').trim();
}

/** Пробуем привести строковые числа вида "17 700" / "17 700" / "17,5" -> number */
function __fuMaybeNumber_(v) {
  if (typeof v === 'number') return v;
  if (typeof v !== 'string') return v;

  const s = v.replace(/[\s\u00A0]/g, '').replace(',', '.');
  const num = parseFloat(s);
  return isNaN(num) ? v : num;
}

/**
 * Грузит data + ищет строку заголовков (в первых 4 строках) и кэширует.
 * Заголовок определяется наличием хотя бы одного столбца из criteria.
 */
function __fuPrimeSheet_(sheetName, criteriaKeys) {
  // Проверяем, нужно ли обновить кэш (если изменилась таблица-источник)
  const currentSourceId = SOURCE_SPREADSHEET_ID;
  if (__FU_CACHE__.sourceId !== currentSourceId) {
    __FU_CACHE__.headersBySheet = new Map();
    __FU_CACHE__.colIndexBySheet = new Map();
    __FU_CACHE__.dataBySheet = new Map();
    __FU_CACHE__.findResultCache = new Map();
    __FU_CACHE__.sourceId = currentSourceId;
  }

  if (__FU_CACHE__.headersBySheet.has(sheetName) && __FU_CACHE__.dataBySheet.has(sheetName)) {
    return;
  }

  // ИСПРАВЛЕНИЕ: используем getSourceSpreadsheet() вместо активной таблицы
  const ss = getSourceSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Лист "${sheetName}" не найден в таблице 2!`);
  }

  const data = sheet.getDataRange().getValues();
  __FU_CACHE__.dataBySheet.set(sheetName, data);

  let headers = [];
  let headerRowIndex = -1;

  for (let i = 0; i < Math.min(4, data.length); i++) {
    const row = data[i].map(cell => __fuNormalizeHeader_(cell));
    const hasAny = criteriaKeys.some(k => row.includes(k));
    if (hasAny) {
      headers = row;
      headerRowIndex = i;
      break;
    }
  }

  if (headerRowIndex === -1) {
    __FU_CACHE__.headersBySheet.set(sheetName, { headers: [], headerRowIndex: -1 });
    __FU_CACHE__.colIndexBySheet.set(sheetName, new Map());
    return;
  }

  const map = new Map();
  headers.forEach((h, idx) => {
    if (!h) return;
    if (!map.has(h)) map.set(h, idx);
  });

  __FU_CACHE__.headersBySheet.set(sheetName, { headers, headerRowIndex });
  __FU_CACHE__.colIndexBySheet.set(sheetName, map);
}

/**
 * Делает стабильный ключ под кэш результата:
 * sheetName + targetColumnName + JSON(criteria sorted keys)
 */
function __fuMakeKey_(sheetName, criteria, targetColumnName) {
  const keys = Object.keys(criteria).sort();
  const obj = {};
  keys.forEach(k => obj[k] = __fuNormValue_(criteria[k]));
  return `${sheetName}||${targetColumnName}||${JSON.stringify(obj)}`;
}

/**
 * Универсальная функция поиска значения в листе по нескольким критериям.
 * @param {string} sheetName - Имя листа для поиска.
 * @param {Object.<string, any>} criteria - Объект, где ключ - имя столбца, значение - искомое значение.
 * @param {string} targetColumnName - Имя столбца, из которого нужно вернуть значение.
 * @returns {any|null} Найденное значение или null.
 */
function findUniversal(sheetName, criteria, targetColumnName) {
  const criteriaKeys = Object.keys(criteria || {});
  if (criteriaKeys.length === 0) return null;

  // Проверяем, нужно ли обновить кэш (если изменилась таблица-источник)
  const currentSourceId = SOURCE_SPREADSHEET_ID;
  if (__FU_CACHE__.sourceId !== currentSourceId) {
    __FU_CACHE__.headersBySheet = new Map();
    __FU_CACHE__.colIndexBySheet = new Map();
    __FU_CACHE__.dataBySheet = new Map();
    __FU_CACHE__.findResultCache = new Map();
    __FU_CACHE__.sourceId = currentSourceId;
  }

  // кэш результата (часто findUniversal вызывается много раз с одинаковыми аргументами)
  const cacheKey = __fuMakeKey_(sheetName, criteria, targetColumnName);
  if (__FU_CACHE__.findResultCache.has(cacheKey)) {
    return __FU_CACHE__.findResultCache.get(cacheKey);
  }

  // загрузка data + заголовков
  __fuPrimeSheet_(sheetName, criteriaKeys);

  const meta = __FU_CACHE__.headersBySheet.get(sheetName);
  const data = __FU_CACHE__.dataBySheet.get(sheetName) || [];

  if (!meta || meta.headerRowIndex === -1) {
    __FU_CACHE__.findResultCache.set(cacheKey, null);
    return null;
  }

  const colMap = __FU_CACHE__.colIndexBySheet.get(sheetName) || new Map();

  // индексы колонок по критериям
  const searchCols = {};
  for (const colName of criteriaKeys) {
    const idx = colMap.get(colName);
    if (typeof idx !== 'number') {
      __FU_CACHE__.findResultCache.set(cacheKey, null);
      return null;
    }
    searchCols[colName] = idx;
  }

  // индекс целевой колонки
  const targetIdx = colMap.get(targetColumnName);
  if (typeof targetIdx !== 'number') {
    __FU_CACHE__.findResultCache.set(cacheKey, null);
    return null;
  }

  // поиск строк данных
  for (let r = meta.headerRowIndex + 1; r < data.length; r++) {
    const row = data[r];
    if (!row || row.every(cell => cell === null || cell === '' || cell === undefined)) continue;

    const isMatch = criteriaKeys.every(colName => {
      const idx = searchCols[colName];
      const cellStr = __fuNormValue_(row[idx]);
      const critStr = __fuNormValue_(criteria[colName]);
      return cellStr === critStr;
    });

    if (!isMatch) continue;

    let result = row[targetIdx];

    // Приводим строковые числа вида "17 700" -> 17700
    result = __fuMaybeNumber_(result);

    // Пустое -> null
    const finalRes = (result === '' || typeof result === 'undefined') ? null : result;

    __FU_CACHE__.findResultCache.set(cacheKey, finalRes);
    return finalRes;
  }

  __FU_CACHE__.findResultCache.set(cacheKey, null);
  return null;
}

/** Оптимизированный поиск даты: читает только последние 35 строк вместо всего столбца */
function findClassDate(savedCellAddress, activeSheet) {
  const range = activeSheet.getRange(savedCellAddress);
  const row = range.getRow();
  const col = range.getColumn() - 2;
  if (col < 1) return null;

  // Читаем только блок, где реально может быть "Дата"
  const searchHeight = Math.min(row, 35);
  const startRow = row - searchHeight + 1;

  const data = activeSheet.getRange(startRow, col, searchHeight, 2).getValues();
  for (let i = data.length - 1; i >= 0; i--) {
    if (String(data[i][0]).trim() === "Дата") {
      return data[i][1];
    }
  }
  return null;
}

/**
 * Находит педагога(ов) для занятия.
 * @returns {Array<{name: string, phone: string|null}>} Массив объектов педагогов.
 */
function findPedagogue(savedCellAddress, activeSheet) {
  const range = activeSheet.getRange(savedCellAddress);
  const row = range.getRow();
  const col = range.getColumn() - 1;
  if (col < 1) return [];

  const columnData = activeSheet.getRange(1, col, row, 1).getValues();
  let pedagoguesNames = [];
  for (let i = columnData.length - 1; i >= 0; i--) {
    if (columnData[i][0]) {
      pedagoguesNames = String(columnData[i][0]).split('/').map(p => p.trim());
      break;
    }
  }
  if (pedagoguesNames.length === 0) return [];

  const staffSheet = checkSheetExists(CONSTANTS.SHEET_NAMES.STAFF);
  const lastRow = staffSheet.getLastRow();

  // Кеш по сотрудникам
  if (__STAFF_CACHE__.byName === null || __STAFF_CACHE__.lastRow !== lastRow) {
    const staffData = staffSheet.getDataRange().getValues();
    const headers = staffData[1].map(String);
    const nameCol = headers.indexOf('Имя');
    const phoneCol = headers.indexOf('Телефон');
    const map = new Map();
    for (const row of staffData) {
      const name = row[nameCol];
      if (name) map.set(String(name), row[phoneCol] || null);
    }
    __STAFF_CACHE__.byName = map;
    __STAFF_CACHE__.lastRow = lastRow;
  }

  return pedagoguesNames.map(name => ({
    name,
    phone: __STAFF_CACHE__.byName.get(name) ?? null
  })).filter(p => p.name);
}

/**
 * Находит данные родителей по имени ребенка (с использованием адреса ячейки).
 * @returns {Array<{name: string, phone: string|null}>} Массив объектов родителей.
 */
function findParentNamesByKidName(savedCellAddress, activeSheet) {
  const childName = activeSheet.getRange(savedCellAddress).getValue();
  return findParentNamesByKidNameByExactName(childName);
}

/**
 * Считает количество детей в группе.
 */
function countChildrenInGroup(savedCellAddress, activeSheet) {
  const range = activeSheet.getRange(savedCellAddress);
  const row = range.getRow();
  const col = range.getColumn();
  
  const data = activeSheet.getRange(1, col - 1, activeSheet.getLastRow(), 2).getValues();

  let groupStartRow = -1;
  for (let i = row - 1; i >= 0; i--) {
    if (data[i][0]) { // Нашли педагога в левой колонке
      groupStartRow = i;
      break;
    }
  }
  if (groupStartRow === -1) return 0;
  
  let count = 0;
  for (let i = groupStartRow; i < data.length; i++) {
    if (i > groupStartRow && data[i][0]) break; // Нашли следующего педагога
    if (data[i][1]) count++; // Есть ребенок в правой колонке
  }
  return count;
}


/**
 * Определяет услугу, оказанную ребенку.
 */
function sessionType(savedCellAddress, activeSheet) {
  const range = activeSheet.getRange(savedCellAddress);
  return activeSheet.getRange(range.getRow(), range.getColumn() + 1).getValue();
}

/**
 * Определяет тип ячейки (ребенок или педагог) по заголовку столбца.
 */
function getCellType(savedCellAddress, activeSheet) {
  const range = activeSheet.getRange(savedCellAddress);
  const col = range.getColumn();
  const headerData = activeSheet.getRange(1, col, range.getRow()).getValues();
  for (let i = headerData.length - 1; i >= 0; i--) {
    const header = String(headerData[i][0]).trim();
    if (header === "С кем занятие") return "Child";
    if (header === "Специалист") return "Pedagogue";
  }
  logAndAlert('Ошибка', 'Не удалось определить тип', 'Проверьте заголовки "С кем занятие" или "Специалист" в столбце.');
  throw new Error("Не удалось определить тип ячейки.");
}

/**
 * Проверяет, существует ли лист с таким именем.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function checkSheetExists(sheetName) {
  const sheet = SPREADSHEET.getSheetByName(sheetName);
  if (!sheet) {
    logAndAlert('Критическая ошибка', `Лист "${sheetName}" не найден!`, 'Обратитесь к разработчику. Выполнение скрипта остановлено.');
    throw new Error(`Лист "${sheetName}" не найден.`);
  }
  return sheet;
}

/**
 * Проверяет, есть ли ребенок в базе "Клиенты".
 */
function getChildrenNameSet_() {
  const clientsSheet = checkSheetExists(CONSTANTS.SHEET_NAMES.CLIENTS);
  const last = clientsSheet.getLastRow();

  // если кэш актуален — возвращаем сразу
  if (__CHILDREN_CACHE__.set && __CHILDREN_CACHE__.lastRow === last) {
    return __CHILDREN_CACHE__.set;
  }

  if (last < 2) {
    __CHILDREN_CACHE__.set = new Set();
    __CHILDREN_CACHE__.lastRow = last;
    return __CHILDREN_CACHE__.set;
  }

  const values = clientsSheet.getRange(2, 1, last - 1, 1).getValues().flat();
  const s = new Set();
  for (const v of values) {
    const name = String(v || '').trim();
    if (name) s.add(name);
  }

  __CHILDREN_CACHE__.set = s;
  __CHILDREN_CACHE__.lastRow = last;
  return s;
}

function isChildInDatabase(savedCellAddress, activeSheet) {
  const childName = String(activeSheet.getRange(savedCellAddress).getValue() || '').trim();
  if (!childName) return false;

  const set = getChildrenNameSet_();
  return set.has(childName);
}



/**
 * Добавляет ребенка в базу "Клиенты" и "Баланс".
 */
function addChildToDatabase(savedCellAddress, activeSheet) {
  const childName = activeSheet.getRange(savedCellAddress).getValue();
  checkSheetExists(CONSTANTS.SHEET_NAMES.BALANCE).appendRow([childName]);
  const clientsSheet = checkSheetExists(CONSTANTS.SHEET_NAMES.CLIENTS);
  const newRow = clientsSheet.getLastRow() + 1;
  clientsSheet.getRange(newRow, 1).setValue(childName);
  SPREADSHEET.setActiveSheet(clientsSheet);
  clientsSheet.setActiveRange(clientsSheet.getRange(newRow, 2));
  logAndAlert('Ребенок добавлен', `"${childName}" добавлен в "Баланс" и "Клиенты".`, `Теперь введите данные родителя.`);
    // Сброс кэша базы детей (чтобы следующий вызов пересобрал Set)
  __CHILDREN_CACHE__.set = null;
  __CHILDREN_CACHE__.lastRow = 0;
}

/**
 * Логирует сообщение и показывает диалоговое окно.
 */
function logAndAlert(logMessage, alertTitle, alertText) {
  Logger.log(logMessage);
  getUI().alert(alertTitle, alertText, getUI().ButtonSet.OK);
}

// =================================== ЛОГИКА МАССОВЫХ ОПЕРАЦИЙ ===================================

/**
 * Находит диапазон с детьми и дату для определенного дня в расписании.
 * @param {string} savedCellAddress - Адрес ячейки, от которой идет поиск.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} activeSheet - Активный лист.
 * @returns {{childrenRange: GoogleAppsScript.Spreadsheet.Range, currentDate: any}|null}
 */
function getChildrenByDate(savedCellAddress, activeSheet) {
    const range = activeSheet.getRange(savedCellAddress);
    const col = range.getColumn();
    const row = range.getRow();

    const allData = activeSheet.getDataRange().getValues();

    // Ищем верхнюю границу (строку со словом "Время")
    let topRowIndex = -1;
    for (let i = row - 1; i >= 0; i--) {
        // Ищем в столбце на 2 левее колонки с детьми
        if (allData[i][col - 3] && String(allData[i][col - 3]).trim() === "Время") {
            topRowIndex = i;
            break;
        }
    }
    if (topRowIndex === -1 || topRowIndex <= 0) {
      logAndAlert('Ошибка', 'Структура нарушена', "Не найдена верхняя граница группы (ячейка 'Время') или она в первой строке.");
      return null;
    }

    // Ищем нижнюю границу (строку со словом "Дата" СЛЕДУЮЩЕЙ группы)
    let bottomRowIndex = allData.length;
    for (let i = topRowIndex + 1; i < allData.length; i++) {
        if (allData[i][col - 3] && String(allData[i][col - 3]).trim() === "Дата") {
            bottomRowIndex = i;
            break;
        }
    }

    // Определяем дату (находится на одну строку выше "Время")
    const currentDate = allData[topRowIndex - 1][col - 2];
    const startRow = topRowIndex + 2; // +1 чтобы перейти на строку ниже "Время", еще +1 для 1-based индексации
    const numRows = bottomRowIndex - (topRowIndex + 1);

    if (numRows <= 0) {
        logAndAlert('Ошибка', 'Нет данных', 'В найденной группе нет строк с детьми.');
        return null;
    }

    const childrenRange = activeSheet.getRange(startRow, col, numRows, 1);

    return {
        childrenRange: childrenRange,
        currentDate: currentDate,
    };
}

/**
 * Добавляет посещения для всех детей за выбранный день и сообщает о детях с нулевой стоимостью.
 */
/**
* Добавляет посещения для всех детей за выбранный день.
* ОПТИМИЗАЦИЯ: пакетная запись одним setValues + пакетная подсветка.
*/
function processDateAttendance(savedCellAddress, activeSheet) {
  const data = getChildrenByDate(savedCellAddress, activeSheet);
  if (!data) return;

  const childrenSet = getChildrenNameSet_();
  const childrenRange = data.childrenRange;
  const childrenValues = childrenRange.getValues();

  const missingCosts = [];
  const allDataToInsert = [];
  const cellsToHighlight = [];

  childrenValues.forEach((row, index) => {
    const childName = row[0];
    if (!childName || typeof childName !== 'string' || childName.trim() === '') return;

    const childCellAddress = childrenRange.getCell(index + 1, 1).getA1Notation();

    if (!childrenSet.has(String(childName).trim())) {
      const response = getUI().alert(
        'Новый ребенок?',
        `Похоже, "${childName}" - новый ребенок.\nДобавить его в базу "Клиенты"?`,
        getUI().ButtonSet.YES_NO
      );
      if (response === getUI().Button.YES) {
        addChildToDatabase(childCellAddress, activeSheet);
        childrenSet.add(String(childName).trim());
      }
    }

    // ⚡ Режим 'collect' — собираем данные без записи
    const result = addAttendance(childCellAddress, null, data.currentDate, activeSheet, 'collect');

    if (result && result.success) {
      if (Array.isArray(result.dataToInsert) && result.dataToInsert.length > 0) {
        allDataToInsert.push(...result.dataToInsert);
        cellsToHighlight.push(childCellAddress);
      }
      if (result.costWasMissing) {
        missingCosts.push({ name: result.childName, service: result.service });
      }
    }
  });

  // === ОДИН вызов setValues для всех строк дня ===
  if (allDataToInsert.length > 0) {
    try {
      const sheet = checkSheetExists(CONSTANTS.SHEET_NAMES.ATTENDANCE);
      const targetRow = sheet.getLastRow() + 1;
      const numCols = allDataToInsert[0].length;
      sheet.getRange(targetRow, 1, allDataToInsert.length, numCols).setValues(allDataToInsert);
      Logger.log(`Пакетно записано ${allDataToInsert.length} строк посещений за день.`);
    } catch (e) {
      logAndAlert('Ошибка', 'Не удалось записать посещения', e.toString());
      return;
    }
  }

  // === Пакетная подсветка ===
  if (cellsToHighlight.length > 0) {
    try {
      const rangeList = activeSheet.getRangeList(cellsToHighlight);
      rangeList.setBackground(CONSTANTS.COLOR_ATTENDED_KID);
    } catch (e) {
      Logger.log(`Не удалось подсветить ячейки: ${e.message}`);
    }
  }

  // === Итоговое сообщение ===
  if (missingCosts.length > 0) {
    let warningMessage = 'Посещения всех детей добавлены.\nВНИМАНИЕ: Для следующих детей не была найдена стоимость услуг (добавлено с 0 руб.):\n';
    missingCosts.forEach(item => {
      warningMessage += `- ${item.name} (услуга: ${item.service})\n`;
    });
    logAndAlert('Завершено с предупреждением', 'Завершено с предупреждением', warningMessage);
  } else {
    logAndAlert('Готово', 'Посещения добавлены', 'Посещения всех детей за данный день успешно добавлены в лист "Посещения".');
  }
}


/**
 * Собирает уникальных педагогов за выбранный день.
 */
function getPedagoguesByDate(savedCellAddress, activeSheet) {
  const range = activeSheet.getRange(savedCellAddress);
  const col = range.getColumn(); // Столбец с педагогом
  const row = range.getRow();
  
  const allData = activeSheet.getDataRange().getValues();

  // Ищем верхнюю границу (строку со словом "Время")
  let topRowIndex = -1;
  for (let i = row - 1; i >= 0; i--) {
    // "Время" находится на 2 столбца левее педагога
    if (allData[i][col - 2] && String(allData[i][col - 2]).trim() === "Время") {
      topRowIndex = i;
      break;
    }
  }
  
  if (topRowIndex === -1) {
    logAndAlert('Ошибка', 'Структура нарушена', "Не найдена верхняя граница группы (ячейка 'Время').");
    return [];
  }

  // Ищем нижнюю границу (строку со словом "Дата" СЛЕДУЮЩЕЙ группы)
  let bottomRowIndex = allData.length;
  for (let i = topRowIndex + 1; i < allData.length; i++) {
    if (allData[i][col - 2] && String(allData[i][col - 2]).trim() === "Дата") {
      bottomRowIndex = i;
      break;
    }
  }

  // Вычисляем диапазон педагогов
  // Первый педагог: строка "Время" + 1
  const startRow = topRowIndex + 1;
  // Последний педагог: строка "Дата" следующей группы - 2
  const numRows = bottomRowIndex - startRow - 1;

  if (numRows <= 0) {
    logAndAlert('Ошибка', 'Нет данных', 'В найденной группе нет строк с педагогами.');
    return [];
  }

  // Получаем все имена педагогов в этом диапазоне
  const pedagogueNamesRaw = activeSheet.getRange(startRow + 1, col, numRows, 1) // +1 для 1-based индексации
    .getValues()
    .flat()
    .filter(cell => {
      const value = String(cell).trim();
      // Исключаем даты и слово "Специалист"
      return value && 
             value !== "Специалист" && 
             value !== "специалист" &&
             !/^\d{1,2}\.\d{1,2}\.\d{4}$/.test(value) && // не дата dd.mm.yyyy
             !/^\d{4}-\d{2}-\d{2}$/.test(value) &&       // не дата yyyy-mm-dd
             !(value instanceof Date);                   // не объект Date
    });

  // Обрабатываем имена (разделяем по "/" и убираем пробелы)
  const uniqueNames = [...new Set(
    pedagogueNamesRaw.flatMap(p => 
      String(p).split('/')
        .map(name => name.trim())
        .filter(name => name && 
                       name !== "Специалист" && 
                       !(name instanceof Date) &&
                       name.length > 1)
    )
  )];

  // Получаем телефоны педагогов
  return uniqueNames.map(name => {
    const phone = findUniversal(CONSTANTS.SHEET_NAMES.STAFF, { 'Имя': name }, 'Телефон');
    return { name, phone };
  });
}

// =================================== ОТПРАВКА СООБЩЕНИЙ WHATSAPP ===================================

/**
 * Генерирует HTML-окно со ссылками для отправки сообщений в WhatsApp.
 * @param {Array<{name: string, phone: string|null}>} contacts - Массив контактов.
 * @param {string} baseMessage - Текст сообщения без приветствия.
 */
function sendShortMessage(contacts, baseMessage) {
  if (!Array.isArray(contacts) || contacts.length === 0) {
    logAndAlert('Ошибка', 'Нет контактов', 'Не найдены контакты для отправки сообщения.');
    return;
  }

  // Определяем название мессенджера по базовому URL
  const messengerName = MESSENGER_BASE_URL.includes('t.me') ? 'Telegram' : 'WhatsApp';

  const linksHtml = contacts.map(contact => {
    if (!contact.phone) {
      return `<p style="color: red;">❌ ${contact.name} - телефон не найден</p>`;
    }
    const onlyName = String(contact.name).split(' ')[0];
    const finalMessage = `Здравствуйте, ${onlyName}. ${baseMessage}`;
    const encodedMessage = encodeURIComponent(finalMessage);
    // Используем константу MESSENGER_BASE_URL
    const messageLink = `${MESSENGER_BASE_URL}${contact.phone}?text=${encodedMessage}`;
    //const whatsappLink = `https://wa.me/${contact.phone}?text=${encodedMessage}`; WA больше не работает
    return `<p><a href="${messageLink}" target="_blank">Отправить сообщение: ${contact.name}</a></p>`;
  }).join('');

  const html = HtmlService.createHtmlOutput(`
    <div style="font-family: sans-serif;">
      <h3>Нажмите на ссылки для отправки:</h3>
      ${linksHtml}
    </div>
  `).setWidth(500).setHeight(300);

  // Динамический заголовок в зависимости от мессенджера
  getUI().showModalDialog(html, `Отправка сообщений ${messengerName}`);
}

/**
 * Отправляет сообщения для диапазона детей.
 */
function sendShortMessageForRange(data, baseMessage) {
  const activeSheet = SPREADSHEET.getActiveSheet();
  const names = [...new Set(data.childrenRange.getValues().flat().filter(Boolean))];
  
  const allContacts = names.flatMap(name => {
    const cellAddress = findCellAddressByName(data.childrenRange, name);
    return cellAddress ? findParentNamesByKidName(cellAddress, activeSheet) : [];
  });
  
  sendShortMessage(allContacts, baseMessage);
}

/**
 * Отправляет напоминания о занятиях всем родителям за день.
 */
function sendWhatsAppRemindAttendanceDate(data) {
  const activeSheet = SPREADSHEET.getActiveSheet();
  const childrenData = data.childrenRange.getValues();
  const formattedDate = formatDateSafe_(data.currentDate, 'dd.MM.yyyy');
  
  // Используем Set для отслеживания уникальных детей
  const uniqueChildren = new Set();
  let allContacts = [];
  
  childrenData.forEach((row, index) => {
    const childName = row[0];
    if (!childName || /перерыв|пауза|отмена/i.test(childName)) return;

    // Проверяем, не обрабатывали ли мы уже этого ребенка
    if (uniqueChildren.has(childName)) {
      return; // Пропускаем, если ребенок уже был обработан
    }
    
    // Добавляем ребенка в список обработанных
    uniqueChildren.add(childName);

    const childCellAddress = data.childrenRange.getCell(index + 1, 1).getA1Notation();
    const classTime = findClassTime(childCellAddress, activeSheet);
    const parentData = findParentNamesByKidName(childCellAddress, activeSheet);

    if (parentData.length > 0) {
      parentData.forEach(parent => {
        if (parent.phone) {
          const onlyParentName = parent.name.split(' ')[0];
          const onlyChildName = childName.split(' ')[0];
          const baseMessage = `Здравствуйте, ${onlyParentName}. Напоминаем Вам, что ${onlyChildName} записан(а) на занятие ${formattedDate} в ${classTime} в центре Перемена. Сообщите, пожалуйста, придете ли Вы?`;
          
          // Добавляем контакт с персонализированным сообщением
          allContacts.push({
            name: `${parent.name} (ребенок: ${childName})`,
            phone: parent.phone,
            baseMessage: baseMessage
          });
        } else {
          // Если нет телефона, все равно добавляем для отображения ошибки
          allContacts.push({
            name: `${parent.name} (ребенок: ${childName})`,
            phone: null,
            baseMessage: ''
          });
        }
      });
    }
  });

  if (allContacts.length === 0) {
    logAndAlert('Ошибка', 'Нет контактов', 'Не найдены контакты для отправки напоминаний.');
    return;
  }

  // Создаем модифицированную версию sendShortMessage для работы с разными сообщениями
  showCustomMessages(allContacts);
}

/**
 * Показывает окно с ссылками для отправки разных сообщений разным контактам.
 * @param {Array<{name: string, phone: string|null, baseMessage: string}>} contacts - Массив контактов с их сообщениями.
 */
function showCustomMessages(contacts) {
  if (!Array.isArray(contacts) || contacts.length === 0) {
    logAndAlert('Ошибка', 'Нет контактов', 'Не найдены контакты для отправки сообщения.');
    return;
  }

  const messengerName = MESSENGER_BASE_URL.includes('t.me') ? 'Telegram' : 'WhatsApp';

  const linksHtml = contacts.map(contact => {
    if (!contact.phone) {
      return `<p style="color: red;">❌ ${contact.name} - телефон не найден</p>`;
    }
    const onlyName = String(contact.name).split(' ')[0];
    const messageLink = `${MESSENGER_BASE_URL}${contact.phone}?text=${encodeURIComponent(contact.baseMessage)}`;
    return `<p><a href="${messageLink}" target="_blank">Отправить: ${contact.name}</a></p>`;
  }).join('');

  const html = HtmlService.createHtmlOutput(`
    <div style="font-family: sans-serif;">
      <h3>Напоминания о занятиях</h3>
      ${linksHtml}
    </div>
  `).setWidth(600).setHeight(500);

  getUI().showModalDialog(html, `Отправка напоминаний ${messengerName}`);
}


function findCellAddressByName(range, name) {
    const values = range.getValues();
    for (let i = 0; i < values.length; i++) {
        if (values[i][0] === name) {
            return range.getCell(i + 1, 1).getA1Notation();
        }
    }
    return null;
}

// --- Функция для формирования и отправки отчета родителю ---
function sendReportToParent(savedCellAddress) {
  const ui = SpreadsheetApp.getUi();
  const activeSheet = SPREADSHEET.getActiveSheet();
  const childName = activeSheet.getRange(savedCellAddress).getValue();
  
  if (!childName) {
    logAndAlert('Ошибка', 'Не выбрано имя ребенка', 'Пожалуйста, выберите ячейку с именем ребенка.');
    return;
  }
  
  try {
    // 1. Формируем отчет
    const report = generateChildReport(childName);
    Logger.log ('generateChildReport сработала в репорт');
    
    if (!report || report.records.length === 0) {
      logAndAlert('Информация', 'Нет данных для отчета', 
        `Для ребенка "${childName}" не найдено данных о посещениях и оплатах.`);
      return;
    }
    
    // 2. Формируем визуальную таблицу для показа
    const visualTable = formatReportAsTable(report);
        Logger.log ('formatReportAsTable сработала в репорт');
    
    // 3. Формируем CSV для Excel
    const csvData = formatReportAsCSV(report);
            Logger.log ('formatReportAsCSV сработала в репорт/ Перед Показываем диалоговое окно с отчетом в новом стиле ' + savedCellAddress);
    
    // 4. Показываем диалоговое окно с отчетом в новом стиле
    showReportAttendance(savedCellAddress, visualTable, csvData);
    
  } catch (error) {
    logAndAlert('Ошибка', 'Не удалось сформировать отчет', error.toString());
  }
}

// --- Новое диалоговое окно с флажком для Excel-отчета и фильтром по дате ---
/**
 * Показывает диалоговое окно с отчетом по ребенку.
 * @param {string} childIdentifier - Адрес ячейки (например, "A1") или имя ребенка.
 * @param {string} visualTable - Отформатированная таблица для Telegram.
 * @param {string} csvData - Данные в формате CSV для Excel.
 */
function showReportAttendance(childIdentifier, visualTable, csvData) {
  
  Logger.log('showReportAttendance вызвана с идентификатором: ' + childIdentifier);
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeSheet = ss.getActiveSheet();
  
  let childName;
  let sourceDescription = '';
  
  // Определяем тип входных данных
  if (typeof childIdentifier === 'string') {
    const isCellAddress = /^[A-Z]+[0-9]+$/.test(childIdentifier);
    
    if (isCellAddress) {
      try {
        const range = activeSheet.getRange(childIdentifier);
        childName = range.getValue();
        sourceDescription = `из ячейки ${childIdentifier}`;
        Logger.log(`Получено имя "${childName}" ${sourceDescription}`);
      } catch (e) {
        Logger.log(`Не удалось получить значение из ячейки ${childIdentifier}: ${e.message}. Используем как имя.`);
        childName = childIdentifier;
        sourceDescription = 'как строка (после ошибки ячейки)';
      }
    } else {
      childName = childIdentifier;
      sourceDescription = 'как строка (прямое имя)';
      Logger.log(`Используем прямое имя: "${childName}"`);
    }
  } else {
    childName = String(childIdentifier || '').trim();
    sourceDescription = 'как строковое представление';
  }
  
  childName = String(childName || '').trim();
  
  if (!childName) {
    logAndAlert('Ошибка', 'Не найдено имя ребенка', 
      `Не удалось определить имя ребенка по идентификатору: "${childIdentifier}"`);
    return;
  }
  
  Logger.log(`Итоговое имя ребенка: "${childName}" (получено ${sourceDescription})`);
  
  const parentData = findParentNamesByKidNameByExactName(childName);
  
  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head><base target="_top">
        <style>
          body { 
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; 
            padding: 15px; 
            margin: 0; 
            background-color: #f8f9fa; 
            color: #3c4043;
            height: 100vh;
            overflow: hidden;
          }
          .container {
            background-color: white;
            border-radius: 8px;
            padding: 20px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.1);
            height: calc(100vh - 70px);
            display: flex;
            flex-direction: column;
          }
          textarea {
            width: 100%;
            flex: 1;
            min-height: 0;
            font-family: "SF Mono","Menlo","Courier New",monospace;
            font-size: 12px;
            padding: 10px;
            border: 1px solid #dadce0;
            border-radius: 4px;
            resize: vertical;
            box-sizing: border-box;
            white-space: pre;
            word-wrap: normal;
            overflow-x: auto;
          }
          .header {
            display: flex;
            align-items: center;
            margin-bottom: 15px;
            flex-shrink: 0;
          }
          .child-name {
            font-size: 18px;
            font-weight: 600;
            color: #202124;
            margin-left: 10px;
          }
          .controls-container {
            margin: 15px 0;
            flex-shrink: 0;
          }
          .control-group {
            margin-bottom: 12px;
            display: flex;
            align-items: center;
          }
          .control-label {
            margin-right: 10px;
            font-size: 14px;
            min-width: 100px;
          }
          .checkbox-container {
            display: flex;
            align-items: center;
          }
          .checkbox-label {
            margin-left: 8px;
            font-size: 14px;
          }
          .date-input {
            padding: 8px 12px;
            border: 1px solid #dadce0;
            border-radius: 4px;
            font-size: 14px;
            width: 150px;
          }
          .clear-date {
            margin-left: 10px;
            padding: 8px 15px;
            background-color: #1a73e8;
            color: white;
            border: 1px solid #1a73e8;
            border-radius: 4px;
            cursor: pointer;
            font-size: 13px;
            font-weight: 500;
            transition: background-color 0.2s;
          }
          .clear-date:hover {
            background-color: #0d62d9;
          }
          .date-hint {
            margin-left: 10px;
            font-size: 12px;
            color: #5f6368;
            font-style: italic;
          }
          .button-container {
            display: flex;
            gap: 10px;
            margin-top: 15px;
            flex-shrink: 0;
          }
          .button-container button {
            flex: 1;
            margin-top: 0;
          }
          button { 
            padding: 12px 24px; 
            border-radius: 6px; 
            cursor: pointer; 
            font-size: 14px; 
            font-weight: 500; 
            border: 1px solid transparent; 
            transition: background-color 0.2s; 
            box-sizing: border-box; 
            background-color: #1a73e8; 
            color: white; 
          }
          button:hover {
            background-color: #0d62d9;
          }
          button.success { 
            background-color: #34a853 !important; 
          }
          button.telegram {
            background-color: #0088cc;
          }
          button.telegram:hover {
            background-color: #0077b3;
          }
          button.max-copy {
            background-color: #007AFF;
          }
          button.max-copy:hover {
            background-color: #0055cc;
          }
          button.max-copy:disabled {
            background-color: #6c757d;
            cursor: not-allowed;
            opacity: 0.6;
          }
          button.disabled {
            background-color: #6c757d;
            cursor: not-allowed;
            opacity: 0.6;
          }
          button.disabled:hover {
            background-color: #6c757d;
          }
          .no-contacts-warning {
            margin-top: 10px;
            padding: 8px 12px;
            background-color: #fff3cd;
            border: 1px solid #ffeaa7;
            border-radius: 4px;
            color: #856404;
            font-size: 13px;
            display: none;
          }
        </style>
      </head>
      <body>
        <div class="container">
          
          <div class="controls-container">
            <div class="control-group">
              <span class="control-label">Начиная с:</span>
              <input type="date" id="filter-date" class="date-input" value="">
              <button type="button" id="clear-date" class="clear-date">Очистить</button>
              <span class="date-hint">(оставьте пустым для всей таблицы)</span>
            </div>
            
            <div class="control-group">
              <span class="control-label"></span>
              <div class="checkbox-container">
                <input type="checkbox" id="add-excel-report">
                <label class="checkbox-label" for="add-excel-report">Добавить отчет для Excel</label>
              </div>
            </div>
          </div>

          <div id="no-contacts-warning" class="no-contacts-warning">
            Контакты родителей не найдены. Вы можете скопировать отчет и отправить его вручную.
          </div>
          
          <textarea id="output-text" readonly></textarea>
          
          <div class="button-container">
            <button id="copy-btn">📋 Копировать в буфер</button>
            <button id="telegram-btn" class="telegram">📤 Отправить в Telegram</button>
            <button id="max-copy-btn" class="max-copy">📋 Копировать для MAX</button>
          </div>
        </div>

        <script>
          const visualData = ${JSON.stringify(visualTable || '')};
          const excelData = ${JSON.stringify(csvData || '')};
          const parentData = ${JSON.stringify(parentData || [])};
          
          const outputTextarea = document.getElementById('output-text');
          const checkbox = document.getElementById('add-excel-report');
          const filterDateInput = document.getElementById('filter-date');
          const clearDateBtn = document.getElementById('clear-date');
          const copyBtn = document.getElementById('copy-btn');
          const telegramBtn = document.getElementById('telegram-btn');
          const maxCopyBtn = document.getElementById('max-copy-btn');
          const warningDiv = document.getElementById('no-contacts-warning');
          
          // Проверяем наличие контактов родителей
          if (!parentData || parentData.length === 0) {
            telegramBtn.classList.add('disabled');
            warningDiv.style.display = 'block';
          } else {
            console.log('Найдены контакты родителей:', parentData);
          }
          
          // Функция для фильтрации таблицы по дате
          function filterTableByDate(tableData, startDate) {
            if (!startDate) return tableData;
            
            const lines = tableData.split('\\n');
            if (lines.length <= 1) return tableData;
            
            const header = lines[0];
            const dataLines = lines.slice(1);
            
            const filteredLines = dataLines.filter(line => {
              if (!line.trim()) return false;
              
              const dateMatch = line.match(/(\\d{2}[./-]\\d{2}[./-]\\d{4}|\\d{4}[./-]\\d{2}[./-]\\d{2})/);
              if (!dateMatch) return true;
              
              const lineDateStr = dateMatch[0];
              let lineDate;
              
              if (lineDateStr.includes('.')) {
                const [day, month, year] = lineDateStr.split('.');
                lineDate = new Date(year, month - 1, day);
              } else {
                lineDate = new Date(lineDateStr);
              }
              
              const filterDate = new Date(startDate);
              filterDate.setHours(0, 0, 0, 0);
              lineDate.setHours(0, 0, 0, 0);
              
              return lineDate >= filterDate;
            });
            
            return [header, ...filteredLines].join('\\n');
          }
          
          // Функция для фильтрации CSV данных
          function filterCsvByDate(csvData, startDate) {
            if (!startDate || !csvData) return csvData;
            
            const lines = csvData.split('\\n');
            if (lines.length <= 1) return csvData;
            
            const header = lines[0];
            const dataLines = lines.slice(1);
            
            const filteredLines = dataLines.filter(line => {
              if (!line.trim()) return false;
              
              const dateMatch = line.match(/^([^,;]+)[,;]/);
              if (!dateMatch) return true;
              
              const dateStr = dateMatch[1];
              let lineDate;
              
              try {
                if (dateStr.includes('.')) {
                  const [day, month, year] = dateStr.split('.');
                  lineDate = new Date(year, month - 1, day);
                } else if (dateStr.includes('-')) {
                  lineDate = new Date(dateStr);
                } else {
                  return true;
                }
                
                const filterDate = new Date(startDate);
                filterDate.setHours(0, 0, 0, 0);
                lineDate.setHours(0, 0, 0, 0);
                
                return lineDate >= filterDate;
              } catch (e) {
                return true;
              }
            });
            
            return [header, ...filteredLines].join('\\n');
          }
          
          // Функция обновления текста в textarea
          function updateOutputText() {
            const startDate = filterDateInput.value;
            
            let filteredVisualData = visualData;
            let filteredExcelData = excelData;
            
            if (startDate) {
              filteredVisualData = filterTableByDate(visualData, startDate);
              filteredExcelData = filterCsvByDate(excelData, startDate);
            }
            
            if (checkbox.checked) {
              outputTextarea.value = filteredVisualData + '\\n\\n' + 
                'Этот вид отчета повторяет табличный, \\nно его удобно использовать в Excel.\\nПросто перенесите его через буфер обмена в Excel.' + 
                '\\n\\n' + filteredExcelData;
            } else {
              outputTextarea.value = filteredVisualData;
            }
          }
          
          // Инициализация текста
          updateOutputText();
          
          // Обработчики событий
          checkbox.addEventListener('change', updateOutputText);
          filterDateInput.addEventListener('change', updateOutputText);
          
          clearDateBtn.addEventListener('click', function() {
            filterDateInput.value = '';
            updateOutputText();
          });
          
          // Функция для копирования текста
          function copyToClipboard(text, button) {
            return new Promise((resolve, reject) => {
              if (navigator.clipboard && window.isSecureContext) {
                navigator.clipboard.writeText(text).then(() => {
                  if (button) showCopySuccess(button, '✓ Скопировано!');
                  resolve();
                }).catch(err => {
                  useFallbackCopy(text, button, resolve, reject);
                });
              } else {
                useFallbackCopy(text, button, resolve, reject);
              }
            });
          }
          
          function useFallbackCopy(text, button, resolve, reject) {
            const tempTextarea = document.createElement('textarea');
            tempTextarea.value = text;
            tempTextarea.style.position = 'fixed';
            tempTextarea.style.left = '-999999px';
            tempTextarea.style.top = '-999999px';
            document.body.appendChild(tempTextarea);
            
            tempTextarea.select();
            tempTextarea.setSelectionRange(0, 99999);
            
            try {
              const successful = document.execCommand('copy');
              if (successful) {
                if (button) showCopySuccess(button, '✓ Скопировано!');
                resolve();
              } else {
                reject(new Error('Не удалось скопировать текст'));
              }
            } catch (err) {
              reject(err);
            }
            
            document.body.removeChild(tempTextarea);
          }
          
          function showCopySuccess(button, message) {
            const originalText = button.textContent;
            const originalBackground = button.style.backgroundColor;
            
            button.textContent = message;
            button.style.backgroundColor = '#34a853';
            button.classList.add('success');
            
            setTimeout(() => { 
              button.textContent = originalText; 
              button.style.backgroundColor = originalBackground;
              button.classList.remove('success');
            }, 2000);
          }
          
          // Обработчик кнопки копирования
          copyBtn.addEventListener('click', function() {
            const textToCopy = outputTextarea.value;
            copyToClipboard(textToCopy, this);
          });
          
          // Обработчик кнопки Telegram
          telegramBtn.addEventListener('click', async function() {
            if (telegramBtn.classList.contains('disabled')) {
              alert('Контакты родителей не найдены. Пожалуйста, скопируйте отчет и отправьте его вручную.');
              return;
            }
            
            try {
              // 1. Копируем отфильтрованную таблицу в буфер обмена
              const tableText = outputTextarea.value;
              await copyToClipboard(tableText);
              
              // 2. Открываем Telegram для каждого родителя
              let parentsWithNoPhone = [];
              
              parentData.forEach((parent, index) => {
                setTimeout(() => {
                  if (!parent.phone || parent.phone.trim() === '') {
                    parentsWithNoPhone.push(parent.name);
                    return;
                  }
                  
                  const parentName = parent.name || '';
                  const shortMessage = 'Здравствуйте, ' + parentName + (parentName ? '. ' : '') + '\\nЭто Центр Перемена.\\nУ вас закончились деньги на абонементе.\\nНиже приведен отчет.\\nПроверьте, если все правильно, оплатите пожалуйста, занятия.';
                  
                  const encodedMessage = encodeURIComponent(shortMessage) + '%0A%0A';
                  const telegramUrl = 'https://t.me/+' + parent.phone + '?text=' + encodedMessage;
                  window.open(telegramUrl, '_blank', 'noopener,noreferrer');
                  
                }, index * 1000);
              });
              
              setTimeout(() => {
                if (parentsWithNoPhone.length > 0) {
                  const message = 'Не удалось отправить сообщение следующим родителям (нет номера телефона):\\n' + 
                    parentsWithNoPhone.join(', ');
                  alert(message);
                }
                
                showCopySuccess(this, '✅ Telegram открыт! Таблица скопирована.');
                
              }, parentData.length * 1000 + 500);
              
            } catch (error) {
              alert('Ошибка при отправке в Telegram: ' + error.message);
            }
          });
          // ===== ОБРАБОТЧИК ДЛЯ КНОПКИ "Копировать для MAX" =====

          maxCopyBtn.addEventListener('click', function() {
            const btn = this;
            const originalText = btn.textContent;
            
            try {
              // Получаем текущий текст из textarea
              let currentText = outputTextarea.value;
              
              // Если в тексте есть Excel-отчет, берем только первую часть
              const excelMarker = 'Этот вид отчета повторяет табличный';
              if (currentText.includes(excelMarker)) {
                currentText = currentText.split(excelMarker)[0].trim();
              }
              
              // Показываем, что началась обработка
              btn.textContent = '⏳ Форматируем...';
              btn.disabled = true;
              
              // Вызываем серверную функцию для форматирования в HTML
              google.script.run
                .withSuccessHandler(function(htmlFormatted) {
                  // Копируем HTML-текст в буфер обмена
                  copyToClipboard(htmlFormatted, btn);
                  btn.textContent = '✓ Скопировано для MAX!';
                  btn.disabled = false;
                })
                .withFailureHandler(function(error) {
                  console.error('Ошибка форматирования:', error);
                  alert('Не удалось отформатировать таблицу. Попробуйте скопировать вручную.');
                  btn.textContent = originalText;
                  btn.disabled = false;
                })
                .formatTableForMAX(currentText);
                
            } catch (error) {
              console.error('Ошибка:', error);
              alert('Произошла ошибка: ' + error.message);
              btn.textContent = originalText;
              btn.disabled = false;
            }
          });
          
          // Автоматически выделяем весь текст при фокусе
          outputTextarea.addEventListener('focus', function() {
            this.select();
          });
        </script>
      </body>
    </html>
  `).setWidth(750).setHeight(650);
  
  SpreadsheetApp.getUi().showModalDialog(html, 'Отчет по занятиям: ' + childName);
}
              
// --- Форматирование отчета как таблицы (выравнивание чисел по правому краю, без итоговой строки) ---
/**
 * Форматирует отчет как ровную таблицу с выравниванием.
 * Столбцы: Дата, Услуга, Сумма (вправо), Баланс (вправо)
 * @param {Object} report - Отчет, сгенерированный generateChildReport()
 * @returns {string} Отформатированная таблица
 */
/**
 * Форматирует отчет как ровную таблицу с выравниванием.
 * Столбцы: Дата, Услуга, Сумма (вправо), Баланс (вправо)
 * @param {Object} report - Отчет, сгенерированный generateChildReport()
 * @returns {string} Отформатированная таблица в моноширинном блоке
 */
function formatReportAsTable(report) {
  const records = report.records;
  
  if (records.length === 0) {
    return "Нет данных для отображения";
  }
  
  // Формируем строки данных
  const rows = [];
  
  for (const record of records) {
    const dateStr = formatDateSafe_(record.date, 'dd.MM.yyyy');
    const service = record.service;
    
    let amountDisplay;
    if (record.isPayment) {
      amountDisplay = `+${formatNumberNoSpaces(record.rawAmount)}`;
    } else {
      amountDisplay = `-${formatNumberNoSpaces(record.rawAmount)}`;
    }
    const balanceDisplay = formatNumberNoSpaces(record.balance);
    
    rows.push([dateStr, service, amountDisplay, balanceDisplay]);
  }
  
  // Определяем максимальную ширину каждого столбца
  const colWidths = [0, 0, 0, 0];
  
  // Заголовки
  const headers = ['Дата', 'Услуга', 'Сумма', 'Баланс'];
  colWidths[0] = headers[0].length;
  colWidths[1] = headers[1].length;
  colWidths[2] = headers[2].length;
  colWidths[3] = headers[3].length;
  
  // Данные
  for (const row of rows) {
    for (let i = 0; i < row.length; i++) {
      const cellLength = String(row[i]).length;
      if (cellLength > colWidths[i]) {
        colWidths[i] = cellLength;
      }
    }
  }
  
  // Формируем строки с выравниванием
  const tableLines = [];
  
  // Заголовок (все влево)
  tableLines.push(
    headers.map((h, i) => h.padEnd(colWidths[i])).join('  ')
  );
  
  // Разделитель
  tableLines.push(
    colWidths.map(w => '-'.repeat(w)).join('  ')
  );
  
  // Данные: Дата и Услуга влево, Сумма и Баланс вправо
  for (const row of rows) {
    const dateCol = row[0].padEnd(colWidths[0]);
    const serviceCol = row[1].padEnd(colWidths[1]);
    const amountCol = row[2].padStart(colWidths[2]);     // вправо
    const balanceCol = row[3].padStart(colWidths[3]);    // вправо
    
    tableLines.push(`${dateCol}  ${serviceCol}  ${amountCol}  ${balanceCol}`);
  }
  
  // Оборачиваем в моноширинный блок (для Telegram)
  // ВАЖНО: ``` должны быть на ОТДЕЛЬНЫХ строках!
  return '```\n' + tableLines.join('\n') + '\n```';
}

// Новая вспомогательная функция - форматирование чисел БЕЗ ПРОБЕЛОВ
function formatNumberNoSpaces(num) {
  if (num === undefined || num === null) return "0";
  if (typeof num === 'string') {
    const parsed = parseFloat(num.replace(',', '.'));
    if (isNaN(parsed)) return "0";
    num = parsed;
  }
  if (!isFinite(num)) return "0";
  
  // Округляем до целых (без копеек)
  num = Math.round(num);
  
  // Форматируем без пробелов - просто число как строку
  return num.toString();
}

// --- Форматирование отчета как CSV (без итоговой строки) ---
function formatReportAsCSV(report) {
  const records = report.records;
  
  if (records.length === 0) {
    return "Нет данных для отображения";
  }
  
  // Создаем заголовки
  const headers = ['Дата', 'Услуга', 'Сумма', 'Баланс'];
  
  // Создаем строки данных (без итоговой строки)
  const data = records.map(record => {
    const dateStr = formatDateSafe_(record.date, 'dd.MM.yyyy');
    const service = record.service;
    
    // Для CSV используем числовые значения с правильным знаком
    const amount = record.isPayment ? record.rawAmount : -record.rawAmount;
    const balance = record.balance;
    
    return [dateStr, service, amount, balance];
  });
  
  // Используем существующую функцию для создания CSV
  const allRows = [headers, ...data];
  return createSemicolonCsv(allRows);
}

// --- Вспомогательная функция для форматирования чисел ---
function formatNumber(num) {
  if (num === undefined || num === null) return "0";
  if (typeof num === 'string') {
    // Пытаемся преобразовать строку в число
    const parsed = parseFloat(num.replace(',', '.'));
    if (isNaN(parsed)) return "0";
    num = parsed;
  }
  if (!isFinite(num)) return "0";
  
  // Форматируем число с 2 знаками после запятой
  return num.toLocaleString('ru-RU', { 
    minimumFractionDigits: 0,
    maximumFractionDigits: 2 
  });
}

// --- Функция генерации отчета по ребенку (исправленная) ---
function generateChildReport(childName) {
  const ss = SPREADSHEET;
  const visitsSheet = ss.getSheetByName('Посещения');
  const paymentsSheet = ss.getSheetByName('Оплаты');


  // === ДИАГНОСТИКА ===
  Logger.log("=== ДИАГНОСТИКА generateChildReport ===");
  Logger.log("Лист 'Посещения' найден: " + (visitsSheet !== null));
  if (visitsSheet !== null) {
    Logger.log("Последняя строка 'Посещения': " + visitsSheet.getLastRow());
    Logger.log("Название листа: " + visitsSheet.getName());
  }
  
  Logger.log("Лист 'Оплаты' найден: " + (paymentsSheet !== null));
  if (paymentsSheet !== null) {
    Logger.log("Последняя строка 'Оплаты': " + paymentsSheet.getLastRow());
    Logger.log("Название листа: " + paymentsSheet.getName());
  }
  Logger.log("Имя ребенка для поиска: " + childName);
  // === КОНЕЦ ДИАГНОСТИКИ ===
  
  // Получаем все данные

  const vLast = visitsSheet.getLastRow();
  const pLast = paymentsSheet.getLastRow();

  const visitsData = (vLast >= 2) ? visitsSheet.getRange(2, 1, vLast - 1, 11).getValues() : [];
  const paymentsData = (pLast >= 2) ? paymentsSheet.getRange(2, 1, pLast - 1, 4).getValues() : [];
  const records = [];
  
  // Обрабатываем посещения (отрицательные суммы)
  visitsData.forEach(row => {
    if (row[3] === childName) { // Имя ребенка в столбце D
      const date = row[0];
      const service = row[7] || 'Не указано'; // Услуга в столбце H
      const amount = row[4] || 0; // Стоимость занятия
      
      // Проверяем, что date - это дата
      const dateObj = toDateAny_(date);
      if (!dateObj) return; // пропускаем строку, если дата не распознана
      
      records.push({
        date: dateObj,
        type: 'Занятие',
        service: service,
        amount: -amount, // Отрицательное значение для занятия
        rawAmount: amount,
        isPayment: false
      });
    }
  });
  
  // Обрабатываем оплаты (положительные суммы)
  paymentsData.forEach(row => {
    if (row[1] === childName) { // Имя ребенка в столбце B
      const date = row[0];
      const amount = row[3] || 0; // Сумма оплаты
      
      // Проверяем, что date - это дата
      const dateObj = toDateAny_(date);
      if (!dateObj) return; // пропускаем строку, если дата не распознана
      
      records.push({
        date: dateObj,
        type: 'Оплата',
        service: 'Опл.',
        amount: amount, // Положительное значение для оплаты
        rawAmount: amount,
        isPayment: true
      });
    }
  });
  
  // Сортируем по дате (от старых к новым)
  records.sort((a, b) => a.date - b.date);
  
  // Рассчитываем сквозной баланс
  let runningBalance = 0;
  records.forEach(record => {
    runningBalance += record.amount;
    record.balance = runningBalance;
  });
  
  const totalBalance = records.length > 0 ? records[records.length - 1].balance : 0;
  Logger.log("generateChildReport завершилась " + childName);
  return {
    childName: childName,
    records: records,
    totalBalance: totalBalance,
    startDate: records.length > 0 ? records[0].date : null,
    endDate: records.length > 0 ? records[records.length - 1].date : null
  };
}

/**
 * Создает текст, где столбцы разделены точкой с запятой, ВКЛЮЧАЯ ЗАГОЛОВОК.
 * @param {Array<Array<string>>} rows Двумерный массив с данными.
 * @returns {string} Текст в формате CSV с разделителем ";".
 */
function createSemicolonCsv(rows) {
  return rows.map(row =>
    row.map(cell => {
      // Очищаем от переносов как в createVisualTelegramTable
      let cellStr = String(cell || '').trim().replace(/\n/g, ' ');
      
      // Обрабатываем 0
      if (cell === 0 || cell === '0') {
        cellStr = '0';
      }
      
      // Для числовых значений убираем все пробелы
      if (typeof cell === 'number' || (typeof cell === 'string' && /^[\d\s\u00A0,.]+$/.test(cell))) {
        cellStr = cellStr.replace(/[\s\u00A0]/g, '');
      }
      
      // Экранируем если нужно
      if (cellStr.includes(';') || cellStr.includes('"') || cellStr.includes('\n')) {
        cellStr = '"' + cellStr.replace(/"/g, '""') + '"';
      }
      return cellStr;
    }).join(';')
  ).join('\n');
}

/**
 * Нормализация текста для матчинга:
 * - null/undefined -> ''
 * - trim
 * - lower
 * - ё -> е
 * - схлопнуть пробелы/переносы
 */
function normalizeTextForMatch_(v) {
  const s = String(v ?? '').trim();
  if (!s) return '';
  return s
    .toLowerCase()
    .replace(/ё/g, 'е')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Максимально широкий regex по отсутствиям:
 * Болезнь / неявка / отмена / перенос / "не будет" / "у врача" и т.п.
 *
 * Важно: НЕ включаем сюда слова услуг типа "смк", "нейромасс" и т.д.
 */
function buildAbsenceRegex_() {
  // Блоки шаблонов — легко расширять
  const patterns = [
    // Болезнь
    'забол\\w*',            // заболел/заболела/заболели/заболел(и)
    'боле\\w*',             // болеет/болел/болела
    'простуд\\w*',
    'температур\\w*',
    'кашл\\w*',
    'сопл\\w*',
    'орви|грипп|ангин\\w*',
    'карантин\\w*',
    'врач\\w*|к\\s*врач\\w*|у\\s*врач\\w*|поликлин\\w*|больниц\\w*',

    // Неявка / не придет
    'не\\s*прид[её]т',
    'не\\s*приду\\b',
    'не\\s*приш[её]л',
    'не\\s*пришл\\w*',
    'не\\s*сможет',
    'не\\s*смог\\w*',
    'не\\s*будет',
    'не\\s*получ(ится|илось|ится)',
    'не\\s*выходит',

    // Пропуски / отсутствие
    'пропуск\\w*',
    'пропуст\\w*',
    'отсутств\\w*',         // отсутствовал/отсутствует/отсутствие
    'не\\s*был\\w*',         // не было / не был / не была
    'не\\s*будет',           // отдельно оставляем — часто пишут кратко

    // Отмена / перенос
    'отмен\\w*',             // отмена/отменили/отменен
    'перенос\\w*|перенес\\w*|перен[её]с\\w*',
    'сорвал\\w*',
    'не\\s*получилось',

    // “Нет занятия”
    'занят\\w*\\s*не\\s*будет',
    'не\\s*занима\\w*',
    
    // Каникулы и производные
    'каникул\\w*',           // каникулы/каникулах/каникулярный
    
    // Отпуск и производные
    'отпуск\\w*'             // отпуск/отпуска/отпускной
];

  // Собираем в один regex: ищем ВХОЖДЕНИЕ где угодно
  // (без якорей, чтобы ловить фразы типа "отмена, идут к врачу")
  const source = '(' + patterns.join('|') + ')';
  return new RegExp(source, 'i');
}

/**
* Предрассчитанная регулярка для определения пропусков/отмен/болезней.
* Строится ОДИН РАЗ при загрузке скрипта и переиспользуется во всех вызовах.
* Логика матчинга НЕ изменена — это та же регулярка, что возвращала buildAbsenceRegex_().
* @type {RegExp}
*/
const ABSENCE_RE = buildAbsenceRegex_();


/**
 * Находит время занятия, двигаясь вверх от ячейки ребенка.
 * Оптимизировано: читает 1 столбец за один раз.
 */
function findClassTime(savedCellAddress, activeSheet) {
  const range = activeSheet.getRange(savedCellAddress);
  const row = range.getRow();
  const col = range.getColumn() - 2;
  if (col < 1) return null;

  const columnData = activeSheet.getRange(1, col, row, 1).getValues();
  for (let i = columnData.length - 1; i >= 0; i--) {
    if (columnData[i][0]) {
      return columnData[i][0];
    }
  }
  return null;
}

/**
 * Генерирует HTML-окно с ТРЕМЯ кнопками: WhatsApp | Telegram | Max
 * Для всех: копирует текст в буфер → открывает мессенджер
 */
function sendMessageNew(contacts, baseMessage) {
  if (!Array.isArray(contacts) || contacts.length === 0) {
    logAndAlert('Ошибка', 'Нет контактов', 'Не найдены контакты для отправки сообщения.');
    return;
  }

  const htmlParts = [];
  htmlParts.push(`
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; padding: 20px; background-color: #f8f9fa; overflow: hidden; }
.container { max-width: 900px; margin: 0 auto; background: white; border-radius: 8px; padding: 20px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); }
.message-box { width: 100%; height: 180px; font-family: inherit; padding: 12px; margin: 15px 0; border: 1px solid #dadce0; border-radius: 6px; resize: vertical; font-size: 14px; line-height: 1.5; box-sizing: border-box; }
.contact-info { background: #f8f9fa; padding: 15px; margin: 15px 0; border-radius: 8px; border-left: 4px solid #1a73e8; }
.contact-name { font-weight: 600; font-size: 16px; margin-bottom: 10px; color: #202124; }
.buttons-row { display: flex; gap: 8px; flex-wrap: wrap; }
.messenger-btn { flex: 1; min-width: 90px; padding: 10px 8px; border: none; border-radius: 6px; color: white; font-weight: 500; font-size: 12px; cursor: pointer; transition: opacity 0.2s; display: flex; align-items: center; justify-content: center; gap: 4px; }
.messenger-btn:hover { opacity: 0.9; }
.messenger-btn:active { opacity: 0.8; }
.messenger-btn.telegram { background-color: #0088cc; }
.messenger-btn.whatsapp { background-color: #25D366; }
.messenger-btn.max { background-color: #007AFF; }
.messenger-btn.disabled { background-color: #cccccc !important; cursor: not-allowed; opacity: 0.6; }
.messenger-btn.success { background-color: #34a853 !important; }
hr { border: none; border-top: 1px solid #e0e0e0; margin: 20px 0; }
.no-data-note { font-size: 11px; color: #ea4335; margin-top: 6px; font-style: italic; }
.notification { position: fixed; top: 20px; right: 20px; background: #34a853; color: white; padding: 12px 20px; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.15); font-size: 14px; opacity: 0; transform: translateY(-10px); transition: all 0.3s; z-index: 1000; pointer-events: none; }
.notification.show { opacity: 1; transform: translateY(0); }
</style>
</head>
<body>
<div id="notification" class="notification">✓ Текст скопирован! Вставьте в мессенджер (Ctrl+V)</div>
<div class="container">`);

  contacts.forEach((contact, index) => {
    const onlyName = String(contact.name).split(' ')[0];
    const finalMessage = `Здравствуйте, ${onlyName}. ${baseMessage}`;
    const messageId = 'message-' + index;
    
    // 1. Очищаем телефон: оставляем ТОЛЬКО цифры
    let cleanPhone = contact.phone ? String(contact.phone).replace(/\D/g, '') : null;
    
    // 2. Если телефон начинается с 8 и длина 11 цифр (российский формат), меняем на 7
    if (cleanPhone && cleanPhone.startsWith('8') && cleanPhone.length === 11) {
      cleanPhone = '7' + cleanPhone.substring(1);
    }
    
    const maxData = contact.maxId || null; 
    
    htmlParts.push(`
<div class="contact-info">
<div class="contact-name">${contact.name}</div>
<textarea id="${messageId}" class="message-box">${finalMessage.replace(/</g, '&lt;').replace(/>/g, '&gt;')}</textarea>
<div class="buttons-row">
<button class="messenger-btn whatsapp ${!cleanPhone ? 'disabled' : ''}"
onclick="openMessenger('WHATSAPP', '${cleanPhone || ''}', '${messageId}', this, ${!!cleanPhone})">
💬 WhatsApp
</button>
<button class="messenger-btn telegram ${!cleanPhone ? 'disabled' : ''}"
onclick="openMessenger('TELEGRAM', '${cleanPhone || ''}', '${messageId}', this, ${!!cleanPhone})">
✈️ Telegram
</button>
<button class="messenger-btn max"
onclick="openMaxMessenger('${maxData || ''}', '${messageId}', this)">
🔷 Max
</button>
</div>
${!cleanPhone ? '<div class="no-data-note">❌ Нет телефона для WhatsApp/Telegram</div>' : ''}
${!maxData ? '<div class="no-data-note">ℹ️ Max ID не найден. Откроется главная страница.</div>' : ''}
</div>
${index < contacts.length - 1 ? '<hr>' : ''}`);
  });

  htmlParts.push(`
</div>
<script>
function showNotification() {
const notif = document.getElementById('notification');
notif.classList.add('show');
setTimeout(() => notif.classList.remove('show'), 2500);
}

function copyToClipboard(text, button, onSuccess) {
const copy = () => {
if (navigator.clipboard && window.isSecureContext) {
navigator.clipboard.writeText(text).then(() => {
if (onSuccess) onSuccess();
showNotification();
}).catch(() => fallbackCopy(text));
} else {
fallbackCopy(text);
}
};
const fallbackCopy = (text) => {
const tempTextarea = document.createElement('textarea');
tempTextarea.value = text;
tempTextarea.style.position = 'fixed';
tempTextarea.style.left = '-999999px';
tempTextarea.style.top = '-999999px';
document.body.appendChild(tempTextarea);
tempTextarea.select();
tempTextarea.setSelectionRange(0, 99999);
try {
document.execCommand('copy');
if (onSuccess) onSuccess();
showNotification();
} catch(e) {
alert('Не удалось скопировать текст. Выделите его вручную и нажмите Ctrl+C');
}
document.body.removeChild(tempTextarea);
};
copy();
}

function openMaxMessenger(maxData, messageId, button) {
const textarea = document.getElementById(messageId);
const message = textarea.value;

copyToClipboard(message, button, function() {
const originalText = button.textContent;
button.textContent = '✓ Скопировано!';
button.classList.add('success');
setTimeout(() => {
button.textContent = originalText;
button.classList.remove('success');
}, 1500);
});

let url = 'https://web.max.ru/'; // Fallback

if (maxData && maxData.trim() !== '') {
const cleanData = String(maxData).trim();
if (cleanData.startsWith('http')) {
url = cleanData;
} else if (cleanData.startsWith('-')) {
url = 'https://web.max.ru/chat/' + encodeURIComponent(cleanData);
} else {
url = 'https://web.max.ru/' + encodeURIComponent(cleanData);
}
}

try {
window.open(url, '_blank', 'noopener,noreferrer');
} catch(e) {
console.error('Ошибка открытия Max', e);
}
}

function openMessenger(messengerKey, identifier, messageId, button, hasIdentifier) {
const textarea = document.getElementById(messageId);
const message = textarea.value;
const encodedMessage = encodeURIComponent(message);

// Визуальная обратная связь
const originalText = button.textContent;
button.textContent = '✓ Открыто!';
button.classList.add('success');
setTimeout(() => {
button.textContent = originalText;
button.classList.remove('success');
}, 1500);

if (messengerKey === 'TELEGRAM' && hasIdentifier && identifier) {
// 1. Пытаемся открыть приложение Telegram через deep link
const appUrl = 'tg://resolve?phone=' + identifier + '&text=' + encodedMessage;
// 2. Запасной вариант - веб-версия (теперь с гарантированно правильным номером, начинающимся с 7)
const webUrl = 'https://t.me/+' + identifier + '?text=' + encodedMessage;

window.location.href = appUrl;

setTimeout(function() {
window.open(webUrl, '_blank', 'noopener,noreferrer');
}, 1500);
return;
} 
else if (messengerKey === 'WHATSAPP' && hasIdentifier && identifier) {
const url = 'https://wa.me/' + identifier + '?text=' + encodedMessage;
window.open(url, '_blank', 'noopener,noreferrer');
}
else {
let fallbackUrl = 'https://web.telegram.org/';
if (messengerKey === 'WHATSAPP') fallbackUrl = 'https://web.whatsapp.com/';
window.open(fallbackUrl, '_blank', 'noopener,noreferrer');
}
}
</script>
</body>
</html>`);

  const html = HtmlService.createHtmlOutput(htmlParts.join('')).setWidth(950).setHeight(700);
  const titleText = contacts.map(c => `${c.name}${c.phone ? ' (' + c.phone + ')' : ''}`).join(', ');
  SpreadsheetApp.getUi().showModalDialog(html, titleText);
}

/**
 * Находит все занятия для выбранного ребенка в расписании на текущую неделю.
 * Возвращает массив с информацией: день недели, время, специалист, услуга.
 * @param {string} savedCellAddress - Адрес ячейки с именем ребенка.
 * @returns {Array<{dayOfWeek: string, time: string, specialist: string, service: string}>}
 */
function findChildScheduleForWeek(savedCellAddress) {
  const scheduleSheet = SPREADSHEET.getSheetByName(CONSTANTS.SHEET_NAMES.SCHEDULE);
  if (!scheduleSheet) {
    getUI().alert('Ошибка', 'Лист "Расписание" не найден.', getUI().ButtonSet.OK);
    return [];
  }

  // Получаем имя ребенка из ячейки
  const childName = scheduleSheet.getRange(savedCellAddress).getValue();
  if (!childName) {
    return [];
  }

  const lastRow = scheduleSheet.getLastRow();
  const lastCol = scheduleSheet.getLastColumn();

  if (lastRow < 2 || lastCol < 4) {
    return [];
  }

  const allData = scheduleSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const childSchedule = [];

  // Ищем все "Дата" по всему листу
  for (let r = 0; r < allData.length; r++) {
    for (let c = 0; c < allData[r].length; c++) {
      if (String(allData[r][c]).trim() !== 'Дата') continue;

      const rawDateValue = (c + 1 < lastCol) ? allData[r][c + 1] : null;
      const rawDateStr = String(rawDateValue ?? '').trim();
      
      if (!rawDateStr) continue;

      const dateObj = toDateAny_(rawDateValue);
      if (!dateObj) continue;

      // Определяем день недели
      const daysOfWeek = ['Вс', 'Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб'];
      const dayOfWeek = daysOfWeek[dateObj.getDay()];

      const timeHeaderRow = findTimeHeaderRow_(allData, r, c);
      if (timeHeaderRow === -1) continue;

      const timeCol = c;
      const specCol = c + 1;
      const childCol = c + 2;
      const serviceCol = c + 3;

      if (serviceCol >= lastCol) continue;

      const startRow = timeHeaderRow + 1;
      const endRowExclusive = findNextDateRowInColumn_(allData, c, timeHeaderRow + 1);

      for (let rr = startRow; rr < endRowExclusive; rr++) {
        const currentChildName = safeCellStr_(allData, rr, childCol);
        
        if (currentChildName === childName) {
          const time = safeCellStr_(allData, rr, timeCol);
          const specialist = safeCellStr_(allData, rr, specCol);
          const service = safeCellStr_(allData, rr, serviceCol);
          
          if (!time || !specialist || !service) continue;
          if (/перерыв|пауза|отмена/i.test(currentChildName)) continue;
          if (/перерыв|пауза|отмена/i.test(service)) continue;

          childSchedule.push({
            dayOfWeek: dayOfWeek,
            time: time,
            specialist: specialist,
            service: service
          });
        }
      }
    }
  }
  return childSchedule;
}

function processSalaryReport() {
  const sheet = SPREADSHEET.getSheetByName('Отчет ЗП');
  if (!sheet) {
    getUI().alert('Ошибка', 'Лист "Отчет ЗП" не найден.', getUI().ButtonSet.OK);
    return;
  }

  const empName = String(sheet.getRange('C2').getDisplayValue() || '').trim();
  if (!empName) {
    getUI().alert('Ошибка', 'В ячейке C2 не указан сотрудник.', getUI().ButtonSet.OK);
    return;
  }

  // Даты могут быть пустыми
  const dFromRaw = sheet.getRange('A2').getValue();
  const dToRaw   = sheet.getRange('B2').getValue();

  const dateFrom = toDateAny_(dFromRaw); // ваша функция уже есть
  const dateTo   = toDateAny_(dToRaw);

  // Телефон сотрудника из "Сотрудники"
  const empPhone = findUniversal(CONSTANTS.SHEET_NAMES.STAFF, { 'Имя': empName }, 'Телефон');

  // Собираем строки отчета из "Посещения"
  const report = generateSalaryReport_(empName, dateFrom, dateTo);
  if (!report || report.rows.length <= 1) {
    getUI().alert('Информация', `Нет данных по начислениям для "${empName}" в выбранном диапазоне.`, getUI().ButtonSet.OK);
    return;
  }

  // Визуальный отчет для Telegram (ровные колонки)
  const visualTable = createVisualTelegramTable(report.rows);

  // CSV для Excel (с ;)
  const excelCsv = createSemicolonCsv(report.rows);

  // Окно — как showReportAttendance, но без фильтра даты
  showReportSalary(empName, empPhone, visualTable, excelCsv);
}

function generateSalaryReport_(empName, dateFrom, dateTo) {
  const visitsSheet = checkSheetExists(CONSTANTS.SHEET_NAMES.ATTENDANCE); // "Посещения"
  const lastRow = visitsSheet.getLastRow();
  if (lastRow < 2) return { rows: [['Дата','Имя ребенка','Услуга','Сумма']] };

  const data = visitsSheet.getRange(2, 1, lastRow - 1, 11).getValues();

  const rows = [['Дата', 'Имя ребенка', 'Услуга', 'Сумма']];

  const fromMs = dateFrom ? new Date(dateFrom.getFullYear(), dateFrom.getMonth(), dateFrom.getDate()).getTime() : null;
  const toMs   = dateTo   ? new Date(dateTo.getFullYear(),   dateTo.getMonth(),   dateTo.getDate()).getTime()   : null;

  for (const r of data) {
    const rowDate = r[0];
    const child   = r[3];
    const service = r[7];
    const salary  = r[9];
    const who     = r[5];

    if (String(who || '').trim() !== empName) continue;

    // дата в "Посещения" обычно строкой dd.MM.yy; приводим к Date
    const d = toDateAny_(rowDate);
    if (!d) continue;

    const dMs = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
    if (fromMs !== null && dMs < fromMs) continue;
    if (toMs   !== null && dMs > toMs) continue;

    let salaryNum = (typeof salary === 'number') ? salary : parseNumber(String(salary || ''));
    if (!isFinite(salaryNum)) salaryNum = 0; // важно: пропуски/отмены часто идут с 0 — их НЕ убираем

    const dateStr = formatDateSafe_(d, 'dd.MM.yyyy');

    rows.push([
      dateStr,
      String(child || '').trim(),
      String(service || '').trim(),
      salaryNum
    ]);
  }

  // сортируем по дате (как строки dd.MM.yyyy)
  const toSortKey = s => {
    const p = String(s).split('.');
    if (p.length !== 3) return 0;
    const [d, m, y] = p;
    const yy = y.length === 2 ? '20' + y : y;
    return +(yy + m.padStart(2, '0') + d.padStart(2, '0'));
  };
  rows.splice(1, rows.length - 1,
    ...rows.slice(1).sort((a, b) => toSortKey(a[0]) - toSortKey(b[0]))
  );

  return { rows };
}

function showReportSalary (empName, empPhone, visualTable, csvData) {
  const phoneSafe = empPhone ? String(empPhone).trim() : '';

  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head><base target="_top">
        <style>
          body { 
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; 
            padding: 15px; margin: 0; background-color: #f8f9fa; color: #3c4043;
            height: 100vh; overflow: hidden;
          }
          .container { 
            background-color: white; 
            border-radius: 8px; 
            padding: 20px; 
            box-shadow: 0 4px 12px rgba(0,0,0,0.1);

            height: calc(100vh - 70px);   /* ВАЖНО: без +100 */
            display: flex; 
            flex-direction: column;
          }

          textarea { 
            width: 100%;
            flex: 1;
            min-height: 0;               /* ВАЖНО для flex, иначе кнопки уезжают/режутся */
            font-family: "SF Mono","Menlo","Courier New",monospace;
            font-size: 12px;
            padding: 10px;
            border: 1px solid #dadce0;
            border-radius: 4px;
            resize: vertical;
            box-sizing: border-box;
            white-space: pre;
            word-wrap: normal;
            overflow-x: auto;
          }
          .button-container { display: flex; gap: 10px; margin-top: 15px; flex-shrink: 0; }
          .button-container button { flex: 1; margin-top: 0; }
          button { 
            padding: 12px 24px; border-radius: 6px; cursor: pointer;
            font-size: 14px; font-weight: 500; border: 1px solid transparent;
            transition: background-color 0.2s; box-sizing: border-box;
            background-color: #1a73e8; color: white;
          }
          button:hover { background-color: #0d62d9; }
          button.success { background-color: #34a853 !important; }
          button.telegram { background-color: #0088cc; }
          button.telegram:hover { background-color: #0077b3; }
          button.max-copy { background-color: #007AFF; }
          button.max-copy:hover { background-color: #0055cc; }
          button.disabled { background-color: #6c757d; cursor: not-allowed; opacity: 0.6; }
          button.disabled:hover { background-color: #6c757d; }
          .no-phone-warning {
            margin-top: 10px; padding: 8px 12px; background-color: #fff3cd;
            border: 1px solid #ffeaa7; border-radius: 4px; color: #856404;
            font-size: 13px; display: none; flex-shrink: 0;
          }
        </style>
      </head>

      <body>
        <div class="container">
          <div class="controls-container">
            <div class="control-group">
              <div class="checkbox-container">
                <input type="checkbox" id="add-excel-report">
                <label class="checkbox-label" for="add-excel-report">Добавить отчет для Excel</label>
              </div>
            </div>
          </div>

          <div id="no-phone-warning" class="no-phone-warning">
            Телефон сотрудника не найден (лист "Сотрудники"). Вы можете скопировать отчет и отправить вручную.
          </div>

          <textarea id="output-text" readonly></textarea>

          <div class="button-container">
            <button id="copy-btn">Копировать в буфер</button>
            <button id="telegram-btn" class="telegram">Отправить в Телеграм</button>
            <button id="max-copy-btn" class="max-copy">Копировать для MAX</button>
          </div>
        </div>

        <script>
          const visualData = ${JSON.stringify(visualTable || '')};
          const excelData  = ${JSON.stringify(csvData || '')};
          const empPhone   = ${JSON.stringify(phoneSafe)};
          const empName    = ${JSON.stringify(empName)};

          const outputTextarea = document.getElementById('output-text');
          const checkbox = document.getElementById('add-excel-report');
          const copyBtn = document.getElementById('copy-btn');
          const telegramBtn = document.getElementById('telegram-btn');
          const maxCopyBtn = document.getElementById('max-copy-btn');
          const warningDiv = document.getElementById('no-phone-warning');

          if (!empPhone) {
            telegramBtn.classList.add('disabled');
            warningDiv.style.display = 'block';
          }

          function updateOutputText() {
            if (checkbox.checked) {
              outputTextarea.value = visualData + '\\n\\n' +
                'Этот вид отчета повторяет табличный, \\nно его удобно использовать в Excel.\\nПросто перенесите его через буфер обмена в Excel.' +
                '\\n\\n' + excelData;
            } else {
              outputTextarea.value = visualData;
            }
          }

          updateOutputText();
          checkbox.addEventListener('change', updateOutputText);

          function showCopySuccess(button, message) {
            const originalText = button.textContent;
            button.textContent = message;
            button.classList.add('success');
            setTimeout(() => {
              button.textContent = originalText;
              button.classList.remove('success');
            }, 2000);
          }

          function copyToClipboard(text) {
            return new Promise((resolve, reject) => {
              if (navigator.clipboard && window.isSecureContext) {
                navigator.clipboard.writeText(text).then(resolve).catch(() => {
                  useFallbackCopy(text, resolve, reject);
                });
              } else {
                useFallbackCopy(text, resolve, reject);
              }
            });
          }

          function useFallbackCopy(text, resolve, reject) {
            const tempTextarea = document.createElement('textarea');
            tempTextarea.value = text;
            tempTextarea.style.position = 'fixed';
            tempTextarea.style.left = '-999999px';
            tempTextarea.style.top = '-999999px';
            document.body.appendChild(tempTextarea);
            tempTextarea.select();
            tempTextarea.setSelectionRange(0, 99999);
            try {
              const ok = document.execCommand('copy');
              document.body.removeChild(tempTextarea);
              ok ? resolve() : reject(new Error('copy failed'));
            } catch (e) {
              document.body.removeChild(tempTextarea);
              reject(e);
            }
          }

          // Копировать — копируем ВЕСЬ текст textarea (как в showReportAttendance)
          copyBtn.addEventListener('click', async function() {
            try {
              await copyToClipboard(outputTextarea.value || '');
              showCopySuccess(this, '✓ Скопировано!');
            } catch (e) {
              alert('Не удалось скопировать текст');
            }
          });

          // Telegram — тоже копируем ВЕСЬ отчет textarea (с Excel-блоком если включено)
          telegramBtn.addEventListener('click', async function() {
            if (telegramBtn.classList.contains('disabled')) {
              alert('Телефон сотрудника не найден. Скопируйте отчет и отправьте вручную.');
              return;
            }

            try {
              await copyToClipboard(outputTextarea.value || '');

              const msg = 'Здравствуйте, ' + empName + '.\\nПроверьте, пожалуйста, отчет.\\nСообщите, все ли правильно.\\n\\n';
              const telegramUrl = 'https://t.me/+' + empPhone + '?text=' + encodeURIComponent(msg);

              window.open(telegramUrl, '_blank', 'noopener,noreferrer');
              showCopySuccess(this, '✅ Telegram открыт! Отчет скопирован.');
            } catch (e) {
              alert('Ошибка при отправке в Telegram: ' + (e && e.message ? e.message : e));
            }
          });

          // ===== ОБРАБОТЧИК ДЛЯ КНОПКИ "Копировать для MAX" =====
          maxCopyBtn.addEventListener('click', function() {
            const btn = this;
            const originalText = btn.textContent;
            
            try {
              // Получаем текущий текст из textarea
              let currentText = outputTextarea.value;
              
              // Если в тексте есть Excel-отчет, берем только первую часть
              const excelMarker = 'Этот вид отчета повторяет табличный';
              if (currentText.includes(excelMarker)) {
                currentText = currentText.split(excelMarker)[0].trim();
              }
              
              // Показываем, что началась обработка
              btn.textContent = '⏳ Форматируем...';
              btn.disabled = true;
              
              // Вызываем серверную функцию для форматирования
              google.script.run
                .withSuccessHandler(function(formattedTable) {
                  // Копируем в буфер обмена
                  copyToClipboard(formattedTable, btn);
                  btn.textContent = '✓ Скопировано для MAX!';
                  btn.disabled = false;
                })
                .withFailureHandler(function(error) {
                  console.error('Ошибка форматирования:', error);
                  alert('Не удалось отформатировать таблицу. Попробуйте скопировать вручную.');
                  btn.textContent = originalText;
                  btn.disabled = false;
                })
                .formatTableForMAX(currentText);
                
            } catch (error) {
              console.error('Ошибка:', error);
              alert('Произошла ошибка: ' + error.message);
              btn.textContent = originalText;
              btn.disabled = false;
            }
          });

          outputTextarea.addEventListener('focus', function() { this.select(); });
        </script>
      </body>
    </html>
  `).setWidth(750).setHeight(650);

  SpreadsheetApp.getUi().showModalDialog(html, 'Отчет по зп: ' + empName);
}

/**
 * Показывает задачи на дату занятия выбранного ребенка.
 * Анализирует всю группу (всех детей) в этот день и формирует задачи.
 * @param {string} savedCellAddress - Адрес ячейки с именем ребенка
 * @param {GoogleAppsScript.Spreadsheet.Sheet} activeSheet - Активный лист
 */
function showTasksForChildDate(savedCellAddress, activeSheet) {
  try {
    // Получаем данные о группе (всех детей за этот день)
    const groupData = getChildrenByDate(savedCellAddress, activeSheet);
    if (!groupData) {
      getUI().alert('Ошибка', 'Не удалось определить дату занятия или найти группу.', getUI().ButtonSet.OK);
      return;
    }
    
    const classDate = groupData.currentDate;
    const dateObj = toDateAny_(classDate);
    if (!dateObj) {
      getUI().alert('Ошибка', 'Не удалось распознать дату занятия.', getUI().ButtonSet.OK);
      return;
    }
    
    const dateStr = formatDateSafe_(dateObj, "dd.MM.yyyy");
    const dayOfWeek = ['Вс', 'Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб'][dateObj.getDay()];
    
    // Получаем диапазон с детьми и их значения
    const childrenRange = groupData.childrenRange;
    const childrenValues = childrenRange.getValues();
    
    // Собираем задачи
    const tasks = {
      reminders: [],      // Блок 1: напоминания родителям о занятиях
      cancellations: [],  // Блок 2: уведомления специалистам об отменах
      debts: []           // Блок 3: уведомления о задолженностях
    };
    
    // Регулярное выражение для определения пропусков/отмен
    const absenceRe = ABSENCE_RE;
    
    // Получаем данные обо всех строках в этой группе (чтобы достать специалистов и услуги)
    const startRow = childrenRange.getRow();
    const childCol = childrenRange.getColumn();
    const timeCol = childCol - 2;  // Время на 2 колонки левее
    const specCol = childCol - 1;   // Специалист на 1 колонку левее
    const serviceCol = childCol + 1; // Услуга на 1 колонку правее
    
    // Получаем все данные группы
    const timeData = activeSheet.getRange(startRow, timeCol, childrenValues.length, 1).getValues();
    const specData = activeSheet.getRange(startRow, specCol, childrenValues.length, 1).getValues();
    const serviceData = activeSheet.getRange(startRow, serviceCol, childrenValues.length, 1).getValues();
    
    // Обрабатываем каждого ребенка в группе
    for (let i = 0; i < childrenValues.length; i++) {
      const childName = String(childrenValues[i][0] || '').trim();
      if (!childName) continue;
      
      // Пропускаем служебные строки
      if (/перерыв|пауза|окно|отдых/i.test(childName)) continue;
      
      const time = String(timeData[i][0] || '').trim();
      const specialist = String(specData[i][0] || '').trim();
      const service = String(serviceData[i][0] || '').trim();
      
      if (!specialist) continue; // Нет специалиста - пропускаем
      
      // === БЛОК 1 и 2: Анализируем услугу ===
      const isAbsence = absenceRe.test(normalizeTextForMatch_(service));
      
      if (isAbsence) {
        // === БЛОК 2: Отмена / пропуск — уведомить специалиста ===
        // Получаем телефон специалиста
        const specialistPhone = findUniversal(
          CONSTANTS.SHEET_NAMES.STAFF,
          { 'Имя': specialist },
          'Телефон'
        );
        
        tasks.cancellations.push({
          type: 'cancellation',
          specialist: specialist,
          specialistPhone: specialistPhone,
          date: dateStr,
          time: time,
          childName: childName,
          reason: service, // Причина из ячейки "Услуга"
          displayText: `${specialist}  ||  ${dateStr} ${time} ${childName}  ||  ${service}`
        });
      } else {
        // === БЛОК 1: Обычное занятие — напомнить родителям ===
        const parentData = findParentNamesByKidNameByExactName(childName);
        
        if (parentData.length > 0) {
          // Определяем тип занятия (обычное или НПД)
          const isNPD = normalizeTextForMatch_(service).includes('нпд');
          
          parentData.forEach(parent => {
            tasks.reminders.push({
              type: isNPD ? 'npd_reminder' : 'reminder',
              childName: childName,
              parentName: parent.name,
              parentPhone: parent.phone,
              date: dateStr,
              time: time,
              service: service,
              specialist: specialist,
              displayText: `${childName}  ||  ${parent.name}  ||  ${isNPD ? 'напомнить о НПД' : 'напомнить о занятии'}`
            });
          });
        }
      }
    }
    
    // === БЛОК 3: Проверка балансов для ВСЕХ детей ===
    const allDebtors = findClientsWithNegativeBalance();
    
    allDebtors.forEach(client => {
      const parentData = findParentNamesByKidNameByExactName(client.childName);
      
      if (parentData.length > 0) {
        parentData.forEach(parent => {
          tasks.debts.push({
            type: 'debt',
            childName: client.childName,
            parentName: parent.name,
            parentPhone: parent.phone,
            balance: client.balance,
            displayText: `${client.childName}  ||  ${parent.name}  ||  сообщить о задолженности (${formatNumber(client.balance)} руб.)`
          });
        });
      } else {
        tasks.debts.push({
          type: 'debt',
          childName: client.childName,
          parentName: 'Родитель не найден',
          parentPhone: null,
          balance: client.balance,
          displayText: `${client.childName}  ||  Родитель не найден  ||  задолженность ${formatNumber(client.balance)} руб.`
        });
      }
    });
    
    // Показываем диалоговое окно с задачами
    showTasksForDateDialog(tasks, dateStr, dayOfWeek, 
                          `на основе занятия ${childrenValues[0][0]}`);
    
  } catch (error) {
    logAndAlert('Ошибка', 'Не удалось сформировать задачи', error.toString());
  }
}

/**
 * Находит родителей по точному имени ребенка (без использования адреса ячейки).
 * @param {string} childName - Имя ребенка
 * @returns {Array<{name: string, phone: string|null}>}
 */
function findParentNamesByKidNameByExactName(childName) {
  if (!childName) return [];
  
  // ИСПРАВЛЕНИЕ: используем getSourceSpreadsheet() вместо checkSheetExists()
  const ss = getSourceSpreadsheet();
  const clientsSheet = ss.getSheetByName(CONSTANTS.SHEET_NAMES.CLIENTS);
  if (!clientsSheet) {
    throw new Error('Лист "Клиенты" не найден в таблице 2!');
  }
  
  const lastRow = clientsSheet.getLastRow();

  // Обновляем кеш, если данные изменились
  if (__PARENTS_CACHE__.byChild === null || __PARENTS_CACHE__.lastRow !== lastRow) {
    const data = clientsSheet.getDataRange().getValues();
    const headers = data[1].map(String);
    const nameCol = headers.indexOf('Имя');
    const parentCol = headers.indexOf('Имя родителя');
    const phoneCol = headers.indexOf('Телефон');

    const map = new Map();
    if (nameCol !== -1 && parentCol !== -1) {
      for (let i = 2; i < data.length; i++) {
        const key = String(data[i][nameCol] || '').trim();
        if (!key) continue;
        const parentName = data[i][parentCol];
        const phone = data[i][phoneCol] ? String(data[i][phoneCol]).trim() : null;
        if (!parentName) continue;
        if (!map.has(key)) map.set(key, []);
        const arr = map.get(key);
        const pk = `${parentName}|${phone}`;
        if (!arr.some(p => `${p.name}|${p.phone}` === pk)) {
          arr.push({ name: parentName, phone });
        }
      }
    }
    __PARENTS_CACHE__.byChild = map;
    __PARENTS_CACHE__.lastRow = lastRow;
  }

  return __PARENTS_CACHE__.byChild.get(childName) || [];
}

/**
 * Находит всех клиентов с отрицательным балансом в листе "Баланс".
 * Имя ребенка в столбце A, баланс в столбце F.
 * @returns {Array<{childName: string, balance: number}>}
 */
function findClientsWithNegativeBalance() {
  const balanceSheet = checkSheetExists(CONSTANTS.SHEET_NAMES.BALANCE);
  const lastRow = balanceSheet.getLastRow();
  if (lastRow < 2) return [];

  if (__BALANCE_CACHE__.debtors === null || __BALANCE_CACHE__.lastRow !== lastRow) {
    const names = balanceSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    const balances = balanceSheet.getRange(2, 6, lastRow - 1, 1).getValues();
    const result = [];
    for (let i = 0; i < names.length; i++) {
      const childName = String(names[i][0] || '').trim();
      if (!childName) continue;
      const balanceRaw = balances[i][0];
      let balance = 0;
      if (typeof balanceRaw === 'number') balance = balanceRaw;
      else if (typeof balanceRaw === 'string') {
        balance = parseFloat(balanceRaw.replace(/\s/g, '').replace(',', '.'));
      }
      if (isFinite(balance) && balance < -1) {
        result.push({ childName, balance });
      }
    }
    __BALANCE_CACHE__.debtors = result;
    __BALANCE_CACHE__.lastRow = lastRow;
  }
  return __BALANCE_CACHE__.debtors;
}

/**
 * Показывает диалоговое окно с задачами на конкретную дату.
 * @param {Object} tasks - Объект с тремя массивами задач
 * @param {string} dateStr - Дата в формате DD.MM.YYYY
 * @param {string} dayOfWeek - День недели
 * @param {string} context - Контекст (для заголовка)
 */
function showTasksForDateDialog(tasks, dateStr, dayOfWeek, context = '') {
  const totalTasks = tasks.reminders.length + tasks.cancellations.length + tasks.debts.length;
  
  if (totalTasks === 0) {
    getUI().alert('Задачи на дату', `На ${dateStr} (${dayOfWeek}) задач не найдено.`, getUI().ButtonSet.OK);
    return;
  }
  
  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head>
        <style>
          .overlay {
            position: fixed;
            top: 0;
            left: 0;
            right: 0;
            bottom: 0;
            background-color: rgba(0, 0, 0, 0.5);
            z-index: 1000;
            display: flex;
            justify-content: center;
            align-items: center;
          }
          body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            padding: 0;
            margin: 0;
            background-color: #f8f9fa;
            height: 100vh;
            overflow: hidden;
          }
          .container {
            height: 100vh;
            display: flex;
            flex-direction: column;
            background-color: white;
          }
          .header {
            padding: 16px 20px;
            background: linear-gradient(135deg, #1a73e8 0%, #0d62d9 100%);
            color: white;
            flex-shrink: 0;
          }
          .header h2 {
            margin: 0;
            font-size: 20px;
            font-weight: 500;
          }
          .header .context {
            margin: 5px 0 0 0;
            font-size: 13px;
            opacity: 0.9;
          }
          .tasks-container {
            flex: 1;
            overflow-y: auto;
            padding: 20px;
          }
          .task-section {
            margin-bottom: 25px;
            background: white;
            border-radius: 8px;
            border: 1px solid #e0e0e0;
          }
          .section-header {
            padding: 12px 16px;
            background-color: #f1f3f4;
            border-bottom: 1px solid #e0e0e0;
            border-radius: 8px 8px 0 0;
            font-weight: 600;
            color: #202124;
            display: flex;
            align-items: center;
            gap: 8px;
          }
          .section-header .count {
            background-color: #5f6368;
            color: white;
            padding: 2px 8px;
            border-radius: 12px;
            font-size: 12px;
            margin-left: 8px;
          }
          .section-content {
            padding: 16px;
          }
          .task-item {
            margin-bottom: 12px;
            padding: 8px 12px;
            border-bottom: 1px solid #f0f0f0;
            font-family: 'SF Mono', 'Menlo', 'Courier New', monospace;
            font-size: 13px;
          }
          .task-item:last-child {
            border-bottom: none;
            margin-bottom: 0;
          }
          .task-link {
            color: #1a0dab;
            text-decoration: none;
            display: block;
            padding: 4px 0;
            transition: all 0.2s;
            font-weight: 500;
            cursor: pointer;
          }
          .task-link:hover {
            color: #d93025;
            text-decoration: underline;
            text-decoration-thickness: 2px;
          }
          .task-link.visited {
            color: #681da8;
          }
          .task-link.disabled {
            color: #9aa0a6;
            cursor: not-allowed;
            text-decoration: none;
            font-weight: normal;
          }
          .task-link.disabled:hover {
            text-decoration: none;
          }
          .task-text {
            display: flex;
            align-items: baseline;
            gap: 8px;
          }
          .task-icon {
            font-size: 16px;
            min-width: 24px;
          }
          .task-content {
            flex: 1;
            word-break: break-word;
          }
          .no-phone-note {
            font-size: 11px;
            color: #ea4335;
            margin-left: 32px;
            margin-top: 2px;
            font-weight: 500;
          }
          .footer {
            padding: 15px 20px;
            border-top: 1px solid #e0e0e0;
            background-color: #f8f9fa;
            flex-shrink: 0;
          }
          .summary {
            display: flex;
            justify-content: space-between;
            align-items: center;
            color: #5f6368;
            font-size: 13px;
          }
          .debt-amount {
            color: #d93025;
            font-weight: 600;
            margin-left: 8px;
          }
        </style>
      </head>
      <body>
        <div class="container">          
          <div class="tasks-container">
            <!-- БЛОК 1: Напоминания о занятиях -->
            ${tasks.reminders.length > 0 ? `
            <div class="task-section">
              <div class="section-header">
                <span>Напоминания родителям</span>
                <span class="count">${tasks.reminders.length}</span>
              </div>
              <div class="section-content">
                ${tasks.reminders.map((task, index) => `
                  <div class="task-item">
                    <div class="task-text">
                      ${task.parentPhone ? `
                        <div class="task-link" id="reminder-${index}"
                           onclick="sendReminder('${task.parentPhone}', '${task.parentName}', '${task.childName}', '${task.date}', '${task.time}', ${task.type === 'npd_reminder'}, ${index}); return false;">
                          <span class="task-content">${task.displayText}</span>
                        </div>
                      ` : `
                        <span class="task-link disabled">
                          <span class="task-content">${task.displayText}</span>
                        </span>
                      `}
                    </div>
                    ${!task.parentPhone ? `
                      <div class="no-phone-note">Нет телефона</div>
                    ` : ''}
                  </div>
                `).join('')}
              </div>
            </div>
            ` : ''}
            
            <!-- БЛОК 2: Уведомления специалистам об отменах -->
            ${tasks.cancellations.length > 0 ? `
            <div class="task-section">
              <div class="section-header">
                <span>Отмены / Пропуски (уведомить специалистов)</span>
                <span class="count">${tasks.cancellations.length}</span>
              </div>
              <div class="section-content">
                ${tasks.cancellations.map((task, index) => `
                  <div class="task-item">
                    <div class="task-text">
                      ${task.specialistPhone ? `
                        <div class="task-link" id="cancellation-${index}"
                           onclick="sendCancellation('${task.specialistPhone}', '${task.specialist}', '${task.date}', '${task.time}', '${task.childName}', '${task.reason}', ${index}); return false;">
                          <span class="task-content">${task.displayText}</span>
                        </div>
                      ` : `
                        <span class="task-link disabled">
                          <span class="task-content">${task.displayText}</span>
                        </span>
                      `}
                    </div>
                    ${!task.specialistPhone ? `
                      <div class="no-phone-note">Нет телефона специалиста</div>
                    ` : ''}
                  </div>
                `).join('')}
              </div>
            </div>
            ` : ''}
            
            <!-- БЛОК 3: Задолженности -->
            ${tasks.debts.length > 0 ? `
            <div class="task-section">
              <div class="section-header">
                <span>Задолженности (отрицательный баланс)</span>
                <span class="count">${tasks.debts.length}</span>
              </div>
              <div class="section-content">
                ${tasks.debts.map((task, index) => {
                  const balanceAbs = Math.abs(task.balance);
                  return `
                    <div class="task-item">
                      <div class="task-text">
                        <div class="task-link" id="debt-${index}"
                           onclick="openChildReport('${task.childName.replace(/'/g, "\\'")}', ${index}); return false;">
                          <span class="task-content">${task.displayText}</span>
                          <span class="debt-amount">−${formatNumber(balanceAbs)} ₽</span>
                        </div>
                      </div>
                    </div>
                  `;
                }).join('')}
              </div>
            </div>
            ` : ''}
          </div>
          
          <div class="footer">
            <div class="summary">
              <span>✅ Всего задач: ${totalTasks}</span>
              <span>⚡ Нажмите на ссылку, чтобы отправить сообщение или открыть отчет (окно не закроется)</span>
            </div>
          </div>
        </div>
        
        <script>
          // Отслеживаем посещенные ссылки
          const visitedLinks = new Set();
          
          function formatNumber(num) {
            return new Intl.NumberFormat('ru-RU', { 
              minimumFractionDigits: 0,
              maximumFractionDigits: 0 
            }).format(num);
          }
          
          function sendReminder(phone, parentName, childName, date, time, isNPD, index) {
            // Помечаем ссылку как посещенную
            const link = document.getElementById('reminder-' + index);
            if (link) {
              link.classList.add('visited');
              visitedLinks.add('reminder-' + index);
            }
            
            const onlyParentName = parentName.split(' ')[0];
            const onlyChildName = childName.split(' ')[0];
            
            let message;
            if (isNPD) {
              message = 'Здравствуйте, ' + onlyParentName + 
                       '.\\n\\nХотим напомнить, что у вас ' + date + ' в ' + time + 
                       ' запланирована нейропсихологическая диагностика.\\n\\n' +
                       'На диагностику желательно принести:\\n' +
                       '- медицинскую карту (если она на руках);\\n' +
                       '- заключения других специалистов;\\n' +
                       '- результаты обследований (ЭЭГ, УЗДГ, МРТ);\\n' +
                       '- тетради по русскому языку и математике (если школьник).\\n\\n' +
                       'Сообщите, пожалуйста, придете ли Вы?';
            } else {
              message = 'Здравствуйте, ' + onlyParentName + 
                       '. Напоминаем Вам, что ' + onlyChildName + 
                       ' записан(а) на занятие ' + date + ' в ' + time + 
                       ' в центре Перемена. Сообщите, пожалуйста, придете ли Вы?';
            }
            
            const telegramUrl = 'https://t.me/+' + phone + '?text=' + encodeURIComponent(message);
            window.open(telegramUrl, '_blank');
            
            return false;
          }
          
          function sendCancellation(phone, specialistName, date, time, childName, reason, index) {
            // Помечаем ссылку как посещенную
            const link = document.getElementById('cancellation-' + index);
            if (link) {
              link.classList.add('visited');
              visitedLinks.add('cancellation-' + index);
            }
            
            const onlySpecialistName = specialistName.split(' ')[0];
            const message = 'Здравствуйте, ' + onlySpecialistName + 
                           '.\\n\\nХочу уведомить, что занятия ' + date + ' в ' + time + 
                           ' с ' + childName + ' не будет.\\nПричина: ' + reason;
            
            const telegramUrl = 'https://t.me/+' + phone + '?text=' + encodeURIComponent(message);
            window.open(telegramUrl, '_blank');
            
            return false;
          }
          
          function openChildReport(childName, index) {
            // Помечаем ссылку как посещенную
            const link = document.getElementById('debt-' + index);
            if (link) {
              link.classList.add('visited');
              visitedLinks.add('debt-' + index);
            }
            
            // Создаем модальный диалог прямо в этом окне
            google.script.run
              .withSuccessHandler(function(reportHtml) {
                // Создаем затемненный фон
                const overlay = document.createElement('div');
                overlay.style.cssText = "position: fixed; top: 0; left: 0; right: 0; bottom: 0; background-color: rgba(0, 0, 0, 0.5); z-index: 1000; display: flex; justify-content: center; align-items: center;";
                
                // Создаем контейнер для отчета
                const reportContainer = document.createElement('div');
                reportContainer.style.cssText = "background-color: white; border-radius: 8px; box-shadow: 0 4px 20px rgba(0, 0, 0, 0.2); width: 100%; height: 100%; max-width: none; display: flex; flex-direction: column; position: relative;";
                // Добавляем кнопку закрытия
                const closeButton = document.createElement('button');
                closeButton.innerHTML = '✕';
                closeButton.style.cssText = "position: absolute; top: 10px; right: 10px; width: 30px; height: 30px; border-radius: 15px; border: none; background-color: #f1f3f4; color: #5f6368; font-size: 16px; cursor: pointer; z-index: 1001; display: flex; justify-content: center; align-items: center;";
                closeButton.onclick = function() {
                  document.body.removeChild(overlay);
                };
                
                // Создаем iframe для отчета
                const iframe = document.createElement('iframe');
                iframe.style.cssText = "width: 100%; height: 100%; border: none; border-radius: 8px;";
                iframe.srcdoc = reportHtml;
                
                // Собираем все вместе
                reportContainer.appendChild(closeButton);
                reportContainer.appendChild(iframe);
                overlay.appendChild(reportContainer);
                document.body.appendChild(overlay);
              })
              .withFailureHandler(function(error) {
                console.error('Ошибка:', error);
                alert('Не удалось открыть отчет: ' + error);
              })
              .getReportHtmlForChild(childName);
            
            return false;
          }
          
          // Восстанавливаем состояние посещенных ссылок (на случай обновления страницы)
          window.onload = function() {
            visitedLinks.forEach(id => {
              const link = document.getElementById(id);
              if (link) link.classList.add('visited');
            });
          };
        </script>
      </body>
    </html>
  `).setWidth(750).setHeight(600);
  
  SpreadsheetApp.getUi().showModalDialog(html, `Задачи на ${dateStr} (${dayOfWeek})`);
}

function openReportForChild(childName) {
  try {
    Logger.log('openReportForChild вызвана с именем: ' + childName);
    
    // Генерируем отчет
    const report = generateChildReport(childName);
    
    if (!report || report.records.length === 0) {
      logAndAlert('Информация', 'Нет данных для отчета', 
        `Для ребенка "${childName}" не найдено данных о посещениях и оплатах.`);
      return;
    }
    
    // Формируем таблицы
    const visualTable = formatReportAsTable(report);
    const csvData = formatReportAsCSV(report);
    
    // Показываем отчет
    showReportAttendance(childName, visualTable, csvData);
    
  } catch (error) {
    logAndAlert('Ошибка', 'Не удалось сформировать отчет', error.toString());
  }
}

/**
 * Показывает диалоговое окно со списком всех должников в виде гиперссылок.
 * При клике на ссылку открывается отчет, но основное окно не закрывается.
 */
function showAllDebtorsDialog() {
  try {
    // Находим всех должников
    const debtors = findClientsWithNegativeBalance();
    
    if (debtors.length === 0) {
      getUI().alert('Должники', 'Поздравляем! Нет клиентов с отрицательным балансом.', getUI().ButtonSet.OK);
      return;
    }
    
    // Сортируем должников по убыванию долга (самые большие долги сверху)
    debtors.sort((a, b) => a.balance - b.balance);
    
    // Общая сумма долга для отображения
    const totalDebt = debtors.reduce((sum, d) => sum + Math.abs(d.balance), 0);
    
    // Создаем HTML-диалог в нашем стандартном стиле
    const html = HtmlService.createHtmlOutput(`
      <!DOCTYPE html>
      <html>
        <head>
          <style>
            .overlay {
              position: fixed;
              top: 0;
              left: 0;
              right: 0;
              bottom: 0;
              background-color: rgba(0, 0, 0, 0.5);
              z-index: 1000;
              display: flex;
              justify-content: center;
              align-items: center;
            }
            body { 
              font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; 
              padding: 15px; 
              margin: 0; 
              background-color: #f8f9fa; 
              color: #3c4043;
              height: 100vh;
              overflow: hidden;
            }
            .container {
              background-color: white;
              border-radius: 8px;
              padding: 20px;
              box-shadow: 0 4px 12px rgba(0,0,0,0.1);
              height: calc(100vh - 70px);
              display: flex;
              flex-direction: column;
            }
            .header {
              display: flex;
              align-items: center;
              margin-bottom: 15px;
              flex-shrink: 0;
              padding-bottom: 10px;
              border-bottom: 2px solid #d93025;
            }
            .header h2 {
              margin: 0;
              font-size: 18px;
              color: #202124;
              flex: 1;
            }
            .stats {
              font-size: 14px;
              color: #5f6368;
              background: #f1f3f4;
              padding: 6px 12px;
              border-radius: 16px;
            }
            .stats strong {
              color: #d93025;
            }
            .debtors-list {
              flex: 1;
              overflow-y: auto;
              padding: 5px 0;
            }
            .debtor-item {
              padding: 6px 0;
              border-bottom: 1px solid #f0f0f0;
              font-size: 14px;
            }
            .debtor-item:last-child {
              border-bottom: none;
            }
            .debtor-link {
              color: #1a0dab;
              text-decoration: none;
              display: flex;
              align-items: center;
              padding: 4px 0;
              transition: all 0.2s;
              cursor: pointer;
            }
            .debtor-link:hover {
              color: #d93025;
              text-decoration: underline;
              text-decoration-thickness: 2px;
            }
            .debtor-link.visited {
              color: #681da8;
            }
            .debtor-name {
              flex: 1;
              white-space: nowrap;
              overflow: hidden;
              text-overflow: ellipsis;
            }
            .debtor-amount {
              font-family: 'SF Mono', 'Menlo', 'Courier New', monospace;
              color: #d93025;
              font-weight: 600;
              margin-left: 16px;
              min-width: 100px;
              text-align: right;
            }
            .footer {
              margin-top: 15px;
              padding-top: 10px;
              border-top: 1px solid #e0e0e0;
              flex-shrink: 0;
              display: flex;
              justify-content: space-between;
              align-items: center;
              color: #5f6368;
              font-size: 13px;
            }
            .total-debt {
              font-weight: 600;
              color: #d93025;
            }
            .hint {
              font-size: 12px;
              color: #9aa0a6;
              font-style: italic;
            }
            .status-badge {
              display: inline-block;
              width: 8px;
              height: 8px;
              border-radius: 50%;
              margin-right: 8px;
            }
            .status-badge.small-debt {
              background-color: #fbbc04;
            }
            .status-badge.medium-debt {
              background-color: #fa903e;
            }
            .status-badge.large-debt {
              background-color: #d93025;
            }
          </style>
        </head>
        <body>
          <div class="container">
            <div class="header">
              <h2>Список должников</h2>
              <span class="stats">Найдено: <strong>${debtors.length}</strong> | Общий долг: <strong>${formatNumber(totalDebt)} ₽</strong></span>
            </div>
            
            <div class="debtors-list" id="debtorsList">
              ${debtors.map((debtor, index) => {
                const balanceAbs = Math.abs(debtor.balance);
                // Определяем "тяжесть" долга для цветового индикатора
                let badgeClass = 'small-debt';
                if (balanceAbs > 10000) badgeClass = 'large-debt';
                else if (balanceAbs > 5000) badgeClass = 'medium-debt';
                
                return `
                  <div class="debtor-item">
                    <div class="debtor-link" id="link-${index}" 
                       onclick="openChildReport('${debtor.childName.replace(/'/g, "\\'")}', ${index});">
                      <span class="status-badge ${badgeClass}"></span>
                      <span class="debtor-name">${debtor.childName}</span>
                      <span class="debtor-amount">−${formatNumber(balanceAbs)} ₽</span>
                    </div>
                  </div>
                `;
              }).join('')}
            </div>
            
            <div class="footer">
              <span class="hint">⚡ Нажмите на ссылку, чтобы открыть отчет (окно не закроется)</span>
              <span class="total-debt">Итого: ${formatNumber(totalDebt)} ₽</span>
            </div>
          </div>
          
          <script>
            // Отслеживаем посещенные ссылки
            const visitedLinks = new Set();
            
            function formatNumber(num) {
              return new Intl.NumberFormat('ru-RU', { 
                minimumFractionDigits: 0,
                maximumFractionDigits: 0 
              }).format(num);
            }
            
            function openChildReport(childName, index) {
              // Помечаем ссылку как посещенную
              const link = document.getElementById('link-' + index);
              if (link) {
                link.classList.add('visited');
                visitedLinks.add(index);
              }
              
              // Создаем модальный диалог прямо в этом окне
              google.script.run
                .withSuccessHandler(function(reportHtml) {
                  // Создаем затемненный фон
                  const overlay = document.createElement('div');
                  overlay.style.cssText = "position: fixed; top: 0; left: 0; right: 0; bottom: 0; background-color: rgba(0, 0, 0, 0.5); z-index: 1000; display: flex; justify-content: center; align-items: center;";
                  
                  // Создаем контейнер для отчета
                  const reportContainer = document.createElement('div');
                  reportContainer.style.cssText = "background-color: white; border-radius: 8px; box-shadow: 0 4px 20px rgba(0, 0, 0, 0.2); width: 100%; height: 100%; max-width: none; display: flex; flex-direction: column; position: relative;";
                  
                  // Добавляем кнопку закрытия
                  const closeButton = document.createElement('button');
                  closeButton.innerHTML = '✕';
                  closeButton.style.cssText = "position: absolute; top: 10px; right: 10px; width: 30px; height: 30px; border-radius: 15px; border: none; background-color: #f1f3f4; color: #5f6368; font-size: 16px; cursor: pointer; z-index: 1001; display: flex; justify-content: center; align-items: center;";
                  closeButton.onclick = function() {
                    document.body.removeChild(overlay);
                  };
                  
                  // Создаем iframe для отчета
                  const iframe = document.createElement('iframe');
                  iframe.style.cssText = "width: 100%; height: 100%; border: none; border-radius: 8px;";
                  iframe.srcdoc = reportHtml;
                  
                  // Собираем все вместе
                  reportContainer.appendChild(closeButton);
                  reportContainer.appendChild(iframe);
                  overlay.appendChild(reportContainer);
                  document.body.appendChild(overlay);
                })
                .withFailureHandler(function(error) {
                  console.error('Ошибка:', error);
                  alert('Не удалось открыть отчет: ' + error);
                })
                .getReportHtmlForChild(childName);
              
              return false;
            }
            
            // Восстанавливаем состояние посещенных ссылок (на случай обновления страницы)
            window.onload = function() {
              visitedLinks.forEach(index => {
                const link = document.getElementById('link-' + index);
                if (link) link.classList.add('visited');
              });
            };
          </script>
        </body>
      </html>
    `).setWidth(750).setHeight(600);
    
    SpreadsheetApp.getUi().showModalDialog(html, 'Управление долгами');
    
  } catch (error) {
    logAndAlert('Ошибка', 'Не удалось загрузить список должников', error.toString());
  }
}

/**
 * Генерирует HTML для отчета по ребенку (без показа диалога)
 * Используется для открытия в новом окне
 */
function getReportHtmlForChild(childName) {
  try {
    Logger.log('getReportHtmlForChild вызвана с именем: ' + childName);
    
    // Генерируем отчет
    const report = generateChildReport(childName);
    
    if (!report || report.records.length === 0) {
      return createErrorHtml(`Для ребенка "${childName}" не найдено данных о посещениях и оплатах.`);
    }
    
    // Формируем таблицы
    const visualTable = formatReportAsTable(report);
    const csvData = formatReportAsCSV(report);
    
    // Получаем данные родителей
    const parentData = findParentNamesByKidNameByExactName(childName);
    
    // Создаем HTML для нового окна
    return createReportHtml(childName, visualTable, csvData, parentData);
    
  } catch (error) {
    return createErrorHtml(error.toString());
  }
}

/**
 * Создает HTML для отчета по ребенку
 */
function createReportHtml(childName, visualTable, csvData, parentData) {
  return `
    <!DOCTYPE html>
    <html>
      <head>
        <style>
          body { 
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; 
            padding: 15px; 
            margin: 0; 
            background-color: #f8f9fa; 
            color: #3c4043;
            height: 100vh;
            overflow: hidden;
          }
          .container {
            background-color: white;
            border-radius: 8px;
            padding: 20px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.1);
            height: calc(100vh - 70px);
            display: flex;
            flex-direction: column;
          }
          .header {
            display: flex;
            align-items: center;
            margin-bottom: 15px;
            flex-shrink: 0;
          }
          .child-name {
            font-size: 18px;
            font-weight: 600;
            color: #202124;
            margin-left: 10px;
          }
          .controls-container {
            margin: 15px 0;
            flex-shrink: 0;
          }
          .control-group {
            margin-bottom: 12px;
            display: flex;
            align-items: center;
          }
          .control-label {
            margin-right: 10px;
            font-size: 14px;
            min-width: 100px;
          }
          .checkbox-container {
            display: flex;
            align-items: center;
          }
          .checkbox-label {
            margin-left: 8px;
            font-size: 14px;
          }
          .date-input {
            padding: 8px 12px;
            border: 1px solid #dadce0;
            border-radius: 4px;
            font-size: 14px;
            width: 150px;
          }
          .clear-date {
            margin-left: 10px;
            padding: 8px 15px;
            background-color: #1a73e8;
            color: white;
            border: 1px solid #1a73e8;
            border-radius: 4px;
            cursor: pointer;
            font-size: 13px;
            font-weight: 500;
            transition: background-color 0.2s;
          }
          .clear-date:hover {
            background-color: #0d62d9;
          }
          .date-hint {
            margin-left: 10px;
            font-size: 12px;
            color: #5f6368;
            font-style: italic;
          }
          .button-container {
            display: flex;
            gap: 10px;
            margin-top: 15px;
            flex-shrink: 0;
          }
          .button-container button {
            flex: 1;
            margin-top: 0;
          }
          button { 
            padding: 12px 24px; 
            border-radius: 6px; 
            cursor: pointer; 
            font-size: 14px; 
            font-weight: 500; 
            border: 1px solid transparent; 
            transition: background-color 0.2s; 
            box-sizing: border-box; 
            background-color: #1a73e8; 
            color: white; 
          }
          button:hover {
            background-color: #0d62d9;
          }
          button.success { 
            background-color: #34a853 !important; 
          }
          button.telegram {
            background-color: #0088cc;
          }
          button.telegram:hover {
            background-color: #0077b3;
          }
          button.disabled {
            background-color: #6c757d;
            cursor: not-allowed;
            opacity: 0.6;
          }
          button.disabled:hover {
            background-color: #6c757d;
          }
          .no-contacts-warning {
            margin-top: 10px;
            padding: 8px 12px;
            background-color: #fff3cd;
            border: 1px solid #ffeaa7;
            border-radius: 4px;
            color: #856404;
            font-size: 13px;
            display: none;
          }
          textarea {
            width: 100%;
            flex: 1;
            min-height: 0;
            font-family: "SF Mono","Menlo","Courier New",monospace;
            font-size: 12px;
            padding: 10px;
            border: 1px solid #dadce0;
            border-radius: 4px;
            resize: vertical;
            box-sizing: border-box;
            white-space: pre;
            word-wrap: normal;
            overflow-x: auto;
          }
        </style>
      </head>
      <body>
        <div class="container">
          <div class="header">
            <span>Отчет по ребенку:</span>
            <span class="child-name">${childName}</span>
          </div>
          
          <div class="controls-container">
            <div class="control-group">
              <span class="control-label">Начиная с:</span>
              <input type="date" id="filter-date" class="date-input" value="">
              <button type="button" id="clear-date" class="clear-date">Очистить</button>
              <span class="date-hint">(оставьте пустым для всей таблицы)</span>
            </div>
            
            <div class="control-group">
              <span class="control-label"></span>
              <div class="checkbox-container">
                <input type="checkbox" id="add-excel-report">
                <label class="checkbox-label" for="add-excel-report">Добавить отчет для Excel</label>
              </div>
            </div>
          </div>

          <div id="no-contacts-warning" class="no-contacts-warning" style="${parentData.length === 0 ? 'display:block;' : 'display:none;'}">
            Контакты родителей не найдены. Вы можете скопировать отчет и отправить его вручную.
          </div>
          
          <textarea id="output-text" readonly></textarea>
          
          <div class="button-container">
            <button id="copy-btn">📋 Копировать в буфер</button>
            <button id="telegram-btn" class="telegram ${parentData.length === 0 ? 'disabled' : ''}">📤 Отправить в Telegram</button>
          </div>
        </div>

        <script>
          const visualData = ${JSON.stringify(visualTable || '')};
          const excelData = ${JSON.stringify(csvData || '')};
          const parentData = ${JSON.stringify(parentData || [])};
          
          const outputTextarea = document.getElementById('output-text');
          const checkbox = document.getElementById('add-excel-report');
          const filterDateInput = document.getElementById('filter-date');
          const clearDateBtn = document.getElementById('clear-date');
          const copyBtn = document.getElementById('copy-btn');
          const telegramBtn = document.getElementById('telegram-btn');
          
          // Функция для фильтрации таблицы по дате
          function filterTableByDate(tableData, startDate) {
            if (!startDate) return tableData;
            
            const lines = tableData.split('\\n');
            if (lines.length <= 1) return tableData;
            
            const header = lines[0];
            const dataLines = lines.slice(1);
            
            const filteredLines = dataLines.filter(line => {
              if (!line.trim()) return false;
              
              const dateMatch = line.match(/(\\d{2}[./-]\\d{2}[./-]\\d{4}|\\d{4}[./-]\\d{2}[./-]\\d{2})/);
              if (!dateMatch) return true;
              
              const lineDateStr = dateMatch[0];
              let lineDate;
              
              if (lineDateStr.includes('.')) {
                const [day, month, year] = lineDateStr.split('.');
                lineDate = new Date(year, month - 1, day);
              } else {
                lineDate = new Date(lineDateStr);
              }
              
              const filterDate = new Date(startDate);
              filterDate.setHours(0, 0, 0, 0);
              lineDate.setHours(0, 0, 0, 0);
              
              return lineDate >= filterDate;
            });
            
            return [header, ...filteredLines].join('\\n');
          }
          
          // Функция для фильтрации CSV данных
          function filterCsvByDate(csvData, startDate) {
            if (!startDate || !csvData) return csvData;
            
            const lines = csvData.split('\\n');
            if (lines.length <= 1) return csvData;
            
            const header = lines[0];
            const dataLines = lines.slice(1);
            
            const filteredLines = dataLines.filter(line => {
              if (!line.trim()) return false;
              
              const dateMatch = line.match(/^([^,;]+)[,;]/);
              if (!dateMatch) return true;
              
              const dateStr = dateMatch[1];
              let lineDate;
              
              try {
                if (dateStr.includes('.')) {
                  const [day, month, year] = dateStr.split('.');
                  lineDate = new Date(year, month - 1, day);
                } else if (dateStr.includes('-')) {
                  lineDate = new Date(dateStr);
                } else {
                  return true;
                }
                
                const filterDate = new Date(startDate);
                filterDate.setHours(0, 0, 0, 0);
                lineDate.setHours(0, 0, 0, 0);
                
                return lineDate >= filterDate;
              } catch (e) {
                return true;
              }
            });
            
            return [header, ...filteredLines].join('\\n');
          }
          
          function updateOutputText() {
            const startDate = filterDateInput.value;
            
            let filteredVisualData = visualData;
            let filteredExcelData = excelData;
            
            if (startDate) {
              filteredVisualData = filterTableByDate(visualData, startDate);
              filteredExcelData = filterCsvByDate(excelData, startDate);
            }
            
            if (checkbox.checked) {
              outputTextarea.value = filteredVisualData + '\\n\\n' + 
                'Этот вид отчета повторяет табличный, \\nно его удобно использовать в Excel.\\nПросто перенесите его через буфер обмена в Excel.' + 
                '\\n\\n' + filteredExcelData;
            } else {
              outputTextarea.value = filteredVisualData;
            }
          }
          
          updateOutputText();
          
          checkbox.addEventListener('change', updateOutputText);
          filterDateInput.addEventListener('change', updateOutputText);
          
          clearDateBtn.addEventListener('click', function() {
            filterDateInput.value = '';
            updateOutputText();
          });
          
          function copyToClipboard(text, button) {
            if (navigator.clipboard && window.isSecureContext) {
              navigator.clipboard.writeText(text).then(() => {
                if (button) showCopySuccess(button, '✓ Скопировано!');
              }).catch(() => {
                useFallbackCopy(text, button);
              });
            } else {
              useFallbackCopy(text, button);
            }
          }
          
          function useFallbackCopy(text, button) {
            const tempTextarea = document.createElement('textarea');
            tempTextarea.value = text;
            tempTextarea.style.position = 'fixed';
            tempTextarea.style.left = '-999999px';
            tempTextarea.style.top = '-999999px';
            document.body.appendChild(tempTextarea);
            
            tempTextarea.select();
            tempTextarea.setSelectionRange(0, 99999);
            
            try {
              const successful = document.execCommand('copy');
              if (successful && button) showCopySuccess(button, '✓ Скопировано!');
            } catch (err) {
              console.error('Ошибка копирования:', err);
            }
            
            document.body.removeChild(tempTextarea);
          }
          
          function showCopySuccess(button, message) {
            const originalText = button.textContent;
            button.textContent = message;
            button.classList.add('success');
            setTimeout(() => { 
              button.textContent = originalText; 
              button.classList.remove('success'); 
            }, 2000);
          }
          
          copyBtn.addEventListener('click', function() {
            copyToClipboard(outputTextarea.value, this);
          });
          
          telegramBtn.addEventListener('click', function() {
            if (telegramBtn.classList.contains('disabled')) {
              alert('Контакты родителей не найдены. Пожалуйста, скопируйте отчет и отправьте его вручную.');
              return;
            }
            
            copyToClipboard(outputTextarea.value);
            
            parentData.forEach((parent, index) => {
              setTimeout(() => {
                if (!parent.phone || parent.phone.trim() === '') return;
                
                const parentName = parent.name || '';
                const shortMessage = 'Здравствуйте, ' + parentName + (parentName ? '. ' : '') + 
                  '\\nЭто Центр Перемена.\\nУ вас закончились деньги на абонементе.\\nНиже приведен отчет.\\nПроверьте, если все правильно, оплатите пожалуйста, занятия.';
                
                const telegramUrl = 'https://t.me/+' + parent.phone + '?text=' + encodeURIComponent(shortMessage) + '%0A%0A';
                window.open(telegramUrl, '_blank', 'noopener,noreferrer');
              }, index * 1000);
            });
            
            showCopySuccess(this, '✅ Открываю Telegram...');
          });
          
          outputTextarea.addEventListener('focus', function() {
            this.select();
          });
        </script>
      </body>
    </html>
  `;
}

/**
 * Создает HTML для сообщения об ошибке
 */
function createErrorHtml(errorMessage) {
  return `
    <!DOCTYPE html>
    <html>
      <head>
        <style>
          body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            padding: 20px;
            background-color: #f8f9fa;
          }
          .error-container {
            background-color: white;
            border-radius: 8px;
            padding: 30px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.1);
            text-align: center;
            max-width: 500px;
            margin: 50px auto;
          }
          .error-icon {
            font-size: 48px;
            margin-bottom: 20px;
          }
          .error-title {
            font-size: 18px;
            font-weight: 600;
            color: #d93025;
            margin-bottom: 10px;
          }
          .error-message {
            color: #5f6368;
            font-size: 14px;
            line-height: 1.5;
          }
        </style>
      </head>
      <body>
        <div class="error-container">
          <div class="error-icon">❌</div>
          <div class="error-title">Ошибка при формировании отчета</div>
          <div class="error-message">${errorMessage}</div>
        </div>
      </body>
    </html>
  `;
}

/**
 * Форматирует таблицу для MAX с идеальным выравниванием в HTML теге <pre>.
 * - Дата в формате ДД.ММ.ГГ
 * - Короткие названия услуг
 * - Сумма и Баланс выравниваются ВПРАВО
 * - Баланс всегда со знаком + или -
 * - Идеальное выравнивание для браузера
 * @param {string} tableText - Текст таблицы для форматирования
 * @returns {string} HTML-форматированный текст с тегом <pre>
 */
function formatTableForMAX(tableText) {
  // Убираем маркеры ``` если есть
  let cleanText = tableText.replace(/^```\s*\n?/, '').replace(/\n?```\s*$/, '');
  
  // Разбиваем на строки
  const lines = cleanText.split('\n');
  
  if (lines.length < 2) return `<pre>${tableText}</pre>`;
  
  // ===== 1. Находим строку-разделитель =====
  let separatorIndex = -1;
  for (let i = 0; i < lines.length; i++) {
    if (/^-{2,}/.test(lines[i])) {
      separatorIndex = i;
      break;
    }
  }
  
  // ===== 2. Парсим все строки в столбцы =====
  const allRows = [];
  const headerRow = [];
  
  for (let i = 0; i < lines.length; i++) {
    if (i === separatorIndex) continue;
    const line = lines[i].trim();
    if (!line) continue;
    
    // Разбиваем по 2+ пробелам или табуляции
    let parts = line.split(/\s{2,}/).filter(p => p.trim().length > 0);
    
    // Если не разбилось, пробуем по пробелам
    if (parts.length < 2) {
      parts = line.split(/\s+/).filter(p => p.trim().length > 0);
    }
    
    if (parts.length === 0) continue;
    
    // Сохраняем заголовок отдельно
    if (i === 0 || (i < separatorIndex && separatorIndex > 0)) {
      if (headerRow.length === 0) {
        headerRow.push(...parts);
      }
    }
    
    allRows.push(parts);
  }
  
  if (allRows.length === 0) return `<pre>${tableText}</pre>`;
  
  // ===== 3. Определяем количество столбцов =====
  let numCols = 0;
  for (const row of allRows) {
    if (row.length > numCols) numCols = row.length;
  }
  
  // Если столбцов меньше 2, пробуем другой подход
  if (numCols < 2) {
    const tempRows = [];
    for (const line of lines) {
      if (line.includes('---')) continue;
      const parts = line.split(/\s+/).filter(p => p.trim().length > 0);
      if (parts.length > 0) tempRows.push(parts);
    }
    if (tempRows.length > 0) {
      allRows.length = 0;
      allRows.push(...tempRows);
      numCols = 0;
      for (const row of allRows) {
        if (row.length > numCols) numCols = row.length;
      }
    }
  }
  
  if (numCols < 2) return `<pre>${tableText}</pre>`;
  
  // ===== 4. Выравниваем все строки до одинакового количества столбцов =====
  const normalizedRows = allRows.map(row => {
    const newRow = [...row];
    while (newRow.length < numCols) {
      newRow.push('');
    }
    return newRow;
  });
  
  // ===== 5. Обрабатываем каждую ячейку =====
  const processedRows = normalizedRows.map(row => {
    return row.map((cell, index) => {
      let clean = String(cell || '').trim();
      
      // === ДАТА (индекс 0) - приводим к короткому формату ===
      if (index === 0 && clean.length > 0) {
        // Пробуем преобразовать дату в формат ДД.ММ.ГГ
        const dateMatch = clean.match(/(\d{2})\.(\d{2})\.(\d{4})/);
        if (dateMatch) {
          // ДД.ММ.ГГГГ -> ДД.ММ.ГГ
          clean = dateMatch[1] + '.' + dateMatch[2] + '.' + dateMatch[3].slice(-2);
        } else {
          // Уже короткий формат или другой - оставляем как есть
          clean = clean.replace(/\.(\d{4})/g, (m, y) => '.' + y.slice(-2));
        }
        return clean;
      }
      
      // === УСЛУГА (индекс 1) - сокращаем длинные названия ===
      if (index === 1 && clean.length > 0) {
        // Убираем точки в услугах
        clean = clean.replace(/\./g, '');
        
        // Словарь сокращений
        const abbreviations = {
          'НейроМасс30': 'НМ30',
          'НейроМасс45': 'НМ45',
          'НейроМасс60': 'НМ60',
          'НейроМасс': 'НМ',
          'Сенсомоторная коррекция': 'СМК',
          'Сенсомотор коррекция': 'СМК',
          'Сенсомоторная': 'СМК',
          'СМК индивидуально': 'СМК',
          'СМК группа': 'СМК',
          'Нейропсихологическая диагностика': 'НПД',
          'Нейропсихолог диагност': 'НПД',
          'Нейро диагностика': 'НПД',
          'Перенос на след неделю': 'Перенос',
          'Перенос на след': 'Перенос',
          'Перенос на вт': 'Перенос',
          'Перенос на чт': 'Перенос',
          'Перенос на пн': 'Перенос',
          'Перенос на ср': 'Перенос',
          'Каникулы': 'Каник',
          'Отпуск': 'Отпуск',
        };
        
        // Ищем совпадение
        let found = false;
        for (const [full, short] of Object.entries(abbreviations)) {
          if (clean.includes(full)) {
            clean = short;
            found = true;
            break;
          }
        }
        
        // Если не нашли и название длинное - обрезаем
        if (!found && clean.length > 8) {
          clean = clean.substring(0, 8);
        }
        
        return clean;
      }
      
      // === ЧИСЛОВЫЕ СТОЛБЦЫ (индексы 2, 3, ...) - Сумма и Баланс ===
      if (index >= 2) {
        // Убираем точки из чисел (разделители тысяч)
        clean = clean.replace(/\./g, '');
        
        // Убираем лишние пробелы
        clean = clean.trim();
        
        // Если это "0" или "-0", приводим к "0"
        if (clean === '-0' || clean === '0' || clean === '') {
          clean = '0';
        }
        
        // Проверяем, что это число (содержит цифры, знаки + или -)
        if (/^[\d\-+]+$/.test(clean)) {
          // Преобразуем в число для работы со знаком
          let num = parseInt(clean, 10);
          
          // Если это столбец БАЛАНС (индекс 3), добавляем знак +
          if (index === 3) {
            // Баланс - всегда со знаком
            if (num > 0) {
              clean = '+' + num;
            } else if (num < 0) {
              clean = String(num); // уже есть знак -
            } else {
              clean = '0'; // ноль без знака
            }
          }
          
          // Для столбца СУММА (индекс 2) - оставляем как есть
          // (там уже есть + или - из исходных данных)
          
          return clean;
        }
        
        // Если не число, оставляем как есть
        return clean;
      }
      
      return clean;
    });
  });
  
  // ===== 6. Определяем, какие столбцы являются числовыми =====
  const numericColumns = new Set();
  
  // Проверяем первые 10 строк данных (не считая заголовка)
  const checkStart = Math.min(1, processedRows.length - 1);
  for (let i = checkStart; i < Math.min(checkStart + 10, processedRows.length); i++) {
    const row = processedRows[i];
    for (let j = 2; j < row.length; j++) {
      const cell = row[j];
      if (/^[\d\-+]+$/.test(cell) && cell !== '') {
        numericColumns.add(j);
      }
    }
  }
  
  // Если не определили числовые столбцы, считаем все столбцы с индексом >= 2 числовыми
  if (numericColumns.size === 0) {
    for (let j = 2; j < numCols; j++) {
      numericColumns.add(j);
    }
  }
  
  // ===== 7. ВЫЧИСЛЯЕМ МАКСИМАЛЬНУЮ ШИРИНУ КАЖДОГО СТОЛБЦА =====
  const colWidths = new Array(numCols).fill(0);
  
  // Сначала проходим по всем данным, чтобы найти максимальную ширину
  for (const row of processedRows) {
    for (let i = 0; i < row.length; i++) {
      const width = row[i].length;
      if (width > colWidths[i]) {
        colWidths[i] = width;
      }
    }
  }
  
  // Добавляем отступы (по 2 пробела между столбцами)
  for (let i = 0; i < colWidths.length; i++) {
    colWidths[i] += 2; // Добавляем по 2 пробела с каждой стороны
  }
  
  // Минимальные ширины для каждого столбца
  const minWidths = [10, 8, 8, 8];
  for (let i = 0; i < Math.min(minWidths.length, colWidths.length); i++) {
    if (colWidths[i] < minWidths[i]) {
      colWidths[i] = minWidths[i];
    }
  }
  
  // ===== 8. ФОРМИРУЕМ ОТФОРМАТИРОВАННЫЙ ВЫВОД =====
  const result = [];
  
  // Заголовок
  if (processedRows.length > 0) {
    const headerRowData = processedRows[0];
    const formatted = headerRowData
      .map((cell, i) => {
        // Заголовки числовых столбцов выравниваем вправо
        if (numericColumns.has(i)) {
          return cell.padStart(colWidths[i]);
        }
        // Иначе влево
        return cell.padEnd(colWidths[i]);
      })
      .join('');
    result.push(formatted);
  }
  
  // Разделитель (используем точное количество дефисов для каждой колонки)
  const separator = colWidths.map(w => '-'.repeat(w)).join('');
  result.push(separator);
  
  // Остальные строки
  const startIndex = processedRows.length > 0 ? 1 : 0;
  for (let i = startIndex; i < processedRows.length; i++) {
    const row = processedRows[i];
    if (row.every(cell => cell === '')) continue;
    
    const formatted = row
      .map((cell, j) => {
        // ЧИСЛОВЫЕ СТОЛБЦЫ - ВПРАВО
        if (numericColumns.has(j)) {
          return cell.padStart(colWidths[j]);
        }
        // ДАТА (индекс 0) - ВЛЕВО
        if (j === 0) {
          return cell.padEnd(colWidths[j]);
        }
        // УСЛУГА (индекс 1) - ВЛЕВО
        if (j === 1) {
          return cell.padEnd(colWidths[j]);
        }
        // Остальные - ВЛЕВО
        return cell.padEnd(colWidths[j]);
      })
      .join('');
    result.push(formatted);
  }
  
  // ===== 9. Возвращаем HTML с тегом <pre> =====
  // Убеждаемся, что в начале и конце нет лишних пробелов
  const finalText = result.join('\n');
  return '<pre>\n' + finalText + '\n</pre>';
}

/**
 * Отправляет расписание сотрудника на текущую неделю в Max.
 * Собирает все занятия специалиста из листа "Расписание" файла "Расписание ..." центра, заданного в константах, на текущую неделю
 * и отправляет в мессенджер Max.
 * @param {string} pedagogueName - Имя сотрудника (специалиста)
 */
function sendWeekSchedule(pedagogueName) {
  try {
    // 1. Получаем ID пользователя Max для сотрудника
    const maxUserId = findUniversal(
      CONSTANTS.SHEET_NAMES.STAFF,
      { 'Имя': pedagogueName },
      'Max'
    );
    
    if (!maxUserId) {
      getUI().alert('Ошибка', 
        `Не найден идентификатор Max для сотрудника "${pedagogueName}".\n` +
        `Проверьте поле "Max" в листе "Сотрудники".`, 
        getUI().ButtonSet.OK);
      return;
    }
    
    // 2. Получаем расписание из внешнего файла
    const weekSchedule = getPedagogueWeekSchedule(pedagogueName);
    
    if (weekSchedule.length === 0) {
      getUI().alert('Информация', 
        `На этой неделе не найдено занятий для сотрудника "${pedagogueName}".`, 
        getUI().ButtonSet.OK);
      return;
    }
    
    // 3. Формируем сообщение (используем глобальную константу CENTER)
    const message = formatWeekScheduleMessage(weekSchedule, pedagogueName);
    
    // 4. Отправляем в Max
    sendMessageToStaffMAX(pedagogueName, message);
    
    getUI().alert('Успех', 
      `Расписание отправлено сотруднику "${pedagogueName}" в Max (центр ${CENTER}).`, 
      getUI().ButtonSet.OK);
    
  } catch (error) {
    logAndAlert('Ошибка', 'Не удалось отправить расписание', error.toString());
  }
}

/**
 * Собирает расписание сотрудника из текущего листа "Расписание".
 * Сканирует все блоки "Дата" на листе и собирает занятия для указанного специалиста.
 * @param {string} pedagogueName - Имя сотрудника
 * @returns {Array<Object>} Массив объектов с информацией о занятиях
 */
function getPedagogueWeekSchedule(pedagogueName) {
  const scheduleSheet = getScheduleSheetFromExternalFile();
  if (!scheduleSheet) {
    throw new Error('Лист "Расписание" не найден.');
  }

  const lastRow = scheduleSheet.getLastRow();
  const lastCol = scheduleSheet.getLastColumn();

  if (lastRow < 2 || lastCol < 4) {
    return [];
  }

  const allData = scheduleSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const weekSchedule = [];

  // Ищем все "Дата" по всему листу
  for (let r = 0; r < allData.length; r++) {
    for (let c = 0; c < allData[r].length; c++) {
      if (String(allData[r][c]).trim() !== 'Дата') continue;

      // Получаем дату справа от "Дата"
      const rawDateValue = (c + 1 < lastCol) ? allData[r][c + 1] : null;
      if (!rawDateValue) continue;

      const dateObj = toDateAny_(rawDateValue);
      if (!dateObj) continue;

      // Определяем день недели
      const dayOfWeek = ['Вс', 'Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб'][dateObj.getDay()];

      // Ищем строку "Время" под блоком
      const timeHeaderRow = findTimeHeaderRow_(allData, r, c);
      if (timeHeaderRow === -1) continue;

      // Определяем колонки блока
      const timeCol = c;          // Время
      const specCol = c + 1;      // Специалист
      const childCol = c + 2;     // С кем занятие (ребенок)
      const serviceCol = c + 3;   // Услуга

      if (serviceCol >= lastCol) continue;

      // Находим границы блока (до следующей "Дата")
      const startRow = timeHeaderRow + 1;
      const endRowExclusive = findNextDateRowInColumn_(allData, c, timeHeaderRow + 1);

      // Проходим по всем строкам блока
      for (let rr = startRow; rr < endRowExclusive; rr++) {
        const currentSpecialist = safeCellStr_(allData, rr, specCol);
        
        // Проверяем, что специалист совпадает с искомым
        if (currentSpecialist !== pedagogueName) continue;
        
        const childName = safeCellStr_(allData, rr, childCol);
        if (!childName) continue;
        
        // Пропускаем служебные строки
        if (/перерыв|пауза|окно|отдых|отмена/i.test(childName)) continue;
        
        const time = safeCellStr_(allData, rr, timeCol);
        const service = safeCellStr_(allData, rr, serviceCol);
        
        // Пропускаем отмененные занятия (если в услуге указана отмена)
        if (service && ABSENCE_RE.test(normalizeTextForMatch_(service))) {
          continue;
        }
        
        // Получаем примечание к ячейке с именем ребенка
        const childCell = scheduleSheet.getRange(rr + 1, childCol + 1);
        const note = childCell.getNote() || '';
        
        weekSchedule.push({
          dayOfWeek: dayOfWeek,
          date: dateObj,
          time: time || '--:--',
          childName: childName,
          service: service || 'не указана',
          note: note
        });
      }
    }
  }

  // Сортируем по дате (от понедельника к субботе)
  weekSchedule.sort((a, b) => a.date - b.date);
  
  return weekSchedule;
}

/**
 * Форматирует расписание сотрудника в читаемое сообщение для Max.
 * @param {Array<Object>} schedule - Массив занятий
 * @param {string} pedagogueName - Имя сотрудника
 * @returns {string} Отформатированное сообщение
 */
function formatWeekScheduleMessage(schedule, pedagogueName) {
  if (schedule.length === 0) {
    return `Здравствуйте, ${pedagogueName}.\n\nНа этой неделе занятий нет.`;
  }

  let message = `Здравствуйте, ${pedagogueName}.\n\n`;
  message += `Ваше расписание на эту неделю (центр ${CENTER}):\n\n`;
  
  // Группируем по дням недели в правильном порядке
  const daysOrder = ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс'];
  const grouped = {};
  
  schedule.forEach(item => {
    if (!grouped[item.dayOfWeek]) {
      grouped[item.dayOfWeek] = [];
    }
    grouped[item.dayOfWeek].push(item);
  });
  
  // Выводим по дням недели
  daysOrder.forEach(day => {
    if (!grouped[day]) return;
    
    const items = grouped[day];
    items.forEach((item) => {
      const timeStr = item.time.trim();
      message += `${day}  ${timeStr}  ${item.childName}  ${item.service}\n`;
      
      if (item.note) {
        const noteLines = item.note.split('\n').filter(line => line.trim() !== '');
        
        let phone = '';
        let otherNotes = [];
        
        noteLines.forEach(line => {
          const trimmedLine = line.trim();
          const phoneMatch = trimmedLine.match(/([\+\d][\d\s\-\(\)]{5,})/);
          if (phoneMatch && !phone) {
            phone = phoneMatch[0].trim();
          } else if (trimmedLine) {
            otherNotes.push(trimmedLine);
          }
        });
        
        if (phone) {
          // Добавляем + если его нет
          const formattedPhone = phone.startsWith('+') ? phone : '+' + phone;
          message += `Тел.: ${formattedPhone}\n`;
        }
        
        if (otherNotes.length > 0) {
          const combinedNotes = otherNotes.join(' ');
          const cleanNote = combinedNotes.replace(/\s+/g, ' ').trim();
          if (cleanNote) {
            message += `[${cleanNote}]\n`;
          }
        }
      }
      
      message += `------------------------\n`;
    });
  });
  
  const totalLessons = schedule.length;
  message += `\n✅ Всего занятий: ${totalLessons}`;
  
  return message;
}

/**
 * Отправляет сообщение сотруднику в MAX через API
 * @param {string} pedagogueName - Имя сотрудника (для получения user_Id из листа "Сотрудники")
 * @param {string} message - Текст сообщения (до 4000 символов)
 * @returns {Object} Ответ от API
 * @throws {Error} Если не удалось отправить сообщение
 */
function sendMessageToStaffMAX(pedagogueName, message) {
  // Проверка обязательных параметров
  if (!pedagogueName) {
    throw new Error('❌ Не указано имя сотрудника');
  }
  
  if (!message || typeof message !== 'string') {
    throw new Error('❌ Сообщение не может быть пустым');
  }
  
  if (message.length > 4000) {
    throw new Error('❌ Сообщение превышает лимит в 4000 символов');
  }
  
  // Получаем ID пользователя из листа "Сотрудники"
  const userId = findUniversal(
    CONSTANTS.SHEET_NAMES.STAFF,
    { 'Имя': pedagogueName },
    'Max'
  );
  
  if (!userId) {
    throw new Error(`❌ Не найден user_Id для сотрудника: ${pedagogueName}`);
  }
  
  // Формируем запрос
  const url = `https://platform-api.max.ru/messages?user_id=${encodeURIComponent(userId)}`;
  
  const payload = {
    text: message,
    format: "html"
  };
  
  const options = {
    method: 'post',
    headers: {
      'Authorization': ACCESS_MAX_TOKEN,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };
  
  try {
    const response = UrlFetchApp.fetch(url, options);
    const statusCode = response.getResponseCode();
    const responseText = response.getContentText();
    const result = JSON.parse(responseText);
    
    if (statusCode !== 200 && statusCode !== 201) {
      Logger.log(`⚠️ API вернул код ${statusCode}: ${responseText}`);
      throw new Error(`Ошибка API: ${statusCode} - ${result.error || result.message || responseText}`);
    }
    
    Logger.log(`✅ Сообщение отправлено сотруднику ${userId} (${pedagogueName})`);
    return result;
    
  } catch (error) {
    Logger.log(`❌ Ошибка при отправке сообщения: ${error.toString()}`);
    throw new Error(`Не удалось отправить сообщение для ${pedagogueName}: ${error.message}`);
  }
}

/**
 * Получает лист "Расписание" из внешнего файла "Расписание Вольная"
 */
function getScheduleSheetFromExternalFile() {
  const externalSpreadsheet = SpreadsheetApp.openById(SCHEDULE_FILE_ID);
  return externalSpreadsheet.getSheetByName(CONSTANTS.SHEET_NAMES.SCHEDULE);
}


// =================================== ТОЧКИ ВХОДА ДЛЯ ТАБЛИЦЫ 1 ===================================

/**
 * Отправляет сообщение родителям ребенка
 * @param {string} childName - Имя ребенка
 * @param {string} messageText - Текст сообщения
 */
function sendMessageToChild(childName, messageText) {
  // Находим родителей по имени ребенка
  const parentData = findParentNamesByKidNameByExactName(childName);
  
  if (!parentData || parentData.length === 0) {
    throw new Error(`Родители для ребенка "${childName}" не найдены`);
  }
  
  // Отправляем сообщение (используем существующую функцию)
  sendMessageNew(parentData, messageText);
}

/**
 * Отправляет сообщение специалисту
 * @param {string} specialistName - Имя специалиста
 * @param {string} messageText - Текст сообщения
 */
function sendMessageToSpecialist(specialistName, messageText) {
  // findUniversal теперь работает с таблицей 2
  const phone = findUniversal(CONSTANTS.SHEET_NAMES.STAFF, { 'Имя': specialistName }, 'Телефон');
  
  if (!phone) {
    throw new Error(`Телефон для специалиста "${specialistName}" не найден`);
  }
  
  sendShortMessage([{ name: specialistName, phone: phone }], messageText);
  return { success: true };
}

/**
 * Отправляет сообщения группе контактов
 * @param {Array} contacts - Массив контактов
 * @param {string} messageText - Текст сообщения
 */
function sendShortMessageWrapper(contacts, messageText) {
  sendShortMessage(contacts, messageText);
}


// =================================== ПРОВЕРКА ЦЕЛОСТНОСТИ ДАННЫХ ===================================

/**
 * Запускает полную проверку целостности данных с индикатором прогресса
 */
function runIntegrityCheck() {
  const ui = SpreadsheetApp.getUi();
  
  // Показываем диалог с прогрессом
  const html = HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head>
        <style>
          body { 
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; 
            padding: 30px; 
            margin: 0; 
            background-color: #ffffff; 
            color: #202124;
          }
          .container {
            max-width: 500px;
            margin: 0 auto;
          }
          h3 {
            margin: 0 0 20px 0;
            font-weight: 500;
            color: #202124;
            font-size: 18px;
          }
          .progress-item {
            display: flex;
            align-items: center;
            padding: 10px 0;
            border-bottom: 1px solid #f1f3f4;
            font-size: 14px;
            color: #5f6368;
          }
          .progress-item:last-child {
            border-bottom: none;
          }
          .progress-item .status {
            margin-right: 12px;
            font-weight: 500;
            min-width: 80px;
          }
          .progress-item .status.pending {
            color: #9aa0a6;
          }
          .progress-item .status.running {
            color: #1a73e8;
          }
          .progress-item .status.done {
            color: #1e8e3e;
          }
          .progress-item .status.error {
            color: #d93025;
          }
          .progress-item .label {
            flex: 1;
          }
          .progress-item .result {
            font-size: 13px;
            color: #5f6368;
            min-width: 40px;
            text-align: right;
          }
          .progress-item .result.has-issues {
            color: #d93025;
            font-weight: 500;
          }
          .spinner {
            display: inline-block;
            width: 16px;
            height: 16px;
            border: 2px solid #e8eaed;
            border-top: 2px solid #1a73e8;
            border-radius: 50%;
            animation: spin 0.8s linear infinite;
          }
          @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
          }
          .summary {
            margin-top: 20px;
            padding-top: 16px;
            border-top: 2px solid #f1f3f4;
            font-size: 15px;
            font-weight: 500;
          }
          .summary .total {
            color: #202124;
          }
          .summary .issues {
            color: #d93025;
          }
          .summary .ok {
            color: #1e8e3e;
          }
        </style>
      </head>
      <body>
        <div class="container">
          <h3>Проверка целостности данных</h3>
          
          <div id="progress-list">
            <div class="progress-item" id="check-1">
              <span class="status pending">Ожидание</span>
              <span class="label">Дети в Расписание без записи в Клиенты</span>
              <span class="result" id="result-1"></span>
            </div>
            <div class="progress-item" id="check-2">
              <span class="status pending">Ожидание</span>
              <span class="label">Дети в Клиенты без записи в Баланс</span>
              <span class="result" id="result-2"></span>
            </div>
            <div class="progress-item" id="check-3">
              <span class="status pending">Ожидание</span>
              <span class="label">Дубли в Посещения</span>
              <span class="result" id="result-3"></span>
            </div>
            <div class="progress-item" id="check-4">
              <span class="status pending">Ожидание</span>
              <span class="label">Дубли в Оплаты</span>
              <span class="result" id="result-4"></span>
            </div>
            <div class="progress-item" id="check-5">
              <span class="status pending">Ожидание</span>
              <span class="label">Дубли в Клиенты (по Имя + Группа/Индива + Услуга)</span>
              <span class="result" id="result-5"></span>
            </div>
            <div class="progress-item" id="check-6">
              <span class="status pending">Ожидание</span>
              <span class="label">Дубли в Баланс</span>
              <span class="result" id="result-6"></span>
            </div>
          </div>
          
          <div class="summary" id="summary">
            <span class="total">Всего проблем: </span>
            <span class="issues" id="total-issues">0</span>
          </div>
        </div>
        
        <script>
          let totalIssues = 0;
          
          function updateProgress(checkId, status, resultText, isError = false) {
            const item = document.getElementById(checkId);
            const statusSpan = item.querySelector('.status');
            const resultSpan = document.getElementById('result-' + checkId.split('-')[1]);
            
            statusSpan.textContent = status;
            statusSpan.className = 'status';
            if (status === 'Выполняется') {
              statusSpan.classList.add('running');
              statusSpan.innerHTML = '<span class="spinner"></span>';
            } else if (status === 'Готово') {
              statusSpan.classList.add('done');
              statusSpan.textContent = 'Готово';
            } else if (status === 'Ошибка') {
              statusSpan.classList.add('error');
              statusSpan.textContent = 'Ошибка';
            } else {
              statusSpan.classList.add('pending');
              statusSpan.textContent = 'Ожидание';
            }
            
            if (resultText !== undefined && resultText !== null) {
              resultSpan.textContent = resultText;
              if (resultText !== '0' && resultText !== 'нет') {
                resultSpan.className = 'result has-issues';
              } else {
                resultSpan.className = 'result';
              }
            }
          }
          
          function setTotalIssues(count) {
            totalIssues = count;
            document.getElementById('total-issues').textContent = count;
          }
          
          // Запускаем проверку
          google.script.run
            .withSuccessHandler(function(result) {
              // Обновляем все результаты
              // Проверка 1: Дети в расписании без записи в клиентах
              updateProgress('check-1', 'Готово', result.missingInClients.length > 0 ? result.missingInClients.length : '0');
              
              // Проверка 2: Дети в клиентах без записи в балансе
              updateProgress('check-2', 'Готово', result.missingInBalance.length > 0 ? result.missingInBalance.length : '0');
              
              // Проверка 3: Дубли в посещениях
              updateProgress('check-3', 'Готово', result.duplicateVisits.length > 0 ? result.duplicateVisits.length : '0');
              
              // Проверка 4: Дубли в оплатах
              updateProgress('check-4', 'Готово', result.duplicatePayments.length > 0 ? result.duplicatePayments.length : '0');
              
              // Проверка 5: Дубли в клиентах
              updateProgress('check-5', 'Готово', result.duplicateClients.length > 0 ? result.duplicateClients.length : '0');

              // Проверка 6: Дубли в балансе
              updateProgress('check-6', 'Готово', result.duplicateBalance.length > 0 ? result.duplicateBalance.length : '0');
              
              // Общее количество проблем
              const total = result.missingInClients.length + result.missingInBalance.length + 
                            result.duplicateVisits.length + result.duplicatePayments.length + 
                            result.duplicateClients.length + result.duplicateBalance.length;
              setTotalIssues(total);
              
              // Если есть проблемы, показываем детали
              if (total > 0) {
                setTimeout(function() {
                  google.script.run.showIntegrityReport(result);
                }, 500);
              } else {
                // Если проблем нет, показываем сообщение и закрываем через 2 секунды
                setTimeout(function() {
                  google.script.run.showIntegrityReport(result);
                }, 500);
              }
            })
            .withFailureHandler(function(error) {
              // Обработка ошибок
              document.querySelectorAll('.progress-item .status').forEach(el => {
                el.textContent = 'Ошибка';
                el.className = 'status error';
              });
              document.getElementById('total-issues').textContent = 'Ошибка';
              alert('Ошибка при выполнении проверки: ' + error.message);
            })
            .runIntegrityCheckAsync();
          
          // Имитация выполнения для визуального эффекта
          setTimeout(() => updateProgress('check-1', 'Выполняется'), 100);
          setTimeout(() => updateProgress('check-2', 'Выполняется'), 300);
          setTimeout(() => updateProgress('check-3', 'Выполняется'), 500);
          setTimeout(() => updateProgress('check-4', 'Выполняется'), 700);
          setTimeout(() => updateProgress('check-5', 'Выполняется'), 900);
          setTimeout(() => updateProgress('check-6', 'Выполняется'), 1100);
        </script>
      </body>
    </html>
  `).setWidth(550).setHeight(400);
  
  ui.showModalDialog(html, 'Проверка целостности данных');
}

/**
 * Асинхронная версия проверки целостности (вызывается из HTML)
 * @returns {Object} Результаты проверки
 */
function runIntegrityCheckAsync() {
  const result = {
    missingInClients: [],
    missingInBalance: [],
    duplicateVisits: [],
    duplicatePayments: [],
    duplicateClients: [],
    duplicateBalance: []  
  };
  
  try {
    result.missingInClients = findChildrenInScheduleNotInClients();
  } catch (e) {
    Logger.log(`Ошибка проверки "Дети в Расписании": ${e.message}`);
    result.missingInClients = ['Ошибка: ' + e.message];
  }
  
  try {
    result.missingInBalance = findChildrenInClientsNotInBalance();
  } catch (e) {
    Logger.log(`Ошибка проверки "Дети в Клиенты не в Баланс": ${e.message}`);
    result.missingInBalance = ['Ошибка: ' + e.message];
  }
  
  try {
    result.duplicateVisits = findDuplicateRowsInSheet('Посещения', [3]);
  } catch (e) {
    Logger.log(`Ошибка проверки дублей в Посещения: ${e.message}`);
    result.duplicateVisits = [{ rows: 'Ошибка', content: e.message }];
  }
  
  try {
    result.duplicatePayments = findDuplicateRowsInSheet('Оплаты', [1]);
  } catch (e) {
    Logger.log(`Ошибка проверки дублей в Оплаты: ${e.message}`);
    result.duplicatePayments = [{ rows: 'Ошибка', content: e.message }];
  }
  
  try {
    result.duplicateClients = findDuplicateNamesInClients();
  } catch (e) {
    Logger.log(`Ошибка проверки дублей в Клиенты: ${e.message}`);
    result.duplicateClients = [{ rows: 'Ошибка', content: e.message }];
  }
  
  try {
    result.duplicateBalance = findDuplicateNamesInBalance();
  } catch (e) {
    Logger.log(`Ошибка проверки дублей в Баланс: ${e.message}`);
    result.duplicateBalance = [{ rows: 'Ошибка', content: e.message }];
  }
  
  return result;
}

/**
 * Находит детей в Расписании, которых нет в листе Клиенты
 * @returns {Array<string>} Список имен детей
 */
function findChildrenInScheduleNotInClients() {
  const scheduleSheet = SPREADSHEET.getSheetByName(CONSTANTS.SHEET_NAMES.SCHEDULE);
  if (!scheduleSheet) {
    throw new Error('Лист "Расписание" не найден');
  }
  
  const lastRow = scheduleSheet.getLastRow();
  const lastCol = scheduleSheet.getLastColumn();
  if (lastRow < 2 || lastCol < 4) {
    return [];
  }
  
  const allData = scheduleSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const childrenSet = getChildrenNameSet_();
  const missingChildren = new Set();
  
  // Ищем все "Дата" по всему листу
  for (let r = 0; r < allData.length; r++) {
    for (let c = 0; c < allData[r].length; c++) {
      if (String(allData[r][c]).trim() !== 'Дата') continue;
      
      const timeHeaderRow = findTimeHeaderRow_(allData, r, c);
      if (timeHeaderRow === -1) continue;
      
      const childCol = c + 2;
      if (childCol >= lastCol) continue;
      
      const startRow = timeHeaderRow + 1;
      const endRowExclusive = findNextDateRowInColumn_(allData, c, timeHeaderRow + 1);
      
      for (let rr = startRow; rr < endRowExclusive; rr++) {
        const childName = safeCellStr_(allData, rr, childCol);
        if (!childName) continue;
        if (/перерыв|пауза|окно|отдых/i.test(childName)) continue;
        
        // Проверяем, есть ли ребенок в базе Клиенты
        if (!childrenSet.has(childName)) {
          missingChildren.add(childName);
        }
      }
    }
  }
  
  return Array.from(missingChildren).sort();
}

/**
 * Находит детей в Клиенты, которых нет в Баланс
 * @returns {Array<string>} Список имен детей
 */
function findChildrenInClientsNotInBalance() {
  const clientsSheet = checkSheetExists(CONSTANTS.SHEET_NAMES.CLIENTS);
  const balanceSheet = checkSheetExists(CONSTANTS.SHEET_NAMES.BALANCE);
  
  // Получаем всех детей из Клиенты
  const clientsLastRow = clientsSheet.getLastRow();
  if (clientsLastRow < 2) return [];
  
  const clientsData = clientsSheet.getRange(2, 1, clientsLastRow - 1, 1).getValues();
  const clientsSet = new Set();
  clientsData.forEach(row => {
    const name = String(row[0] || '').trim();
    if (name) clientsSet.add(name);
  });
  
  // Получаем всех детей из Баланс
  const balanceLastRow = balanceSheet.getLastRow();
  if (balanceLastRow < 2) return Array.from(clientsSet).sort();
  
  const balanceData = balanceSheet.getRange(2, 1, balanceLastRow - 1, 1).getValues();
  const balanceSet = new Set();
  balanceData.forEach(row => {
    const name = String(row[0] || '').trim();
    if (name) balanceSet.add(name);
  });
  
  // Находим детей, которые есть в Клиенты, но нет в Баланс
  const missing = [];
  clientsSet.forEach(name => {
    if (!balanceSet.has(name)) {
      missing.push(name);
    }
  });
  
  return missing.sort();
}

/**
 * Находит дублирующиеся строки в указанном листе по ключевым столбцам
 * @param {string} sheetName - Имя листа
 * @param {Array<number>} keyColumns - Индексы столбцов (0-based) для сравнения
 * @returns {Array<{rows: string, content: string}>} Массив с информацией о дублях
 */
function findDuplicateRowsInSheet(sheetName, keyColumns) {
  const sheet = SPREADSHEET.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Лист "${sheetName}" не найден`);
  }
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  
  // Получаем ВСЕ данные
  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  
  // Создаем карту: ключ -> [номера строк, ...]
  const map = new Map();
  
  data.forEach((row, index) => {
    // Создаем ключ из всех столбцов для полного сравнения
    const fullRowKey = row.map(cell => String(cell || '').trim()).join('|||');
    
    if (!map.has(fullRowKey)) {
      map.set(fullRowKey, {
        rows: [],
        content: row.map(cell => String(cell || '').trim()).join(' | ')
      });
    }
    map.get(fullRowKey).rows.push(index + 2); // +2 потому что данные начинаются со строки 2
  });
  
  // Собираем дубли (где больше 1 строки)
  const duplicates = [];
  map.forEach((value, key) => {
    if (value.rows.length > 1) {
      duplicates.push({
        rows: value.rows.join(', '),
        content: value.content
      });
    }
  });
  
  return duplicates;
}

/**
 * Находит дубли по комбинации (Имя, Группа/Индива, Услуга) в листе Клиенты
 * @returns {Array<{rows: string, childName: string, groupType: string, service: string}>} 
 *          Массив с информацией о дублях
 */
function findDuplicateNamesInClients() {
  const clientsSheet = checkSheetExists(CONSTANTS.SHEET_NAMES.CLIENTS);
  const lastRow = clientsSheet.getLastRow();
  if (lastRow < 2) return [];
  
  // Получаем заголовки из ВТОРОЙ строки (строка 2)
  const headersRow = clientsSheet.getRange(2, 1, 1, clientsSheet.getLastColumn()).getValues()[0];
  
  // Нормализуем заголовки: убираем переносы строк и лишние пробелы
  const normalizedHeaders = headersRow.map(h => {
    if (!h) return '';
    return String(h).replace(/\n/g, ' ').replace(/\s+/g, ' ').trim();
  });
  
  // Ищем нужные столбцы по нормализованным названиям
  const nameColIdx = normalizedHeaders.findIndex(h => h === 'Имя');
  
  // Ищем "Группа/Индива" с учетом возможных переносов и пробелов
  let groupColIdx = normalizedHeaders.findIndex(h => h === 'Группа / Индива' || h === 'Группа/Индива');
  if (groupColIdx === -1) {
    groupColIdx = normalizedHeaders.findIndex(h => h.includes('Группа') && h.includes('Индива'));
  }
  if (groupColIdx === -1) {
    groupColIdx = normalizedHeaders.findIndex(h => h.includes('Групп'));
  }
  
  // Ищем "Услуга"
  let serviceColIdx = normalizedHeaders.findIndex(h => h === 'Услуга');
  if (serviceColIdx === -1) {
    serviceColIdx = normalizedHeaders.findIndex(h => h.includes('Услуг'));
  }
  
  // Проверяем, что все нужные столбцы найдены
  if (nameColIdx === -1) {
    throw new Error('Столбец "Имя" не найден в листе Клиенты');
  }
  if (groupColIdx === -1) {
    throw new Error('Столбец "Группа/Индива" не найден в листе Клиенты');
  }
  if (serviceColIdx === -1) {
    throw new Error('Столбец "Услуга" не найден в листе Клиенты');
  }
  
  // Получаем данные (со строки 3 до последней, потому что строка 2 - заголовки)
  const data = clientsSheet.getRange(3, 1, lastRow - 2, clientsSheet.getLastColumn()).getValues();
  
  // Карта: ключ (Имя|Группа/Индива|Услуга) -> [номера строк, ...]
  const map = new Map();
  
  data.forEach((row, index) => {
    const childName = String(row[nameColIdx] || '').trim();
    const groupType = String(row[groupColIdx] || '').trim();
    const service = String(row[serviceColIdx] || '').trim();
    
    // Пропускаем пустые строки
    if (!childName) return;
    
    // Создаем уникальный ключ из трех полей
    const key = `${childName}|||${groupType}|||${service}`;
    
    if (!map.has(key)) {
      map.set(key, {
        rows: [],
        childName: childName,
        groupType: groupType || '(не указано)',
        service: service || '(не указано)'
      });
    }
    map.get(key).rows.push(index + 3); // +3 потому что данные начинаются со строки 3
  });
  
  // Собираем дубли (где больше 1 строки)
  const duplicates = [];
  map.forEach((value, key) => {
    if (value.rows.length > 1) {
      duplicates.push({
        rows: value.rows.join(', '),
        childName: value.childName,
        groupType: value.groupType || '(не указано)',
        service: value.service || '(не указано)'
      });
    }
  });
  
  // Сортируем по имени ребенка
  duplicates.sort((a, b) => a.childName.localeCompare(b.childName));
  
  return duplicates;
}

/**
 * Находит дубли по имени в листе Баланс
 * @returns {Array<{rows: string, childName: string}>} 
 *          Массив с информацией о дублях
 */
function findDuplicateNamesInBalance() {
  const balanceSheet = checkSheetExists(CONSTANTS.SHEET_NAMES.BALANCE);
  const lastRow = balanceSheet.getLastRow();
  if (lastRow < 2) return [];
  
  // Получаем данные (со строки 2 до последней)
  // Столбец A - Имя ребенка
  const data = balanceSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  
  // Карта: имя -> [номера строк, ...]
  const map = new Map();
  
  data.forEach((row, index) => {
    const childName = String(row[0] || '').trim();
    
    // Пропускаем пустые строки
    if (!childName) return;
    
    if (!map.has(childName)) {
      map.set(childName, {
        rows: [],
        childName: childName
      });
    }
    map.get(childName).rows.push(index + 2); // +2 потому что данные начинаются со строки 2
  });
  
  // Собираем дубли (где больше 1 строки)
  const duplicates = [];
  map.forEach((value, key) => {
    if (value.rows.length > 1) {
      duplicates.push({
        rows: value.rows.join(', '),
        childName: value.childName
      });
    }
  });
  
  // Сортируем по имени ребенка
  duplicates.sort((a, b) => a.childName.localeCompare(b.childName));
  
  return duplicates;
}

/**
 * Показывает отчет о проверке целостности
 * @param {Object} result - Результаты проверки
 */
function showIntegrityReport(result) {
  const ui = SpreadsheetApp.getUi();
  
  // Проверяем, что result - это объект
  if (typeof result === 'string') {
    try {
      result = JSON.parse(result);
    } catch (e) {
      ui.alert('Ошибка', 'Не удалось обработать результаты проверки', ui.ButtonSet.OK);
      return;
    }
  }
  
  // Подсчитываем общее количество проблем
  const missingClientsCount = Array.isArray(result.missingInClients) ? result.missingInClients.length : 0;
  const missingBalanceCount = Array.isArray(result.missingInBalance) ? result.missingInBalance.length : 0;
  const dupVisitsCount = Array.isArray(result.duplicateVisits) ? result.duplicateVisits.length : 0;
  const dupPaymentsCount = Array.isArray(result.duplicatePayments) ? result.duplicatePayments.length : 0;
  const dupClientsCount = Array.isArray(result.duplicateClients) ? result.duplicateClients.length : 0;
  const dupBalanceCount = Array.isArray(result.duplicateBalance) ? result.duplicateBalance.length : 0; 

  const totalIssues = missingClientsCount + missingBalanceCount + 
                      dupVisitsCount + dupPaymentsCount + dupClientsCount + dupBalanceCount; 
  

  
  // Если проблем нет, показываем простое сообщение
  if (totalIssues === 0) {
    ui.alert(
      'Проверка целостности данных', 
      'Все данные в порядке.\n\n' +
      'Дети из расписания присутствуют в клиентах\n' +
      'Дети из клиентов присутствуют в балансе\n' +
      'Дубли в таблицах не обнаружены',
      ui.ButtonSet.OK
    );
    return;
  }
  
  // Формируем HTML-отчет
  let htmlContent = `
    <!DOCTYPE html>
    <html>
      <head>
        <style>
          body { 
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; 
            padding: 15px; 
            margin: 0; 
            background-color: #f8f9fa; 
            color: #3c4043;
          }
          .container {
            background-color: white;
            border-radius: 8px;
            padding: 20px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.1);
            max-width: 100%;
          }
          .summary {
            background: #f1f3f4;
            padding: 12px 16px;
            border-radius: 6px;
            margin-bottom: 20px;
          }
          .summary h3 {
            margin: 0;
            color: #202124;
            font-weight: 500;
          }
          .summary p {
            margin: 4px 0 0 0;
            font-size: 14px;
            color: #5f6368;
          }
          .issue-section {
            margin-bottom: 20px;
          }
          .issue-section h4 {
            margin: 8px 0;
            padding: 8px 12px;
            border-radius: 4px;
            font-weight: 500;
          }
          .issue-section h4.error {
            background-color: #fce8e6;
            color: #d93025;
          }
          .issue-section h4.ok {
            background-color: #e6f4ea;
            color: #1e8e3e;
          }
          .issue-list {
            max-height: 250px;
            overflow-y: auto;
            background: #f8f9fa;
            border-radius: 4px;
            padding: 8px 12px;
            font-family: "SF Mono", "Menlo", "Courier New", monospace;
            font-size: 12px;
            white-space: pre-wrap;
            word-break: break-all;
            border: 1px solid #e0e0e0;
          }
          .issue-item {
            padding: 2px 0;
            border-bottom: 1px solid #e8eaed;
          }
          .issue-item:last-child {
            border-bottom: none;
          }
          .duplicate-item {
            padding: 4px 0;
            border-bottom: 1px solid #e8eaed;
          }
          .duplicate-item:last-child {
            border-bottom: none;
          }
          .duplicate-item .rows {
            color: #1a73e8;
            font-weight: 600;
          }
          .duplicate-item .content {
            color: #5f6368;
          }
          .duplicate-item .details {
            color: #5f6368;
            font-size: 11px;
            margin-left: 8px;
          }
          .count-badge {
            display: inline-block;
            background: #5f6368;
            color: white;
            padding: 0px 8px;
            border-radius: 12px;
            font-size: 12px;
            margin-left: 8px;
          }
          .count-badge.error { background: #d93025; }
          .count-badge.ok { background: #1e8e3e; }
          .ok-text {
            color: #1e8e3e;
            font-size: 14px;
            padding-left: 12px;
          }
          .error-text {
            color: #d93025;
            font-size: 14px;
            padding-left: 12px;
          }
        </style>
      </head>
      <body>
        <div class="container">
          <div class="summary">
            <h3>Отчет о проверке целостности данных</h3>
            <p>
              Найдено проблем: <strong style="color: ${totalIssues > 0 ? '#d93025' : '#1e8e3e'};">${totalIssues}</strong>
              ${totalIssues > 0 ? ' (требуется исправление)' : ' (все в порядке)'}
            </p>
          </div>
          
          <!-- 1. Дети в Расписании, которых нет в Клиенты -->
          <div class="issue-section">
            <h4 class="${missingClientsCount > 0 ? 'error' : 'ok'}">
              Дети в Расписание, которых нет в Клиенты
              <span class="count-badge ${missingClientsCount > 0 ? 'error' : 'ok'}">${missingClientsCount}</span>
            </h4>
            ${missingClientsCount > 0 ? 
              `<div class="issue-list">${result.missingInClients.map(name => `<div class="issue-item">${name}</div>`).join('')}</div>` :
              `<div class="ok-text">Все дети из расписания присутствуют в клиентах</div>`
            }
          </div>
          
          <!-- 2. Дети в Клиенты, которых нет в Баланс -->
          <div class="issue-section">
            <h4 class="${missingBalanceCount > 0 ? 'error' : 'ok'}">
              Дети в Клиенты, которых нет в Баланс
              <span class="count-badge ${missingBalanceCount > 0 ? 'error' : 'ok'}">${missingBalanceCount}</span>
            </h4>
            ${missingBalanceCount > 0 ? 
              `<div class="issue-list">${result.missingInBalance.map(name => `<div class="issue-item">${name}</div>`).join('')}</div>` :
              `<div class="ok-text">Все дети из клиентов присутствуют в балансе</div>`
            }
          </div>
          
          <!-- 3. Дубли в Посещениях -->
          <div class="issue-section">
            <h4 class="${dupVisitsCount > 0 ? 'error' : 'ok'}">
              Дубли в Посещения
              <span class="count-badge ${dupVisitsCount > 0 ? 'error' : 'ok'}">${dupVisitsCount}</span>
            </h4>
            ${dupVisitsCount > 0 ? 
              `<div class="issue-list">${result.duplicateVisits.map(d => 
                `<div class="duplicate-item">
                  <span class="rows">[${d.rows}]</span>
                  <span class="content">${d.content}</span>
                </div>`
              ).join('')}</div>` :
              `<div class="ok-text">Дубли в Посещения не обнаружены</div>`
            }
          </div>
          
          <!-- 4. Дубли в Оплатах -->
          <div class="issue-section">
            <h4 class="${dupPaymentsCount > 0 ? 'error' : 'ok'}">
              Дубли в Оплаты
              <span class="count-badge ${dupPaymentsCount > 0 ? 'error' : 'ok'}">${dupPaymentsCount}</span>
            </h4>
            ${dupPaymentsCount > 0 ? 
              `<div class="issue-list">${result.duplicatePayments.map(d => 
                `<div class="duplicate-item">
                  <span class="rows">[${d.rows}]</span>
                  <span class="content">${d.content}</span>
                </div>`
              ).join('')}</div>` :
              `<div class="ok-text">Дубли в Оплаты не обнаружены</div>`
            }
          </div>

          <!-- 5. Дубли в Баланс -->
          <div class="issue-section">
            <h4 class="${dupBalanceCount > 0 ? 'error' : 'ok'}">
              Дубли в Баланс
              <span class="count-badge ${dupBalanceCount > 0 ? 'error' : 'ok'}">${dupBalanceCount}</span>
            </h4>
            ${dupBalanceCount > 0 ? 
              `<div class="issue-list">${result.duplicateBalance.map(d => 
                `<div class="duplicate-item">[${d.rows}] | ${d.childName}</div>`
              ).join('')}</div>` :
              `<div class="ok-text">Дубли в Баланс не обнаружены</div>`
            }
          </div>
          
          <!-- 6. Дубли в Клиенты -->
          <div class="issue-section">
            <h4 class="${dupClientsCount > 0 ? 'error' : 'ok'}">
              Дубли в Клиенты (по Имя + Группа/Индива + Услуга)
              <span class="count-badge ${dupClientsCount > 0 ? 'error' : 'ok'}">${dupClientsCount}</span>
            </h4>
            ${dupClientsCount > 0 ? 
              `<div class="issue-list">${result.duplicateClients.map(d => 
                `<div class="duplicate-item">
                  [${d.rows}] | ${d.childName} | ${d.groupType} | ${d.service}
                </div>`
              ).join('')}</div>` :
              `<div class="ok-text">Дубли в Клиенты не обнаружены</div>`
            }
          </div>
        </div>
      </body>
    </html>
  `;
  
  const html = HtmlService.createHtmlOutput(htmlContent).setWidth(800).setHeight(700);
  ui.showModalDialog(html, 'Отчет о проверке целостности');
}

/**
 * Отправляет сообщение пользователю в max.ru по user_id напрямую
 * (без поиска по имени — в отличие от sendMessageToMAX)
 * 
 * @param {string|number} userId - ID пользователя в Max
 * @param {string} message - Текст сообщения (до 4000 символов)
 * @returns {Object} Ответ от API
 */
function sendMessageToMAX_byId(userId, message) {
  if (!userId) {
    throw new Error('Не указан userId');
  }
  
  if (!message || typeof message !== 'string') {
    throw new Error('Сообщение не может быть пустым');
  }
  
  if (message.length > 4000) {
    throw new Error('Сообщение превышает лимит в 4000 символов');
  }
  
  // Токен — тот же, что и в sendMessageToMAX
  
  // Очищаем userId от возможных пробелов и невидимых символов
  const cleanUserId = String(userId).replace(/\D/g, '');
  
  if (!cleanUserId) {
    throw new Error('userId не содержит цифр');
  }
  
  // URL — точно как в sendMessageToMAX
  const url = 'https://platform-api.max.ru/messages?user_id=' + encodeURIComponent(cleanUserId);
  
  // Payload — точно как в sendMessageToMAX
  const payload = {
    text: message,
    format: 'html'
  };
  
  // Options — точно как в sendMessageToMAX
  const options = {
    method: 'post',
    headers: {
      'Authorization': ACCESS_MAX_TOKEN,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };
  
  try {
    const response = UrlFetchApp.fetch(url, options);
    const statusCode = response.getResponseCode();
    const responseText = response.getContentText();
    const result = JSON.parse(responseText);
    
    if (statusCode !== 200 && statusCode !== 201) {
      Logger.log('API вернул код ' + statusCode + ': ' + responseText);
      throw new Error('Ошибка API: ' + statusCode + ' - ' + (result.error || result.message || responseText));
    }
    
    Logger.log('Сообщение отправлено пользователю ' + cleanUserId);
    return result;
    
  } catch (error) {
    Logger.log('Ошибка при отправке: ' + error.toString());
    throw new Error('Не удалось отправить сообщение для userId ' + cleanUserId + ': ' + error.message);
  }
}

function testSendToMax() {
  // Попробуем отправить через РАБОЧУЮ функцию
  try {
    var result = sendMessageToMAX_byId('294283501', 'Тест из библиотеки');
    Logger.log('Успех: ' + JSON.stringify(result));
  } catch (e) {
    Logger.log('Ошибка: ' + e.message);
  }
}

/**
 * НОВАЯ ОПЦИЯ МЕНЮ: "Архивирование и проводка за неделю"
 *
 * Шаги:
 *  1. Проверяет/создаёт архив текущего листа "Расписание" (копия с именем по диапазону дат).
 *  2. Проверяет, что неделя в текущем "Расписание" — ПРЕДЫДУЩАЯ по отношению
 *     к неделе из внешнего файла SCHEDULE_FILE_ID. Если нет — прерывает.
 *     Если да — копирует расписание из внешнего файла в текущий лист "Расписание".
 *  3. Ставит фокус на C4 и запускает processAllDaysInSchedule()
 *     (проводка посещений за неделю + итоговое окно).
 *
 * Все диалоги — только через getUI() (запуск из меню, не из триггера).
 */
function archiveAndProcessWeek() {
  const ui = getUI();
  const ss = SPREADSHEET;

  // ---------- ШАГ 1. Архив текущего расписания ----------
  try {
    const archiveName = getScheduleArchiveName_(ss);
    if (!ss.getSheetByName(archiveName)) {
      copyScheduleSheetWithDateRange();
      Logger.log(`Создан архив: ${archiveName}`);
    } else {
      Logger.log(`Архив уже существует: ${archiveName}`);
    }
  } catch (e) {
    ui.alert('Ошибка архивирования', 
      `Не удалось создать архив расписания:\n${e.message}`, 
      ui.ButtonSet.OK);
    return;
  }

  // ---------- ШАГ 2. Проверка "предыдущая неделя" и копирование ----------
  let checkResult;
  try {
    checkResult = isCurrentSchedulePreviousWeekOfSource_(ss);
  } catch (e) {
    ui.alert('Ошибка проверки недели', 
      `Не удалось сравнить недели:\n${e.message}`, 
      ui.ButtonSet.OK);
    return;
  }

  if (!checkResult.ok) {
    ui.alert('Проводка отменена', checkResult.message, ui.ButtonSet.OK);
    return;
  }

  // Копируем расписание из внешнего файла в текущий
  try {
    copySourceScheduleToCurrent_(ss);
  } catch (e) {
    ui.alert('Ошибка копирования расписания', 
      `Не удалось скопировать расписание из внешнего файла:\n${e.message}`, 
      ui.ButtonSet.OK);
    return;
  }

  // ---------- ШАГ 3. Фокус на C4 + проводка за неделю ----------
  const scheduleSheet = ss.getSheetByName(CONSTANTS.SHEET_NAMES.SCHEDULE);
  if (!scheduleSheet) {
    ui.alert('Ошибка', 'Лист "Расписание" не найден.', ui.ButtonSet.OK);
    return;
  }
  ss.setActiveSheet(scheduleSheet);
  scheduleSheet.setActiveRange(scheduleSheet.getRange('C4'));

  // processAllDaysInSchedule() сам показывает итоговое окно с результатами
  processAllDaysInSchedule();
}


/**
 * Возвращает имя архивного листа для текущего "Расписание"
 * в формате "dd.MM.yy-dd.MM.yy" (как в copyScheduleSheetWithDateRange).
 */
function getScheduleArchiveName_(ss) {
  const sheet = ss.getSheetByName(CONSTANTS.SHEET_NAMES.SCHEDULE);
  if (!sheet) throw new Error("Лист 'Расписание' не найден.");

  const maxRows = 30;
  const maxCols = 12;
  const data = sheet.getRange(1, 1, maxRows, maxCols).getValues();

  const dates = [];
  for (let row = 0; row < data.length; row++) {
    for (let col = 0; col < data[row].length - 1; col++) {
      const cellValue = data[row][col];
      if (typeof cellValue === 'string' && cellValue.trim() === 'Дата') {
        const dateCell = data[row][col + 1];
        if (dateCell instanceof Date && !isNaN(dateCell.getTime())) {
          dates.push(dateCell);
        }
      }
    }
  }
  if (dates.length === 0) {
    throw new Error("Не найдены даты рядом с ячейками, содержащими 'Дата'.");
  }

  const minDate = new Date(Math.min(...dates));
  const maxDate = new Date(Math.max(...dates));
  const formatDate = (d) => formatDateSafe_(d, 'dd.MM.yy');
  return `${formatDate(minDate)}-${formatDate(maxDate)}`;
}

/**
 * Возвращает {minDate, maxDate} (обе — Date, нормализованные на начало дня)
 * для диапазона дат листа "Расписание" в переданной таблице.
 */
function getScheduleWeekRange_(ss = SPREADSHEET, sheetName) {
  const sheet = ss.getSheetByName(sheetName || CONSTANTS.SHEET_NAMES.SCHEDULE);
  if (!sheet) throw new Error(`Лист '${sheetName || CONSTANTS.SHEET_NAMES.SCHEDULE}' не найден.`);

  const maxRows = Math.min(sheet.getLastRow(), 80);
  const maxCols = Math.min(sheet.getLastColumn(), 20);
  if (maxRows < 1 || maxCols < 2) throw new Error('Лист расписания пуст.');

  const data = sheet.getRange(1, 1, maxRows, maxCols).getValues();
  const dates = [];
  for (let row = 0; row < data.length; row++) {
    for (let col = 0; col < data[row].length - 1; col++) {
      const cellValue = data[row][col];
      if (typeof cellValue === 'string' && cellValue.trim() === 'Дата') {
        const d = toDateAny_(data[row][col + 1]);
        if (d) dates.push(d);
      }
    }
  }
  if (dates.length === 0) {
    throw new Error(`В листе '${sheetName || CONSTANTS.SHEET_NAMES.SCHEDULE}' не найдены даты рядом с 'Дата'.`);
  }

  const minDate = new Date(Math.min(...dates));
  const maxDate = new Date(Math.max(...dates));

  // ВАЖНО: start — начало дня min, end — КОНЕЦ дня max (23:59:59.999),
  // иначе scanSheetForWeek_ отбросит занятия последнего дня недели.
  const start = new Date(minDate.getFullYear(), minDate.getMonth(), minDate.getDate(), 0, 0, 0, 0);
  const end   = new Date(maxDate.getFullYear(), maxDate.getMonth(), maxDate.getDate(), 23, 59, 59, 999);

  return { start, end, datesFound: dates.length };
}

/**
 * Проверяет, что неделя текущего "Расписание" — ПРЕДЫДУЩАЯ
 * по отношению к неделе из внешнего файла SCHEDULE_FILE_ID.
 *
 * Логика:
 *  - Берём диапазон [min, max] текущей недели.
 *  - Берём диапазон [minS, maxS] внешней недели.
 *  - "Предыдущая" значит: max текущей < min внешней, и разница между
 *    min внешней и max текущей не превышает 7 дней (т.е. это соседние недели).
 *
 * @returns {{ok: boolean, message: string}}
 */
function isCurrentSchedulePreviousWeekOfSource_(ss) {
  const cur = getScheduleWeekRange_(ss, CONSTANTS.SHEET_NAMES.SCHEDULE);
  const sourceSS = SpreadsheetApp.openById(SCHEDULE_FILE_ID);
  const src = getScheduleWeekRange_(sourceSS, CONSTANTS.SHEET_NAMES.SCHEDULE);

  const fmt = (d) => formatDateSafe_(d, 'dd.MM.yy');
  const curStr = `${fmt(cur.start)}–${fmt(cur.end)}`;
  const srcStr = `${fmt(src.start)}–${fmt(src.end)}`;

  const dayMs = 24 * 60 * 60 * 1000;
  const diffDays = Math.round((src.start.getTime() - cur.end.getTime()) / dayMs);

  // Условие "предыдущая неделя":
  //  - текущая заканчивается раньше, чем начинается внешняя
  //  - разрыв между ними — от 1 до 7 дней (соседние недели)
  if (diffDays >= 1 && diffDays <= 7) {
    return {
      ok: true,
      message: `Текущая неделя ${curStr} является предыдущей по отношению к ${srcStr}.`
    };
  }

  let reason;
  if (diffDays < 1) {
    reason = `Текущая неделя ${curStr} НЕ является предыдущей: она пересекается с внешней неделей ${srcStr} или идёт после неё.`;
  } else {
    reason = `Текущая неделя ${curStr} НЕ является непосредственно предыдущей: разрыв с внешней неделей ${srcStr} составляет ${diffDays} дн.`;
  }

  return { ok: false, message: reason };
}

/**
 * Копирует содержимое листа "Расписание" из внешнего файла SCHEDULE_FILE_ID
 * в лист "Расписание" текущей таблицы.
 *
 * Копируются значения и форматирование. Формулы не переносятся как формулы —
 * копируются вычисленные значения (чтобы не тянуть внешние ссылки).
 */
function copySourceScheduleToCurrent_(ss) {
  const sourceSS = SpreadsheetApp.openById(SCHEDULE_FILE_ID);
  const sourceSheet = sourceSS.getSheetByName(CONSTANTS.SHEET_NAMES.SCHEDULE);
  if (!sourceSheet) {
    throw new Error(`Во внешнем файле не найден лист '${CONSTANTS.SHEET_NAMES.SCHEDULE}'.`);
  }

  const targetSheet = ss.getSheetByName(CONSTANTS.SHEET_NAMES.SCHEDULE);
  if (!targetSheet) {
    throw new Error(`В текущей таблице не найден лист '${CONSTANTS.SHEET_NAMES.SCHEDULE}'.`);
  }

  const srcLastRow = sourceSheet.getLastRow();
  const srcLastCol = sourceSheet.getLastColumn();
  if (srcLastRow < 1 || srcLastCol < 1) {
    throw new Error('Внешний лист "Расписание" пуст.');
  }

  // Очищаем текущий лист (по его фактическому размеру, но не меньше нужного)
  const tgtLastRow = Math.max(targetSheet.getLastRow(), srcLastRow);
  const tgtLastCol = Math.max(targetSheet.getLastColumn(), srcLastCol);
  targetSheet.getRange(1, 1, tgtLastRow, tgtLastCol).clear({ contentsOnly: false });

  // Копируем значения
  const srcValues = sourceSheet.getRange(1, 1, srcLastRow, srcLastCol).getValues();
  targetSheet.getRange(1, 1, srcLastRow, srcLastCol).setValues(srcValues);

  // Копируем форматирование (числовые форматы, заливку и т.п.)
  try {
    const srcRange = sourceSheet.getRange(1, 1, srcLastRow, srcLastCol);
    const tgtRange = targetSheet.getRange(1, 1, srcLastRow, srcLastCol);
    srcRange.copyTo(tgtRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  } catch (e) {
    Logger.log(`Не удалось скопировать форматирование: ${e.message}`);
  }

  // Сбрасываем кэши, зависящие от содержимого "Расписание"
  // (кэши клиентов/сотрудников от этого не зависят, но на всякий случай — детей сбрасываем,
  //  если в расписании могли появиться новые имена)
  __CHILDREN_CACHE__.set = null;
  __CHILDREN_CACHE__.lastRow = 0;

  Logger.log('Расписание успешно скопировано из внешнего файла.');
}

// =================================== СТАТИСТИКА НЕДЕЛИ ===================================

/**
 * Статистика за прошлую неделю (Пн—Вс).
 * Формат вывода — как у «Архивирование и проводка за неделю»: простой текстовый alert.
 */
function calculateWeeklyStats() {
  try {
    // Период из «Расписания» (используем существующую getScheduleWeekRange_)
    let week, periodSource = 'по листу «Расписание»';
    try {
      week = getScheduleWeekRange_();  // ss по умолчанию = SPREADSHEET
    } catch (e) {
      // getScheduleWeekRange_ бросает, если дат нет — это нормальный fallback
      week = getCurrentWeekRange_();
      periodSource = 'по календарю (текущая неделя, fallback)';
    }

    const startStr = formatDateSafe_(week.start, 'dd.MM.yy');
    const endStr   = formatDateSafe_(week.end,   'dd.MM.yy');

    Logger.log(`Статистика недели: ${startStr} — ${endStr} (${periodSource})`);

    // ===== Посещения =====
    const visits = { total: 0, paid: 0, free: 0, amount: 0, salary: 0, errors: [], freeItems: [] };
    try {
      const sh = SPREADSHEET.getSheetByName(CONSTANTS.SHEET_NAMES.ATTENDANCE);
      if (sh) {
        const r = scanSheetForWeek_(sh, week.start, week.end, 'visit');
        visits.total  = r.total;
        visits.paid   = r.paid;
        visits.free   = r.free;
        visits.amount = r.amount;
        visits.salary = r.salary;
        visits.freeItems = r.freeItems;
      } else {
        visits.errors.push('лист «Посещения» не найден');
      }
    } catch (e) {
      visits.errors.push('Посещения: ' + e.message);
    }

    // ===== Оплаты =====
    const payments = { total: 0, amount: 0, errors: [] };
    try {
      const sh = SPREADSHEET.getSheetByName(CONSTANTS.SHEET_NAMES.PAYMENTS);
      if (sh) {
        const r = scanSheetForWeek_(sh, week.start, week.end, 'payment');
        payments.total  = r.total;
        payments.amount = r.amount;
      } else {
        payments.errors.push('лист «Оплаты» не найден');
      }
    } catch (e) {
      payments.errors.push('Оплаты: ' + e.message);
    }

    // ===== Формируем сообщение =====
    const lines = [];
    lines.push('Готово.');
    lines.push(`Период: ${startStr} — ${endStr}`);
    lines.push(`Источник периода: ${periodSource}`);
    if (week.datesFound) lines.push(`Дат в «Расписании»: ${week.datesFound}`);
    lines.push('');

    lines.push('По листу «Посещения»:');
    lines.push(`  Всего визитов: ${visits.total}`);
    lines.push(`  Занятий со стоимостью > 0: ${visits.paid}`);
    lines.push(`  Без стоимости (0 руб.): ${visits.free}`);
    lines.push(`  Стоимость оказанных услуг: ${fmtMoney_(visits.amount)}`);
    lines.push(`  ЗП сотрудникам: ${fmtMoney_(visits.salary)}`);
    lines.push(`  Выручка (услуги − ЗП): ${fmtMoney_(visits.amount - visits.salary)}`);

    if (visits.freeItems.length) {
      lines.push('');
      lines.push(`ВНИМАНИЕ: добавлено с 0 руб. (не найдена стоимость): ${visits.freeItems.length}`);
      visits.freeItems.slice(0, 20).forEach(x => {
        lines.push(`- ${x.date}: ${x.child} (${x.service || 'услуга не указана'})`);
      });
      if (visits.freeItems.length > 20) {
        lines.push(`... и ещё ${visits.freeItems.length - 20}`);
      }
    }

    if (visits.errors.length) {
      lines.push('');
      lines.push('Ошибки чтения «Посещений»:');
      visits.errors.forEach(e => lines.push('- ' + e));
    }

    lines.push('');
    lines.push('По листу «Оплаты»:');
    lines.push(`  Поступлений: ${payments.total}`);
    lines.push(`  Сумма оплат: ${fmtMoney_(payments.amount)}`);

    if (payments.errors.length) {
      lines.push('');
      lines.push('Ошибки чтения «Оплат»:');
      payments.errors.forEach(e => lines.push('- ' + e));
    }

    const balance = payments.amount - visits.amount;
    const balanceStr = (balance >= 0 ? '+' : '') + fmtMoney_(balance);
    lines.push('');
    lines.push('─────');
    lines.push(`Баланс (оплаты − услуги): ${balanceStr}`);

    getUI().alert('Статистика недели', lines.join('\n'), getUI().ButtonSet.OK);
  } catch (err) {
    Logger.log(`calculateWeeklyStats error: ${err}\n${err.stack || ''}`);
    getUI().alert('Не удалось посчитать статистику',
      'Произошла ошибка:\n\n' + (err && err.message ? err.message : String(err)),
      getUI().ButtonSet.OK);
  }
}

/**
 * Диапазон недели (Пн—Вс).
 * weeksAgo = 1 → прошлая неделя, 0 → текущая.
 */
function getLastWeekRange_(weeksAgo) {
  if (typeof weeksAgo !== 'number') weeksAgo = 1;
  const now = new Date();
  const dow = (now.getDay() + 6) % 7; // 0=Пн ... 6=Вс
  const mondayThis = new Date(now.getFullYear(), now.getMonth(), now.getDate() - dow, 0, 0, 0, 0);
  const monday = new Date(mondayThis.getTime() - weeksAgo * 7 * 86400 * 1000);
  const sunday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 6, 23, 59, 59, 999);
  return { start: monday, end: sunday };
}

/**
 * Читает лист и считает данные за неделю.
 * kind: 'visit' — из «Посещений», 'payment' — из «Оплат».
 */
function scanSheetForWeek_(sh, start, end, kind) {
  const lastRow = sh.getLastRow();
  if (lastRow < 2) {
    return { total: 0, paid: 0, free: 0, amount: 0, salary: 0, freeItems: [] };
  }
  const lastCol = sh.getLastColumn();
  const hdrRow = findHeaderRowStats_(sh, lastCol);
  const hdr = sh.getRange(hdrRow, 1, 1, lastCol).getValues()[0]
    .map(h => String(h || '').toLowerCase().trim());

  const idxDate  = hdr.findIndex(h => h.indexOf('дата') !== -1);
  const idxChild = hdr.findIndex(h => h === 'ребенок' || h === 'ребёнок' || h === 'имя' || h.indexOf('ребенок') !== -1);
  const idxAmt   = hdr.findIndex(h => h.indexOf('сумм') !== -1 || h.indexOf('стоимост') !== -1);
  const idxSvc   = hdr.findIndex(h => h.indexOf('услуг') !== -1);
  const idxSalary   = hdr.findIndex(h => h.indexOf('начислено') !== -1);
  const idxChildren = hdr.findIndex(h => h.indexOf('детей') !== -1 || h.indexOf('групп') !== -1);

  const dataStart = hdrRow + 1;
  if (lastRow < dataStart) {
    return { total: 0, paid: 0, free: 0, amount: 0, salary: 0, freeItems: [] };
  }
  const data = sh.getRange(dataStart, 1, lastRow - dataStart + 1, lastCol).getValues();

  let total = 0, paid = 0, free = 0, amount = 0, salary = 0;
  const freeItems = [];
  const sMs = start.getTime();
  const eMs = end.getTime();

  for (const row of data) {
    const dt = parseAnyDateStats_(row[idxDate]);
    if (!dt) continue;
    const t = dt.getTime();
    if (t < sMs || t > eMs) continue;

    const sum = (idxAmt >= 0)
      ? (Number(String(row[idxAmt]).replace(/[^0-9.,\-]/g, '').replace(',', '.')) || 0)
      : 0;

    if (kind === 'payment') {
      total++;
      amount += sum;
    } else {
      total++;
      if (sum > 0) {
        paid++;
        amount += sum;
      } else {
        free++;
        freeItems.push({
          date: formatDateSafe_(dt, 'dd.MM.yy'),
          child: String(row[idxChild] || '').trim() || '—',
          service: idxSvc >= 0 ? String(row[idxSvc] || '').trim() : ''
        });
      }

      // ЗП: сумма по столбцу «Начислено», умноженная на число детей в группе
      if (idxSalary >= 0) {
        const sal = Number(String(row[idxSalary]).replace(/[^0-9.,\-]/g, '').replace(',', '.')) || 0;
        const children = idxChildren >= 0
          ? (Number(String(row[idxChildren]).replace(/[^0-9]/g, '')) || 1)
          : 1;
        if (sal > 0) salary += sal * children;
      }
    }
  }

  return { total, paid, free, amount, salary, freeItems };
}

function findHeaderRowStats_(sh, lastCol) {
  const last = sh.getLastRow();
  const scan = Math.min(5, last);
  if (scan < 1) return 1;
  const vals = sh.getRange(1, 1, scan, lastCol).getValues();
  for (let r = 0; r < vals.length; r++) {
    const row = vals[r].map(v => String(v || '').toLowerCase().trim());
    if (row.some(h => h.indexOf('дата') !== -1) &&
        row.some(h => h.indexOf('сумм') !== -1 || h.indexOf('стоимост') !== -1)) {
      return r + 1;
    }
  }
  return 1;
}

function parseAnyDateStats_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  if (typeof v === 'number' && v > 20000 && v < 80000) {
    return new Date(Math.round((v - 25569) * 86400 * 1000));
  }
  const s = String(v ?? '').trim();
  const m = s.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{2,4})/);
  if (!m) return null;
  let y = Number(m[3]); if (y < 100) y += 2000;
  const d = new Date(y, Number(m[2]) - 1, Number(m[1]));
  return isNaN(d.getTime()) ? null : d;
}

function fmtMoney_(n) {
  const v = Math.round(Number(n) || 0);
  return v.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
}

function getCurrentWeekRange_() {
  const now = new Date();
  const dow = now.getDay(); // 0=Вс
  const daysToMon = (dow === 0) ? 6 : dow - 1;
  const mon = new Date(now);
  mon.setDate(now.getDate() - daysToMon);
  mon.setHours(0,0,0,0);
  const sun = new Date(mon);
  sun.setDate(mon.getDate() + 6);
  sun.setHours(23,59,59,999);
  return { start: mon, end: sun, datesFound: 0 };
}
