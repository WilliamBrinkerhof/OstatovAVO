/**
 * Google Apps Script для Telegram WebApp: Учёт остатков оборудования АВО (Версия 3.1)
 * Таблица: https://docs.google.com/spreadsheets/d/1auQ-xq-EOxEJ8kHnZYlWyxPnhHczS2JOG8LCj-DrWWY/edit
 */

// Администратор системы
const ADMIN_ID = 7538863876;

// Запрещенные/служебные листы, в которые скрипт НИКОГДА не лезет
const PROTECTED_SHEETS = [
  "_настройки", 
  "шаблон", 
  "учёт остатков оборудования", 
  "учет остатков оборудования"
];

// Пользователи по умолчанию
const DEFAULT_USERS = [
  { id: 7538863876, name: "Alex", role: "admin", group: "admin", colName: "*" },
  { id: 1981235818, name: "Саша", role: "installer", group: "installers", colName: "Саша" },
  { id: 492584057,  name: "Вадим", role: "installer", group: "installers", colName: "Вадим" },
  { id: 430435477,  name: "Максим", role: "warehouse", group: "warehouse", colName: "Склад" },
  { id: 849329965,  name: "Саша", role: "warehouse", group: "warehouse", colName: "Склад" }
];

// Точный маппинг строк таблицы
const ROW_MAPPING = {
  "main": {
    "Флит телематик ст+ 24в Зеленый": 4,
    // Строка 5: Заголовок "Комплекты" (не заполняется)
    "Аво (Пальмита)": 6,
    "Флит телематик 12в Синий": 7,
    "Фарос Коричневый": 8,
    "Фарос pules М  Белый": 9,
    "Маяк без магнита": 10,
    "Маяк с магнитом": 11,
    "Маяк Мини": 12,
    "Маяк Мини с Магнитом": 13,
    "Маяк Мини plus без магнита": 14,
    "Маяк Мини plus с  магнита": 15,
    "Флит ст 24в без маяка": 16
  },
  "defect": {
    "Флит телематик 12в Синий": 18,
    "Флит телематик ст+ 24в Зеленый": 19,
    "Фарос": 20,
    "Маяк": 21,
    "Маяк магнит": 22,
    "МТ-5": 23
  },
  "dismantle": {
    "Флит телематик 12в Синий": 25,
    "Флит телематик ст+ 24в Зеленый": 26,
    "Фарос": 27,
    "Маяк": 28,
    "Демонтаж 12в (МТ-5)": 29,
    "Аво (Пальмира) комплект+маяк": 30,
    "Аво (Пальмира) Уровень": 31
  }
};

/**
 * GET-запросы
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    return handleDispatcher(e.parameter);
  }
  return ContentService.createTextOutput("OK: WebApp Google Apps Script работает корректно!")
    .setMimeType(ContentService.MimeType.TEXT);
}

/**
 * POST-запросы
 */
function doPost(e) {
  if (!e || !e.postData || !e.postData.contents) {
    return jsonOut({ status: "error", message: "Пустой запрос" });
  }
  const payload = JSON.parse(e.postData.contents);
  return handleDispatcher(payload);
}

/**
 * Единый диспетчер запросов
 */
function handleDispatcher(payload) {
  try {
    const action = payload.action || "get_init";
    const userId = Number(payload.userId);

    const user = getUserByTelegramId(userId);
    if (!user) {
      return jsonOut({ 
        status: "forbidden", 
        message: "Доступ ограничен. Обратитесь к администратору @BigMamGlobal" 
      });
    }

    // 1. Инициализация при открытии приложения
    if (action === "get_init") {
      const visibleMonths = getMonthSheets(false); // только не скрытые
      const allMonths = (user.role === "admin") ? getMonthSheets(true) : [];
      const hiddenMonths = getHiddenMonthsList();
      const currentMonth = findCurrentMonthSheet(visibleMonths);
      
      const availableCols = getAvailableWorkers(currentMonth);
      const workerCol = (user.role === "admin" && payload.requestedCol) 
        ? payload.requestedCol 
        : (user.role === "admin" ? availableCols[0] : user.colName);

      const data = currentMonth ? readSheetData(currentMonth, workerCol) : {};
      const settings = (user.role === "admin") ? getAdminSettings() : null;

      return jsonOut({
        status: "success",
        user: {
          id: user.id,
          name: user.name,
          role: user.role,
          colName: user.colName
        },
        months: visibleMonths,
        allMonths: allMonths,
        hiddenMonths: hiddenMonths,
        currentMonth: currentMonth,
        availableCols: availableCols,
        selectedWorker: workerCol,
        data: data,
        settings: settings
      });
    }

    // 2. Чтение данных при смене месяца или сотрудника
    if (action === "get_month_data") {
      const month = payload.month;
      const workerCol = (user.role === "admin" && payload.requestedCol) ? payload.requestedCol : user.colName;
      const data = readSheetData(month, workerCol);
      return jsonOut({ status: "success", data: data });
    }

    // 3. Сохранение остатков
    if (action === "save_data") {
      const month = payload.month;
      const workerCol = (user.role === "admin" && payload.requestedCol) ? payload.requestedCol : user.colName;
      
      if (user.role !== "admin" && workerCol !== user.colName) {
        return jsonOut({ status: "error", message: "У вас нет прав на редактирование этой колонки" });
      }

      let items = payload.items || [];
      if (typeof items === "string") {
        try { items = JSON.parse(items); } catch(e) {}
      }

      const updatedCount = writeSheetData(month, workerCol, items);

      return jsonOut({
        status: "success",
        message: `Успешно сохранено ${updatedCount} позиций для ${workerCol} (${month})`
      });
    }

    // 4. Админка: Создание нового месяца
    if (action === "create_month") {
      if (user.role !== "admin") return jsonOut({ status: "forbidden" });
      const newMonthName = String(payload.monthName).trim();
      const result = createNewMonthSheet(newMonthName);
      return jsonOut(result);
    }

    // 5. Админка: Добавление нового пользователя
    if (action === "add_user") {
      if (user.role !== "admin") return jsonOut({ status: "forbidden" });
      const newId = Number(payload.newUserId);
      const newName = String(payload.newName).trim();
      const userType = String(payload.userType || "installer").trim();
      const result = saveNewUser(newId, newName, userType);
      return jsonOut(result);
    }

    // 6. Админка: Переключение видимости месяца (скрыть / показать в Telegram)
    if (action === "toggle_month_visibility") {
      if (user.role !== "admin") return jsonOut({ status: "forbidden" });
      const monthName = String(payload.monthName).trim();
      const hide = Boolean(payload.hide);
      const result = setMonthHidden(monthName, hide);
      return jsonOut(result);
    }

    // 7. Админка: Отправка книги на email (Excel + PDF)
    if (action === "send_email") {
      if (user.role !== "admin") return jsonOut({ status: "forbidden" });
      const email = String(payload.email || "").trim();
      const includePdf = Boolean(payload.includePdf);
      const result = sendSpreadsheetByEmail(email, includePdf);
      return jsonOut(result);
    }

    return jsonOut({ status: "error", message: "Неизвестное действие: " + action });

  } catch (err) {
    return jsonOut({ status: "error", message: err.toString() });
  }
}

/**
 * Проверка: является ли лист служебным/запрещенным
 */
function isProtectedSheet(sheetName) {
  if (!sheetName) return true;
  const lower = sheetName.toLowerCase().trim();
  if (lower.startsWith("_")) return true;
  return PROTECTED_SHEETS.some(p => lower.includes(p));
}

/**
 * Список скрытых месяцев из листа _Настройки
 */
function getHiddenMonthsList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("_Настройки");
  if (!sheet) return [];

  const data = sheet.getDataRange().getValues();
  const hidden = [];
  // Ищем колонку "Скрытые месяцы" (колонка F)
  for (let i = 1; i < data.length; i++) {
    if (data[i][5]) {
      hidden.push(String(data[i][5]).trim());
    }
  }
  return hidden;
}

/**
 * Переключение видимости месяца
 */
function setMonthHidden(monthName, hide) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("_Настройки");
  if (!sheet) sheet = initSettingsSheet(ss);

  const data = sheet.getDataRange().getValues();
  let foundRow = -1;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][5]).trim().toLowerCase() === monthName.toLowerCase()) {
      foundRow = i + 1;
      break;
    }
  }

  if (hide) {
    if (foundRow === -1) {
      // Находим первую свободную строку в колонке F
      let targetRow = 2;
      while (sheet.getRange(targetRow, 6).getValue() !== "") {
        targetRow++;
      }
      sheet.getRange(targetRow, 6).setValue(monthName);
    }
  } else {
    if (foundRow !== -1) {
      sheet.getRange(foundRow, 6).clearContent();
    }
  }

  return {
    status: "success",
    message: hide ? `Месяц «${monthName}» скрыт из Telegram` : `Месяц «${monthName}» теперь виден в Telegram`,
    months: getMonthSheets(false),
    hiddenMonths: getHiddenMonthsList()
  };
}

/**
 * Список доступных листов месяцев
 * @param {boolean} includeHidden - включать ли скрытые месяцы (для настроек админа)
 */
function getMonthSheets(includeHidden) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hidden = includeHidden ? [] : getHiddenMonthsList();

  return ss.getSheets()
    .map(s => s.getName())
    .filter(name => {
      if (isProtectedSheet(name)) return false;
      if (!includeHidden && hidden.includes(name)) return false;
      return true;
    });
}

/**
 * Автоматический выбор текущего месяца по сегодняшней дате
 */
function findCurrentMonthSheet(months) {
  if (!months || months.length === 0) return "";
  const now = new Date();
  const ruMonths = ["январ", "феврал", "март", "апрел", "ма", "июн", "июл", "август", "сентябр", "октябр", "ноябр", "декабр"];
  const curPrefix = ruMonths[now.getMonth()];
  
  const found = months.find(m => m.toLowerCase().includes(curPrefix));
  if (found) return found;

  return months[months.length - 1];
}

/**
 * Поиск колонки сотрудника в строке 3 выбранного листа
 */
function findColumnIndex(sheet, colName) {
  const row3 = sheet.getRange(3, 1, 1, Math.max(sheet.getLastColumn(), 10)).getValues()[0];
  for (let c = 0; c < row3.length; c++) {
    if (String(row3[c]).trim().toLowerCase() === colName.trim().toLowerCase()) {
      return c + 1;
    }
  }
  if (colName === "Вадим") return 4;
  if (colName === "Саша") return 5;
  if (colName === "Склад") return 6;
  return null;
}

/**
 * Список доступных сотрудников из строки 3 листа
 */
function getAvailableWorkers(sheetName) {
  const defaultList = ["Вадим", "Саша", "Склад"];
  if (!sheetName) return defaultList;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return defaultList;

  const row3 = sheet.getRange(3, 1, 1, Math.max(sheet.getLastColumn(), 10)).getValues()[0];
  const list = [];
  
  for (let c = 3; c < row3.length; c++) {
    const val = String(row3[c]).trim();
    if (val && !val.toLowerCase().includes("итог") && !val.toLowerCase().includes("кол") && !list.includes(val)) {
      list.push(val);
    }
  }

  return list.length > 0 ? list : defaultList;
}

/**
 * Чтение текущих остатков
 */
function readSheetData(sheetName, colName) {
  if (isProtectedSheet(sheetName)) return {};

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return {};

  const colIndex = findColumnIndex(sheet, colName);
  if (!colIndex) return {};

  const result = {};

  for (const section in ROW_MAPPING) {
    result[section] = {};
    for (const itemName in ROW_MAPPING[section]) {
      const rowIndex = ROW_MAPPING[section][itemName];
      const val = sheet.getRange(rowIndex, colIndex).getValue();
      if (val !== "" && !isNaN(val)) {
        result[section][itemName] = Number(val);
      }
    }
  }

  return result;
}

/**
 * Запись остатков в таблицу
 */
function writeSheetData(sheetName, colName, items) {
  if (isProtectedSheet(sheetName)) {
    throw new Error("Запись в данный служебный лист запрещена!");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error("Лист не найден: " + sheetName);

  const colIndex = findColumnIndex(sheet, colName);
  if (!colIndex) throw new Error("Колонка не найдена: " + colName);

  let updatedCount = 0;

  items.forEach(item => {
    const section = item.section;
    const name = item.name;
    const qty = item.qty;

    if (ROW_MAPPING[section] && ROW_MAPPING[section][name] !== undefined) {
      const rowIndex = ROW_MAPPING[section][name];
      const range = sheet.getRange(rowIndex, colIndex);

      if (qty === null || qty === "" || isNaN(qty)) {
        range.clearContent();
      } else {
        range.setValue(Number(qty));
        updatedCount++;
      }
    }
  });

  return updatedCount;
}

/**
 * Создание чистого листа для нового месяца
 */
function createNewMonthSheet(newMonthName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(newMonthName)) {
    return { status: "error", message: `Лист «${newMonthName}» уже существует!` };
  }

  // Копируем из последнего актуального месяца (НИКОГДА не из служебных!)
  const months = getMonthSheets(true);
  const validTemplate = months.length > 0 ? ss.getSheetByName(months[months.length - 1]) : null;

  if (!validTemplate) {
    return { status: "error", message: "Не найден базовый лист месяца для копирования!" };
  }

  const newSheet = validTemplate.copyTo(ss);
  newSheet.setName(newMonthName);

  // Очищаем ячейки остатков сотрудников (строки 4–31), сохраняя формулы и названия
  const maxCol = Math.max(newSheet.getLastColumn(), 6);
  newSheet.getRange(4, 4, 28, maxCol - 3).clearContent();

  ss.setActiveSheet(newSheet);

  return { 
    status: "success", 
    message: `Чистый лист «${newMonthName}» успешно создан!`,
    months: getMonthSheets(false)
  };
}

/**
 * Добавление нового пользователя
 */
function saveNewUser(id, name, userType) {
  if (!id || !name) {
    return { status: "error", message: "Укажите ID и имя сотрудника!" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("_Настройки");
  if (!sheet) {
    sheet = initSettingsSheet(ss);
  }

  const colName = (userType === "warehouse") ? "Склад" : name;
  const roleName = (userType === "warehouse") ? "warehouse" : "installer";

  if (userType !== "warehouse") {
    const months = getMonthSheets(true);
    months.forEach(m => {
      const mSheet = ss.getSheetByName(m);
      if (mSheet && !findColumnIndex(mSheet, colName)) {
        const lastCol = mSheet.getLastColumn();
        mSheet.insertColumnAfter(lastCol);
        mSheet.getRange(3, lastCol + 1).setValue(colName).setFontWeight("bold");
      }
    });
  }

  sheet.appendRow([id, name, roleName, colName]);
  return { 
    status: "success", 
    message: `Сотрудник ${name} добавлен! (${userType === "warehouse" ? "Группа Склад" : "Персональная колонка: " + colName})` 
  };
}

/**
 * Получение пользователя по Telegram ID
 */
function getUserByTelegramId(telegramId) {
  if (!telegramId) return null;
  
  if (telegramId === ADMIN_ID) {
    return { id: ADMIN_ID, name: "Alex", role: "admin", colName: "Вадим" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = ss.getSheetByName("_Настройки");
  
  if (settingsSheet) {
    const data = settingsSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (Number(data[i][0]) === telegramId) {
        return {
          id: Number(data[i][0]),
          name: data[i][1],
          role: data[i][2],
          colName: data[i][3]
        };
      }
    }
  }

  return DEFAULT_USERS.find(u => u.id === telegramId) || null;
}

/**
 * Инициализация листа _Настройки
 */
function initSettingsSheet(ss) {
  let sheet = ss.getSheetByName("_Настройки");
  if (!sheet) {
    sheet = ss.insertSheet("_Настройки");
  }
  
  sheet.getRange("A1:F1").setValues([["Telegram ID", "Имя", "Роль", "Колонка", "---", "Скрытые месяцы в Telegram"]]);
  
  DEFAULT_USERS.forEach((u, idx) => {
    sheet.getRange(idx + 2, 1, 1, 4).setValues([[u.id, u.name, u.role, u.colName]]);
  });

  sheet.getRange("A1:F1").setFontWeight("bold").setBackground("#f0f0f0");
  return sheet;
}

/**
 * Получение списка настроек
 */
function getAdminSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("_Настройки") || initSettingsSheet(ss);
  const data = sheet.getDataRange().getValues();
  const users = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      users.push({
        id: data[i][0],
        name: data[i][1],
        role: data[i][2],
        colName: data[i][3]
      });
    }
  }

  return { users: users };
}

/**
 * Отправка книги на email
 */
function sendSpreadsheetByEmail(recipientEmail, includePdf) {
  if (!recipientEmail || !recipientEmail.includes("@")) {
    return { status: "error", message: "Укажите корректный email!" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ssId = ss.getId();
  const ssName = ss.getName();

  const attachments = [];

  const xlsxUrl = `https://docs.google.com/spreadsheets/d/${ssId}/export?format=xlsx`;
  const params = {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  };
  const xlsxBlob = UrlFetchApp.fetch(xlsxUrl, params).getBlob().setName(`${ssName}.xlsx`);
  attachments.push(xlsxBlob);

  if (includePdf) {
    const pdfUrl = `https://docs.google.com/spreadsheets/d/${ssId}/export?format=pdf&size=A4&portrait=true&fitw=true`;
    const pdfBlob = UrlFetchApp.fetch(pdfUrl, params).getBlob().setName(`${ssName}.pdf`);
    attachments.push(pdfBlob);
  }

  GmailApp.sendEmail(
    recipientEmail,
    `Отчёт по остаткам АВО: ${ssName}`,
    `Здравствуйте!\n\nВо вложении отчёт по остаткам оборудования на ${new Date().toLocaleDateString("ru-RU")}.\nПрикреплены форматы: Excel (.xlsx)${includePdf ? ' и PDF' : ''}.\n\nС уважением,\nСистема учёта остатков АВО.`,
    {
      attachments: attachments
    }
  );

  return { 
    status: "success", 
    message: `Отчёт успешно отправлен на ${recipientEmail} (${attachments.length} файла во вложении)` 
  };
}

function jsonOut(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
