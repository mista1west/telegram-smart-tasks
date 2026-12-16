const HABITS_SHEET = 'Habits';
const CHECKS_SHEET = 'Checks';

function setupProject() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  PropertiesService
    .getScriptProperties()
    .setProperty('SPREADSHEET_ID', ss.getId());

  let habits = ss.getSheetByName(HABITS_SHEET);

  if (!habits) {
    habits = ss.insertSheet(HABITS_SHEET);
    habits.appendRow([
      'id',
      'name',
      'active',
      'created_at'
    ]);
  }

  let checks = ss.getSheetByName(CHECKS_SHEET);

  if (!checks) {
    checks = ss.insertSheet(CHECKS_SHEET);
    checks.appendRow([
      'habit_id',
      'date',
      'done'
    ]);
  }

  return 'Готово';
}

function getDB_() {
  const id = PropertiesService
    .getScriptProperties()
    .getProperty('SPREADSHEET_ID');

  return SpreadsheetApp.openById(id);
}

function today_() {
  const db = getDB_();

  return Utilities.formatDate(
    new Date(),
    db.getSpreadsheetTimeZone(),
    'yyyy-MM-dd'
  );
}

function addHabit(name) {
  name = String(name || '').trim();

  if (!name) {
    throw new Error('Введите название');
  }

  const db = getDB_();
  const sheet = db.getSheetByName(HABITS_SHEET);

  const id = 'H' + Date.now();

  sheet.appendRow([
    id,
    name,
    true,
    new Date()
  ]);

  return getHabits();
}

// --- ОБНОВЛЕННАЯ ФУНКЦИЯ ПОЛУЧЕНИЯ СПИСКА С ПОДСЧЕТОМ STREAK ---
function getHabits() {
  const db = getDB_();
  const timezone = db.getSpreadsheetTimeZone();

  const habitsSheet = db.getSheetByName(HABITS_SHEET);
  const checksSheet = db.getSheetByName(CHECKS_SHEET);

  const habitRows = habitsSheet.getDataRange().getValues();
  const checkRows = checksSheet.getDataRange().getValues();

  const date = today_(); // Сегодняшняя дата в формате 'yyyy-MM-dd'

  // 1. Собираем выполненные привычки на сегодня
  const completed = new Set();
  for (let i = 1; i < checkRows.length; i++) {
    // Сравниваем даты, игнорируя возможные ошибки формата
    if (
      normalizeDate_(checkRows[i][1], timezone) === date &&
      checkRows[i][2] === true
    ) {
      completed.add(String(checkRows[i][0]));
    }
  }

  // 2. Формируем список активных привычек и считаем Streak
  const result = [];
  for (let i = 1; i < habitRows.length; i++) {
    if (habitRows[i][2] !== true) continue;

    const habitId = String(habitRows[i][0]);
    
    // Собираем все выполненные даты для этой привычки
    const habitDates = [];
    for (let j = 1; j < checkRows.length; j++) {
      if (String(checkRows[j][0]) === habitId && checkRows[j][2] === true) {
        habitDates.push(normalizeDate_(checkRows[j][1], timezone));
      }
    }
    
    // Убираем дубликаты (если один день отметили дважды) и сортируем от новых к старым
    const uniqueDates = [...new Set(habitDates)].sort((a, b) => b.localeCompare(a)); 
    
    let streak = 0;
    let expectedDate = new Date(); // Начинаем проверку с сегодняшнего дня
    
    // Если сегодня еще не отмечали, начинаем проверку со вчерашнего дня
    if (uniqueDates.length > 0 && uniqueDates[0] !== date) {
       const yesterday = new Date();
       yesterday.setDate(yesterday.getDate() - 1);
       if (uniqueDates[0] === Utilities.formatDate(yesterday, timezone, 'yyyy-MM-dd')) {
           expectedDate = yesterday;
       }
    }

    // Идем по датам и считаем непрерывную цепочку
    for (let k = 0; k < uniqueDates.length; k++) {
      const expectedStr = Utilities.formatDate(expectedDate, timezone, 'yyyy-MM-dd');
      
      if (uniqueDates[k] === expectedStr) {
        streak++;
        expectedDate.setDate(expectedDate.getDate() - 1); // Сдвигаем ожидаемую дату на день назад
      } else if (uniqueDates[k] < expectedStr) {
        break; // Цепочка прервалась (пропущен день)
      }
    }

    result.push({
      id: habitId,
      name: String(habitRows[i][1]),
      done: completed.has(habitId),
      streak: streak // Передаем подсчитанный стрик
    });
  }

  return result;
}

function normalizeDate_(value, timezone) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      timezone,
      'yyyy-MM-dd'
    );
  }

  // Если дата записана как строка (например, 2026-12-10)
  return String(value).trim();
}

function clearTodayChecks_(sheet, rows, id, date, timezone) {
  for (let i = rows.length - 1; i >= 1; i--) {
    if (
      String(rows[i][0]) === String(id) &&
      normalizeDate_(rows[i][1], timezone) === date &&
      rows[i][2] === true
    ) {
      sheet.deleteRow(i + 1);
    }
  }
}

function toggleHabit(id) {
  const db = getDB_();
  const timezone = db.getSpreadsheetTimeZone();

  const sheet = db.getSheetByName(CHECKS_SHEET);
  const rows = sheet.getDataRange().getValues();
  const date = today_();

  for (let i = 1; i < rows.length; i++) {
    if (
      String(rows[i][0]) === String(id) &&
      normalizeDate_(rows[i][1], timezone) === date &&
      rows[i][2] === true
    ) {
      clearTodayChecks_(sheet, rows, id, date, timezone);
      return getHabits();
    }
  }

  sheet.appendRow([
    id,
    date,
    true
  ]);

  return getHabits();
}

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('Smart Tracker');
}

function telegramToken_() {
  return PropertiesService
    .getScriptProperties()
    .getProperty('TELEGRAM_TOKEN');
}

function sendTelegram_(chatId, text) {
  const token = telegramToken_();

  const url = `https://api.telegram.org/bot${token}/sendMessage`;

  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      chat_id: chatId,
      text: text
    })
  });
}

function hasSeenTelegramUpdate_(updateId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache();
    const key = 'telegram_update_' + updateId;
    if (cache.get(key)) return true;
    cache.put(key, '1', 21600);
    return false;
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  try {
    const update = JSON.parse(e.postData.contents);

    if (hasSeenTelegramUpdate_(update.update_id)) {
      return HtmlService.createHtmlOutput('ok');
    }

    if (!update.message) {
      return HtmlService.createHtmlOutput('ok');
    }

    const chatId = update.message.chat.id;
    const text = String(update.message.text || '').trim();

    if (text === '/start') {
      sendTelegram_(
        chatId,
        '🔥 Smart Tracker\n\n' +
        '/list — список\n' +
        '/add текст — добавить\n' +
        '/done номер — выполнить\n' +
        '/ai — экспорт для AI'
      );
    }
    else if (text === '/list') {
      sendHabitList_(chatId);
    }
    else if (text.startsWith('/add ')) {
      const name = text.substring(5).trim();
      addHabit(name);
      sendTelegram_(chatId, '✅ Добавлено:\n' + name);
    }
    else if (text.startsWith('/done ')) {
      const number = Number(text.substring(6).trim());
      toggleHabitByNumber_(number);
      sendHabitList_(chatId);
    }
    else if (text === '/ai') {
      sendTelegram_(chatId, exportForAI());
    }
    else {
      sendTelegram_(chatId, 'Не понимаю команду.\nИспользуйте /start');
    }
  } catch (error) {
    console.error(error.stack || error);
  }

  return HtmlService.createHtmlOutput('ok');
}

function sendHabitList_(chatId) {
  const habits = getHabits();

  if (habits.length === 0) {
    sendTelegram_(chatId, 'Список пока пуст.');
    return;
  }

  let text = '🔥 Сегодня\n\n';

  habits.forEach((habit, index) => {
    const streakIcon = habit.streak > 0 ? ` 🔥${habit.streak}` : '';
    text += `${habit.done ? '✅' : '⬜'} ${index + 1}. ${habit.name}${streakIcon}\n`;
  });

  text += '\n/done номер';
  sendTelegram_(chatId, text);
}

function toggleHabitByNumber_(number) {
  const habits = getHabits();

  if (!number || number < 1 || number > habits.length) {
    throw new Error('Нет такой привычки');
  }

  const habit = habits[number - 1];
  return toggleHabit(habit.id);
}

function checkTelegramWebhook() {
  const token = telegramToken_();
  const response = UrlFetchApp.fetch(
    `https://api.telegram.org/bot${token}/getWebhookInfo`
  );
  const info = JSON.parse(response.getContentText()).result;
  console.log(JSON.stringify({
    url: info.url,
    pending_update_count: info.pending_update_count,
    last_error_date: info.last_error_date || null,
    last_error_message: info.last_error_message || null
  }, null, 2));
}

function setTelegramWebhook() {
  const token = telegramToken_();
  const webAppUrl = PropertiesService.getScriptProperties().getProperty('WEB_APP_URL');

  const url = `https://api.telegram.org/bot${token}/setWebhook`;

  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    payload: {
      url: webAppUrl,
      max_connections: 1
    }
  });

  console.log(response.getContentText());
}

function exportForAI() {
  const db = getDB_();
  const habitsSheet = db.getSheetByName(HABITS_SHEET);
  const checksSheet = db.getSheetByName(CHECKS_SHEET);

  const habits = habitsSheet.getDataRange().getValues();
  const checks = checksSheet.getDataRange().getValues();
  const timezone = db.getSpreadsheetTimeZone();

  const today = new Date();
  const start = new Date();
  start.setDate(start.getDate() - 6);

  const counts = {};

  for (let i = 1; i < habits.length; i++) {
    if (habits[i][2] !== true) continue;
    const id = String(habits[i][0]);
    counts[id] = {
      name: String(habits[i][1]),
      count: 0
    };
  }

  for (let i = 1; i < checks.length; i++) {
    if (checks[i][2] !== true) continue;
    const id = String(checks[i][0]);
    if (!counts[id]) continue;

    let date = checks[i][1];
    if (!(date instanceof Date)) date = new Date(date);
    if (isNaN(date.getTime())) continue;

    if (
      date >= new Date(start.getFullYear(), start.getMonth(), start.getDate()) &&
      date <= new Date(today.getFullYear(), today.getMonth(), today.getDate(), 23, 59, 59)
    ) {
      counts[id].count++;
    }
  }

  let text = 'Проанализируй мои привычки за последние 7 дней.\n\n';
  Object.values(counts).forEach(item => {
    text += `${item.name}: ${item.count}/7\n`;
  });

  text += '\nОтветь кратко:\n1. Что получается лучше всего?\n2. Где есть проблемы?\n3. Какой один небольшой шаг стоит попробовать на следующей неделе?';

  return text;
}
