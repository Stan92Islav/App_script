// App script

// Глобальная переменная для отслеживания времени последнего запроса
var lastApiCallTime = 0;
// Минимальное время между запросами (в мс) — 2 секунды
var minTimeBetweenCalls = 2000;

// Инициализация хранилища старых значений
function initializeOldValues() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[3]; // 4‑й лист
  var dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, 9); // строки 2+ столбцы A–I
  var values = dataRange.getValues();

  var oldValues = {};
  for (var i = 0; i < values.length; i++) {
    var row = i + 2; // номер строки в таблице (начинаем с 2)
    oldValues[row] = {
      typeProject: values[i][0], // столбец A
      hourlyRate: values[i][2]  // столбец C
    };
  }

  PropertiesService.getScriptProperties().setProperty('oldValues', JSON.stringify(oldValues));
}

function onEdit(e) {
  var range = e.range;
  var sheet = range.getSheet();
  var row = range.getRow();
  var column = range.getColumn(); // ПОЛУЧАЕМ НОМЕР СТОЛБЦА

  // ПРОВЕРЯЕМ, ЧТО ИЗМЕНЕНИЕ ПРОИЗОШЛО В СТОЛБЦЕ A («Тип проекта») ИЛИ C («Ставка часа»)
  if (row > 1 && sheet.getIndex() === 4 && (column === 1 || column === 3)) {
    // Определяем тип изменения
    var changeType = (column === 1) ? 'status' : 'rate';

    // ПОЛУЧАЕМ АКТУАЛЬНОЕ ЗНАЧЕНИЕ ИЗ ИЗМЕНЁННОЙ ЯЧЕЙКИ
    var newValue = range.getValue();

    // Получаем URL из столбца I (индекс 9) для изменённой строки
    var urlCell = sheet.getRange(row, 9);
    var richTextValue = urlCell.getRichTextValue();
    var url = richTextValue ? richTextValue.getLinkUrl() : null;

    if (url) {
      // Извлекаем ID компании из URL
      var companyId = extractLastNumberFromUrl(url);

      if (companyId !== null) {
        Logger.log('В строке ' + row + ' найден ID: ' + companyId);

        // ПОЛУЧАЕМ АКТУАЛЬНЫЕ ЗНАЧЕНИЯ ИЗ ТАБЛИЦЫ
        var companyName = sheet.getRange(row, 2).getValue(); // столбец B
        var typeProject = sheet.getRange(row, 1).getValue(); // столбец A
        var hourlyRate = sheet.getRange(row, 3).getValue(); // столбец C

        // Определяем параметры для API НА ОСНОВЕ АКТУАЛЬНЫХ ДАННЫХ
        var statusId = getStatusId(typeProject);
        var rateId = getRateId(hourlyRate);

        if ((changeType === 'status' && statusId !== null) ||
            (changeType === 'rate' && rateId !== null)) {

          // ОТПРАВЛЯЕМ ТОЛЬКО НУЖНЫЕ ДАННЫЕ НА ПОРТАЛ
          try {
            company_update(companyId, changeType, statusId, rateId);
            Logger.log('Данные успешно отправлены для строки ' + row);

            // --- НАЧАЛО ФРАГМЕНТА ПО ОТПРАВКЕ ПИСЬМА ---
            try {
              // ПОЛУЧАЕМ СТАРЫЕ ЗНАЧЕНИЯ ИЗ ХРАНИЛИЩА ДЛЯ СРАВНЕНИЯ В ПИСЬМЕ
              var properties = PropertiesService.getScriptProperties();
              var storedOldValues = properties.getProperty('oldValues');
              var oldValues = storedOldValues ? JSON.parse(storedOldValues) : {};

              var currentOldValues = oldValues[row] || {
                typeProject: 'Неизвестно',
                hourlyRate: 'Неизвестно'
              };

              // Преобразуем ID в читаемые значения
              var displayStatusNew = getDisplayValue(statusId);
              var displayRateNew = getDisplayValue(rateId);

              var user = Session.getEffectiveUser().getEmail();
              var timestamp = new Date();

              var emailBody =
                'Пользователь: ' + (user || 'Неизвестен') + '\n' +
                'Название компании: ' + (companyName || 'Не указано') + '\n' +
                'ID компании: ' + companyId + '\n';

              if (changeType === 'status') {
                emailBody +=
                  '\n--- ИЗМЕНЕНИЯ (Тип проекта) ---\n' +
                  'Старое значение: ' + currentOldValues.typeProject + '\n' +
                  'Новое значение: ' + displayStatusNew + '\n';
              } else if (changeType === 'rate') {
                emailBody +=
                  '\n--- ИЗМЕНЕНИЯ (Ставка часа) ---\n' +
                  'Старое значение: ' + currentOldValues.hourlyRate + '\n' +
                  'Новое значение: ' + displayRateNew + '\n';
              }

              emailBody +=
                '\nВремя изменения: ' + timestamp.toLocaleString() + '\n' +
                'Строка в таблице: ' + row;

              MailApp.sendEmail({
                to: '<ПОЧТА>',
                subject: 'Изменение данных компании в таблице — ' + (companyName || companyId),
                body: emailBody
              });

              Logger.log('Email успешно отправлен для компании: ' + (companyName || companyId));

              // ОБНОВЛЯЕМ ХРАНИЛИЩЕ АКТУАЛЬНЫМИ ЗНАЧЕНИЯМИ
              oldValues[row] = {
                typeProject: displayStatusNew,
                hourlyRate: displayRateNew
              };
              properties.setProperty('oldValues', JSON.stringify(oldValues));

            } catch (emailError) {
              Logger.log('Ошибка отправки email: ' + emailError.toString());
              MailApp.sendEmail({
                to: '<ПОЧТА>',
                subject: 'ОШИБКА отправки email в скрипте',
                body: 'Не удалось отправить email для ID ' + companyId +
                  '\nОшибка: ' + emailError.toString()
              });
            }
            // --- КОНЕЦ ФРАГМЕНТА ПО ОТПРАВКЕ ПИСЬМА ---
          } catch (error) {
            Logger.log('Ошибка при отправке данных для строки ' + row + ': ' + error);
          }
        } else {
          Logger.log('Не удалось определить параметры для строки ' + row);
        }
      } else {
        Logger.log('В строке ' + row + ' не удалось извлечь ID из URL: ' + url);
      }
    } else {
      Logger.log('В строке ' + row + ' нет валидного URL в столбце I');
    }
  }
}

// Функция с защитой от частых запросов
// changeType: 'status' или 'rate'
function company_update(company_id, changeType, status_project, hourly_rate) {
  // Рассчитываем время до следующего разрешённого запроса
  var currentTime = new Date().getTime();
  var timeSinceLastCall = currentTime - lastApiCallTime;

  if (timeSinceLastCall < minTimeBetweenCalls) {
    // Ждём необходимое время
    var waitTime = minTimeBetweenCalls - timeSinceLastCall;
    Logger.log('Ожидание ' + waitTime + ' мс перед запросом для ID: ' + company_id);
    Utilities.sleep(waitTime);
  }

  var fields = {};

  if (changeType === 'status' && status_project !== null) {
    fields['UF_CRM_1614957059'] = status_project;
  } else if (changeType === 'rate' && hourly_rate !== null) {
    fields['UF_CRM_1756324495'] = hourly_rate;
  }

  var data = {
    'id': company_id,
    fields: fields
  };

  var options = {
    "contentType": "application/json",
    "method": "post",
    "payload": JSON.stringify(data),
    "muteHttpExceptions": true
  };

  var response = UrlFetchApp.fetch("ВЕБХУК", options);
  var responseCode = response.getResponseCode();

  // Обновляем время последнего запроса
  lastApiCallTime = new Date().getTime();

  if (responseCode !== 200) {
    var responseText = response.getContentText();
    throw new Error('HTTP ' + responseCode + ': ' + responseText);
  }

  return response;
}

// Функция для извлечения последнего числового значения из URL
function extractLastNumberFromUrl(url) {
  // Ищем все последовательности цифр в URL
  var matches = url.match(/\d+/g);
  // Если числа найдены, возвращаем последнее
  if (matches && matches.length > 0) {
    return parseInt(matches[matches.length - 1], 10);
  }
  return null; // Если чисел нет, возвращаем null
}

// Вспомогательные функции для определения ID статуса проекта
function getStatusId(projectType) {
  const config = {
    'проект в работе': 1305,
    'проект в техподдержке': 1307,
    'неактивный проект': 1311
  };
  return config[projectType] || null;
}

// Вспомогательные функции для определения ID ставки часа
function getRateId(rate) {
  if (typeof rate !== 'string') return null;

  const rateMapping = {
    '1500': 26267, '1600': 26263, '2000': 26269,
    '2200': 26265, '2500': 26261, '2700': 33069, '3000': 33071
  };

  for (const [key, value] of Object.entries(rateMapping)) {
    if (rate.includes(key)) return value;
  }
  return null;
}

// Функция для преобразования ID в читаемые значения
function getDisplayValue(id) {
  const mapping = {
    // Статусы проекта
    1305: 'проект в работе',
    1307: 'проект в техподдержке',
    1311: 'неактивный проект',
    // Ставки часа
    26267: '1500 руб',
    26265: '2200 руб',
    26263: '1600 руб',
    26261: '2500 руб',
    26269: '2000 руб',
    33069: '2700 руб',
    33071: '3000 руб'
  };
  return mapping[id] || 'Неизвестно (' + id + ')';
}

// Функция, которая запускается при открытии таблицы
function onOpen() {
  initializeOldValues();
}