const DEFAULT_WEATHER = {
  cityName: 'Viladecans',
  latitude: 41.3167,
  longitude: 2.0167,
  timezone: 'Europe/Madrid'
};

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('Casa Clock')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getWeatherData() {
  const url =
    'https://api.open-meteo.com/v1/forecast' +
    '?latitude=' + DEFAULT_WEATHER.latitude +
    '&longitude=' + DEFAULT_WEATHER.longitude +
    '&current=temperature_2m,apparent_temperature,relative_humidity_2m,weather_code,is_day,wind_speed_10m' +
    '&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max,sunrise,sunset' +
    '&forecast_days=7' +
    '&timezone=' + encodeURIComponent(DEFAULT_WEATHER.timezone);

  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    muteHttpExceptions: true
  });

  if (response.getResponseCode() < 200 || response.getResponseCode() >= 300) {
    throw new Error('No se pudo cargar el tiempo: ' + response.getResponseCode());
  }

  const data = JSON.parse(response.getContentText());
  data.cityName = DEFAULT_WEATHER.cityName;
  return data;
}

function getCalendarList() {
  return CalendarApp.getAllCalendars().map(calendar => ({
    id: calendar.getId(),
    name: calendar.getName()
  }));
}

function getCalendarEvents(calendarId, days) {
  const calendar = calendarId
    ? CalendarApp.getCalendarById(calendarId)
    : CalendarApp.getDefaultCalendar();

  if (!calendar) {
    return {
      calendarName: 'Calendario no encontrado',
      events: []
    };
  }

  const start = new Date();
  start.setHours(0, 0, 0, 0);

  const end = new Date(start);
  end.setDate(end.getDate() + (days || 8));

  const events = calendar
    .getEvents(start, end)
    .slice(0, 120)
    .map(event => ({
      title: event.getTitle(),
      start: event.getStartTime().getTime(),
      end: event.getEndTime().getTime(),
      allDay: event.isAllDayEvent()
    }));

  return {
    calendarName: calendar.getName(),
    events: events
  };
}

function getMenuData(sheetIdOrUrl, sheetName) {
  const sheetId = extractSheetId_(sheetIdOrUrl);

  if (!sheetId) {
    return {
      configured: false,
      message: 'Falta configurar el Google Sheets de A la mesa.',
      days: []
    };
  }

  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = sheetName
    ? ss.getSheetByName(sheetName)
    : ss.getSheets()[0];

  if (!sheet) {
    return {
      configured: false,
      message: 'No se encontró la pestaña indicada.',
      days: []
    };
  }

  const values = sheet.getDataRange().getDisplayValues();

  if (!values || values.length < 2) {
    return {
      configured: true,
      message: 'La hoja no tiene suficientes datos.',
      days: []
    };
  }

  const parsed = parseMenuRows_(values);

  return {
    configured: true,
    sheetName: sheet.getName(),
    days: parsed.days,
    warnings: parsed.warnings
  };
}

function getTodayMenu(sheetIdOrUrl, sheetName) {
  const data = getMenuData(sheetIdOrUrl, sheetName);

  if (!data.configured) {
    return data;
  }

  const today = new Date();
  const names = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
  const shortNames = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'];

  const todayName = normalize_(names[today.getDay()]);
  const todayShort = normalize_(shortNames[today.getDay()]);

  const match = data.days.find(day => {
    const key = normalize_(day.day || '');
    return key === todayName || key === todayShort || key.indexOf(todayName) !== -1;
  });

  return {
    configured: true,
    sheetName: data.sheetName,
    day: match || null,
    warnings: data.warnings || []
  };
}

function extractSheetId_(sheetIdOrUrl) {
  if (!sheetIdOrUrl) return '';

  const text = String(sheetIdOrUrl).trim();

  const match = text.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) return match[1];

  return text;
}

function parseMenuRows_(values) {
  const warnings = [];
  const header = values[0].map(normalize_);

  const dayIndex = findHeader_(header, ['dia', 'día', 'day', 'fecha', 'date']);
  const comidaIndex = findHeader_(header, ['comida', 'lunch', 'dinar']);
  const cenaIndex = findHeader_(header, ['cena', 'dinner', 'sopar']);
  const tipoIndex = findHeader_(header, ['tipo', 'type', 'momento']);
  const menuIndex = findHeader_(header, ['menu', 'menú', 'receta', 'plato', 'nombre', 'title']);

  const daysMap = {};

  function ensureDay(dayLabel) {
    const key = normalize_(dayLabel || 'Sin día');
    if (!daysMap[key]) {
      daysMap[key] = {
        day: dayLabel || 'Sin día',
        comida: [],
        cena: [],
        otros: []
      };
    }
    return daysMap[key];
  }

  if (dayIndex !== -1 && comidaIndex !== -1 && cenaIndex !== -1) {
    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const dayLabel = row[dayIndex];
      if (!dayLabel) continue;

      const day = ensureDay(dayLabel);

      if (row[comidaIndex]) day.comida.push(row[comidaIndex]);
      if (row[cenaIndex]) day.cena.push(row[cenaIndex]);
    }
  } else if (dayIndex !== -1 && tipoIndex !== -1 && menuIndex !== -1) {
    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const dayLabel = row[dayIndex];
      const tipo = normalize_(row[tipoIndex]);
      const menu = row[menuIndex];

      if (!dayLabel || !menu) continue;

      const day = ensureDay(dayLabel);

      if (tipo.indexOf('comida') !== -1 || tipo.indexOf('lunch') !== -1 || tipo.indexOf('dinar') !== -1) {
        day.comida.push(menu);
      } else if (tipo.indexOf('cena') !== -1 || tipo.indexOf('dinner') !== -1 || tipo.indexOf('sopar') !== -1) {
        day.cena.push(menu);
      } else {
        day.otros.push(menu);
      }
    }
  } else {
    warnings.push('No he podido detectar automáticamente las columnas del menú. Necesito ver la estructura del Sheet.');
  }

  return {
    days: Object.keys(daysMap).map(key => daysMap[key]),
    warnings: warnings
  };
}

function findHeader_(header, options) {
  const normalizedOptions = options.map(normalize_);

  for (let i = 0; i < header.length; i++) {
    for (let j = 0; j < normalizedOptions.length; j++) {
      if (header[i] === normalizedOptions[j] || header[i].indexOf(normalizedOptions[j]) !== -1) {
        return i;
      }
    }
  }

  return -1;
}

function normalize_(text) {
  return String(text || '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}
