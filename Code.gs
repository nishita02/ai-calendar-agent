const CONFIG = {
  sheetName: 'Form responses 1',
  timezone: 'Australia/Sydney',
  calendarId: 'primary',
  messageHeader: 'What do you want to remember?',
  colorHeader: 'Calendar color',
  remindersHeader: 'Reminder timing',
  outputHeaders: ['Status', 'Parser', 'Type', 'Title', 'Start', 'End', 'Location', 'Notes', 'Calendar Link', 'Event ID', 'Task ID'],
  defaultReminderMinutes: [30, 60, 5],
  geminiModel: 'gemini-3.5-flash',
  useAI: true
};

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheetName) || ss.getSheets()[0];
  ensureOutputHeaders_(sheet);

  ensureTrigger_(ss, 'onFormSubmit', 'formSubmit');
  deleteTrigger_('onSheetEdit');
}

function onFormSubmit(e) {
  const sheet = e && e.range ? e.range.getSheet() : SpreadsheetApp.getActiveSheet();
  const row = e && e.range ? e.range.getRow() : sheet.getLastRow();
  processRow_(sheet, row);
}

function onSheetEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.sheetName || e.range.getRow() < 2) return;

  ensureOutputHeaders_(sheet);
  ensureDoneCheckboxes_(sheet);

  const headers = getHeaders_(sheet);
  const headerMap = getHeaderMap_(headers);
  if (e.range.getColumn() !== headerMap['Done?']) return;

  const isDone = e.value === 'TRUE' || e.range.getValue() === true;
  if (isDone) markRowDone_(sheet, e.range.getRow());
}

function cleanupDoneColumns() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheetName) || SpreadsheetApp.getActiveSheet();
  ['Done At', 'Done?'].forEach(header => {
    const headers = getHeaders_(sheet);
    const headerMap = getHeaderMap_(headers);
    const col = headerMap[header];
    if (col) sheet.deleteColumn(col);
  });
  deleteTrigger_('onSheetEdit');
}

function testLastRow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheetName) || SpreadsheetApp.getActiveSheet();
  const row = findLastMessageRow_(sheet);
  if (row) processRow_(sheet, row);
}

function findLastMessageRow_(sheet) {
  const headers = getHeaders_(sheet);
  const headerMap = getHeaderMap_(headers);
  const messageColumn = headerMap[CONFIG.messageHeader];
  if (!messageColumn) return null;

  for (let row = sheet.getLastRow(); row >= 2; row--) {
    const message = String(sheet.getRange(row, messageColumn).getValue() || '').trim();
    if (message) return row;
  }

  return null;
}

function processRow_(sheet, row) {
  if (row < 2) return;

  ensureOutputHeaders_(sheet);
  const headers = getHeaders_(sheet);
  const values = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
  const headerMap = getHeaderMap_(headers);

  const message = getCellByHeader_(values, headerMap, CONFIG.messageHeader).trim();
  const color = getCellByHeader_(values, headerMap, CONFIG.colorHeader).trim();
  const reminderText = getCellByHeader_(values, headerMap, CONFIG.remindersHeader).trim();

  if (!message) {
    writeResult_(sheet, row, { status: 'Error', notes: 'Missing reminder text.' });
    return;
  }

  const parsed = parseMessage_(message, new Date());
  if (parsed.status !== 'ready') {
    writeResult_(sheet, row, {
      status: 'Needs clarification',
      parser: parsed.parser || '',
      type: parsed.type || '',
      title: parsed.title || '',
      location: parsed.location || '',
      notes: parsed.reason || 'Could not understand the request.'
    });
    return;
  }

  try {
    if (parsed.type === 'reminder') {
      if (hasExplicitTime_(message)) {
        const calendar = CalendarApp.getCalendarById(CONFIG.calendarId);
        const event = calendar.createEvent(parsed.title, parsed.start, parsed.end, {
          description: 'Created by AI Calendar Agent as a timed reminder.\n\nOriginal message: ' + message + '\nParser: ' + parsed.parser,
          location: parsed.location || ''
        });

        applyColor_(event, color);
        applyReminders_(event, reminderText);

        writeResult_(sheet, row, {
          status: 'Added timed reminder to Calendar',
          parser: parsed.parser || '',
          type: 'timed_reminder',
          title: parsed.title,
          start: formatDate_(parsed.start),
          end: formatDate_(parsed.end),
          location: parsed.location || '',
          notes: appendNote_(parsed.notes || parsed.parser, 'Exact time was requested, so this was created as a Calendar event.'),
          link: 'https://calendar.google.com/calendar/u/0/r',
          eventId: event.getId()
        });
        return;
      }

      const task = createTask_(parsed, message);
      writeResult_(sheet, row, {
        status: 'Added to Tasks',
        parser: parsed.parser || '',
        type: parsed.type,
        title: parsed.title,
        start: formatDate_(parsed.start),
        end: formatDate_(parsed.end),
        location: parsed.location || '',
        notes: appendNote_(parsed.notes || parsed.parser, 'No exact time was requested, so this was created as a Google Task.'),
        link: 'https://tasks.google.com/',
        taskId: task.id
      });
      return;
    }

    const calendar = CalendarApp.getCalendarById(CONFIG.calendarId);
    const event = calendar.createEvent(parsed.title, parsed.start, parsed.end, {
      description: 'Created by AI Calendar Agent from Quick Reminder form.\n\nOriginal message: ' + message + '\nParser: ' + parsed.parser,
      location: parsed.location || ''
    });

    applyColor_(event, color);
    applyReminders_(event, reminderText);

    writeResult_(sheet, row, {
      status: 'Added to Calendar',
      parser: parsed.parser || '',
      type: parsed.type,
      title: parsed.title,
      start: formatDate_(parsed.start),
      end: formatDate_(parsed.end),
      location: parsed.location || '',
      notes: parsed.notes || parsed.parser,
      link: 'https://calendar.google.com/calendar/u/0/r',
      eventId: event.getId()
    });
  } catch (err) {
    writeResult_(sheet, row, {
      status: 'Error',
      parser: parsed.parser || '',
      type: parsed.type,
      title: parsed.title,
      start: parsed.start ? formatDate_(parsed.start) : '',
      end: parsed.end ? formatDate_(parsed.end) : '',
      location: parsed.location || '',
      notes: err.message
    });
  }
}

function parseMessage_(message, now) {
  if (CONFIG.useAI) {
    try {
      const aiResult = parseWithGemini_(message, now);
      const normalized = normalizeAIResult_(aiResult);
      if (normalized.status === 'ready' || normalized.status === 'needs_clarification') {
        return normalized;
      }
    } catch (err) {
      const fallback = parseRuleMessage_(message, now);
      fallback.notes = 'Gemini parser unavailable, used rule parser. AI error: ' + err.message;
      fallback.parser = 'rule_fallback';
      return fallback;
    }
  }

  const parsed = parseRuleMessage_(message, now);
  parsed.parser = 'rule_parser';
  return parsed;
}

function parseWithGemini_(message, now) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('Missing GEMINI_API_KEY in Script properties.');
  }

  const prompt = JSON.stringify({
    role: 'AI calendar agent',
    instructions: [
      'Convert the user message into strict JSON for the AI Calendar Agent.',
      'Use Australia/Sydney timezone.',
      'If a reminder has a time but no date, use today if the time is still upcoming in Australia/Sydney; otherwise use tomorrow.',
      'If a reminder has a date but no exact time, return ready with start 09:00 and end 09:15 on that date; it will be created as a date-only Google Task.',
      'If a reminder has an exact time, keep type reminder; automation will create a small Calendar event because exact time matters.',
      'If a calendar_block is missing date or time, return status needs_clarification.',
      'Small tasks are reminder. Focused scheduled work is calendar_block.',
      'For vague dayparts use morning=09:00, afternoon=14:00, evening=18:00, night=20:00.',
      'For work shifts, bookings, or hour ranges like 6-10 without am/pm, infer PM/evening unless wording clearly says morning. Example: book 6-10 stedman shift moore park means 18:00-22:00.',
      'Default reminder duration is 15 minutes.',
      'Default calendar_block duration is 60 minutes.',
      'Extract location if the message contains a place, venue, suburb, room, building, campus, or address. Examples: moore park, Fisher Library, office, home.',
      'Do not include the location words in the title when they are clearly only the place.',
      'Never include markdown. Return only JSON.'
    ],
    today: Utilities.formatDate(now, CONFIG.timezone, 'yyyy-MM-dd'),
    now: Utilities.formatDate(now, CONFIG.timezone, "yyyy-MM-dd'T'HH:mm:ssXXX"),
    timezone: CONFIG.timezone,
    message: message
  });

  const schema = {
    type: 'OBJECT',
    properties: {
      status: { type: 'STRING', enum: ['ready', 'needs_clarification'] },
      type: { type: 'STRING', enum: ['reminder', 'calendar_block'] },
      title: { type: 'STRING' },
      start: { type: 'STRING' },
      end: { type: 'STRING' },
      location: { type: 'STRING' },
      reason: { type: 'STRING' },
      confidence: { type: 'STRING', enum: ['low', 'medium', 'high'] }
    },
    required: ['status', 'type', 'title', 'start', 'end', 'location', 'reason', 'confidence']
  };

  const payload = {
    contents: [{
      parts: [{ text: prompt }]
    }],
    generationConfig: {
      response_mime_type: 'application/json',
      response_schema: schema
    }
  };

  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + CONFIG.geminiModel + ':generateContent?key=' + encodeURIComponent(apiKey);
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const statusCode = response.getResponseCode();
  const body = response.getContentText();
  if (statusCode < 200 || statusCode >= 300) {
    throw new Error('Gemini API returned ' + statusCode + ': ' + body.slice(0, 300));
  }

  const data = JSON.parse(body);
  const text = extractResponseText_(data);
  if (!text) throw new Error('No structured text returned from Gemini.');
  return JSON.parse(text);
}

function extractResponseText_(data) {
  if (data.candidates && data.candidates[0] && data.candidates[0].content) {
    const parts = data.candidates[0].content.parts || [];
    return parts.map(part => part.text || '').join('');
  }
  if (data.output_text) return data.output_text;
  if (data.outputText) return data.outputText;
  return '';
}

function normalizeAIResult_(result) {
  const title = String(result.title || '').trim() || 'Reminder';
  const location = String(result.location || '').trim();
  const type = result.type === 'calendar_block' ? 'calendar_block' : 'reminder';

  if (result.status !== 'ready') {
    return {
      status: 'needs_clarification',
      type,
      title,
      reason: result.reason || 'AI parser needs a clearer date or time.',
      parser: 'gemini_parser',
      location
    };
  }

  const start = parseISODate_(result.start);
  const end = parseISODate_(result.end);
  if (!start || !end || end <= start) {
    return {
      status: 'needs_clarification',
      type,
      title,
      reason: 'AI parser returned an invalid start or end time.',
      parser: 'gemini_parser',
      location
    };
  }

  return {
    status: 'ready',
    type,
    title,
    start,
    end,
    notes: 'AI parser confidence: ' + result.confidence,
    parser: 'gemini_parser',
    location
  };
}

function parseISODate_(value) {
  if (!value) return null;
  const date = new Date(value);
  return isNaN(date.getTime()) ? null : date;
}

function parseRuleMessage_(message, now) {
  const lower = message.toLowerCase();
  const dateInfo = parseDate_(lower, now);
  const title = cleanTitle_(message) || 'Reminder';
  const isBlock = /\b(block|book|schedule|calendar|meeting|study|work on)\b|\bfrom\b.+\b(to|until)\b|\bfor\s+\d+\s*(h|hr|hrs|hour|hours|m|min|mins|minute|minutes)\b/i.test(message);
  const type = isBlock ? 'calendar_block' : 'reminder';

  const baseDate = dateInfo.date || startOfDay_(now);
  const timeInfo = parseTimeWindow_(lower, baseDate);

  if (!timeInfo.start) {
    if (type === 'reminder' && dateInfo.date) {
      const start = new Date(dateInfo.date);
      start.setHours(9, 0, 0, 0);
      const end = new Date(start.getTime() + 15 * 60 * 1000);
      return {
        status: 'ready',
        type,
        title,
        start,
        end,
        notes: 'No exact time was given; created as a date-only task.',
        parser: 'rule_parser',
        location: ''
      };
    }
    return { status: 'needs_clarification', type, title, reason: 'No time was found. Try something like at 6pm, morning, or from 3pm to 5pm.' };
  }

  if (!dateInfo.date) {
    if (type === 'calendar_block') {
      return { status: 'needs_clarification', type, title, reason: 'No date was found. Try words like today, tomorrow, Friday, or 12/07.' };
    }

    if (timeInfo.start <= now) {
      timeInfo.start = addDays_(timeInfo.start, 1);
      if (timeInfo.end) timeInfo.end = addDays_(timeInfo.end, 1);
      dateInfo.note = 'No date was given, so the next matching time was used.';
    } else {
      dateInfo.note = 'No date was given, so today was used.';
    }
  }

  const durationMinutes = parseDurationMinutes_(lower);
  const start = timeInfo.start;
  let end = timeInfo.end;

  if (!end) {
    const minutes = durationMinutes || (isBlock ? 60 : 15);
    end = new Date(start.getTime() + minutes * 60 * 1000);
  }

  return {
    status: 'ready',
    type,
    title,
    start,
    end,
    notes: [dateInfo.note, timeInfo.note].filter(Boolean).join(' '),
    parser: 'rule_parser',
        location: ''
  };
}

function parseDate_(lower, now) {
  const base = startOfDay_(now);

  if (/\btoday\b/.test(lower)) return { date: base };
  if (/\btomorrow\b/.test(lower)) return { date: addDays_(base, 1) };

  const numeric = lower.match(/\b(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{2,4}))?\b/);
  if (numeric) {
    const day = Number(numeric[1]);
    const month = Number(numeric[2]) - 1;
    const year = numeric[3] ? normalizeYear_(Number(numeric[3])) : base.getFullYear();
    return { date: new Date(year, month, day) };
  }

  const weekdays = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
  for (let i = 0; i < weekdays.length; i++) {
    const re = new RegExp('\\b(next\\s+)?' + weekdays[i] + '\\b');
    const match = lower.match(re);
    if (match) {
      let diff = (i - base.getDay() + 7) % 7;
      if (diff === 0 || match[1]) diff += 7;
      return { date: addDays_(base, diff) };
    }
  }

  return { date: null };
}

function parseTimeWindow_(lower, date) {
  const fromTo = lower.match(/\bfrom\s+(\d{1,2})(?::(\d{2}))?\s*(am|pm)?\s*(?:to|until|-)\s*(\d{1,2})(?::(\d{2}))?\s*(am|pm)?\b/);
  if (fromTo) {
    const start = buildDateTime_(date, fromTo[1], fromTo[2], fromTo[3] || fromTo[6]);
    let end = buildDateTime_(date, fromTo[4], fromTo[5], fromTo[6] || fromTo[3]);
    if (end <= start) end = addDays_(end, 1);
    return { start, end };
  }

  const atTime = lower.match(/\b(?:at\s*)?(\d{1,2})(?::(\d{2}))?\s*(am|pm)\b/);
  if (atTime) {
    return { start: buildDateTime_(date, atTime[1], atTime[2], atTime[3]) };
  }

  const looseTime = lower.match(/\bat\s+(\d{1,2})(?::(\d{2}))?\b/);
  if (looseTime) {
    const hour = Number(looseTime[1]);
    const inferred = hour >= 1 && hour <= 7 ? 'pm' : null;
    return {
      start: buildDateTime_(date, looseTime[1], looseTime[2], inferred),
      note: inferred ? 'Inferred evening time for an ambiguous hour.' : 'Used 24-hour interpretation for an ambiguous hour.'
    };
  }

  const daypartMap = [
    [/\bmorning\b/, 9],
    [/\bafternoon\b/, 14],
    [/\bevening\b/, 18],
    [/\bnight\b/, 20],
    [/\blunch\b/, 12]
  ];

  for (const [regex, hour] of daypartMap) {
    if (regex.test(lower)) {
      const start = new Date(date);
      start.setHours(hour, 0, 0, 0);
      return { start, note: 'Used default time for daypart.' };
    }
  }

  return { start: null };
}

function parseDurationMinutes_(lower) {
  const match = lower.match(/\b(?:for\s+)?(\d+(?:\.\d+)?)\s*(h|hr|hrs|hour|hours|m|min|mins|minute|minutes)\b/);
  if (!match) return null;
  const amount = Number(match[1]);
  return /^h|^hr|hour/.test(match[2]) ? Math.round(amount * 60) : Math.round(amount);
}

function buildDateTime_(date, hourText, minuteText, ampm) {
  let hour = Number(hourText);
  const minute = minuteText ? Number(minuteText) : 0;

  if (ampm === 'pm' && hour < 12) hour += 12;
  if (ampm === 'am' && hour === 12) hour = 0;

  const result = new Date(date);
  result.setHours(hour, minute, 0, 0);
  return result;
}

function cleanTitle_(message) {
  return message
    .replace(/\b(remind me to|remind me|reminder to|please remind me to)\b/ig, '')
    .replace(/\b(block|book|schedule|calendar)\b/ig, '')
    .replace(/\b(work on|study for)\b/ig, '')
    .replace(/\b\d+(?:\.\d+)?\s*(h|hr|hrs|hour|hours|m|min|mins|minute|minutes)\s+for\b/ig, '')
    .replace(/\b(today|tomorrow|morning|afternoon|evening|night|lunch)\b/ig, '')
    .replace(/\b(next\s+)?(monday|tuesday|wednesday|thursday|friday|saturday|sunday)\b/ig, '')
    .replace(/\bfrom\s+\d{1,2}(?::\d{2})?\s*(am|pm)?\s*(to|until|-)\s*\d{1,2}(?::\d{2})?\s*(am|pm)?\b/ig, '')
    .replace(/\bat\s+\d{1,2}(?::\d{2})?\s*(am|pm)?\b/ig, '')
    .replace(/\bfor\s+\d+(?:\.\d+)?\s*(h|hr|hrs|hour|hours|m|min|mins|minute|minutes)\b/ig, '')
    .replace(/\b\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{2,4})?\b/g, '')
    .replace(/^\s*(to|for|on)\s+/i, '')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^./, char => char.toUpperCase());
}

function createTask_(parsed, originalMessage) {
  const task = {
    title: hasExplicitTime_(originalMessage) ? '[' + formatTime_(parsed.start) + '] ' + parsed.title : parsed.title,
    notes: [
      'Created by AI Calendar Agent from Quick Reminder form.',
      'Original message: ' + originalMessage,
      taskTimingNote_(parsed, originalMessage),
      'Parser: ' + parsed.parser
    ].join('\n'),
    due: taskDueDate_(parsed.start)
  };

  return Tasks.Tasks.insert(task, '@default');
}

function hasExplicitTime_(message) {
  return /\b(?:at|by|around)\s+\d{1,2}(?::\d{2})?\s*(?:am|pm)?\b/i.test(message) ||
    /\b\d{1,2}:\d{2}\s*(?:am|pm)?\b/i.test(message) ||
    /\b\d{1,2}\s*(?:am|pm)\b/i.test(message);
}

function taskTimingNote_(parsed, originalMessage) {
  if (hasExplicitTime_(originalMessage)) {
    return 'Requested time: ' + formatDate_(parsed.start) + ' (kept in title/notes because Google Tasks API stores dates only).';
  }
  return 'Due date: ' + Utilities.formatDate(parsed.start, CONFIG.timezone, 'yyyy-MM-dd') + '.';
}

function taskDueDate_(date) {
  const localDate = Utilities.formatDate(date, CONFIG.timezone, 'yyyy-MM-dd');
  return localDate + 'T12:00:00.000Z';
}

function formatTime_(date) {
  return Utilities.formatDate(date, CONFIG.timezone, 'h:mm a');
}

function completeTask_(taskId) {
  return Tasks.Tasks.patch({
    status: 'completed',
    completed: new Date().toISOString()
  }, '@default', taskId);
}

function applyColor_(event, color) {
  if (!color || color === 'Default') return;

  const colorMap = {
    Blue: CalendarApp.EventColor.CYAN,
    Green: CalendarApp.EventColor.PALE_GREEN,
    Purple: CalendarApp.EventColor.MAUVE,
    Grape: CalendarApp.EventColor.MAUVE,
    Red: CalendarApp.EventColor.RED,
    Yellow: CalendarApp.EventColor.YELLOW,
    Orange: CalendarApp.EventColor.ORANGE,
    Grey: CalendarApp.EventColor.GRAY
  };

  if (colorMap[color]) {
    event.setColor(colorMap[color]);
  }
}

function applyReminders_(event, reminderText) {
  const minutes = parseReminderMinutes_(reminderText);
  event.removeAllReminders();
  minutes.forEach(minute => event.addPopupReminder(minute));
}

function parseReminderMinutes_(reminderText) {
  if (!reminderText) return CONFIG.defaultReminderMinutes;

  const lower = reminderText.toLowerCase();
  const minutes = [];
  if (lower.includes('5 minutes before')) minutes.push(5);
  if (lower.includes('30 minutes before')) minutes.push(30);
  if (lower.includes('1 hour before')) minutes.push(60);
  if (lower.includes('1 day before')) minutes.push(1440);

  return minutes.length ? minutes : CONFIG.defaultReminderMinutes;
}

function ensureOutputHeaders_(sheet) {
  const headers = getHeaders_(sheet);
  const missing = CONFIG.outputHeaders.filter(header => !headers.includes(header));
  if (!missing.length) return;

  const startColumn = headers.length + 1;
  sheet.getRange(1, startColumn, 1, missing.length).setValues([missing]);
}

function deleteTrigger_(handlerFunction) {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === handlerFunction) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

function ensureTrigger_(ss, handlerFunction, triggerType) {
  const exists = ScriptApp.getProjectTriggers().some(trigger =>
    trigger.getHandlerFunction() === handlerFunction
  );
  if (exists) return;

  const builder = ScriptApp.newTrigger(handlerFunction).forSpreadsheet(ss);
  if (triggerType === 'formSubmit') {
    builder.onFormSubmit().create();
    return;
  }

  if (triggerType === 'edit') {
    builder.onEdit().create();
  }
}

function ensureDoneCheckboxes_(sheet) {
  const headers = getHeaders_(sheet);
  const headerMap = getHeaderMap_(headers);
  const doneColumn = headerMap['Done?'];
  if (!doneColumn) return;

  const rowCount = Math.max(sheet.getMaxRows() - 1, 1);
  sheet.getRange(2, doneColumn, rowCount, 1).insertCheckboxes();
}

function markRowDone_(sheet, row) {
  const headers = getHeaders_(sheet);
  const headerMap = getHeaderMap_(headers);
  const values = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
  const type = getCellByHeader_(values, headerMap, 'Type').trim();

  if (type === 'reminder') {
    const taskId = getCellByHeader_(values, headerMap, 'Task ID').trim();
    if (!taskId) {
      writeDoneFields_(sheet, row, {
        status: 'Done - task ID missing',
        notes: appendNote_(getCellByHeader_(values, headerMap, 'Notes'), 'Done checked, but this old row does not have a Google Task ID.'),
        doneAt: formatDate_(new Date())
      });
      return;
    }

    completeTask_(taskId);
    writeDoneFields_(sheet, row, {
      status: 'Done',
      notes: appendNote_(getCellByHeader_(values, headerMap, 'Notes'), 'Marked done in Google Tasks.'),
      doneAt: formatDate_(new Date()),
      taskId
    });
    return;
  }

  const calendar = CalendarApp.getCalendarById(CONFIG.calendarId);
  const event = findEventForRow_(calendar, values, headerMap);

  if (!event) {
    writeDoneFields_(sheet, row, {
      status: 'Done - event not found',
      notes: appendNote_(getCellByHeader_(values, headerMap, 'Notes'), 'Done checked, but the linked Calendar event could not be found.'),
      doneAt: formatDate_(new Date())
    });
    return;
  }

  if (!/^\[DONE\]/i.test(event.getTitle())) {
    event.setTitle('[DONE] ' + event.getTitle());
  }
  event.setColor(CalendarApp.EventColor.GRAY);
  event.removeAllReminders();

  writeDoneFields_(sheet, row, {
    status: 'Done',
    notes: appendNote_(getCellByHeader_(values, headerMap, 'Notes'), 'Marked done in Calendar.'),
    doneAt: formatDate_(new Date()),
    eventId: event.getId()
  });
}

function findEventForRow_(calendar, values, headerMap) {
  const eventId = getCellByHeader_(values, headerMap, 'Event ID').trim();
  if (eventId) {
    const event = calendar.getEventById(eventId);
    if (event) return event;
  }

  const title = getCellByHeader_(values, headerMap, 'Title').trim();
  const start = parseSheetDate_(getCellByHeader_(values, headerMap, 'Start'));
  const end = parseSheetDate_(getCellByHeader_(values, headerMap, 'End'));
  if (!title || !start || !end) return null;

  const matches = calendar.getEvents(start, end).filter(event =>
    event.getTitle() === title || event.getTitle() === '[DONE] ' + title
  );
  return matches[0] || null;
}

function writeDoneFields_(sheet, row, values) {
  const headers = getHeaders_(sheet);
  const headerMap = getHeaderMap_(headers);
  const updates = {
    Status: values.status || '',
    Notes: values.notes || '',
    'Done At': values.doneAt || '',
    'Event ID': values.eventId || '',
    'Task ID': values.taskId || ''
  };

  Object.keys(updates).forEach(header => {
    const col = headerMap[header];
    if (col && updates[header] !== '') sheet.getRange(row, col).setValue(updates[header]);
  });
}

function appendNote_(existing, addition) {
  if (!existing) return addition;
  if (existing.indexOf(addition) !== -1) return existing;
  return existing + ' ' + addition;
}

function parseSheetDate_(value) {
  if (!value) return null;
  if (Object.prototype.toString.call(value) === '[object Date]') return value;

  const text = String(value).trim();
  const match = text.match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})$/);
  if (match) {
    return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]), Number(match[4]), Number(match[5]), 0, 0);
  }

  const date = new Date(text);
  return isNaN(date.getTime()) ? null : date;
}

function writeResult_(sheet, row, result) {
  ensureOutputHeaders_(sheet);
  const headers = getHeaders_(sheet);
  const headerMap = getHeaderMap_(headers);

  const values = {
    Status: result.status || '',
    Parser: result.parser || '',
    Type: result.type || '',
    Title: result.title || '',
    Start: result.start || '',
    End: result.end || '',
    Location: result.location || '',
    Notes: result.notes || '',
    'Calendar Link': result.link || '',
    'Event ID': result.eventId || '',
    'Task ID': result.taskId || ''
  };

  Object.keys(values).forEach(header => {
    const col = headerMap[header];
    if (col) sheet.getRange(row, col).setValue(values[header]);
  });
}

function getCellByHeader_(values, headerMap, header) {
  const index = headerMap[header];
  return index ? String(values[index - 1] || '') : '';
}

function getHeaders_(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  return sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(value => String(value || '').trim());
}

function getHeaderMap_(headers) {
  return headers.reduce((map, header, index) => {
    if (header) map[header] = index + 1;
    return map;
  }, {});
}

function startOfDay_(date) {
  const copy = new Date(date);
  copy.setHours(0, 0, 0, 0);
  return copy;
}

function addDays_(date, days) {
  const copy = new Date(date);
  copy.setDate(copy.getDate() + days);
  return copy;
}

function normalizeYear_(year) {
  return year < 100 ? 2000 + year : year;
}

function formatDate_(date) {
  return Utilities.formatDate(date, CONFIG.timezone, 'yyyy-MM-dd HH:mm');
}

function testLastReminderRow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheetName) || SpreadsheetApp.getActiveSheet();
  const headers = getHeaders_(sheet);
  const headerMap = getHeaderMap_(headers);
  const typeColumn = headerMap.Type;
  const messageColumn = headerMap[CONFIG.messageHeader];
  if (!typeColumn || !messageColumn) return;

  for (let row = sheet.getLastRow(); row >= 2; row--) {
    const message = String(sheet.getRange(row, messageColumn).getValue() || '').trim();
    const type = String(sheet.getRange(row, typeColumn).getValue() || '').trim();
    if (message && type === 'reminder') {
      processRow_(sheet, row);
      return;
    }
  }
}
