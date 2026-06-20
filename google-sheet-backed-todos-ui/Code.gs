const SHEET_NAME = 'Todos';
const STATUS_VALUES = ['not done', 'done'];
const USER_SPREADSHEET_ID_PROPERTY = 'TODO_SPREADSHEET_ID';
const TODO_HEADERS = [
  'id',
  'created_date',
  'title',
  'description',
  'status',
  'expected_date',
  'status_updates',
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Todos')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getBootstrapData() {
  const basePayload = {
    statusValues: STATUS_VALUES,
  };

  const userProperties = PropertiesService.getUserProperties();
  const spreadsheetId = userProperties.getProperty(USER_SPREADSHEET_ID_PROPERTY);
  if (!spreadsheetId) {
    return Object.assign(basePayload, {
      isConfigured: false,
      todos: [],
      spreadsheet: null,
      connectionError: '',
    });
  }

  try {
    const spreadsheet = openSpreadsheetById_(spreadsheetId);
    ensureSheetSetup_(spreadsheet);
    return buildConfiguredPayload_(spreadsheet, basePayload);
  } catch (error) {
    return Object.assign(basePayload, {
      isConfigured: false,
      todos: [],
      spreadsheet: null,
      connectionError: `Your saved spreadsheet could not be opened. ${toUserFacingError_(error)}`,
    });
  }
}

function createUserSpreadsheet() {
  const spreadsheet = SpreadsheetApp.create('Todos');
  const sheets = spreadsheet.getSheets();
  if (sheets.length && sheets[0].getName() !== SHEET_NAME) {
    sheets[0].setName(SHEET_NAME);
  }

  ensureSheetSetup_(spreadsheet);
  storeUserSpreadsheetId_(spreadsheet.getId());
  return {
    ok: true,
    payload: buildConfiguredPayload_(spreadsheet),
  };
}

function connectExistingSpreadsheet(spreadsheetRef) {
  const spreadsheetId = parseSpreadsheetId_(spreadsheetRef);
  const spreadsheet = openSpreadsheetById_(spreadsheetId);
  ensureSheetSetup_(spreadsheet);
  storeUserSpreadsheetId_(spreadsheetId);

  return {
    ok: true,
    payload: buildConfiguredPayload_(spreadsheet),
  };
}

function clearUserSpreadsheet() {
  PropertiesService.getUserProperties().deleteProperty(USER_SPREADSHEET_ID_PROPERTY);
  return {
    ok: true,
  };
}

function saveTodo(todoInput) {
  const spreadsheet = getSpreadsheetForCurrentUser_();
  ensureSheetSetup_(spreadsheet);

  const sheet = getTodoSheet_(spreadsheet);
  const now = new Date();
  const isNew = !todoInput.id;
  const rowIndex = isNew ? null : findRowById_(sheet, todoInput.id);
  const id = isNew ? buildTodoId_() : todoInput.id;
  const createdDate = isNew ? now : sheet.getRange(rowIndex, 2).getValue();
  const existingUpdates = isNew ? '' : normalizeCellString_(sheet.getRange(rowIndex, 7).getValue());
  const newUpdate = normalizeCellString_(todoInput.statusUpdateNote);
  const statusUpdates = appendStatusUpdate_(existingUpdates, newUpdate, now);

  const rowValues = [[
    id,
    createdDate,
    normalizeCellString_(todoInput.title),
    normalizeCellString_(todoInput.description),
    normalizeStatus_(todoInput.status),
    normalizeDateValue_(todoInput.expectedDate),
    statusUpdates,
  ]];

  if (isNew) {
    sheet.appendRow(rowValues[0]);
    const insertedRow = sheet.getLastRow();
    applyRowFormatting_(sheet, insertedRow);
  } else {
    sheet.getRange(rowIndex, 1, 1, 7).setValues(rowValues);
    applyRowFormatting_(sheet, rowIndex);
  }

  return {
    ok: true,
    todo: getTodoById_(spreadsheet, id),
  };
}

function setTodoStatus(id, status, note) {
  const spreadsheet = getSpreadsheetForCurrentUser_();
  ensureSheetSetup_(spreadsheet);

  const sheet = getTodoSheet_(spreadsheet);
  const rowIndex = findRowById_(sheet, id);
  const now = new Date();
  const normalizedStatus = normalizeStatus_(status);
  const currentUpdates = normalizeCellString_(sheet.getRange(rowIndex, 7).getValue());
  const statusNote = note
    ? normalizeCellString_(note)
    : `Status changed to ${normalizedStatus}`;
  const nextUpdates = appendStatusUpdate_(currentUpdates, statusNote, now);

  sheet.getRange(rowIndex, 5).setValue(normalizedStatus);
  sheet.getRange(rowIndex, 7).setValue(nextUpdates);

  return {
    ok: true,
    todo: getTodoById_(spreadsheet, id),
  };
}

function addStatusUpdate(id, note) {
  const spreadsheet = getSpreadsheetForCurrentUser_();
  ensureSheetSetup_(spreadsheet);

  if (!normalizeCellString_(note)) {
    throw new Error('A status update note is required.');
  }

  const sheet = getTodoSheet_(spreadsheet);
  const rowIndex = findRowById_(sheet, id);
  const currentUpdates = normalizeCellString_(sheet.getRange(rowIndex, 7).getValue());
  const nextUpdates = appendStatusUpdate_(currentUpdates, note, new Date());

  sheet.getRange(rowIndex, 7).setValue(nextUpdates);

  return {
    ok: true,
    todo: getTodoById_(spreadsheet, id),
  };
}

function listTodos(filters) {
  const spreadsheet = getSpreadsheetForCurrentUser_();
  ensureSheetSetup_(spreadsheet);
  const todos = getTodos_(spreadsheet);
  return applyClientCompatibleFilters_(todos, filters || {});
}

function buildConfiguredPayload_(spreadsheet, basePayload) {
  const payload = basePayload || {
    statusValues: STATUS_VALUES,
  };

  return Object.assign(payload, {
    isConfigured: true,
    todos: getTodos_(spreadsheet),
    spreadsheet: getSpreadsheetMetadata_(spreadsheet),
    connectionError: '',
  });
}

function getTodoById_(spreadsheet, id) {
  const todos = getTodos_(spreadsheet);
  const todo = todos.find((item) => item.id === id);
  if (!todo) {
    throw new Error(`Todo not found: ${id}`);
  }
  return todo;
}

function getTodos_(spreadsheet) {
  const sheet = getTodoSheet_(spreadsheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }

  const values = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  return values
    .filter((row) => row.some((cell) => cell !== ''))
    .map((row) => ({
      id: normalizeCellString_(row[0]),
      createdDate: toIsoString_(row[1]),
      title: normalizeCellString_(row[2]),
      description: normalizeCellString_(row[3]),
      status: normalizeStatus_(row[4]),
      expectedDate: toDateInputValue_(row[5]),
      statusUpdates: normalizeCellString_(row[6]),
    }));
}

function applyClientCompatibleFilters_(todos, filters) {
  const query = normalizeCellString_(filters.query).toLowerCase();
  const status = normalizeCellString_(filters.status);
  const sortBy = normalizeCellString_(filters.sortBy) || 'createdDate';
  const sortDirection = normalizeCellString_(filters.sortDirection) === 'asc' ? 1 : -1;

  return todos
    .filter((todo) => {
      const haystack = [
        todo.id,
        todo.title,
        todo.description,
        todo.statusUpdates,
      ].join(' ').toLowerCase();

      if (status && status !== 'all' && todo.status !== status) {
        return false;
      }

      if (query && !haystack.includes(query)) {
        return false;
      }

      return true;
    })
    .sort((a, b) => compareValues_(a[sortBy], b[sortBy]) * sortDirection);
}

function compareValues_(left, right) {
  const leftValue = left || '';
  const rightValue = right || '';
  if (leftValue < rightValue) {
    return -1;
  }
  if (leftValue > rightValue) {
    return 1;
  }
  return 0;
}

function ensureSheetSetup_(spreadsheet) {
  const sheet = getTodoSheet_(spreadsheet);
  const headerRange = sheet.getRange(1, 1, 1, TODO_HEADERS.length);
  const existingHeaders = headerRange.getValues()[0];
  const needsHeaderRepair = TODO_HEADERS.some((header, index) => existingHeaders[index] !== header);

  if (sheet.getLastRow() === 0 || needsHeaderRepair) {
    headerRange.setValues([TODO_HEADERS]);
  } else if (sheet.getLastRow() === 1 && !sheet.getRange(1, 1).getValue()) {
    headerRange.setValues([TODO_HEADERS]);
  }

  applyHeaderFormatting_(sheet);

  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 7).setWrap(true);
    sheet.getRange(2, 2, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    sheet.getRange(2, 6, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd');
  }
}

function getTodoSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHEET_NAME);
  }
  return sheet;
}

function getSpreadsheetForCurrentUser_() {
  const spreadsheetId = PropertiesService.getUserProperties().getProperty(USER_SPREADSHEET_ID_PROPERTY);
  if (!spreadsheetId) {
    throw new Error('No spreadsheet is connected yet. Create a new spreadsheet or connect an existing one first.');
  }

  return openSpreadsheetById_(spreadsheetId);
}

function openSpreadsheetById_(spreadsheetId) {
  try {
    return SpreadsheetApp.openById(spreadsheetId);
  } catch (error) {
    throw new Error(`Unable to open that spreadsheet. ${toUserFacingError_(error)}`);
  }
}

function storeUserSpreadsheetId_(spreadsheetId) {
  PropertiesService.getUserProperties().setProperty(USER_SPREADSHEET_ID_PROPERTY, spreadsheetId);
}

function getSpreadsheetMetadata_(spreadsheet) {
  return {
    id: spreadsheet.getId(),
    name: spreadsheet.getName(),
    url: spreadsheet.getUrl(),
    sheetName: SHEET_NAME,
  };
}

function parseSpreadsheetId_(spreadsheetRef) {
  const value = normalizeCellString_(spreadsheetRef);
  if (!value) {
    throw new Error('Paste a Google Sheets URL or spreadsheet ID.');
  }

  const urlMatch = value.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (urlMatch) {
    return urlMatch[1];
  }

  const idMatch = value.match(/^[a-zA-Z0-9-_]{20,}$/);
  if (idMatch) {
    return value;
  }

  throw new Error('That does not look like a valid Google Sheets URL or spreadsheet ID.');
}

function applyHeaderFormatting_(sheet) {
  const headerRange = sheet.getRange(1, 1, 1, 7);
  headerRange
    .setBackground('#E5E7EB')
    .setFontColor('#111827')
    .setFontWeight('bold')
    .setWrap(true);

  sheet.setFrozenRows(1);
  sheet.getRange('A:A').setNumberFormat('@');
  sheet.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.getRange('F:F').setNumberFormat('yyyy-mm-dd');
  sheet.getRange('E2:E').setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(STATUS_VALUES, true)
      .setAllowInvalid(false)
      .build()
  );

  sheet.setColumnWidths(1, 1, 110);
  sheet.setColumnWidths(2, 1, 140);
  sheet.setColumnWidths(3, 1, 220);
  sheet.setColumnWidths(4, 1, 320);
  sheet.setColumnWidths(5, 1, 110);
  sheet.setColumnWidths(6, 1, 130);
  sheet.setColumnWidths(7, 1, 360);

  if (sheet.getFilter()) {
    sheet.getFilter().remove();
  }
  const lastRow = Math.max(sheet.getLastRow(), 2);
  sheet.getRange(1, 1, lastRow, 7).createFilter();
}

function applyRowFormatting_(sheet, rowIndex) {
  sheet.getRange(rowIndex, 1, 1, 7).setWrap(true);
  sheet.getRange(rowIndex, 2).setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.getRange(rowIndex, 6).setNumberFormat('yyyy-mm-dd');
}

function findRowById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    throw new Error(`Todo not found: ${id}`);
  }

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  const offset = ids.findIndex((value) => normalizeCellString_(value) === id);
  if (offset === -1) {
    throw new Error(`Todo not found: ${id}`);
  }
  return offset + 2;
}

function appendStatusUpdate_(existingUpdates, note, date) {
  const cleanNote = normalizeCellString_(note);
  if (!cleanNote) {
    return existingUpdates;
  }

  const stamp = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const nextLine = `[${stamp}] ${cleanNote}`;
  return existingUpdates ? `${existingUpdates}\n${nextLine}` : nextLine;
}

function buildTodoId_() {
  const value = Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
  return `TODO-${value}`;
}

function normalizeStatus_(status) {
  return status === 'done' ? 'done' : 'not done';
}

function normalizeCellString_(value) {
  return value == null ? '' : String(value).trim();
}

function normalizeDateValue_(value) {
  if (!value) {
    return '';
  }

  if (Object.prototype.toString.call(value) === '[object Date]') {
    return value;
  }

  return new Date(value);
}

function toIsoString_(value) {
  if (!value) {
    return '';
  }

  const date = Object.prototype.toString.call(value) === '[object Date]' ? value : new Date(value);
  return date.toISOString();
}

function toDateInputValue_(value) {
  if (!value) {
    return '';
  }

  const date = Object.prototype.toString.call(value) === '[object Date]' ? value : new Date(value);
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function toUserFacingError_(error) {
  if (!error || !error.message) {
    return 'Please try again.';
  }
  return String(error.message).replace(/^Exception:\s*/, '');
}
