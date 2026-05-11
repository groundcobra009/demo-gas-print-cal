const MAIN_SHEET_NAME = 'シート1';
const LOG_SHEET_NAME = 'ログシート';
const PROP_CALENDAR_ID = 'CALENDAR_ID';
const LOG_HEADERS = ['実行日時', '登録件数', 'イベントタイトル', '開始日時', '終了日時', 'ステータス', '備考'];
const TIMEZONE = 'Asia/Tokyo';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('カレンダー登録ツール')
    .addItem('初期設定', 'initialSetup')
    .addItem('カレンダーへ登録', 'registerToCalendar')
    .addSeparator()
    .addItem('設定(カレンダー選択)...', 'showSettingsSidebar')
    .addToUi();
}

function showSettingsSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setTitle('カレンダー登録ツール 設定');
  SpreadsheetApp.getUi().showSidebar(html);
}

function getCalendarSettings() {
  const currentId = PropertiesService.getScriptProperties().getProperty(PROP_CALENDAR_ID) || '';
  let defaultId = '';
  try {
    const def = CalendarApp.getDefaultCalendar();
    if (def) defaultId = def.getId();
  } catch (e) {
    // ignore — getDefaultCalendar may throw for some account types
  }

  const calendars = CalendarApp.getAllCalendars().map(function (c) {
    return {
      id: c.getId(),
      name: c.getName(),
      isOwned: c.isOwnedByMe(),
      isPrimary: c.getId() === defaultId
    };
  });

  calendars.sort(function (a, b) {
    if (a.isPrimary !== b.isPrimary) return a.isPrimary ? -1 : 1;
    if (a.isOwned !== b.isOwned) return a.isOwned ? -1 : 1;
    return a.name.localeCompare(b.name);
  });

  return { currentId: currentId, calendars: calendars };
}

function saveCalendarId(calendarId) {
  if (typeof calendarId !== 'string') throw new Error('CALENDAR_ID が不正です');
  const trimmed = calendarId.trim();
  if (!trimmed) throw new Error('CALENDAR_ID が空です');

  const cal = CalendarApp.getCalendarById(trimmed);
  if (!cal) throw new Error('指定したカレンダーにアクセスできません: ' + trimmed);

  PropertiesService.getScriptProperties().setProperty(PROP_CALENDAR_ID, trimmed);
  return { id: trimmed, name: cal.getName() };
}

function clearCalendarId() {
  PropertiesService.getScriptProperties().deleteProperty(PROP_CALENDAR_ID);
  return true;
}

function initialSetup() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const existing = ss.getSheetByName(LOG_SHEET_NAME);

  if (existing) {
    ui.alert('初期設定', 'ログシートは既に存在します。再作成は行いません。', ui.ButtonSet.OK);
    return;
  }

  const logSheet = ss.insertSheet(LOG_SHEET_NAME);
  logSheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
  logSheet.setFrozenRows(1);
  logSheet.autoResizeColumns(1, LOG_HEADERS.length);

  ui.alert('初期設定', '初期設定が完了しました。', ui.ButtonSet.OK);
}

function registerToCalendar() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const calendarId = PropertiesService.getScriptProperties().getProperty(PROP_CALENDAR_ID);
  if (!calendarId) {
    ui.alert('警告', 'スクリプトプロパティ "CALENDAR_ID" が未設定です。設定してから再実行してください。', ui.ButtonSet.OK);
    return;
  }

  let calendar;
  try {
    calendar = CalendarApp.getCalendarById(calendarId);
  } catch (e) {
    ui.alert('エラー', '指定したカレンダーの取得時に例外が発生しました: ' + e.message, ui.ButtonSet.OK);
    return;
  }
  if (!calendar) {
    ui.alert('エラー', '指定したカレンダーを取得できませんでした。CALENDAR_ID を確認してください。', ui.ButtonSet.OK);
    return;
  }

  const logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!logSheet) {
    ui.alert('エラー', 'ログシートが存在しません。先に「初期設定」を実行してください。', ui.ButtonSet.OK);
    return;
  }

  const mainSheet = ss.getSheetByName(MAIN_SHEET_NAME) || ss.getSheets()[0];
  const rawValue = mainSheet.getRange('A1').getValue();
  const text = rawValue == null ? '' : String(rawValue).trim();
  if (!text) {
    ui.alert('情報', 'A1セルが空です。Geminiが出力したJSONを貼り付けてから実行してください。', ui.ButtonSet.OK);
    return;
  }

  const jsonText = stripCodeFence_(text);
  let parsed;
  try {
    parsed = JSON.parse(jsonText);
  } catch (e) {
    ui.alert('エラー', 'A1のJSONをパースできませんでした: ' + e.message, ui.ButtonSet.OK);
    return;
  }

  if (!parsed || !Array.isArray(parsed.events)) {
    ui.alert('エラー', 'JSONのルートに events 配列がありません。', ui.ButtonSet.OK);
    return;
  }

  const events = parsed.events;
  const executedAt = new Date();
  const executedAtStr = Utilities.formatDate(executedAt, TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const totalCount = events.length;
  const logRows = [];

  events.forEach(function (ev) {
    const title = ev && ev.title != null ? String(ev.title) : '';
    const startStr = ev && ev.start != null ? String(ev.start) : '';
    const endStr = ev && ev.end != null ? String(ev.end) : '';
    const description = ev && ev.description != null ? String(ev.description) : '';
    const location = ev && ev.location != null ? String(ev.location) : '';

    let status = '成功';
    let note = '';

    try {
      if (!title) throw new Error('タイトルが空です');
      if (!startStr) throw new Error('開始日時が空です');
      if (!endStr) throw new Error('終了日時が空です');

      const startDate = new Date(startStr);
      const endDate = new Date(endStr);
      if (isNaN(startDate.getTime())) throw new Error('開始日時の形式が不正です: ' + startStr);
      if (isNaN(endDate.getTime())) throw new Error('終了日時の形式が不正です: ' + endStr);
      if (startDate.getTime() > endDate.getTime()) throw new Error('開始日時が終了日時より後です');

      calendar.createEvent(title, startDate, endDate, {
        description: description,
        location: location
      });
    } catch (err) {
      status = '失敗';
      note = err && err.message ? err.message : String(err);
    }

    logRows.push([executedAtStr, totalCount, title, startStr, endStr, status, note]);
  });

  if (logRows.length === 0) {
    logSheet.appendRow([executedAtStr, 0, '', '', '', '成功', '登録対象なし']);
  } else {
    logSheet
      .getRange(logSheet.getLastRow() + 1, 1, logRows.length, LOG_HEADERS.length)
      .setValues(logRows);
  }

  ui.alert('カレンダーへの登録が終わりました');
  mainSheet.getRange('A1').clearContent();
}

function stripCodeFence_(text) {
  const fenceMatch = text.match(/^```(?:json)?\s*([\s\S]*?)\s*```$/i);
  if (fenceMatch) return fenceMatch[1].trim();
  return text;
}
