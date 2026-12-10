/**
 * Googleスプレッドシート、Calendar、MailApp、時間主導型トリガーを連携するGAS層。
 * 設定・実行状態は「設定」シート、通知対象データは「案件管理」シートで管理する。
 * 通知判定とメール本文生成はNotificationLogic.jsに委譲する。
 */

var MN_TIME_ZONE = 'Asia/Tokyo';
var MN_APPLICATION_SHEET = '案件管理';
var MN_SETTINGS_SHEET = '設定';
var MN_TRIGGER_HANDLER = 'runDailyNotifications';
var MN_SUBJECT = '【案件管理】対応が必要な案件のお知らせ';
var MN_HOLIDAY_CALENDAR_ID = 'ja.japanese#holiday@group.v.calendar.google.com';

/**
 * 案件管理・設定シートを作成し、未設定の見出しや初期値を補う。
 * 既存の入力値と数式は上書きしない。
 * @returns {void}
 * 副作用: シート、列幅、書式、入力規則を更新する。
 */
function initializeMailNotifier() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var applicationSheet = mnGetOrCreateSheet_(spreadsheet, MN_APPLICATION_SHEET);
  var settingsSheet = mnGetOrCreateSheet_(spreadsheet, MN_SETTINGS_SHEET);

  mnFillBlankCells_(applicationSheet.getRange(1, 1, 1, 8), [[
    '案件ID', '応募前確認中', '案件名', '応募先', '応募期限', '応募日', 'ステータス', '案件URL', '備考'
  ]]);
  mnFillBlankCells_(settingsSheet.getRange(1, 1, 5, 2), [
    ['通知設定', ''],
    ['通知先メールアドレス', ''],
    ['通知実行時間', 9],
    ['フォロー通知基準営業日数', 10],
    ['応募期限通知日数', 1]
  ]);
  mnFillBlankCells_(settingsSheet.getRange(7, 1, 4, 2), [
    ['稼働状態', '停止中'],
    ['最終実行日時', ''],
    ['最終実行結果', ''],
    ['最終通知日時', '']
  ]);

  applicationSheet.setFrozenRows(1);
  applicationSheet.setColumnWidths(1, 8, 140);
  applicationSheet.setColumnWidth(2, 240);
  applicationSheet.setColumnWidth(7, 260);
  applicationSheet.setColumnWidth(8, 300);
  applicationSheet.getRange('D2:E').setNumberFormat('yyyy/mm/dd');

  var statusValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(['未応募', '応募前確認中', '応募済', '選考中', '契約成立', '見送り', '不採用'], true)
    .setAllowInvalid(false)
    .build();
  applicationSheet.getRange(2, 6, Math.max(applicationSheet.getMaxRows() - 1, 1), 1)
    .setDataValidation(statusValidation);

  settingsSheet.setColumnWidth(1, 240);
  settingsSheet.setColumnWidth(2, 300);
  settingsSheet.getRange('B8').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  settingsSheet.getRange('B10').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  mnSetStatus_(hasDailyNotificationTrigger_() ? '稼働中' : '停止中');
}

/**
 * 通知設定を検証し、Asia/Tokyoの毎日実行トリガーを設定する。
 * 既存トリガーの削除・登録に失敗した場合は実状態を表示してエラーを再送出する。
 * @returns {void}
 * @throws {Error} 設定不正またはトリガー操作失敗時
 * 副作用: 通知トリガーと設定シートの状態・実行結果を更新する。
 */
function startAutomaticNotifications() {
  var settings = mnReadSettings_();
  try {
    mnValidateSettings_(settings);
  } catch (error) {
    mnSetRunResult_('自動通知開始失敗: ' + error.message);
    throw error;
  }

  try {
    mnDeleteDailyNotificationTriggers_();
    ScriptApp.newTrigger(MN_TRIGGER_HANDLER)
      .timeBased()
      .atHour(settings.triggerHour)
      .everyDays(1)
      .inTimezone(MN_TIME_ZONE)
      .create();
    if (!mnRefreshTriggerStatus_()) {
      throw new Error('登録後に通知トリガーを確認できません。');
    }
    mnSetRunResult_('自動通知を開始しました。');
  } catch (error) {
    mnRecordTriggerOperationError_('開始', error);
    throw error;
  }
}

/**
 * 本ツールの通知ハンドラーに属するトリガーだけを削除する。
 * 削除後の実状態を設定シートに反映し、失敗時はエラーを記録して再送出する。
 * @returns {void}
 * @throws {Error} トリガー削除または状態更新の確認に失敗した場合
 * 副作用: 通知トリガーと設定シートの状態・実行結果を更新する。
 */
function stopAutomaticNotifications() {
  try {
    mnDeleteDailyNotificationTriggers_();
    if (mnRefreshTriggerStatus_()) {
      throw new Error('削除後も通知トリガーが残っています。');
    }
    mnSetRunResult_('自動通知を停止しました。');
  } catch (error) {
    mnRecordTriggerOperationError_('停止', error);
    throw error;
  }
}

/**
 * 設定された宛先へ確認メールを送り、ダイアログで成否を知らせる。
 * 自動通知の実行日時・結果・通知日時は変更しない。
 * @returns {void}
 * @throws {Error} 宛先不正またはMailAppの送信失敗時
 * 副作用: MailAppでメールを送信し、スプレッドシートUIに結果を表示する。
 */
function sendTestEmail() {
  try {
    var settings = mnReadSettings_();
    mnValidateEmail_(settings.email);
    MailApp.sendEmail({
      to: settings.email,
      subject: '【案件管理】テストメール',
      body: 'メール通知の設定を確認するためのテストメールです。'
    });
  } catch (error) {
    Logger.log('テストメール送信失敗: ' + error.message);
    SpreadsheetApp.getUi().alert('テストメール送信失敗: ' + error.message);
    throw error;
  }
  SpreadsheetApp.getUi().alert('テストメールを送信しました。');
}

/**
 * 日次通知を実行し、対象を種別ごとにまとめて一度だけ送信する。
 * CalendarAppで日本の祝日を取得し、ScriptLockとスクリプトプロパティで重複送信を抑止する。
 * @returns {void}
 * @throws {Error} 設定、祝日情報、メール送信などの処理に失敗した場合
 * 副作用: 実行状態をシートに記録し、必要に応じてMailAppからメールを送信する。
 */
function runDailyNotifications() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('別の通知処理が実行中のため、今回の処理をスキップしました。');
    return;
  }

  var now = new Date();
  try {
    mnSetLastRunTime_(now);
    var settings = mnReadSettings_();
    mnValidateSettings_(settings);

    var today = Utilities.formatDate(now, MN_TIME_ZONE, 'yyyy-MM-dd');
    var rows = mnReadApplications_();
    var followUpRows = rows.filter(function (row) {
      return row.status === '応募済';
    });
    var holidayKeys = mnGetHolidayKeys_(followUpRows, today);
    var classification = mnClassifyApplications(rows, today, settings, holidayKeys);

    classification.errors.forEach(function (message) {
      Logger.log(message);
    });

    if (classification.deadlines.length === 0 && classification.followUps.length === 0) {
      mnSetRunResult_(
        classification.errors.length > 0
          ? '通知対象なし（不正データ ' + classification.errors.length + ' 件を除外）'
          : '通知対象なし'
      );
      return;
    }

    var properties = PropertiesService.getScriptProperties();
    if (properties.getProperty('lastSuccessfulNotificationDate') === today) {
      mnSetRunResult_('本日の通知は送信済みのためスキップしました。');
      return;
    }

    MailApp.sendEmail({
      to: settings.email,
      subject: MN_SUBJECT,
      body: mnBuildEmailBody(classification, SpreadsheetApp.getActiveSpreadsheet().getUrl())
    });
    properties.setProperty('lastSuccessfulNotificationDate', today);
    mnSetLastNotificationTime_(now);
    mnSetRunResult_(
      '通知を送信しました。' +
        (classification.errors.length > 0
          ? '（不正データ ' + classification.errors.length + ' 件を除外）'
          : '')
    );
  } catch (error) {
    Logger.log('通知処理失敗: ' + error.message);
    mnSetRunResult_('エラー: ' + error.message);
    throw error;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 指定名のシートを取得し、存在しなければ新規作成する。
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet 対象スプレッドシート
 * @param {string} name シート名
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} 取得または作成したシート
 */
function mnGetOrCreateSheet_(spreadsheet, name) {
  return spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
}

/**
 * 既定値を空セルだけに設定し、数式セルを含む既存セルには書き込まない。
 * @param {GoogleAppsScript.Spreadsheet.Range} range 補完対象範囲
 * @param {Array<Array<*>>} defaults 範囲と同じ形の既定値
 * @returns {void}
 * 副作用: 数式のない空セルだけを更新する。
 */
function mnFillBlankCells_(range, defaults) {
  var values = range.getValues();
  var formulas = range.getFormulas();
  for (var row = 0; row < values.length; row++) {
    for (var column = 0; column < values[row].length; column++) {
      if (
        (values[row][column] === '' || values[row][column] === null) &&
        formulas[row][column] === ''
      ) {
        range.getCell(row + 1, column + 1).setValue(defaults[row][column]);
      }
    }
  }
}

/**
 * 設定シートから通知先と通知条件を読み取る。
 * @returns {{email:string, triggerHour:*, followUpBusinessDays:*, deadlineNoticeDays:*}} 設定値
 * @throws {Error} 設定シートが存在しない場合
 */
function mnReadSettings_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MN_SETTINGS_SHEET);
  if (!sheet) {
    throw new Error('設定シートがありません。initializeMailNotifier を実行してください。');
  }
  return {
    email: String(sheet.getRange('B2').getValue()).trim(),
    triggerHour: sheet.getRange('B3').getValue(),
    followUpBusinessDays: sheet.getRange('B4').getValue(),
    deadlineNoticeDays: sheet.getRange('B5').getValue()
  };
}

/**
 * 通知先、実行時間、日数設定を一括検証する。
 * @param {{email:string, triggerHour:*, followUpBusinessDays:*, deadlineNoticeDays:*}} settings 検証対象
 * @returns {void}
 * @throws {Error} いずれかの値が仕様外の場合
 */
function mnValidateSettings_(settings) {
  mnValidateEmail_(settings.email);
  mnValidateTriggerHour_(settings.triggerHour);
  if (!Number.isInteger(settings.followUpBusinessDays) || settings.followUpBusinessDays < 0) {
    throw new Error('フォロー通知基準営業日数は0以上の整数を設定してください。');
  }
  if (!Number.isInteger(settings.deadlineNoticeDays) || settings.deadlineNoticeDays < 1) {
    throw new Error('応募期限通知日数は1以上の整数を設定してください。');
  }
}

/**
 * メールアドレスの形式を検証する。
 * @param {string} email 検証する宛先
 * @returns {void}
 * @throws {Error} 未設定または形式不正の場合
 */
function mnValidateEmail_(email) {
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error('通知先メールアドレスが未設定または不正です。');
  }
}

/**
 * 時間主導型トリガーに指定する時刻を検証する。
 * @param {*} hour 0から23までの整数であるべき設定値
 * @returns {void}
 * @throws {Error} 整数以外または範囲外の場合
 */
function mnValidateTriggerHour_(hour) {
  if (!Number.isInteger(hour) || hour < 0 || hour > 23) {
    throw new Error('通知実行時間は0から23までの整数を設定してください。');
  }
}

/**
 * 案件管理シートのデータ行を読み、日付値を日付キーへ正規化する。
 * @returns {Object[]} 判定ロジック用の案件行
 * @throws {Error} 案件管理シートが存在しない場合
 */
function mnReadApplications_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MN_APPLICATION_SHEET);
  if (!sheet) {
    throw new Error('案件管理シートがありません。initializeMailNotifier を実行してください。');
  }
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }
  return sheet.getRange(2, 1, lastRow - 1, 8).getValues().map(function (values) {
    return {
      id: values[0],
      name: values[1],
      destination: values[2],
      dueDate: mnToDateKey_(values[3]),
      applicationDate: mnToDateKey_(values[4]),
      status: values[5],
      url: values[6],
      notes: values[7]
    };
  });
}

/**
 * シートの値をyyyy-MM-dd形式に変換する。
 * @param {*} value シートから取得した日付、空欄、または不正値
 * @returns {string} 日付キー。不正値は判定側で記録できるよう文字列化する。
 * 外部依存: Date値はUtilities.formatDateでAsia/Tokyoの日付に変換する。
 */
function mnToDateKey_(value) {
  if (value === '' || value === null) {
    return '';
  }
  if (!(value instanceof Date) || isNaN(value.getTime())) {
    return String(value);
  }
  return Utilities.formatDate(value, MN_TIME_ZONE, 'yyyy-MM-dd');
}

/**
 * 応募済案件に関係する期間の祝日を取得し、法定休日の日付だけ返す。
 * Googleの公開カレンダー説明欄の分類を利用し、未知の形式は失敗として扱う。
 * @param {Object[]} followUpRows 応募済案件
 * @param {string} today 実行日（yyyy-MM-dd）
 * @returns {string[]} 国民の祝日等の日付キー
 * @throws {Error} カレンダーがない、取得に失敗、または分類形式が未知の場合
 * 外部依存: CalendarAppでイベントを取得し、Utilitiesで日付を整形する。
 */
function mnGetHolidayKeys_(followUpRows, today) {
  if (followUpRows.length === 0) {
    return [];
  }
  var validDates = followUpRows
    .map(function (row) { return row.applicationDate; })
    .filter(function (dateKey) {
      return mnIsValidDateKey(dateKey) && dateKey < today;
    });
  if (validDates.length === 0) {
    return [];
  }

  var calendar = CalendarApp.getCalendarById(MN_HOLIDAY_CALENDAR_ID);
  if (!calendar) {
    throw new Error('日本の祝日カレンダーを取得できません。');
  }
  var startKey = validDates.sort()[0];
  var start = mnDateFromKey_(startKey);
  var end = new Date(mnDateFromKey_(today).getTime() + 24 * 60 * 60 * 1000);
  var events;
  try {
    events = calendar.getEvents(start, end);
  } catch (error) {
    throw new Error('日本の祝日情報を取得できません: ' + error.message);
  }
  return events
    .filter(function (event) {
      return mnIsJapanesePublicHolidayDescription(event.getDescription());
    })
    .map(function (event) {
      return Utilities.formatDate(event.getStartTime(), MN_TIME_ZONE, 'yyyy-MM-dd');
    });
}

/**
 * 日付キーの東京時間午前0時を表すDateを作る。
 * @param {string} dateKey 日付キー（yyyy-MM-dd）
 * @returns {Date} Asia/Tokyoの当日開始時刻
 */
function mnDateFromKey_(dateKey) {
  return new Date(dateKey + 'T00:00:00+09:00');
}

/**
 * 設定シートの稼働状態セルを更新する。
 * @param {string} status 表示する稼働状態
 * @returns {void}
 * 副作用: 設定シートのB7を書き換える。
 */
function mnSetStatus_(status) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MN_SETTINGS_SHEET);
  if (sheet) {
    sheet.getRange('B7').setValue(status);
  }
}

/**
 * 設定シートに自動通知の最終実行日時を記録する。
 * @param {Date} date 実行日時
 * @returns {void}
 * 副作用: 設定シートのB8を書き換える。
 */
function mnSetLastRunTime_(date) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MN_SETTINGS_SHEET);
  if (sheet) {
    sheet.getRange('B8').setValue(date);
  }
}

/**
 * 設定シートに直近処理の結果を記録する。
 * @param {string} result 利用者に表示する結果
 * @returns {void}
 * 副作用: 設定シートのB9を書き換える。
 */
function mnSetRunResult_(result) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MN_SETTINGS_SHEET);
  if (sheet) {
    sheet.getRange('B9').setValue(result);
  }
}

/**
 * 設定シートに最後に通知メールを送信した日時を記録する。
 * @param {Date} date 送信日時
 * @returns {void}
 * 副作用: 設定シートのB10を書き換える。
 */
function mnSetLastNotificationTime_(date) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MN_SETTINGS_SHEET);
  if (sheet) {
    sheet.getRange('B10').setValue(date);
  }
}

/**
 * プロジェクト内に本ツールの通知トリガーがあるか調べる。
 * @returns {boolean} 通知ハンドラーのトリガーが存在する場合はtrue
 * 外部依存: ScriptAppからトリガー一覧を取得する。
 */
function hasDailyNotificationTrigger_() {
  return ScriptApp.getProjectTriggers().some(function (trigger) {
    return trigger.getHandlerFunction() === MN_TRIGGER_HANDLER;
  });
}

/**
 * 実際のトリガー一覧に基づいて設定シートの稼働状態を更新する。
 * @returns {boolean} 通知トリガーが存在する場合はtrue
 * 副作用: ScriptAppと設定シートを参照・更新する。
 * @throws {Error} トリガー一覧またはシートの更新に失敗した場合
 */
function mnRefreshTriggerStatus_() {
  var active = hasDailyNotificationTrigger_();
  mnSetStatus_(active ? '稼働中' : '停止中');
  return active;
}

/**
 * トリガー操作失敗を記録し、可能な範囲で実状態と設定シートを同期する。
 * 状態確認や記録自体が失敗した場合もLoggerに残し、元の操作エラーを優先する。
 * @param {string} operation 失敗した操作（開始または停止）
 * @param {Error} error 発生した操作エラー
 * @returns {void}
 * 副作用: Loggerと設定シートにエラー、稼働状態を記録する。
 */
function mnRecordTriggerOperationError_(operation, error) {
  Logger.log('自動通知トリガー' + operation + '失敗: ' + error.message);
  try {
    mnRefreshTriggerStatus_();
  } catch (statusError) {
    Logger.log('トリガー状態を確認できません: ' + statusError.message);
    try {
      mnSetStatus_('状態確認エラー');
    } catch (writeError) {
      Logger.log('稼働状態を更新できません: ' + writeError.message);
    }
  }
  try {
    mnSetRunResult_('自動通知トリガー' + operation + '失敗: ' + error.message);
  } catch (writeError) {
    Logger.log('トリガー操作結果を記録できません: ' + writeError.message);
  }
}

/**
 * 本ツールのハンドラーに一致するトリガーだけをすべて削除する。
 * @returns {void}
 * @throws {Error} トリガー一覧の取得または削除に失敗した場合
 * 副作用: ScriptAppから本ツールの時間主導型トリガーを削除する。
 */
function mnDeleteDailyNotificationTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === MN_TRIGGER_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}
