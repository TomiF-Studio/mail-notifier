/**
 * GASサービス連携の振る舞いをNode.js上で検証するテスト。
 * Sheets、Calendar、MailApp、ScriptApp等をインメモリのモックに置き換え、外部送信を行わない。
 */

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const sources = [
  fs.readFileSync(path.join(__dirname, '../src/NotificationLogic.js'), 'utf8'),
  fs.readFileSync(path.join(__dirname, '../src/MailNotifier.js'), 'utf8')
].join('\n');

/**
 * テスト対象コードを実行するGASサービスのモック環境を作る。
 * @param {Object} [options] 日付固定や各サービスの失敗を指定する設定
 * @param {string} [options.now] 固定する現在日時
 * @param {boolean} [options.failMail] MailAppの送信を失敗させる
 * @param {boolean} [options.failTriggerCreate] トリガー登録を失敗させる
 * @param {boolean} [options.failTriggerDelete] トリガー削除を失敗させる
 * @param {boolean} [options.failHolidayFetch] 祝日イベント取得を失敗させる
 * @param {Object[]} [options.holidayEvents] モックする祝日カレンダーイベント
 * @returns {Object} GAS実行コンテキストと状態確認用のモック
 */
function createHarness(options = {}) {
  const sheets = new Map();
  const messages = [];
  const logs = [];
  const alerts = [];
  const properties = new Map();
  const triggers = [];
  const spreadsheet = {
    getSheetByName(name) {
      return sheets.get(name) || null;
    },
    insertSheet(name) {
      const sheet = createSheet();
      sheets.set(name, sheet);
      return sheet;
    },
    getUrl() {
      return 'https://docs.google.com/spreadsheets/d/example';
    }
  };

  /**
   * 数式と値を分けて保持する、テスト用Spreadsheet Sheetモックを作る。
   * @returns {Object} 使用するRange操作を備えたシートモック
   */
  function createSheet() {
    const cells = new Map();
    const formulas = new Map();
    return {
      getRange(row, column, rowCount = 1, columnCount = 1) {
        if (typeof row === 'string') {
          const match = row.match(/^([A-Z]+)(\d+)(?::([A-Z]+))?$/);
          if (!match) throw new Error('Unsupported range: ' + row);
          row = Number(match[2]);
          column = columnNumber(match[1]);
          if (match[3]) {
            columnCount = columnNumber(match[3]) - column + 1;
            rowCount = 100 - row + 1;
          }
        }
        return {
          getCell(rowOffset, columnOffset) {
            const cellRow = row + rowOffset - 1;
            const cellColumn = column + columnOffset - 1;
            return {
              setValue(value) {
                cells.set(cellRow + ',' + cellColumn, value);
                formulas.delete(cellRow + ',' + cellColumn);
              }
            };
          },
          getValue() {
            return cells.get(row + ',' + column) ?? '';
          },
          setValue(value) {
            cells.set(row + ',' + column, value);
            formulas.delete(row + ',' + column);
          },
          getValues() {
            return Array.from({ length: rowCount }, (_, r) =>
              Array.from({ length: columnCount }, (_, c) =>
                cells.get((row + r) + ',' + (column + c)) ?? ''
              )
            );
          },
          getFormulas() {
            return Array.from({ length: rowCount }, (_, r) =>
              Array.from({ length: columnCount }, (_, c) =>
                formulas.get((row + r) + ',' + (column + c)) ?? ''
              )
            );
          },
          setValues(values) {
            values.forEach((valuesRow, r) => valuesRow.forEach((value, c) => {
              cells.set((row + r) + ',' + (column + c), value);
              formulas.delete((row + r) + ',' + (column + c));
            }));
          },
          setNumberFormat() {},
          setDataValidation() {}
        };
      },
      setFormula(row, column, formula, value = '') {
        cells.set(row + ',' + column, value);
        formulas.set(row + ',' + column, formula);
      },
      getLastRow() {
        return Math.max(0, ...Array.from(cells.keys(), (key) => Number(key.split(',')[0])));
      },
      getMaxRows() {
        return 100;
      },
      setFrozenRows() {},
      setColumnWidths() {},
      setColumnWidth() {}
    };
  }

  /**
   * A1列記号を1始まりの列番号に変換する。
   * @param {string} letters 列記号（例: A、AB）
   * @returns {number} 1始まりの列番号
   */
  function columnNumber(letters) {
    return letters.split('').reduce((value, letter) =>
      value * 26 + letter.charCodeAt(0) - 64, 0
    );
  }

  /**
   * 指定セルに値を設定するテスト用ヘルパー。
   * @param {string} sheetName シート名
   * @param {number} row 1始まりの行番号
   * @param {number} column 1始まりの列番号
   * @param {*} value セルに設定する値
   * @returns {void}
   */
  function setCell(sheetName, row, column, value) {
    if (!sheets.has(sheetName)) sheets.set(sheetName, createSheet());
    sheets.get(sheetName).getRange(row, column).setValue(value);
  }

  /**
   * 指定セルの値を取得するテスト用ヘルパー。
   * @param {string} sheetName シート名
   * @param {number} row 1始まりの行番号
   * @param {number} column 1始まりの列番号
   * @returns {*} セル値
   */
  function getCell(sheetName, row, column) {
    return sheets.get(sheetName).getRange(row, column).getValue();
  }

  /**
   * 実行日を固定するDateモック。引数なしのnew Date()だけ既定日時を返す。
   */
  const realDate = Date;
  class FixedDate extends realDate {
    constructor(...args) {
      super(...(args.length ? args : [options.now || '2026-03-10T03:00:00Z']));
    }
  }

  const context = {
    Date: FixedDate,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => spreadsheet,
      getUi: () => ({ alert: (message) => alerts.push(message) }),
      newDataValidation: () => ({
        requireValueInList() { return this; },
        setAllowInvalid() { return this; },
        build() { return {}; }
      })
    },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger(trigger) {
        if (options.failTriggerDelete) throw new Error('trigger deletion failed');
        const index = triggers.indexOf(trigger);
        if (index >= 0) triggers.splice(index, 1);
      },
      newTrigger(handler) {
        const trigger = { handler };
        const builder = {
          timeBased() { return builder; },
          atHour(hour) { trigger.hour = hour; return builder; },
          everyDays(days) { trigger.days = days; return builder; },
          inTimezone(timeZone) { trigger.timeZone = timeZone; return builder; },
          create() {
            if (options.failTriggerCreate) throw new Error('trigger creation failed');
            trigger.getHandlerFunction = () => trigger.handler;
            triggers.push(trigger);
            return trigger;
          }
        };
        return builder;
      }
    },
    MailApp: {
      sendEmail(message) {
        if (options.failMail) throw new Error('mail unavailable');
        messages.push(message);
      }
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => true,
        releaseLock() {}
      })
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (key) => properties.get(key) ?? null,
        setProperty: (key, value) => properties.set(key, value)
      })
    },
    CalendarApp: {
      getCalendarById: () => options.missingHolidayCalendar
        ? null
        : ({
            getEvents() {
              if (options.failHolidayFetch) throw new Error('calendar unavailable');
              return options.holidayEvents || [];
            }
          })
    },
    Utilities: {
      formatDate(date, timeZone, format) {
        const parts = new Intl.DateTimeFormat('en-CA', {
          timeZone,
          year: 'numeric',
          month: '2-digit',
          day: '2-digit'
        }).formatToParts(date);
        const values = Object.fromEntries(parts.map((part) => [part.type, part.value]));
        if (format === 'yyyy-MM-dd') {
          return `${values.year}-${values.month}-${values.day}`;
        }
        throw new Error('Unsupported date format: ' + format);
      }
    },
    Logger: { log: (message) => logs.push(message) },
    console
  };
  vm.createContext(context);
  vm.runInContext(sources, context);

  setCell('設定', 2, 2, 'user@example.com');
  setCell('設定', 3, 2, 9);
  setCell('設定', 4, 2, 10);
  setCell('設定', 5, 2, 1);
  setCell('案件管理', 1, 1, '案件ID');

  return {
    context,
    messages,
    logs,
    alerts,
    properties,
    triggers,
    setCell,
    setFormula: (sheetName, row, column, formula, value) => {
      if (!sheets.has(sheetName)) sheets.set(sheetName, createSheet());
      sheets.get(sheetName).setFormula(row, column, formula, value);
    },
    getCell,
    sheets
  };
}

/**
 * 開始を繰り返しても本ツールのトリガーが一つに保たれ、停止が他のトリガーを消さない。
 * @returns {void}
 */
test('トリガー開始は重複を作らず時刻変更を反映し、停止は本ツール分だけ削除', () => {
  const harness = createHarness();
  const unrelated = { getHandlerFunction: () => 'anotherHandler' };
  harness.triggers.push(unrelated);

  harness.context.startAutomaticNotifications();
  harness.context.startAutomaticNotifications();
  assert.equal(harness.triggers.filter((trigger) => trigger.handler === 'runDailyNotifications').length, 1);

  harness.setCell('設定', 3, 2, 16);
  harness.context.startAutomaticNotifications();
  const ownTrigger = harness.triggers.find((trigger) => trigger.handler === 'runDailyNotifications');
  assert.equal(ownTrigger.hour, 16);
  assert.equal(ownTrigger.timeZone, 'Asia/Tokyo');

  harness.context.stopAutomaticNotifications();
  assert.deepEqual(harness.triggers, [unrelated]);
});

/**
 * 初期化の複数回実行で、ユーザーが入力した設定値と案件内容が保持される。
 * @returns {void}
 */
test('初期化の再実行で入力済み設定と案件データを保持する', () => {
  const harness = createHarness();
  harness.setCell('設定', 2, 2, 'existing@example.com');
  harness.setCell('案件管理', 2, 2, '保存済み案件');

  harness.context.initializeMailNotifier();
  harness.context.initializeMailNotifier();

  assert.equal(harness.getCell('設定', 2, 2), 'existing@example.com');
  assert.equal(harness.getCell('案件管理', 2, 2), '保存済み案件');
  assert.equal(harness.getCell('設定', 3, 2), 9);
  assert.equal(harness.getCell('案件管理', 1, 6), 'ステータス');
});

/**
 * 値が空文字になる既存数式を、初期値補完で定数に置き換えないことを確認する。
 * @returns {void}
 */
test('初期化の再実行でも空文字を返す既存数式を保持する', () => {
  const harness = createHarness();
  harness.setFormula('案件管理', 1, 2, '=""', '');

  harness.context.initializeMailNotifier();
  harness.context.initializeMailNotifier();

  assert.equal(harness.getCell('案件管理', 1, 2), '');
  assert.equal(harness.sheets.get('案件管理').getRange(1, 2).getFormulas()[0][0], '=""');
});

/**
 * 設定検証に失敗した場合、稼働中トリガーを含むトリガー一覧に変更がない。
 * @returns {void}
 */
test('不正な通知設定ではトリガーを登録・削除しない', () => {
  const harness = createHarness();
  const existing = { getHandlerFunction: () => 'runDailyNotifications' };
  harness.triggers.push(existing);
  harness.setCell('設定', 4, 2, -1);

  assert.throws(() => harness.context.startAutomaticNotifications(), /営業日数/);
  assert.deepEqual(harness.triggers, [existing]);
  assert.match(harness.getCell('設定', 9, 2), /開始失敗/);
});

/**
 * 登録失敗なら停止中、削除失敗なら稼働中と実状態に合わせ、エラーをシートに記録する。
 * @returns {void}
 */
test('トリガー登録・削除失敗時は実状態を表示し、エラーを記録する', () => {
  const failedStart = createHarness({ failTriggerCreate: true });
  assert.throws(() => failedStart.context.startAutomaticNotifications(), /creation failed/);
  assert.equal(failedStart.getCell('設定', 7, 2), '停止中');
  assert.match(failedStart.getCell('設定', 9, 2), /開始失敗/);

  const failedStop = createHarness({ failTriggerDelete: true });
  failedStop.triggers.push({ getHandlerFunction: () => 'runDailyNotifications' });
  assert.throws(() => failedStop.context.stopAutomaticNotifications(), /deletion failed/);
  assert.equal(failedStop.getCell('設定', 7, 2), '稼働中');
  assert.match(failedStop.getCell('設定', 9, 2), /停止失敗/);
});

/**
 * 同日の正常送信を抑止し、メール送信失敗を成功日時として保存しないことを確認する。
 * @returns {void}
 */
test('同一日の正常通知は再送せず、送信失敗は成功日時を記録しない', () => {
  const harness = createHarness();
  harness.setCell('案件管理', 2, 1, 'A-1');
  harness.setCell('案件管理', 2, 2, '案件A');
  harness.setCell('案件管理', 2, 3, '応募先A');
  harness.setCell('案件管理', 2, 4, '2026-03-11');
  harness.setCell('案件管理', 2, 6, '未応募');

  harness.context.runDailyNotifications();
  harness.context.runDailyNotifications();

  assert.equal(harness.messages.length, 1);
  assert.equal(harness.properties.get('lastSuccessfulNotificationDate'), '2026-03-10');
  assert.match(harness.getCell('設定', 9, 2), /送信済み/);

  const failed = createHarness({ failMail: true });
  failed.setCell('案件管理', 2, 1, 'A-1');
  failed.setCell('案件管理', 2, 2, '案件A');
  failed.setCell('案件管理', 2, 3, '応募先A');
  failed.setCell('案件管理', 2, 4, '2026-03-11');
  failed.setCell('案件管理', 2, 6, '未応募');

  assert.throws(() => failed.context.runDailyNotifications(), /MailApp|mail unavailable/);
  assert.equal(failed.properties.has('lastSuccessfulNotificationDate'), false);
  assert.match(failed.getCell('設定', 9, 2), /エラー/);
});

/**
 * 分類結果が空ならMailAppを呼び出さず、正常終了結果を記録する。
 * @returns {void}
 */
test('通知対象が0件ならメールを送信しない', () => {
  const harness = createHarness();
  harness.context.runDailyNotifications();
  assert.equal(harness.messages.length, 0);
  assert.equal(harness.getCell('設定', 9, 2), '通知対象なし');
});

/**
 * CalendarAppの取得失敗で処理を中止し、メール送信前にエラーを表示する。
 * @returns {void}
 */
test('祝日情報取得に失敗した場合は通知を送らずエラーを記録する', () => {
  const harness = createHarness({ failHolidayFetch: true });
  harness.setCell('案件管理', 2, 1, 'A-1');
  harness.setCell('案件管理', 2, 2, '案件A');
  harness.setCell('案件管理', 2, 3, '応募先A');
  harness.setCell('案件管理', 2, 5, '2026-02-02');
  harness.setCell('案件管理', 2, 6, '応募済');

  assert.throws(() => harness.context.runDailyNotifications(), /祝日情報を取得できません/);
  assert.equal(harness.messages.length, 0);
  assert.match(harness.getCell('設定', 9, 2), /calendar unavailable/);
});

/**
 * カレンダーイベントの説明区分を実際の通知処理に通し、祝日だけを休日扱いする。
 * @returns {void}
 */
test('祝日カレンダーの行事は営業日から除外せず、法定祝日は除外する', () => {
  /**
   * 指定説明のカレンダーイベントを作る。
   * @param {string} description カレンダーイベントの説明
   * @returns {Object} CalendarEventの必要なメソッドを持つモック
   */
  const event = (description) => ({
    getDescription: () => description,
    getStartTime: () => new Date('2026-03-20T00:00:00Z')
  });
  /**
   * 指定イベント説明を使って、基準日到達済みの応募案件を含む環境を用意する。
   * @param {string} description カレンダーイベントの説明
   * @returns {Object} 通知結果を確認できるテスト環境
   */
  const createFollowUpHarness = (description) => {
    const harness = createHarness({
      now: '2026-03-20T03:00:00Z',
      holidayEvents: [event(description)]
    });
    harness.setCell('案件管理', 2, 1, 'A-1');
    harness.setCell('案件管理', 2, 2, '案件A');
    harness.setCell('案件管理', 2, 3, '応募先A');
    harness.setCell('案件管理', 2, 5, '2026-03-02');
    harness.setCell('案件管理', 2, 6, '応募済');
    return harness;
  };

  const observance = createFollowUpHarness('祭日\\n七夕');
  observance.context.runDailyNotifications();
  assert.equal(observance.messages.length, 1);

  const publicHoliday = createFollowUpHarness('祝日');
  publicHoliday.context.runDailyNotifications();
  assert.equal(publicHoliday.messages.length, 0);
});

/**
 * テストメールの成否をダイアログで知らせ、自動実行情報を変更しない。
 * @returns {void}
 */
test('テストメールは自動通知の実行情報を変更せずダイアログで結果を知らせる', () => {
  const harness = createHarness();
  harness.setCell('設定', 8, 2, '最終実行日時');
  harness.setCell('設定', 9, 2, '最終実行結果');
  harness.setCell('設定', 10, 2, '最終通知日時');
  harness.context.sendTestEmail();
  assert.equal(harness.messages.length, 1);
  assert.equal(harness.messages[0].subject, '【案件管理】テストメール');
  assert.equal(harness.properties.has('lastSuccessfulNotificationDate'), false);
  assert.deepEqual(harness.alerts, ['テストメールを送信しました。']);
  assert.equal(harness.getCell('設定', 8, 2), '最終実行日時');
  assert.equal(harness.getCell('設定', 9, 2), '最終実行結果');
  assert.equal(harness.getCell('設定', 10, 2), '最終通知日時');

  const failed = createHarness({ failMail: true });
  failed.setCell('設定', 9, 2, '既存結果');
  assert.throws(() => failed.context.sendTestEmail(), /mail unavailable/);
  assert.equal(failed.getCell('設定', 9, 2), '既存結果');
  assert.match(failed.alerts[0], /送信失敗/);
});
