/**
 * NotificationLogic.jsの純粋関数をNode.js上で検証するテスト。
 * GASサービスや実メール送信を使わず、固定した日付と祝日データで判定を再現する。
 */

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const source = fs.readFileSync(
  path.join(__dirname, '../src/NotificationLogic.js'),
  'utf8'
);
const logic = vm.runInNewContext(
  source + '\n({ mnIsValidDateKey, mnAddDays, mnIsBusinessDay, mnBusinessDaysElapsed, mnClassifyApplications, mnIsJapanesePublicHolidayDescription, mnBuildEmailBody })',
  { Set, Date, Object, Error, isNaN }
);

const settings = { followUpBusinessDays: 10, deadlineNoticeDays: 1 };

/**
 * テスト用の案件行を既定値付きで作る。
 * @param {Object} overrides 既定値を置き換える案件フィールド
 * @returns {Object} 通知判定に渡す案件行
 */
function application(overrides = {}) {
  return {
    id: 'A-1',
    name: '案件A',
    destination: '応募先A',
    dueDate: '',
    applicationDate: '',
    status: '未応募',
    url: '',
    ...overrides
  };
}

/**
 * 期限通知が期限の前日だけに限定され、空欄や期限当日以降を含めないことを確認する。
 * @returns {void}
 */
test('応募期限は前日だけ対象になり、当日・期限超過・空欄は対象外', () => {
  const rows = [
    application({ id: 'before', dueDate: '2026-03-11' }),
    application({ id: 'today', dueDate: '2026-03-10' }),
    application({ id: 'past', dueDate: '2026-03-09' }),
    application({ id: 'blank' })
  ];

  const result = logic.mnClassifyApplications(rows, '2026-03-10', settings, []);

  assert.deepEqual(Array.from(result.deadlines, (row) => row.id), ['before']);
});

/**
 * 期限通知は営業日計算を使わず、週末や祝日も暦日どおり対象にすることを確認する。
 * @returns {void}
 */
test('応募期限は土日・祝日でも暦日で通知する', () => {
  const result = logic.mnClassifyApplications(
    [application({ dueDate: '2026-01-04' })],
    '2026-01-03',
    settings,
    ['2026-01-04']
  );
  assert.equal(result.deadlines.length, 1);
});

/**
 * 経過営業日数が十分でも、実行日が週末または平日の祝日ならフォローしないことを確認する。
 * @returns {void}
 */
test('フォロー通知は土曜日・日曜日・平日の祝日には行わない', () => {
  const row = application({
    status: '応募済',
    applicationDate: '2026-03-02'
  });
  const thresholds = { followUpBusinessDays: 0, deadlineNoticeDays: 1 };

  [
    ['2026-03-14', []],
    ['2026-03-15', []],
    ['2026-03-20', ['2026-03-20']]
  ].forEach(([today, holidays]) => {
    const result = logic.mnClassifyApplications([row], today, thresholds, holidays);
    assert.equal(result.followUps.length, 0, today);
  });
});

/**
 * 休日実行時も応募期限通知が抑止されないことを週末・祝日の両方で確認する。
 * @returns {void}
 */
test('休日でも応募期限通知を行う', () => {
  const thresholds = { followUpBusinessDays: 10, deadlineNoticeDays: 1 };
  const weekendResult = logic.mnClassifyApplications(
    [application({ dueDate: '2026-03-15' })],
    '2026-03-14',
    thresholds,
    []
  );
  const holidayResult = logic.mnClassifyApplications(
    [application({ dueDate: '2026-03-21' })],
    '2026-03-20',
    thresholds,
    ['2026-03-20']
  );
  assert.equal(weekendResult.deadlines.length, 1);
  assert.equal(holidayResult.deadlines.length, 1);
});

/**
 * 基準値10営業日の前後で、11営業日目だけがフォロー対象となることを確認する。
 * @returns {void}
 */
test('フォロー通知は10営業日を超えた11営業日目から対象', () => {
  const result = logic.mnClassifyApplications(
    [
      application({ id: 'nine', status: '応募済', applicationDate: '2026-02-04' }),
      application({ id: 'ten', status: '応募済', applicationDate: '2026-02-03' }),
      application({ id: 'eleven', status: '応募済', applicationDate: '2026-02-02' })
    ],
    '2026-02-17',
    settings,
    []
  );
  assert.deepEqual(Array.from(result.followUps, (row) => row.id), ['eleven']);
  assert.equal(
    logic.mnBusinessDaysElapsed('2026-02-04', '2026-02-17', []),
    9
  );
  assert.equal(
    logic.mnBusinessDaysElapsed('2026-02-03', '2026-02-17', []),
    10
  );
  assert.equal(result.followUps[0].elapsedBusinessDays, 11);
});

/**
 * 応募当日を0日とし、週末・祝日・月またぎ・年またぎを計算から除くことを確認する。
 * @returns {void}
 */
test('応募当日は0営業日で、土日・祝日と日付境界を正しく除外する', () => {
  assert.equal(logic.mnBusinessDaysElapsed('2026-01-01', '2026-01-01', []), 0);
  assert.equal(
    logic.mnBusinessDaysElapsed(
      '2025-12-30',
      '2026-01-06',
      ['2026-01-01', '2026-01-02']
    ),
    3
  );
  assert.equal(logic.mnBusinessDaysElapsed('2026-02-27', '2026-03-02', []), 1);
});

/**
 * 応募日が未入力・不正な行を記録し、応募済以外のステータスを対象外にする。
 * @returns {void}
 */
test('不正な応募日は除外理由に記録され、ステータス変更済み案件は通知しない', () => {
  const result = logic.mnClassifyApplications(
    [
      application({ status: '応募済', applicationDate: '' }),
      application({ status: '選考中', applicationDate: '2025-01-01' }),
      application({ status: '応募済', applicationDate: '2025-02-30' })
    ],
    '2026-01-01',
    settings,
    []
  );
  assert.equal(result.followUps.length, 0);
  assert.equal(result.errors.length, 2);
});

/**
 * 設定値の変更が期限日数とフォロー基準に反映され、不正期限が除外されることを確認する。
 * @returns {void}
 */
test('不正な応募期限を除外し、変更した通知条件を判定に反映する', () => {
  const result = logic.mnClassifyApplications(
    [
      application({ dueDate: '2026-02-30' }),
      application({ id: 'configured-deadline', dueDate: '2026-01-29' }),
      application({ status: '応募済', applicationDate: '2026-01-01' })
    ],
    '2026-01-15',
    { followUpBusinessDays: 9, deadlineNoticeDays: 14 },
    []
  );
  assert.deepEqual(Array.from(result.deadlines, (row) => row.id), ['configured-deadline']);
  assert.equal(result.followUps.length, 1);
  assert.equal(result.errors.length, 1);
});

/**
 * 両区分の案件を一つの本文にまとめ、該当しない区分と未登録URLを省略する。
 * @returns {void}
 */
test('複数通知の本文をまとめ、空セクションを省略してスプレッドシートURLを付ける', () => {
  const body = logic.mnBuildEmailBody({
    deadlines: [application({ dueDate: '2026-04-01', url: 'https://example.test/a' })],
    followUps: [
      application({
        status: '応募済',
        applicationDate: '2026-03-01',
        elapsedBusinessDays: 11
      })
    ]
  }, 'https://docs.google.com/spreadsheets/d/example');

  assert.match(body, /【応募期限のお知らせ】/);
  assert.match(body, /【応募後フォローのお知らせ】/);
  assert.match(body, /経過営業日数: 11/);
  assert.match(body, /案件URL: https:\/\/example\.test\/a/);
  assert.match(body, /https:\/\/docs\.google\.com\/spreadsheets\/d\/example/);

  const deadlineOnly = logic.mnBuildEmailBody(
    { deadlines: [application({ dueDate: '2026-04-01' })], followUps: [] },
    'sheet-url'
  );
  assert.doesNotMatch(deadlineOnly, /応募後フォローのお知らせ/);
});

/**
 * ISO日付としての妥当性、うるう日、年末からの加算、祝日判定を確認する。
 * @returns {void}
 */
test('日付キーの厳密な検証と年またぎ加算', () => {
  assert.equal(logic.mnIsValidDateKey('2024-02-29'), true);
  assert.equal(logic.mnIsValidDateKey('2025-02-29'), false);
  assert.equal(logic.mnAddDays('2025-12-31', 1), '2026-01-01');
  assert.equal(logic.mnIsBusinessDay('2026-03-20', ['2026-03-20']), false);
});

/**
 * Googleカレンダーの説明欄で行事と国民の祝日を区別し、未知の形式は失敗させる。
 * @returns {void}
 */
test('祝日カレンダーの分類情報から国民の祝日のみを特定する', () => {
  assert.equal(logic.mnIsJapanesePublicHolidayDescription('祝日'), true);
  assert.equal(logic.mnIsJapanesePublicHolidayDescription('祭日\\n七夕'), false);
  assert.throws(
    () => logic.mnIsJapanesePublicHolidayDescription('不明'),
    /想定外/
  );
});
