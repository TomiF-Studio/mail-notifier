/**
 * 通知判定に必要な日付処理、営業日計算、対象分類、本文生成を提供する。
 * GASサービスには依存せず、祝日の日付キーなどを引数で受け取る純粋処理をまとめる。
 */

/**
 * yyyy-MM-dd形式の日付キーが実在する日付か検証する。
 * @param {string} value 検証する日付キー
 * @returns {boolean} 形式と暦日の両方が正しい場合はtrue
 */
function mnIsValidDateKey(value) {
  if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    return false;
  }
  var date = new Date(value + "T00:00:00Z");
  return !isNaN(date.getTime()) && date.toISOString().slice(0, 10) === value;
}

/**
 * 日付キーに暦日数を加えた日付キーを返す。
 * @param {string} dateKey 基準日（yyyy-MM-dd）
 * @param {number} days 加算する日数。負数は過去方向
 * @returns {string} 加算後の日付キー
 */
function mnAddDays(dateKey, days) {
  var date = new Date(dateKey + "T00:00:00Z");
  date.setUTCDate(date.getUTCDate() + days);
  return date.toISOString().slice(0, 10);
}

/**
 * 土日と指定された祝日を除外して営業日か判定する。
 * @param {string} dateKey 判定する日付キー
 * @param {string[]|Set<string>} holidayKeys 国民の祝日等の日付キー
 * @returns {boolean} 営業日の場合はtrue
 * @throws {Error} 日付キーが不正な場合
 */
function mnIsBusinessDay(dateKey, holidayKeys) {
  if (!mnIsValidDateKey(dateKey)) {
    throw new Error("営業日判定に不正な日付が指定されました。");
  }
  var holidays =
    holidayKeys instanceof Set ? holidayKeys : new Set(holidayKeys);
  var dayOfWeek = new Date(dateKey + "T00:00:00Z").getUTCDay();
  return dayOfWeek !== 0 && dayOfWeek !== 6 && !holidays.has(dateKey);
}

/**
 * 応募日の翌日から終了日までの営業日数を数える。
 * 応募当日は0営業日とする業務仕様に合わせ、開始日は計算に含めない。
 * @param {string} startDate 応募日（yyyy-MM-dd）
 * @param {string} endDate 経過日数を求める日（yyyy-MM-dd）
 * @param {string[]|Set<string>} holidayKeys 国民の祝日等の日付キー
 * @returns {number} 経過営業日数
 * @throws {Error} いずれかの日付キーが不正な場合
 */
function mnBusinessDaysElapsed(startDate, endDate, holidayKeys) {
  if (!mnIsValidDateKey(startDate) || !mnIsValidDateKey(endDate)) {
    throw new Error("営業日計算に不正な日付が指定されました。");
  }

  var holidays =
    holidayKeys instanceof Set ? holidayKeys : new Set(holidayKeys);
  var current = mnAddDays(startDate, 1);
  var count = 0;
  while (current <= endDate) {
    if (mnIsBusinessDay(current, holidays)) {
      count++;
    }
    current = mnAddDays(current, 1);
  }
  return count;
}

/**
 * 案件行を応募期限通知・応募後フォロー通知・データエラーに分類する。
 * 期限通知は暦日、フォロー通知は営業日数と実行日の営業日判定を使う。
 * @param {Object[]} rows 案件シートから正規化した行データ
 * @param {string} today 実行日（yyyy-MM-dd）
 * @param {{followUpBusinessDays:number, deadlineNoticeDays:number}} settings 通知条件
 * @param {string[]|Set<string>} holidayKeys 国民の祝日等の日付キー
 * @returns {{deadlines:Object[], followUps:Object[], errors:string[]}} 分類結果
 * @throws {Error} 実行日が不正な場合
 */
function mnClassifyApplications(rows, today, settings, holidayKeys) {
  if (!mnIsValidDateKey(today)) {
    throw new Error("実行日に不正な日付が指定されました。");
  }

  var deadlines = [];
  var followUps = [];
  var errors = [];
  var holidays = new Set(holidayKeys);

  rows.forEach(function (row, index) {
    if (row.status === "未応募" || row.status === "応募前確認中") {
      if (row.dueDate === "" || row.dueDate === null) {
        return;
      }
      if (!mnIsValidDateKey(row.dueDate)) {
        errors.push("行 " + (index + 2) + ": 応募期限が不正です。");
        return;
      }
      if (row.dueDate === mnAddDays(today, settings.deadlineNoticeDays)) {
        deadlines.push(row);
      }
      return;
    }

    if (row.status !== "応募済") {
      return;
    }
    if (!mnIsValidDateKey(row.applicationDate)) {
      errors.push(
        "行 " + (index + 2) + ": 応募済案件の応募日が未入力または不正です。",
      );
      return;
    }
    var elapsed = mnBusinessDaysElapsed(row.applicationDate, today, holidays);
    if (
      elapsed > settings.followUpBusinessDays &&
      mnIsBusinessDay(today, holidays)
    ) {
      followUps.push(Object.assign({}, row, { elapsedBusinessDays: elapsed }));
    }
  });

  return { deadlines: deadlines, followUps: followUps, errors: errors };
}

/**
 * Googleの日本の祝日カレンダーの説明欄から法定休日かを判定する。
 * 「祝日」は国民の祝日等、「祭日」は行事として扱い、未知の形式は安全のため失敗させる。
 * @param {string} description カレンダーイベントの説明
 * @returns {boolean} 国民の祝日等を示す説明ならtrue
 * @throws {Error} 説明が欠落または未知の形式の場合
 */
function mnIsJapanesePublicHolidayDescription(description) {
  if (typeof description !== "string") {
    throw new Error("祝日カレンダーの分類情報を判定できません。");
  }
  var marker = description.trim();
  if (marker === "祝日") {
    return true;
  }
  if (marker.indexOf("祭日") === 0) {
    return false;
  }
  throw new Error("祝日カレンダーの分類情報が想定外です。");
}

/**
 * 分類済み案件から通知メール本文を組み立てる。
 * 対象のない通知区分は省略し、末尾に案件管理シートのURLを付ける。
 * @param {{deadlines:Object[], followUps:Object[]}} classification 通知対象の分類結果
 * @param {string} spreadsheetUrl 案件管理スプレッドシートのURL
 * @returns {string} メール本文
 */
function mnBuildEmailBody(classification, spreadsheetUrl) {
  var sections = [];

  if (classification.deadlines.length > 0) {
    var deadlineLines = ["【応募期限のお知らせ】"];
    classification.deadlines.forEach(function (row) {
      deadlineLines.push(
        "案件ID: " + row.id,
        "案件名: " + row.name,
        "応募先: " + row.destination,
        "応募期限: " + row.dueDate,
      );
      if (row.url) {
        deadlineLines.push("案件URL: " + row.url);
      }
      deadlineLines.push("");
    });
    sections.push(deadlineLines.join("\n").trim());
  }

  if (classification.followUps.length > 0) {
    var followUpLines = ["【応募後フォローのお知らせ】"];
    classification.followUps.forEach(function (row) {
      followUpLines.push(
        "案件ID: " + row.id,
        "案件名: " + row.name,
        "応募先: " + row.destination,
        "応募日: " + row.applicationDate,
        "経過営業日数: " + row.elapsedBusinessDays,
      );
      if (row.url) {
        followUpLines.push("案件URL: " + row.url);
      }
      followUpLines.push("");
    });
    sections.push(followUpLines.join("\n").trim());
  }

  sections.push("案件管理スプレッドシート: " + spreadsheetUrl);
  return sections.join("\n\n");
}
