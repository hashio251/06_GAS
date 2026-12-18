
/* ==============================
  基本設定
============================== */

const SPREADSHEET_ID = "転記したいシートURLに書き換え";
const USER_NAME = "SS内に記載されている自分の名前に書き換え";
const GITHUB_ORG = "github.com/組織名に書き換え/プロジェクト名に書き換え";
const TIMEZONE = "Asia/Tokyo";
const WAKATIME_API = "https://api.wakatime.com/api/v1"; // WakatimeApiKeyについては、セキュリティ向上のため、別途GASの設定から環境変数として設定をするのでここでは書き換え不要


/* ==============================
  メイン処理
============================== */

function syncWakaTime() {

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {

    // 前日の日付を取得
    const targetDate = getYesterday();

    // API用の日付（2026-12-16）
    const apiDate = Utilities.formatDate(
      targetDate,
      TIMEZONE,
      "yyyy-MM-dd"
    );

    // シート検索用の日付（12/16）
    const monthDay = Utilities.formatDate(
      targetDate,
      TIMEZONE,
      "M/d"
    );

    // 入力対象セルの取得
    const targetCell = findTargetCell(
      monthDay,
      apiDate
    );

    // 対象プロジェクトの取得
    const projects = getTargetProjects();

    // 前日の稼動時間を秒数で取得
    const seconds = getCodingSeconds(
      apiDate,
      projects
    );

    // 稼動時間を反映
    updateWorkingTime(targetCell, seconds);

    console.log(`対象日：${apiDate}`);
    console.log(`対象シート：${targetCell.getSheet().getName()}`);
    console.log(`対象セル：${targetCell.getA1Notation()}`);
    console.log(`稼動時間：${seconds}秒`);
    console.log(`入力結果：${targetCell.getDisplayValue()}`);

  } finally {

    lock.releaseLock();

  }
}


/* ==============================
  前日の日付を取得
============================== */

function getYesterday() {

  const today = new Date();

  // 日本時間では1日 = 86400000ミリ秒
  const yesterday = new Date(
    today.getTime() - 24 * 60 * 60 * 1000
  );

  return yesterday;
}


/* ==============================
  入力対象セルを検索
============================== */

function findTargetCell(monthDay, apiDate) {

  const ss = SpreadsheetApp.openById(
    SPREADSHEET_ID
  );

  // すべてのシートを取得
  const sheets = ss.getSheets();

  const matches = [];

  // シートを順番に検索
  for (const sheet of sheets) {

    const sheetName = sheet.getName();

    // 週別シートのみを検索対象にする
    if (!isScheduleSheet(sheetName)) {
      continue;
    }

    console.log(`検索中：${sheetName}`);

    const range = sheet.getDataRange();
    const values = range.getDisplayValues();
    const rawValues = range.getValues();

    // 自分のテーブルを検索
    for (let row = 0; row < values.length; row++) {

      for (let col = 0;
        col < values[row].length;
        col++) {

        if (values[row][col].trim() !== USER_NAME) {
          continue;
        }

        // 名前の右側に並ぶ日付を検索
        for (let dateCol = col + 1;
          dateCol < values[row].length;
          dateCol++) {

          const cellValue =
            values[row][dateCol].trim();

          // 日付の並びが終わったら終了
          if (!/^\d{1,2}\/\d{1,2}$/.test(cellValue)) {
            break;
          }

          // 01/01などの表記を1/1に統一
          const normalizedDate = cellValue
            .split("/")
            .map(Number)
            .join("/");

          // 前日の日付と比較
          if (normalizedDate !== monthDay) {
            continue;
          }

          // 日付型の場合は年も含めて比較
          const rawDate = rawValues[row][dateCol];

          if (rawDate instanceof Date) {

            const fullDate = Utilities.formatDate(
              rawDate,
              TIMEZONE,
              "yyyy-MM-dd"
            );

            if (fullDate !== apiDate) {
              continue;
            }
          }

          // 同じテーブル内の実稼動時間を検索
          for (let r = row + 1;
            r < values.length;
            r++) {

            const label = values[r][col].trim();

            // テーブルの終端を判定
            if (label === "") {
              break;
            }

            // 次のテーブルに到達したら終了
            if (/^\d{1,2}\/\d{1,2}$/.test(
              (values[r][col + 1] || "").trim()
            )) {
              break;
            }

            // 稼動・稼働の両方に対応
            if (/^実稼[動働]時間$/.test(label)) {

              const targetCell = sheet.getRange(
                r + 1,
                dateCol + 1
              );

              matches.push(targetCell);

              break;
            }
          }
        }
      }
    }

    // 該当日がなければ次のシートへ
  }

  // 対象セルが存在しない場合
  if (matches.length === 0) {

    throw new Error(
      `${USER_NAME}の${apiDate}の実稼動時間セルが見つかりません`
    );
  }

  // 複数存在する場合は誤更新を防止
  if (matches.length > 1) {

    throw new Error(
      `${apiDate}の対象セルが複数存在します`
    );
  }

  return matches[0];
}


/* ==============================
  週別シートの判定
============================== */

function isScheduleSheet(sheetName) {

  // 以下の形式を許可
  // ~12/22
  // 12/23~12/29
  // 12/30~1/5
  // 1/6～1/12

  const pattern =
    /^(?:\d{1,2}\/\d{1,2})?\s*[~～〜]\s*\d{1,2}\/\d{1,2}$/;

  return pattern.test(sheetName.trim());
}


/* ==============================
  WakaTime APIへの通信
============================== */


function fetchWakaTime(endpoint) {

  // OAuthトークンの取得
  const token = PropertiesService
    .getScriptProperties()
    .getProperty("WAKATIME_OAUTH_TOKEN");

  if (!token) {
    throw new Error(
      "WakaTime OAuthトークンが設定されていません"
    );
  }

  // WakaTime APIへのリクエスト
  const response = UrlFetchApp.fetch(
    WAKATIME_API + endpoint,
    {
      method: "get",

      headers: {
        Authorization: "Bearer " + token.trim()
      },

      muteHttpExceptions: true
    }
  );

  const status = response.getResponseCode();

  // エラー処理
  if (status !== 200) {
    throw new Error(
      `WakaTime APIエラー：${status}\n` +
      response.getContentText()
    );
  }

  return JSON.parse(
    response.getContentText()
  );
}


/* ==============================
  組織のプロジェクトを取得
============================== */

function getTargetProjects() {
  return ["github.com/組織名に書き換え/リポジトリ名に書き換え"];
}

/* ==============================
  指定日の稼動時間を取得
============================== */

function getCodingSeconds(date, projects) {

  const endpoint =
    "/users/current/summaries" +
    `?start=${date}` +
    `&end=${date}` +
    `&timezone=${encodeURIComponent(TIMEZONE)}`;

  const result = fetchWakaTime(endpoint);

  if (
    !Array.isArray(result.data) ||
    result.data.length !== 1 ||
    !Array.isArray(result.data[0].projects)
  ) {

    throw new Error(
      "稼動時間を正常に取得できません"
    );
  }

  // 組織のプロジェクトのみ合計
  const totalSeconds = result.data[0].projects

    .filter(project =>
      projects.includes(project.name)
    )

    .reduce((total, project) => {

      const seconds = Number(
        project.total_seconds
      );

      if (!Number.isFinite(seconds) || seconds < 0) {

        throw new Error(
          "取得した稼動時間が不正です"
        );
      }

      return total + seconds;

    }, 0);

  return Math.round(totalSeconds);
}


/* ==============================
  実稼動時間を更新
============================== */

function updateWorkingTime(cell, seconds) {

  // 秒数をスプレッドシートの時間形式へ変換
  const duration = seconds / 86400;

  // 現在の数式を取得
  const formula = cell.getFormula();

  // SUM関数が存在する場合
  if (/^=SUM\s*\(/i.test(formula)) {

    // 第1引数と残りの引数を分離
    const match = formula.match(
      /^=SUM\s*\(\s*(?:TIME\([^()]*\)|[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?(?:\s*\/\s*\d+)?|"(?:[^"]|"")*")\s*([,;])([\s\S]+)\)$/i
    );

    if (!match) {

      throw new Error(
        `SUM関数の形式を確認してください：${formula}`
      );
    }

    // 第1引数だけをWakaTimeの時間に更新
    // 第2引数以降はそのまま維持
    cell.setFormula(
      `=SUM(${seconds}/86400${match[1]}${match[2]})`
    );

  } else {

    // SUM関数がなければ上書き
    cell.setValue(duration);
  }

  // 経過時間形式に設定
  cell.setNumberFormat("[h]:mm:ss");
}


/* ==============================
  毎日午前4時台のトリガー作成
============================== */

function createDailyTrigger() {

  // 既存の同期トリガーを取得
  const triggers = ScriptApp.getProjectTriggers();

  // 同じ関数のトリガーの重複を防止
  for (const trigger of triggers) {

    if (
      trigger.getHandlerFunction() === "syncWakaTime"
    ) {

      ScriptApp.deleteTrigger(trigger);
    }
  }

  // 日本時間の午前4時台に毎日実行
  ScriptApp.newTrigger("syncWakaTime")

    .timeBased()
    .atHour(4)
    .everyDays(1)
    .inTimezone(TIMEZONE)
    .create();

  console.log("トリガーを作成しました");
}


/* ==============================
  テスト：対象セルの確認
  ※書き込みなし
============================== */

function checkTargetCell() {

  const yesterday = getYesterday();

  const apiDate = Utilities.formatDate(
    yesterday,
    TIMEZONE,
    "yyyy-MM-dd"
  );

  const monthDay = Utilities.formatDate(
    yesterday,
    TIMEZONE,
    "M/d"
  );

  const cell = findTargetCell(monthDay, apiDate);

  console.log(`対象日：${apiDate}`);
  console.log(`シート：${cell.getSheet().getName()}`);
  console.log(`セル：${cell.getA1Notation()}`);
  console.log(`現在の値：${cell.getDisplayValue()}`);
  console.log(`現在の数式：${cell.getFormula()}`);
}


/* ==============================
  テスト：WakaTimeのPJ一覧
  ※書き込みなし
============================== */

function checkWakaTimeProjects() {

  const result = fetchWakaTime(
    "/users/current/projects"
  );

  result.data.forEach(project => {

    console.log(
      `${project.name}：${project.repository || "未連携"}`
    );
  });
}
