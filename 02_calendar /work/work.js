// ========================================
// 設定情報
// ========================================

// 同期元スプレッドシートのURL
const sourceUrl = "同期元スプレッドシートURL";

// 同期先スプレッドシートのURL
const targetUrl = "同期先スプレッドシートURL";

// 検索対象の名前
const targetName = "検索対象の名前";

// ヘッダーの行数
const headerRows = 1;


// ========================================
// スプレッドシートの同期処理
// ========================================

function synchronizationSheet() {
  // 同期元と同期先のスプレッドシートを開く
  const sourceSS = SpreadsheetApp.openByUrl(sourceUrl);
  const targetSS = SpreadsheetApp.openByUrl(targetUrl);

  // 同期元の全シートを取得
  const sourceSheets = sourceSS.getSheets();

  // 同期先のシート名リストを取得
  const targetSheetNames = targetSS.getSheets()
    .map(sheet => sheet.getName());

  sourceSheets.forEach(sourceSheet => {
    // シート名を取得
    const sheetName = sourceSheet.getName();

    // 同名のシートが存在する場合はスキップ
    if (targetSheetNames.includes(sheetName)) {
      Logger.log(`「${sheetName}」はすでに存在しています。`);
      return;
    }

    // 検索対象の名前を完全一致で検索
    const namePosition = sourceSheet
      .createTextFinder(targetName)
      .matchEntireCell(true)
      .findNext();

    // 対象者が存在しない場合はスキップ
    if (!namePosition) {
      Logger.log(`「${sheetName}」に対象者が存在しません。`);
      return;
    }

    // 対象者の行番号を取得
    const nameRow = namePosition.getRow();

    // 最終列を取得
    const lastColumn = sourceSheet.getLastColumn();

    // 対象者の行がヘッダーに含まれる場合はスキップ
    if (nameRow <= headerRows) {
      Logger.log(`「${sheetName}」の検索位置を確認してください。`);
      return;
    }

    // ヘッダー情報を取得
    const headerValues = sourceSheet
      .getRange(1, 1, headerRows, lastColumn)
      .getValues();

    // 対象者の勤務情報のみを取得
    const targetValues = sourceSheet
      .getRange(nameRow, 1, 1, lastColumn)
      .getValues();

    // ヘッダーと対象者の勤務情報を結合
    const values = [...headerValues, ...targetValues];

    // 同期先に新しいシートを作成
    const newSheet = targetSS.insertSheet(sheetName);

    // 必要な列数を確保
    if (newSheet.getMaxColumns() < lastColumn) {
      newSheet.insertColumnsAfter(
        newSheet.getMaxColumns(),
        lastColumn - newSheet.getMaxColumns()
      );
    }

    // 必要な行数を確保
    if (newSheet.getMaxRows() < values.length) {
      newSheet.insertRowsAfter(
        newSheet.getMaxRows(),
        values.length - newSheet.getMaxRows()
      );
    }

    // 取得したデータを書き込む
    newSheet
      .getRange(1, 1, values.length, lastColumn)
      .setValues(values);

    // 作成したシートを先頭に移動
    newSheet.activate();
    targetSS.moveActiveSheet(1);

    Logger.log(`「${sheetName}」を同期しました。`);
  });
}


// ========================================
// スプレッドシートとカレンダーの読み込み
// ========================================

function readApp() {
  // 同期先スプレッドシートを開く
  const targetSS = SpreadsheetApp.openByUrl(targetUrl);

  // 先頭のシートを取得
  const sheet = targetSS.getSheets()[0];

  // デフォルトカレンダーを取得
  const calendar = CalendarApp.getDefaultCalendar();

  return { sheet, calendar };
}


// ========================================
// 対象者の行と列を取得
// ========================================

function findRow() {
  const { sheet } = readApp();

  // 検索対象の名前を完全一致で検索
  const namePosition = sheet
    .createTextFinder(targetName)
    .matchEntireCell(true)
    .findNext();

  // 対象者が存在しない場合
  if (!namePosition) {
    Logger.log("対象者が見つかりませんでした。");
    return null;
  }

  // 対象者の名前が存在する列を取得
  const nameColumn = namePosition.getColumn();

  // 対象者の勤務情報が存在する行を取得
  const nameRow = namePosition.getRow();

  Logger.log(`nameColumn: ${nameColumn}, nameRow: ${nameRow}`);

  return { nameColumn, nameRow };
}


// ========================================
// 日付が存在するセルの位置を取得
// ========================================

function findColumn() {
  const { sheet } = readApp();

  // 最終列を取得
  const lastColumn = sheet.getLastColumn();

  // ヘッダーの検索範囲を二次元配列で取得
  const dateRange = sheet
    .getRange(1, 1, headerRows, lastColumn)
    .getValues();

  // 日付とセルの位置情報を格納する配列
  const foundCells = [];

  // シート名から年月を取得
  const sheetDate = matchSheetName();

  if (!sheetDate) {
    return [];
  }

  const { matchYear, matchMonth } = sheetDate;

  // 対象月の最終日を取得
  const lastDay = new Date(matchYear, matchMonth, 0).getDate();

  // 1日から対象月の最終日まで検索
  for (let num = 1; num <= lastDay; num++) {
    let found = false;

    // dateRangeは[行][列]の二次元配列
    for (let r = 0; r < dateRange.length; r++) {
      for (let c = 0; c < dateRange[r].length; c++) {
        const value = dateRange[r][c];

        // セルの値が日付型の場合は日を取得
        const day = value instanceof Date
          ? value.getDate()
          : Number(value);

        // セルの値と検索対象の日付が一致するか確認
        if (day === num) {
          const cellObj = {
            day: num,
            row: r + 1,
            col: c + 1,
          };

          foundCells.push(cellObj);
          found = true;

          Logger.log(
            `${num}日：行=${cellObj.row}, 列=${cellObj.col}`
          );
        }
      }
    }

    // 日付が存在しない場合
    if (!found) {
      Logger.log(`${num}日：日付が見つかりませんでした。`);
    }
  }

  console.log(foundCells);

  return foundCells;
}


// ========================================
// シート名から年月を取得
// ========================================

function matchSheetName() {
  const { sheet } = readApp();

  // シート名を取得
  const sheetName = sheet.getName();

  // シート名から年月を正規表現で抽出
  const sheetNameTmp = sheetName.match(/(\d+)年(\d+)月/);

  // 年月が取得できない場合
  if (!sheetNameTmp) {
    Logger.log(`「${sheetName}」は指定の形式と一致しません。`);
    return null;
  }

  // 年と月を数値型に変換
  const matchYear = Number(sheetNameTmp[1]);
  const matchMonth = Number(sheetNameTmp[2]);

  // 月の範囲を確認
  if (matchMonth < 1 || matchMonth > 12) {
    Logger.log("月の値が不正です。");
    return null;
  }

  Logger.log(`対象年月：${matchYear}年${matchMonth}月`);

  return { matchYear, matchMonth };
}