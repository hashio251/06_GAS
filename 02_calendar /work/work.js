// ========================================
// 設定情報
// ========================================

// 同期元スプレッドシートのURL
const worksUrl = "同期元スプレッドシートURL";

// 同期先スプレッドシートのURL
const myUrl = "同期先スプレッドシートURL";

// 検索対象の名前
const targetName = "検索対象の名前";

// ヘッダーの行数
const headerRows = 7;


// ========================================
// スプレッドシートの同期処理
// ========================================

function synchronizationSheet() {

  // 同期元と同期先のスプレッドシートを開く
  const worksSS = SpreadsheetApp.openByUrl(worksUrl);
  const mySS = SpreadsheetApp.openByUrl(myUrl);

  // 同期元の全シートを取得
  const worksSheets = worksSS.getSheets();

  // 同期先の全シートを取得
  const mySheets = mySS.getSheets();

  // 同期先のシート名リストを作成
  const mySheetNames = mySheets.map(sheet => sheet.getName());

  worksSheets.forEach(worksSheet => {

    // シート名を取得
    const sheetName = worksSheet.getName();

    // 同名のシートが存在する場合はスキップ
    if (mySheetNames.includes(sheetName)) {
      Logger.log(`「${sheetName}」はすでに存在しています。`);
      return;
    }

    // 最終行と最終列を取得
    const lastRow = worksSheet.getLastRow();
    const lastColumn = worksSheet.getLastColumn();

    // 検索対象の範囲が存在するか確認
    if (lastRow <= headerRows || lastColumn === 0) {
      Logger.log(`「${sheetName}」に検索対象の範囲がありません。`);
      return;
    }

    // 8行目以降から対象者の名前を完全一致で検索
    const namePosition = worksSheet
      .getRange(
        headerRows + 1,
        1,
        lastRow - headerRows,
        lastColumn
      )
      .createTextFinder(targetName)
      .matchEntireCell(true)
      .findAll();

    // 対象者が見つからない場合はスキップ
    if (namePosition.length === 0) {
      Logger.log(`「${sheetName}」に対象者が存在しません。`);
      return;
    }

    // 同じ名前が複数存在する場合はスキップ
    if (namePosition.length > 1) {
      Logger.log(`「${sheetName}」に対象者が複数存在します。`);
      return;
    }

    // 対象者の行番号を取得
    const nameRow = namePosition[0].getRow();

    // 1〜7行目のヘッダー情報を取得
    const headerRange = worksSheet.getRange(
      1,
      1,
      headerRows,
      lastColumn
    );

    // 対象者の勤務情報を取得
    const targetRange = worksSheet.getRange(
      nameRow,
      1,
      1,
      lastColumn
    );

    // 同期先に新しいシートを作成
    const newSheet = mySS.insertSheet(sheetName);

    // 必要な列数を確保
    if (newSheet.getMaxColumns() < lastColumn) {
      newSheet.insertColumnsAfter(
        newSheet.getMaxColumns(),
        lastColumn - newSheet.getMaxColumns()
      );
    }

    // ヘッダー情報の書き込み先
    const newHeaderRange = newSheet.getRange(
      1,
      1,
      headerRows,
      lastColumn
    );

    // 対象者の勤務情報の書き込み先
    const newTargetRange = newSheet.getRange(
      headerRows + 1,
      1,
      1,
      lastColumn
    );

    // ヘッダー情報を書き込む
    newHeaderRange.setValues(headerRange.getValues());

    // 対象者の勤務情報を書き込む
    newTargetRange.setValues(targetRange.getValues());

    // ヘッダーの表示形式を反映
    newHeaderRange.setNumberFormats(
      headerRange.getNumberFormats()
    );

    // ヘッダーの背景色を反映
    newHeaderRange.setBackgrounds(
      headerRange.getBackgrounds()
    );

    // 対象者の表示形式を反映
    newTargetRange.setNumberFormats(
      targetRange.getNumberFormats()
    );

    // 対象者の背景色を反映
    newTargetRange.setBackgrounds(
      targetRange.getBackgrounds()
    );

    // フォントカラーを反映
    newHeaderRange.setFontColors(
      headerRange.getFontColors()
    );

    newTargetRange.setFontColors(
      targetRange.getFontColors()
    );

    // フォントの太さを反映
    newHeaderRange.setFontWeights(
      headerRange.getFontWeights()
    );

    newTargetRange.setFontWeights(
      targetRange.getFontWeights()
    );

    // 列幅を反映
    for (let col = 1; col <= lastColumn; col++) {
      newSheet.setColumnWidth(
        col,
        worksSheet.getColumnWidth(col)
      );
    }

    // ヘッダーの行の高さを反映
    for (let row = 1; row <= headerRows; row++) {
      newSheet.setRowHeight(
        row,
        worksSheet.getRowHeight(row)
      );
    }

    // 対象者の行の高さを反映
    newSheet.setRowHeight(
      headerRows + 1,
      worksSheet.getRowHeight(nameRow)
    );

    // 作成したシートを先頭に移動
    newSheet.activate();
    mySS.moveActiveSheet(1);

    Logger.log(`「${sheetName}」を同期しました。`);
  });
}


// ========================================
// スプレッドシートとカレンダーの読み込み
// ========================================

function readApp() {

  // 同期先スプレッドシートを開く
  const mySS = SpreadsheetApp.openByUrl(myUrl);

  // 先頭のシートを取得
  const sheet = mySS.getSheets()[0];

  // デフォルトカレンダーを取得
  const calendar = CalendarApp.getDefaultCalendar();

  return { sheet, calendar };
}


// ========================================
// 対象者の行と列を取得
// ========================================

function findRow() {

  const { sheet } = readApp();

  // 対象者の名前を検索
  const findName = sheet.createTextFinder(targetName);

  // 対象者の名前が完全一致することを確認
  const atNamePosition = findName
    .matchEntireCell(true)
    .findNext();

  // 対象者が見つからない場合
  if (!atNamePosition) {
    Logger.log("対象者が見つかりませんでした。");
    return null;
  }

  // 対象者の名前が存在する列を取得
  const nameColumn = atNamePosition.getColumn();

  // 対象者の勤務情報が存在する行を取得
  const nameRow = atNamePosition.getRow();

  Logger.log(
    `nameColumn: ${nameColumn}, nameRow: ${nameRow}`
  );

  return { nameColumn, nameRow };
}


// ========================================
// 日付が存在するセルの位置を取得
// ========================================

function findColumn() {

  const { sheet } = readApp();

  // 最終列を取得
  const lastColumn = sheet.getLastColumn();

  // 1〜7行目の日付と曜日を二次元配列で取得
  const dateRange = sheet.getRange(
    1,
    1,
    headerRows,
    lastColumn
  ).getValues();

  // 日付とセルの位置情報を格納する配列
  const foundCells = [];

  // シート名から年月を取得
  const sheetDate = matchSheetName();

  if (!sheetDate) {
    return [];
  }

  const { matchYear, matchMonth } = sheetDate;

  // 対象月の最終日を取得
  const lastDay = new Date(
    matchYear,
    matchMonth,
    0
  ).getDate();

  // 1日から対象月の最終日まで検索
  for (let num = 1; num <= lastDay; num++) {

    let found = false;

    // dateRangeは[行][列]の二次元配列
    for (let r = 0; r < dateRange.length; r++) {

      for (let c = 0; c < dateRange[r].length; c++) {

        // セルの値を取得
        const value = dateRange[r][c];

        // 日付型の場合は日を取得
        const day = value instanceof Date
          ? value.getDate()
          : Number(value);

        // セルの値と検索対象の日付が一致するか確認
        if (day === num) {

          const cellObj = {
            day: num,
            row: r + 1,
            col: c + 1
          };

          foundCells.push(cellObj);

          found = true;

          Logger.log(
            `${num}日：行=${cellObj.row}, 列=${cellObj.col}`
          );
        }
      }
    }

    // 日付が見つからない場合
    if (!found) {
      Logger.log(`${num}日：日付が見つかりませんでした。`);
    }
  }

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
  const sheetNameTmp = sheetName.match(
    /(\d+)年(\d+)月/
  );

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

  Logger.log(
    `対象年月：${matchYear}年${matchMonth}月`
  );

  return { matchYear, matchMonth };
}


// ========================================
// 対象者の勤務時間を取得
// ========================================

function getScheduleTime() {

  const { sheet } = readApp();

  // 対象者の行と列を取得
  const namePosition = findRow();

  if (!namePosition) {
    return [];
  }

  const { nameRow } = namePosition;

  // 日付の位置を取得
  const foundCells = findColumn();

  // 対象年月を取得
  const sheetDate = matchSheetName();

  if (!sheetDate) {
    return [];
  }

  const { matchYear, matchMonth } = sheetDate;

  // 勤務予定を格納する配列
  const schedules = [];

  foundCells.forEach(cell => {

    // 対象者の行と日付の列が交差するセルを取得
    const timeValue = sheet.getRange(
      nameRow,
      cell.col
    ).getDisplayValue();

    // 開始時刻と終了時刻を正規表現で抽出
    const timeMatch = timeValue.match(
      /(\d{1,2}):(\d{2})\s*[-－〜～\n]\s*(\d{1,2}):(\d{2})/
    );

    // 勤務時間が取得できない場合はスキップ
    if (!timeMatch) {
      return;
    }

    // 開始時刻を取得
    const startHour = Number(timeMatch[1]);
    const startMinute = Number(timeMatch[2]);

    // 終了時刻を取得
    const endHour = Number(timeMatch[3]);
    const endMinute = Number(timeMatch[4]);

    // 時刻の範囲を確認
    if (
      startHour > 23 ||
      endHour > 23 ||
      startMinute > 59 ||
      endMinute > 59
    ) {
      Logger.log(`${cell.day}日：時刻が不正です。`);
      return;
    }

    // 開始日時を作成
    const startTime = new Date(
      matchYear,
      matchMonth - 1,
      cell.day,
      startHour,
      startMinute
    );

    // 終了日時を作成
    const endTime = new Date(
      matchYear,
      matchMonth - 1,
      cell.day,
      endHour,
      endMinute
    );

    // 終了日時が開始日時以前の場合はスキップ
    if (endTime <= startTime) {
      Logger.log(`${cell.day}日：勤務時間が不正です。`);
      return;
    }

    // 勤務予定を配列に追加
    schedules.push({
      day: cell.day,
      startTime,
      endTime
    });

  });

  return schedules;
}


// ========================================
// カレンダーへの予定登録（実装途中）
// ========================================

function addScheduleMyCalendar() {

  // カレンダーを取得
  const { calendar } = readApp();

  // 勤務予定を取得
  const schedules = getScheduleTime();

  schedules.forEach(schedule => {

    // 曜日を取得
    const dayOfWeek = schedule.startTime.getDay();

    // 土曜日・日曜日はスキップ
    if (dayOfWeek === 0 || dayOfWeek === 6) {
      return;
    }

    // TODO: 祝日の判定処理
    // TODO: 重複登録の防止
    // TODO: 中抜け時間への対応
    // TODO: カレンダーへの予定登録

    // 登録予定の勤務情報を確認
    Logger.log(
      `登録予定：${schedule.startTime} ～ ${schedule.endTime}`
    );

    // カレンダーへの予定登録
    calendar.createEvent(
      `${schedule.startTime} ~ ${schedule.endTime}`,
      schedule.startTime,
      schedule.endTime
    );

    // （実装予定）

  });
}


// ========================================
// テスト用関数
// ========================================

function test() {

  // スプレッドシートを同期
  synchronizationSheet();

  // スプレッドシートへの変更を反映
  SpreadsheetApp.flush();

  // スプレッドシートとカレンダーを取得
  const { sheet, calendar } = readApp();

  Logger.log(`シート名：${sheet.getName()}`);
  Logger.log(`カレンダー名：${calendar.getName()}`);

  // 対象者の位置を取得
  const namePosition = findRow();

  if (!namePosition) {
    return;
  }

  // 日付の位置を取得
  const foundCells = findColumn();

  // 対象年月を取得
  const sheetDate = matchSheetName();

  // 勤務予定を取得
  const schedules = getScheduleTime();

  // 取得結果を確認
  console.log(namePosition);
  console.log(foundCells);
  console.log(sheetDate);
  console.log(schedules);

  // カレンダーへの登録予定を確認
  addScheduleMyCalendar();
}