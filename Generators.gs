/**
 * Generators.gs
 * - DB生成・日付シート/月カレンダー/今日シートの各種生成ロジック
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
/*** シート生成（⽉次／⽇次） ***/
function generateMonthSheet(anyDateInMonth) {
  const ym = Utilities.formatDate(anyDateInMonth, TZ, 'yyyy-MM');
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ym);
  if (!sh) {
    sh = ss.insertSheet(ym);
  } else {
    sh.clear();
  }

  // 見出し
  sh.getRange('A1:I1').setValues([['日付','曜','時限','授業名','教室','担当者','代打募集','代打入力','代打確定']]);
  sh.setFrozenRows(1);

  // チェックボックス列（F,H）
  sh.getRange(2, 6, 10000, 1).insertCheckboxes(); // F
  sh.getRange(2, 8, 10000, 1).insertCheckboxes(); // H

  const days = enumerateBusinessDaysOfMonth(anyDateInMonth);
  const timetable = readTimetable(); // {Mon..Fri: [{periodName, className, persons[]}, ...]}

  let row = 2;
  days.forEach(d => {
    const youbiIdx = d.getDay(); // 1..5が平日
    const youbiStr = '日月火水木金土'[youbiIdx];
    const weekdayKey = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][youbiIdx];
    const dayData = timetable[weekdayKey]; // その曜日の時間割

    if (!dayData) return;

    dayData.forEach(slot => {
      // 担当者を1人ずつ行に展開
      slot.persons.forEach(p => {
        sh.getRange(row, 1, 1, 8).setValues([[
          new Date(d), youbiStr, slot.periodName, slot.className, p, false, '', false
        ]]);
        row++;
      });
    });
  });

  // 体裁
  sh.getRange(2,1, row-2, 1).setNumberFormat('yyyy/MM/dd');
  sh.autoResizeColumns(1, 8);
}

/**
 * 指定期間の平日分、日次シートを生成
 * @param {Date} startDate 生成開始日
 * @param {Date} endDate   生成終了日
 * @param {Array<{start:Date,end:Date}>} excludeRanges 休講期間など除外レンジ
 */
function generateDailySheetsInRange(startDate, endDate, excludeRanges = []) {
  const ss = SpreadsheetApp.getActive();
  if (CLEANUP_OLD_DAILY_SHEETS) {
    deleteDailySheetsInRange(startDate, endDate, ss);
  }

  const days = enumerateBusinessDaysInRange(startDate, endDate)
    .filter(d => !excludeRanges.some(r => r.start <= d && d <= r.end));
  const timetable = readTimetable();

  days.forEach(d => {
    const sheetName = Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); // 例: 2025-10-28
    let sh = ss.getSheetByName(sheetName);
    if (!sh) sh = ss.insertSheet(sheetName); else sh.clear();

    // 見出し（教室を追加）
    sh.getRange('A1:I1').setValues([['日付','曜','時限','授業名','教室','担当者','代打募集','代打入力','代打確定']]);
    sh.setFrozenRows(1);
    // チェックボックスは実データ行数のみ挿入（空行では作らない）
    const estimatedRows = (timetable[weekdayKey] || []).reduce((acc, slot) => acc + Math.max(slot.persons.length || 1, 1), 0);
    if (estimatedRows > 0) {
      sh.getRange(2, 7, estimatedRows, 1).insertCheckboxes(); // G（代打募集）
      sh.getRange(2, 9, estimatedRows, 1).insertCheckboxes(); // I（代打確定）
    }

    const dow = d.getDay();
    const youbiStr = '日月火水木金土'[dow];
    const weekdayKey = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][dow];
    const dayData = timetable[weekdayKey] || [];

    let row = 2;
    dayData.forEach(slot => {
      slot.persons.forEach(p => {
        sh.getRange(row, 1, 1, 9).setValues([[
          new Date(d), youbiStr, slot.periodName, slot.className, slot.room || '', p, false, '', false
        ]]);
        row++;
      });
    });

    const rowsWritten = row - 2;
    if (rowsWritten > 0) {
      sh.getRange(2, 1, rowsWritten, 1).setNumberFormat('yyyy/MM/dd');
      sh.setColumnWidths(1, 1, 90);  // A 日付
      sh.setColumnWidths(2, 1, 40);  // B 曜日
      sh.setColumnWidths(3, 1, 50);  // C 時限
      sh.setColumnWidths(4, 1, 120); // D 授業名
      sh.setColumnWidths(5, 1, 90);  // E 教室
      sh.setColumnWidths(6, 1, 100); // F 担当者
      sh.setColumnWidths(7, 1, 70);  // G 代打募集
      sh.setColumnWidths(8, 1, 100); // H 代打入力
      sh.setColumnWidths(9, 1, 70);  // I 代打確定
    }

    applyDailyConditionalFormatting(sh);
  });

  // 今日シートを最新化（当日シートが生成された場合は内容が反映される）
  updateTodaySheet();
}

/**
 * 今日の日付シートの内容を「今日」シートに表示する
 * データは FILTER 関数で元シートを参照するため、更新が即時反映されます（編集は元シートで実施してください）。
 */
function updateTodaySheet() {
  const ss = SpreadsheetApp.getActive();
  const today = new Date();
  const todayStr = Utilities.formatDate(today, TZ, 'yyyy-MM-dd'); // 幅コピー用（存在しない場合はスキップ）
  const src = ss.getSheetByName(todayStr);

  let dest = ss.getSheetByName(SHEET_TODAY);
  if (!dest) dest = ss.insertSheet(SHEET_TODAY); else dest.clear();

  const sheetNameExpr = 'TEXT(TODAY(),"yyyy-MM-dd")';
  // ヘッダー：元シートが無い場合のフォールバック行も含めた配列式
  dest.getRange(1, 1).setFormula(
    `=IFERROR(INDIRECT(${sheetNameExpr}&"!A1:I1"),{"日付","曜","時限","授業名","教室","担当者","代打募集","代打入力","代打確定"})`
  );
  // データ本体：今日の日付シートを参照。シートが無い/空の場合は空白。
  dest.getRange(2, 1).setFormula(
    `=IFERROR(FILTER(INDIRECT(${sheetNameExpr}&"!A2:I"), LEN(INDIRECT(${sheetNameExpr}&"!A2:A"))), "")`
  );

  dest.setFrozenRows(1);
  dest.getRange('A:A').setNumberFormat('yyyy/MM/dd');

  // 体裁は元シートの幅を踏襲（足りない場合はデフォルト幅のまま）
  if (src) {
    const lastCol = Math.max(9, src.getLastColumn());
    for (let c = 1; c <= Math.min(lastCol, 9); c++) {
      dest.setColumnWidth(c, src.getColumnWidth(c));
    }
  }
}

/*** DBシート（学期全体分）生成＆非表示 ***/
function generateDbForTerm(term) {
  const { start, end, excludeRanges } = getTermRange(term);
  const days = enumerateBusinessDaysInRange(start, end)
    .filter(d => !excludeRanges.some(r => r.start <= d && d <= r.end));
  const timetable = readTimetable();

  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_DB);
  if (!sh) {
    sh = ss.insertSheet(SHEET_DB);
  } else {
    sh.clear();
  }

  sh.getRange('A1:I1').setValues([['日付','曜','時限','授業名','教室','担当者','代打募集','代打入力','代打確定']]);

  const rows = [];
  days.forEach(d => {
    const dow = d.getDay();
    const youbiStr = '日月火水木金土'[dow];
    const weekdayKey = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][dow];
    const dayData = timetable[weekdayKey] || [];
    dayData.forEach(slot => {
      const persons = slot.persons.length ? slot.persons : [''];
      persons.forEach(p => {
        rows.push([new Date(d), youbiStr, slot.periodName, slot.className, slot.room || '', p, false, '', false]);
      });
    });
  });

  if (rows.length) {
    sh.getRange(2, 1, rows.length, 9).setValues(rows);
    sh.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy/MM/dd');
  }
  sh.hideSheet();
}

/*** DBから指定月分を日次シート＆カレンダーに展開 ***/
function createMonthSheetsFromDb(monthDate) {
  const ym = Utilities.formatDate(monthDate, TZ, 'yyyy-MM');
  const monthStart = new Date(monthDate.getFullYear(), monthDate.getMonth(), 1);
  const monthEnd = new Date(monthDate.getFullYear(), monthDate.getMonth() + 1, 0);

  const dbRows = readDbRowsForMonth(monthStart, monthEnd);
  if (!dbRows.length) {
    throw new Error(`${ym} のデータが DB にありません。時間割シートで学期生成を実行してください。`);
  }

  const ss = SpreadsheetApp.getActive();
  if (CLEANUP_OLD_DAILY_SHEETS) {
    deleteDailySheetsInRange(monthStart, monthEnd, ss);
  }

  const grouped = {};
  dbRows.forEach(row => {
    const [date, youbi, period, cls, room, person, recruitFlag, agentName, confirmFlag] = row;
    const key = Utilities.formatDate(date, TZ, 'yyyy-MM-dd');
    if (!grouped[key]) grouped[key] = { date, youbi, rows: [] };
    grouped[key].rows.push([date, youbi, period, cls, room, person, recruitFlag, agentName, confirmFlag]);
  });

  Object.keys(grouped).forEach(key => {
    const { rows } = grouped[key];
    let sh = ss.getSheetByName(key);
    if (!sh) sh = ss.insertSheet(key); else sh.clear();

    sh.getRange('A1:I1').setValues([['日付','曜','時限','授業名','教室','担当者','代打募集','代打入力','代打確定']]);
    sh.setFrozenRows(1);
    if (rows.length > 0) {
      sh.getRange(2, 7, rows.length, 1).insertCheckboxes(); // G
      sh.getRange(2, 9, rows.length, 1).insertCheckboxes(); // I
    }

    if (rows.length > 0) {
      sh.getRange(2, 1, rows.length, 9).setValues(rows);
      sh.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy/MM/dd');
    }

    sh.setColumnWidths(1, 1, 90);
    sh.setColumnWidths(2, 1, 40);
    sh.setColumnWidths(3, 1, 50);
    sh.setColumnWidths(4, 1, 120);
    sh.setColumnWidths(5, 1, 90);  // 教室
    sh.setColumnWidths(6, 1, 100);
    sh.setColumnWidths(7, 1, 70);
    sh.setColumnWidths(8, 1, 100);
    sh.setColumnWidths(9, 1, 70);

    applyDailyConditionalFormatting(sh);
  });

  generateMonthCalendarSheet(monthDate);
  // 月シート生成後に今日シートも同期（当該月に今日が含まれなくても安全に動作）
  updateTodaySheet();
}

/** 日付シートに共通の条件付き書式を設定 */
function applyDailyConditionalFormatting(sh) {
  const maxRows = sh.getMaxRows();
  if (maxRows < 2) return;
  const range = sh.getRange(2, 1, maxRows - 1, 9); // A2:I

  const ruleConfirmWhite = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$I2=TRUE')
    .setBackground('#ffffff')
    .setRanges([range])
    .build();

  const ruleRecruitRed = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$G2=TRUE')
    .setBackground('#f28b82') // Google Sheets 赤系
    .setRanges([range])
    .build();

  // 優先順位は配列順。先に白、次に赤（依頼どおり）。
  sh.setConditionalFormatRules([ruleConfirmWhite, ruleRecruitRed]);
}

/*** DBから指定月の行を抽出 ***/
function readDbRowsForMonth(startDate, endDate) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET_DB);
  if (!sh) throw new Error('DB シートがありません。学期生成を先に実行してください。');

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const values = sh.getRange(2, 1, lastRow - 1, 9).getValues();
  return values.filter(row => {
    const d = row[0];
    if (!d || Object.prototype.toString.call(d) !== '[object Date]') return false;
    return d >= startDate && d <= endDate;
  });
}

/*** 指定月のカレンダーシートを削除 ***/
function deleteMonthCalendar(monthDate, ss) {
  const monthKey = Utilities.formatDate(monthDate, TZ, 'yyyy-MM');
  const calName = `${monthKey} カレンダー`;
  const sh = ss.getSheetByName(calName);
  if (sh) {
    try { ss.deleteSheet(sh); } catch (e) { console.error('deleteMonthCalendar failed', e); }
  }
}

function generateMonthCalendarSheet(anyDateInMonth) {
  const baseDate = new Date(anyDateInMonth);
  const year = baseDate.getFullYear();
  const month = baseDate.getMonth();
  const monthKey = Utilities.formatDate(baseDate, TZ, 'yyyy-MM');
  const ss = SpreadsheetApp.getActive();
  const sheetName = `${monthKey} カレンダー`;
  const timetableSheet = ss.getSheetByName(SHEET_TIMETABLE);

  let sh = ss.getSheetByName(sheetName);
  if (!sh) {
    sh = ss.insertSheet(sheetName);
  } else {
    sh.clear();
  }

  if (timetableSheet) {
    const targetPosition = Math.min(timetableSheet.getIndex() + 1, ss.getNumSheets()); // 1-based position
    const prevActive = ss.getActiveSheet();
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(targetPosition);
    if (prevActive && prevActive !== sh) {
      ss.setActiveSheet(prevActive);
    }
  }

  const title = `${year}年${('0' + (month + 1)).slice(-2)}月 カレンダー`;
  const titleRange = sh.getRange('A1:G1');
  titleRange.merge();
  titleRange.setValue(title).setHorizontalAlignment('center').setFontWeight('bold');
  sh.getRange('C3:G3').setValues([[ '月', '火', '水', '木', '金' ]])
    .setHorizontalAlignment('center')
    .setFontWeight('bold');

  sh.setFrozenRows(3);
  sh.setColumnWidths(3, 5, 70);

  const startRow = 5;
  let currentRow = startRow;
  let lastWeekday = 0;

  const start = new Date(year, month, 1);
  const end = new Date(year, month + 1, 0);
  for (let d = new Date(start); d <= end; d = addDays(d, 1)) {
    const dow = d.getDay();
    if (dow === 0 || dow === 6) {
      continue; // skip 日曜・土曜
    }

    if (lastWeekday && dow <= lastWeekday) {
      currentRow += 1;
    }
    lastWeekday = dow;

    const col = 3 + (dow - 1); // C=3 が月曜(1)
    const cell = sh.getRange(currentRow, col);
    const dayNum = d.getDate();
    const daySheetName = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    const daySheet = ss.getSheetByName(daySheetName);
    if (daySheet) {
      cell.setFormula(`=HYPERLINK("#gid=${daySheet.getSheetId()}", "${dayNum}")`);
    } else {
      cell.setValue(dayNum);
    }
    cell.setHorizontalAlignment('center');
  }

  const lastRow = currentRow;
  if (lastRow >= startRow) {
    sh.getRange(startRow, 3, lastRow - startRow + 1, 5)
      .setVerticalAlignment('middle');
  }
}

/*** 指定期間の既存日次シートを削除 ***/
function deleteDailySheetsInRange(startDate, endDate, ss) {
  const start = Utilities.formatDate(new Date(startDate), TZ, 'yyyy-MM-dd');
  const end = Utilities.formatDate(new Date(endDate), TZ, 'yyyy-MM-dd');
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (!isDailySheetName(name)) return;
    if (name >= start && name <= end) {
      try {
        ss.deleteSheet(sh);
      } catch (e) {
        console.error('deleteDailySheetsInRange failed', { name, e: String(e) });
      }
    }
  });
}
