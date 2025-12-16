/**
 * Logging.gs
 * - 代打募集ログの記録・重複防止・募集ログ削除のユーティリティ
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
/*** ログ出力 ***/
function logRow(type, monthSheet, row, date, period, cls, room, who, result) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET_LOG) || ss.insertSheet(SHEET_LOG);

  // ヘッダーが無ければ設定
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 10).setValues([[
      '記録時刻', '種類', 'シート', '行', '日付', '時限', '授業名', '教室', '募集主/代打', '結果'
    ]]);
  }

  const normSheet = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v).trim();
  const normYMD   = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy/MM/dd') : String(v).trim();
  const normNum   = v => (typeof v === 'number') ? String(v) : (Number(String(v).trim()) + '')
    .replace('NaN', String(v).trim());

  const key = [String(type).trim(), normSheet(monthSheet), normNum(row), normYMD(date), normNum(period), String(cls).trim(), String(room).trim(), String(who).trim()].join('\u0001');

  // 既存の重複記録がある場合は書き込まない（タイプ＋対象行が一致）
  const lastRow = sh.getLastRow();
  if (lastRow >= 2) {
    const values = sh.getRange(2, 1, lastRow - 1, 10).getValues();
    const exists = values.some(r => {
      const key2 = [String(r[1]).trim(), normSheet(r[2]), normNum(r[3]), normYMD(r[4]), normNum(r[5]), String(r[6]).trim(), String(r[7]).trim(), String(r[8]).trim()].join('\u0001');
      return key2 === key;
    });
    if (exists) return; // 重複ならスキップ
  }

  const ts = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  sh.appendRow([ts, type, monthSheet, row, formatDateYMD(date), period, cls, room, who, result]);

  // 日付セルに日付シートへのハイパーリンクを付与（存在する場合のみ）
  try {
    const lastRow = sh.getLastRow();
    const dateKey = Utilities.formatDate(new Date(date), TZ, 'yyyy-MM-dd');
    const targetSheet = ss.getSheetByName(dateKey);
    if (targetSheet) {
      const formula = `=HYPERLINK("#gid=${targetSheet.getSheetId()}", "${formatDateYMD(date)}")`;
      sh.getRange(lastRow, 5).setFormula(formula);
    }
  } catch (linkErr) {
    console.warn('logRow hyperlink set failed', linkErr);
  }
}

/** 募集ログを削除（確定時に視認性を保つため） */
function removeRecruitLog(monthSheet, row, date, period, cls, person) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET_LOG);
  if (!sh) return 0;

  const lastRow = sh.getLastRow();
  if (lastRow < 1) return 0;

  const normSheet = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v).trim();
  const normYMD   = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy/MM/dd') : String(v).trim();
  const normNum   = v => (typeof v === 'number') ? String(v) : (Number(String(v).trim()) + '')
    .replace('NaN', String(v).trim());

  const ymd = formatDateYMD(date);
  const values = sh.getRange(1, 1, lastRow, 10).getValues();

  // デバッグ出力（必要に応じてコメントアウト可）
  console.log('removeRecruitLog try', { monthSheet, row, ymd, period, cls, person, lastRow });

  let deleted = 0;
  let pass = 1;

  const tryDelete = (predicate) => {
    let count = 0;
    for (let i = sh.getLastRow() - 1; i >= 0; i--) {
      const r = sh.getRange(i + 1, 1, 1, 9).getValues()[0];
      if (predicate(r)) {
        sh.deleteRow(i + 1);
        count++;
      }
    }
    return count;
  };

  // Pass1: 厳密一致（タイプ/シート/行/日付/時限/授業名/募集主）
  deleted = tryDelete(r => String(r[1]).trim() === '募集'
    && normSheet(r[2]) === normSheet(monthSheet)
    && normNum(r[3]) === normNum(row)
    && normYMD(r[4]) === normYMD(ymd)
    && normNum(r[5]) === normNum(period)
    && String(r[6]).trim() === String(cls).trim()
    && String(r[8]).trim() === String(person).trim());

  if (deleted > 0) {
    console.log('removeRecruitLog deleted (pass1):', deleted);
    return deleted;
  }

  // Pass2: 中庸一致（タイプ/シート/日付/時限/授業名）
  pass = 2;
  deleted = tryDelete(r => String(r[1]).trim() === '募集'
    && normSheet(r[2]) === normSheet(monthSheet)
    && normYMD(r[4]) === normYMD(ymd)
    && normNum(r[5]) === normNum(period)
    && String(r[6]).trim() === String(cls).trim());
  if (deleted > 0) {
    console.log('removeRecruitLog deleted (pass2):', deleted);
    return deleted;
  }

  // Pass3: 最小一致（タイプ/シート/行）
  pass = 3;
  deleted = tryDelete(r => String(r[1]).trim() === '募集'
    && normSheet(r[2]) === normSheet(monthSheet)
    && normNum(r[3]) === normNum(row));
  if (deleted > 0) {
    console.log('removeRecruitLog deleted (pass3):', deleted);
    return deleted;
  }

  console.warn('removeRecruitLog not found', { monthSheet, row, ymd, period, cls, person, pass });
  return 0; // 削除なし
}
