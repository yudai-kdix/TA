/**
 * Utils.gs
 * - 日付操作・シート名判定など共通ユーティリティ
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
/*** 汎用ユーティリティ ***/
function addDays(d, n) {
  const x = new Date(d);
  x.setDate(x.getDate() + n);
  return x;
}

function isMonthSheetName(name) {
  return /^\d{4}-\d{2}$/.test(name); // 例: 2025-10
}

function isDailySheetName(name) {
  return /^\d{4}-\d{2}-\d{2}$/.test(name); // 例: 2025-10-28
}

function formatDateYMD(d) {
  if (!d) return '';
  return Utilities.formatDate(new Date(d), TZ, 'yyyy/MM/dd');
}

/** 学期設定の取得（年度設定シート A3-F3） */
function getTermRange(term) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET_YEAR_CONFIG);
  if (!sh) throw new Error('年度設定 シートがありません');

  const vals = sh.getRange('A3:F3').getValues()[0];
  const [firstStart, firstEnd, secondStart, winterStart, winterEnd, secondEnd] = vals;

  const toDate = v => (v && Object.prototype.toString.call(v) === '[object Date]') ? new Date(v) : null;
  const fStart = toDate(firstStart);
  const fEnd = toDate(firstEnd);
  const sStart = toDate(secondStart);
  const wStart = toDate(winterStart);
  const wEnd = toDate(winterEnd);
  const sEnd = toDate(secondEnd);

  if (term === '前期') {
    if (!fStart || !fEnd) throw new Error('前期の開始/終了日が年度設定シートに入力されていません');
    return { start: fStart, end: fEnd, excludeRanges: [] };
  }
  if (term === '後期') {
    if (!sStart || !sEnd) throw new Error('後期の開始/終了日が年度設定シートに入力されていません');
    const excludes = (wStart && wEnd) ? [{ start: wStart, end: wEnd }] : [];
    return { start: sStart, end: sEnd, excludeRanges: excludes };
  }

  throw new Error('学期は「前期」または「後期」を指定してください');
}
