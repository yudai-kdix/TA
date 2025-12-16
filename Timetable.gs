/**
 * Timetable.gs
 * - 時間割シートを読み取り、曜日ごとのスロット（授業名/教室/時限/担当者）を構築
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
/*** 時間割の読み取り（縦持ち・複数行対応版） ***/
function readTimetable() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET_TIMETABLE);
  if (!sh) throw new Error('時間割 シートがありません');

  const lastRow = sh.getLastRow();
  const data = {};

  TIMETABLE_WEEKDAY_GROUPS.forEach(group => {
    const slots = [];
    const colClass = group.colStart;      // 授業名
    const colRoom = group.colStart + 1;   // 教室
    const colPeriod = group.colStart + 2; // 時限
    const colPersons = group.colStart + 3;// 担当者

    for (let row = TIMETABLE_DATA_START_ROW; row <= lastRow; row++) {
      const className = String(sh.getRange(row, colClass).getValue() || '').trim();
      const room = String(sh.getRange(row, colRoom).getValue() || '').trim();
      const periodRaw = sh.getRange(row, colPeriod).getValue();
      const periodName = String(periodRaw || `${row - TIMETABLE_DATA_START_ROW + 1}限`).trim();
      const personsRaw = String(sh.getRange(row, colPersons).getValue() || '').trim();
      const persons = personsRaw
        ? personsRaw.split(/[、,，\n]/).map(s => s.trim()).filter(Boolean)
        : [];

      // 行全体が空ならスキップ
      if (!className && !persons.length && !personsRaw && !periodRaw && !room) continue;

      // 授業名が空のときは読み飛ばし
      if (!className) continue;

      slots.push({ periodName, className, room, persons });
    }
    data[group.key] = slots;
  });

  return data;
}
