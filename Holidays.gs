/**
 * Holidays.gs
 * - 祝日カレンダーを考慮した平日列挙ユーティリティ
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
/*** 平日のみ＆祝日除外の列挙 ***/
function enumerateBusinessDaysOfMonth(anyDateInMonth) {
  const year = anyDateInMonth.getFullYear();
  const month = anyDateInMonth.getMonth(); // 0-based
  const start = new Date(year, month, 1);
  const end   = new Date(year, month + 1, 0);

  const holidayCalId = 'ja.japanese#holiday@group.v.calendar.google.com';
  const holidays = CalendarApp.getCalendarById(holidayCalId)
    .getEventsForDayRange
    ? getHolidaySetLegacy(start, end, holidayCalId)
    : getHolidaySet(start, end, holidayCalId); // 互換対応

  const days = [];
  for (let d = new Date(start); d <= end; d = addDays(d, 1)) {
    const dow = d.getDay();
    if (dow === 0 || dow === 6) continue;        // 土日除外
    const ymd = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    if (holidays.has(ymd)) continue;             // 祝日除外
    days.push(new Date(d));
  }
  return days;
}

// 現行API
function getHolidaySet(start, end, calId) {
  const cal = CalendarApp.getCalendarById(calId);
  const events = cal.getEvents(start, addDays(end, 1)); // 月末23:59まで含める
  const set = new Set();
  events.forEach(ev => {
    const d = ev.getAllDayStartDate();
    const ymd = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    set.add(ymd);
  });
  return set;
}

/*** 任意期間の平日列挙（祝日除外） ***/
function enumerateBusinessDaysInRange(startDate, endDate) {
  if (!startDate || !endDate) return [];
  const start = new Date(startDate);
  const end = new Date(endDate);
  if (start > end) return [];

  const holidayCalId = 'ja.japanese#holiday@group.v.calendar.google.com';
  const holidays = CalendarApp.getCalendarById(holidayCalId)
    .getEventsForDayRange
    ? getHolidaySetLegacy(start, end, holidayCalId)
    : getHolidaySet(start, end, holidayCalId);

  const days = [];
  for (let d = new Date(start); d <= end; d = addDays(d, 1)) {
    const dow = d.getDay();
    if (dow === 0 || dow === 6) continue;
    const ymd = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    if (holidays.has(ymd)) continue;
    days.push(new Date(d));
  }
  return days;
}

// 古い実装互換（万一のため）
function getHolidaySetLegacy(start, end, calId) {
  return getHolidaySet(start, end, calId);
}
