/**
 * Auth.gs
 * - 祝日カレンダーへの初回アクセスなど認可確認用の補助関数
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
/*** 初回の権限取得用（任意） ***/
function authorizeCalendarOnce() {
  const calId = 'ja.japanese#holiday@group.v.calendar.google.com';
  const cal = CalendarApp.getCalendarById(calId);
  const now = new Date();
  const s = new Date(now.getFullYear(), now.getMonth(), 1);
  const e = new Date(now.getFullYear(), now.getMonth()+1, 1);
  const events = cal.getEvents(s, e);
  console.log('holiday events:', events.length);
}
