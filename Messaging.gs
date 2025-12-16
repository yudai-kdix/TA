/**
 * Messaging.gs
 * - LINE push送信（簡易マルチキャスト）ユーティリティ
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
/*** LINE送信（pushでの簡易マルチキャスト） ***/
function lineMulticast(text) {
  try {
    const props = PropertiesService.getScriptProperties();
    const token = props.getProperty('LINE_CHANNEL_ACCESS_TOKEN');
    const idStr = props.getProperty('LINE_GROUP_ID') || '';
    if (!token || !idStr) throw new Error('LINEのトークンまたは送信先が未設定です');

    const to = idStr.split(',').map(s => s.trim()).filter(Boolean);
    const urlPush = 'https://api.line.me/v2/bot/message/push';

    to.forEach(id => {
      const payload = { to: id, messages: [{ type: 'text', text }] };
      UrlFetchApp.fetch(urlPush, {
        method: 'post',
        contentType: 'application/json; charset=utf-8',
        headers: { Authorization: `Bearer ${token}` },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
    });
    return true;
  } catch (e) {
    console.error('LINE送信エラー', e);
    return false;
  }
}
