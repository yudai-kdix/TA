/**
 * LineWebhook.gs
 * - LINE Webhook受信とグループID登録、簡易署名検証/返信処理
 *
 * @author Yudai Homma (2212110335)
 * @version 1.0.1
 * @created 2025/12/16
 *
 * @revisions
 * - 2025/12/16 created
 */
// LineWebhook.gs
function doPost(e) {
  const props = PropertiesService.getScriptProperties();
  const CHANNEL_SECRET = props.getProperty('LINE_CHANNEL_SECRET');

  // e 安全にパース
  const body = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';

  // // GAS Webアプリは多くの場合ヘッダを取得できない
  // const signature = getHeaderSafe(e, 'X-Line-Signature'); // たぶん null が返る

  // // 署名が「取得できた時だけ」検証。取得できない環境(GAS)ではスキップ
  // if (signature && !checkSignature(CHANNEL_SECRET, body, signature)) {
  //   return ContentService.createTextOutput('bad signature').setHttpStatusCode(403);
  // }

  const json = JSON.parse(body);
  const event = json.events && json.events[0];
  if (!event) return ContentService.createTextOutput('ok');

  // グループ内の発言などで届く
  const src = event.source || {};
  const isTextMessage = event.type === 'message' && event.message && event.message.type === 'text';
  if (src.type === 'group' && src.groupId && isTextMessage) {
    const msg = (event.message.text || '').trim();

    // 初期設定キーワードでのみ保存
    if (msg === '初期設定') {
      props.setProperty('LINE_GROUP_ID', src.groupId); // 保存
      lineReply(event.replyToken, 'このグループを送信先として登録しました。');
      return ContentService.createTextOutput('ok');
    }

    // 「/id」で確認返信（登録済みの場合のみ）
    if (msg === '/id') {
      const saved = props.getProperty('LINE_GROUP_ID');
      const text = saved ? `登録済みの groupId: ${saved}` : 'まだ登録されていません。「初期設定」と送信してください。';
      lineReply(event.replyToken, text);
    }
  }

  return ContentService.createTextOutput('ok');
}

// 返信（reply）
function lineReply(replyToken, text) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_ACCESS_TOKEN');
  const url = 'https://api.line.me/v2/bot/message/reply';
  const payload = {
    replyToken,
    messages: [{ type: 'text', text }]
  };
  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    headers: { Authorization: `Bearer ${token}` },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
}

// 署名検証（簡易版）
function checkSignature(secret, body, signature) {
  if (!secret) return true; // デバッグ時はスキップ可
  const sig = Utilities.computeHmacSha256Signature(body, secret);
  const enc = Utilities.base64Encode(sig);
  return enc === signature;
}
