// 設定
const CHANNEL_ACCESS_TOKEN = PropertiesService.getScriptProperties().getProperty('CHANNEL_ACCESS_TOKEN');
const USER_ID = PropertiesService.getScriptProperties().getProperty('USER_ID');

// LINEからのメッセージを受信
function doPost(e) {
  const events = JSON.parse(e.postData.contents).events;
  events.forEach(event => {
    // ユーザーIDをスプレッドシートに記録
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    sheet.getRange('E1').setValue(event.source.userId);
    
    if (event.type === 'message' && event.message.type === 'text') {
      const text = event.message.text.trim();
      handleMessage(text);
    }
  });
}

// メッセージ処理
function handleMessage(text) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();

  // 「全」コマンド
  if (text === '全') {
    sendStatus(sheet, lastRow);
    return;
  }

  // 番号コマンド
  const num = parseInt(text);
  if (!isNaN(num) && num >= 1 && num <= lastRow - 1) {
    const row = num + 1;
    const taskName = sheet.getRange(row, 1).getValue();
    const limitHours = sheet.getRange(row, 2).getValue();
    
    // 最終接触時刻を更新
    sheet.getRange(row, 3).setValue(new Date());
    
    // 返信
    const msg = `🔥 ${taskName} 完了！キタコレ！\n残り${limitHours}h`;
    sendMessage(msg);
    return;
  }

  sendMessage('コマンドが違うよ。番号か「全」を送ってね');
}

// 全タスクの状況を返信
function sendStatus(sheet, lastRow) {
  let msg = '📊 EmberTimer 状況\n\n';
  
  for (let i = 2; i <= lastRow; i++) {
    const taskName = sheet.getRange(i, 1).getValue();
    const limitHours = sheet.getRange(i, 2).getValue();
    const lastTouch = sheet.getRange(i, 3).getValue();
    
    const now = new Date();
    const elapsed = lastTouch ? (now - lastTouch) / 3600000 : limitHours;
    const remaining = limitHours - elapsed;
    const gauge = makeGauge(elapsed, limitHours);
    const emoji = remaining <= 24 ? '⚠️' : '✅';
    
    msg += `${emoji} ${i-1}. ${taskName}\n${gauge} 残り${Math.max(0, Math.floor(remaining))}h\n\n`;
  }
  
  sendMessage(msg);
}

// ゲージ生成（7マス）
function makeGauge(elapsed, limit) {
  const ratio = Math.min(elapsed / limit, 1);
  const filled = Math.round(ratio * 7);
  return '[' + '■'.repeat(filled) + '□'.repeat(7 - filled) + ']';
}

// LINEにメッセージ送信
function sendMessage(text) {
  const url = 'https://api.line.me/v2/bot/message/push';
  const payload = {
    to: USER_ID,
    messages: [{ type: 'text', text: text }]
  };
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + CHANNEL_ACCESS_TOKEN
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  Logger.log(response.getContentText()); // エラー詳細を記録
}

// 毎朝7:00の自動通知
function morningNotification() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  sendStatus(sheet, lastRow);
}

function testToken() {
  const url = 'https://api.line.me/v2/bot/info';
  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: {
      'Authorization': 'Bearer ' + CHANNEL_ACCESS_TOKEN
    },
    muteHttpExceptions: true
  });
  Logger.log(response.getContentText());
}
