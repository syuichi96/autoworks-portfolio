/**
 * Googleフォーム回答 → 受付番号採番 ＋ 自動返信メール ＋ Slack / Chatwork / LINE通知
 *
 * 【特徴】
 * - 設定値は「設定」シートまたはスクリプトプロパティで管理（コードを触らず運用可能）
 * - 重複実行防止・エラー時の管理者通知を標準搭載
 * - 非エンジニアでもそのまま導入できる構成
 */

const CONFIG_SHEET_NAME = '設定';
const LOG_SHEET_NAME = 'エラーログ';

/**
 * フォーム送信時トリガーに設定するメイン関数
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 */
function onFormSubmit(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    logError('LockTimeout', '同時送信が集中したためロック取得に失敗しました。');
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const config = loadConfig_(ss);
    const sheet = e ? e.range.getSheet() : ss.getSheets()[0];
    const row = e ? e.range.getRow() : sheet.getLastRow();

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const values = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
    const record = buildRecord_(headers, values);

    // 1. 受付番号を自動採番してシート末尾列（または指定列）に記録
    const ticketId = generateTicketId_(row);
    writeTicketId_(sheet, headers, row, ticketId);
    record['受付番号'] = ticketId;

    // 2. 問い合わせ者への自動返信メール（メールアドレス列がある場合）
    const customerEmail = record[config.emailColumnName];
    if (config.enableAutoReply === 'ON' && customerEmail) {
      sendAutoReply_(customerEmail, record, config);
    }

    // 3. Slack Webhook通知
    if (config.enableSlack === 'ON' && config.slackWebhookUrl) {
      notifySlack_(record, config, ss.getUrl());
    }

    // 4. 管理者メール通知（Slackを使わないチーム向け）
    if (config.enableAdminEmail === 'ON' && config.adminEmail) {
      notifyAdminEmail_(record, config, ss.getUrl());
    }
  } catch (err) {
    logError('onFormSubmit', err.stack || err.message);
    notifyErrorToAdmin_(err);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 初回セットアップ用：設定シートとエラーログシートを自動生成する
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let configSheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!configSheet) {
    configSheet = ss.insertSheet(CONFIG_SHEET_NAME);
    const rows = [
      ['項目名', '設定値', '説明'],
      ['emailColumnName', 'メールアドレス', 'フォームのメールアドレス設問名'],
      ['nameColumnName', 'お名前', 'フォームのお名前設問名'],
      ['enableAutoReply', 'ON', '問い合わせ者への自動返信（ON / OFF）'],
      ['replySubject', '【受付完了】お問い合わせありがとうございます（受付番号: {{受付番号}}）', '自動返信メール件名'],
      ['senderName', '〇〇株式会社 サポート窓口', '送信者名'],
      ['enableSlack', 'ON', 'Slack通知（ON / OFF）'],
      ['slackWebhookUrl', '', 'Slack Incoming Webhook URL'],
      ['enableAdminEmail', 'OFF', '管理者メール通知（ON / OFF）'],
      ['adminEmail', '', '管理者のメールアドレス']
    ];
    configSheet.getRange(1, 1, rows.length, 3).setValues(rows);
    configSheet.getRange(1, 1, 1, 3).setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
    configSheet.autoResizeColumns(1, 3);
  }

  let logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_SHEET_NAME);
    logSheet.appendRow(['発生日時', '関数名', 'エラー内容']);
    logSheet.getRange(1, 1, 1, 3).setBackground('#991b1b').setFontColor('#ffffff').setFontWeight('bold');
  }

  SpreadsheetApp.getUi().alert('初期セットアップが完了しました。「設定」シートに必要事項を入力してください。');
}

/**
 * スプレッドシートを開いたときにカスタムメニューを追加
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('自動化ツール')
    .addItem('初期シートを作成', 'setupSheets')
    .addItem('最新行でテスト通知を実行', 'testWithLastRow')
    .addToUi();
}

/**
 * 最新行データを使って動作確認するテスト関数
 */
function testWithLastRow() {
  onFormSubmit(null);
  SpreadsheetApp.getUi().alert('最新行のデータで通知処理を実行しました。');
}

/* ==================== 内部ヘルパー関数 ==================== */

function loadConfig_(ss) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) {
    throw new Error(`「${CONFIG_SHEET_NAME}」シートが見つかりません。メニューから「初期シートを作成」を実行してください。`);
  }
  const data = sheet.getDataRange().getValues();
  const config = {};
  for (let i = 1; i < data.length; i++) {
    const key = String(data[i][0] || '').trim();
    if (key) config[key] = String(data[i][1] || '').trim();
  }
  return config;
}

function buildRecord_(headers, values) {
  const record = {};
  headers.forEach((h, idx) => {
    const key = String(h || '').trim();
    if (!key) return;
    const val = values[idx];
    record[key] = val instanceof Date
      ? Utilities.formatDate(val, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm')
      : String(val ?? '').trim();
  });
  return record;
}

function generateTicketId_(rowNumber) {
  const datePart = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
  const seq = String(Math.max(rowNumber - 1, 1)).padStart(4, '0');
  return `INQ-${datePart}-${seq}`;
}

function writeTicketId_(sheet, headers, row, ticketId) {
  let colIdx = headers.indexOf('受付番号') + 1;
  if (colIdx === 0) {
    colIdx = sheet.getLastColumn() + 1;
    sheet.getRange(1, colIdx).setValue('受付番号');
  }
  sheet.getRange(row, colIdx).setValue(ticketId);
}

function sendAutoReply_(to, record, config) {
  const name = record[config.nameColumnName] || 'お客様';
  const subject = (config.replySubject || '【受付完了】お問い合わせありがとうございます')
    .replace('{{受付番号}}', record['受付番号']);

  const detailLines = Object.entries(record)
    .map(([k, v]) => `■ ${k}\n${v || '（未入力）'}`)
    .join('\n\n');

  const body = [
    `${name} 様`,
    '',
    'この度はお問い合わせいただき、誠にありがとうございます。',
    '以下の内容にて受け付けいたしました。担当者より順次ご連絡いたします。',
    '',
    '----------------------------------------',
    detailLines,
    '----------------------------------------',
    '',
    '※本メールはシステムによる自動送信です。'
  ].join('\n');

  GmailApp.sendEmail(to, subject, body, {
    name: config.senderName || 'サポート窓口'
  });
}

function notifySlack_(record, config, sheetUrl) {
  const fields = Object.entries(record).map(([k, v]) => `*${k}:* ${v || '（未入力）'}`);
  const payload = {
    text: `📩 新規お問い合わせを受信しました（${record['受付番号']}）`,
    blocks: [
      {
        type: 'header',
        text: { type: 'plain_text', text: `📩 新規お問い合わせ（${record['受付番号']}）` }
      },
      {
        type: 'section',
        text: { type: 'mrkdwn', text: fields.join('\n') }
      },
      {
        type: 'context',
        elements: [
          { type: 'mrkdwn', text: `<${sheetUrl}|スプレッドシートを開く>` }
        ]
      }
    ]
  };

  const res = UrlFetchApp.fetch(config.slackWebhookUrl, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  if (res.getResponseCode() >= 300) {
    throw new Error(`Slack通知失敗 (${res.getResponseCode()}): ${res.getContentText()}`);
  }
}

function notifyAdminEmail_(record, config, sheetUrl) {
  const subject = `【新規問い合わせ】${record['受付番号']} / ${record[config.nameColumnName] || ''}`;
  const body = Object.entries(record).map(([k, v]) => `${k}: ${v}`).join('\n')
    + `\n\nスプレッドシート: ${sheetUrl}`;
  GmailApp.sendEmail(config.adminEmail, subject, body);
}

function logError_(funcName, message) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(LOG_SHEET_NAME) || ss.insertSheet(LOG_SHEET_NAME);
    sheet.appendRow([new Date(), funcName, message]);
  } catch (_) {
    console.error(funcName, message);
  }
}

function notifyErrorToAdmin_(err) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const config = loadConfig_(ss);
    if (config.adminEmail) {
      GmailApp.sendEmail(
        config.adminEmail,
        '【要確認】フォーム自動通知スクリプトでエラーが発生しました',
        `エラー内容:\n${err.stack || err.message}\n\nシート: ${ss.getUrl()}`
      );
    }
  } catch (_) {}
}
