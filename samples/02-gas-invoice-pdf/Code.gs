/**
 * スプレッドシート → PDF請求書一括自動生成 ＋ Googleドライブ保存 ＋ Gmail下書き自動作成
 *
 * 【特徴】
 * - 請求一覧シートから「未発行」の行だけを抽出して一括PDF化
 * - テンプレートシートに差し込み、PDFをGoogleドライブの指定フォルダへ保存
 * - 送信先メールアドレスがあれば、PDF添付済みのGmail下書きを自動生成（誤送信防止）
 * - 処理済みの行に「発行済」ステータスとPDFリンクを自動記録
 */

const SHEET_LIST = '請求一覧';
const SHEET_TEMPLATE = '請求書テンプレート';
const SHEET_CONFIG = '設定';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('請求書自動化')
    .addItem('初期シートを作成（デモデータ込み）', 'setupInvoiceDemo')
    .addItem('未発行の請求書を一括PDF化＋メール下書き作成', 'generateInvoices')
    .addToUi();
}

/**
 * メイン処理：未発行レコードを一括PDF化＆メール下書き作成
 */
function generateInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName(SHEET_LIST);
  const templateSheet = ss.getSheetByName(SHEET_TEMPLATE);
  const config = loadInvoiceConfig_(ss);

  if (!listSheet || !templateSheet) {
    SpreadsheetApp.getUi().alert('シートが見つかりません。先に「初期シートを作成」を実行してください。');
    return;
  }

  const folder = config.outputFolderId
    ? DriveApp.getFolderById(config.outputFolderId)
    : DriveApp.getRootFolder();

  const data = listSheet.getDataRange().getValues();
  let processedCount = 0;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const [invoiceNo, issueDate, dueDate, clientName, email, itemName, qty, unitPrice, status] = row;

    if (!invoiceNo || status === '発行済') continue;

    const subtotal = Number(qty) * Number(unitPrice);
    const tax = Math.floor(subtotal * 0.1);
    const total = subtotal + tax;

    // 1. テンプレートシートに値を差し込み
    templateSheet.getRange('F2').setValue(invoiceNo);
    templateSheet.getRange('F3').setValue(formatDate_(issueDate));
    templateSheet.getRange('F4').setValue(formatDate_(dueDate));
    templateSheet.getRange('B5').setValue(`${clientName} 御中`);
    templateSheet.getRange('B10').setValue(itemName);
    templateSheet.getRange('D10').setValue(qty);
    templateSheet.getRange('E10').setValue(unitPrice);
    templateSheet.getRange('F10').setValue(subtotal);
    templateSheet.getRange('F12').setValue(subtotal);
    templateSheet.getRange('F13').setValue(tax);
    templateSheet.getRange('F14').setValue(total);
    SpreadsheetApp.flush();

    // 2. テンプレートシートをPDFに変換してGoogleドライブへ保存
    const fileName = `請求書_${invoiceNo}_${clientName}.pdf`;
    const pdfBlob = exportSheetToPdf_(ss.getId(), templateSheet.getSheetId(), fileName);
    const pdfFile = folder.createFile(pdfBlob);

    // 3. Gmail下書きを自動作成（誤送信防止のため自動送信ではなく下書き作成）
    if (email && config.createGmailDraft === 'ON') {
      const subject = `【ご請求書送付】${itemName}（${invoiceNo}）`;
      const body = [
        `${clientName} ご担当者様`,
        '',
        'いつも大変お世話になっております。',
        `「${itemName}」のご請求書を添付にてお送りいたします。`,
        '',
        `■ 請求番号：${invoiceNo}`,
        `■ ご請求金額：${total.toLocaleString()}円（税込）`,
        `■ お支払期限：${formatDate_(dueDate)}`,
        '',
        'ご確認のほど、よろしくお願いいたします。',
        '',
        config.senderSignature || ''
      ].join('\n');

      GmailApp.createDraft(email, subject, body, {
        attachments: [pdfFile.getAs(MimeType.PDF)]
      });
    }

    // 4. 一覧シートにステータスとPDF URLを記録
    listSheet.getRange(i + 1, 9).setValue('発行済');
    listSheet.getRange(i + 1, 10).setValue(pdfFile.getUrl());
    processedCount++;
  }

  SpreadsheetApp.getUi().alert(`完了しました：${processedCount}件の請求書PDF（およびメール下書き）を作成しました。`);
}

/**
 * デモ用シート一式を自動構築する関数
 */
function setupInvoiceDemo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. 請求一覧シート
  let listSheet = ss.getSheetByName(SHEET_LIST) || ss.insertSheet(SHEET_LIST);
  listSheet.clear();
  const listRows = [
    ['請求番号', '発行日', '支払期限', '取引先名', 'メールアドレス', '品目', '数量', '単価', 'ステータス', 'PDFリンク'],
    ['INV-202612-001', '2026/12/10', '2026/12/31', '株式会社サンプル商事', 'sample@example.com', '業務自動化システム開発費', 1, 50000, '未発行', ''],
    ['INV-202612-002', '2026/12/10', '2026/12/31', '合同会社テスト企画', 'test@example.com', 'Webサイト保守・修正費', 1, 20000, '未発行', '']
  ];
  listSheet.getRange(1, 1, listRows.length, 10).setValues(listRows);
  listSheet.getRange(1, 1, 1, 10).setBackground('#0f172a').setFontColor('#ffffff').setFontWeight('bold');
  listSheet.autoResizeColumns(1, 10);

  // 2. 請求書テンプレートシート
  let tpl = ss.getSheetByName(SHEET_TEMPLATE) || ss.insertSheet(SHEET_TEMPLATE);
  tpl.clear();
  tpl.getRange('B2').setValue('御 請 求 書').setFontSize(20).setFontWeight('bold');
  tpl.getRange('E2:E4').setValues([['請求番号'], ['発行日'], ['お支払期限']]).setFontWeight('bold');
  tpl.getRange('B5').setValue('取引先名 御中').setFontSize(14).setFontWeight('bold');
  tpl.getRange('B9:F9').setValues([['品目', '', '数量', '単価', '金額']])
    .setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
  tpl.getRange('E12:E14').setValues([['小計'], ['消費税(10%)'], ['合計金額（税込）']]).setFontWeight('bold');
  tpl.getRange('E10:F14').setNumberFormat('#,##0');
  tpl.setColumnWidths(2, 5, 130);

  // 3. 設定シート
  let cfg = ss.getSheetByName(SHEET_CONFIG) || ss.insertSheet(SHEET_CONFIG);
  cfg.clear();
  cfg.getRange(1, 1, 4, 3).setValues([
    ['項目名', '設定値', '説明'],
    ['outputFolderId', '', 'PDF保存先のGoogleドライブフォルダID（空欄ならマイドライブ直下）'],
    ['createGmailDraft', 'ON', 'Gmail下書きの自動作成（ON / OFF）'],
    ['senderSignature', '〇〇株式会社 経理担当', 'メール署名']
  ]);
  cfg.getRange(1, 1, 1, 3).setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
  cfg.autoResizeColumns(1, 3);

  SpreadsheetApp.getUi().alert('デモ用シートを作成しました。「請求書自動化」メニューから一括PDF化を実行できます。');
}

/* ==================== 内部ヘルパー関数 ==================== */

function exportSheetToPdf_(spreadsheetId, sheetId, fileName) {
  const url = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export`
    + `?format=pdf&gid=${sheetId}&size=A4&portrait=true&fitw=true`
    + `&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false`;

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error(`PDF生成に失敗しました (${response.getResponseCode()})`);
  }
  return response.getBlob().setName(fileName);
}

function loadInvoiceConfig_(ss) {
  const sheet = ss.getSheetByName(SHEET_CONFIG);
  const config = {};
  if (!sheet) return config;
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][0] || '').trim();
    if (k) config[k] = String(rows[i][1] || '').trim();
  }
  return config;
}

function formatDate_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Tokyo', 'yyyy/MM/dd');
  }
  return String(val || '');
}
