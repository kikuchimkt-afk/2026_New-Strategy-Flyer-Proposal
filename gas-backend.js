// =============================================================
// Google Apps Script バックエンド
// フライヤー管理システム - ファイルアップロード＆メタ情報管理
// =============================================================
// 
// 【セットアップ手順】
// 1. Google Drive に「FlyerUploads」フォルダを作成し、
//    フォルダIDを FOLDER_ID に設定
// 2. Google Sheets を新規作成し、シートIDを SHEET_ID に設定
// 3. シート名を「HTMLFlyers」と「PDFs」の2つ作成
//    - HTMLFlyers の1行目: id | file | title | desc | category | orientation | driveUrl | createdAt
//    - PDFs の1行目: id | file | title | desc | size | orientation | htmlFile | driveUrl | createdAt
// 4. このスクリプトを GAS にコピーし、ウェブアプリとしてデプロイ
//    - 実行ユーザー: 自分
//    - アクセス: 全員
// =============================================================

// ===== 設定 =====
const FOLDER_ID = '1Yv3jOJKf_AkPvSsg5YXaGw5jRUfVWfw1'; // Google DriveのフォルダID
const SHEET_ID = '16zmuCtQReiZ5-EXO6rqQBpfyvt75rMDBV7awmIXskM8';          // Google SheetsのID
const SHEET_HTML = 'HTMLFlyers';                    // HTMLフライヤー用シート名
const SHEET_PDF = 'PDFs';                          // PDF用シート名

// ===== CORS対応ヘルパー =====
function createJsonOutput(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===== GET API =====
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'list';

    if (action === 'list') {
      return createJsonOutput({ success: true, data: getHtmlFlyers() });
    } else if (action === 'listPdfs') {
      return createJsonOutput({ success: true, data: getPdfFiles() });
    } else if (action === 'listAll') {
      return createJsonOutput({
        success: true,
        data: {
          htmlFlyers: getHtmlFlyers(),
          pdfs: getPdfFiles()
        }
      });
    } else {
      return createJsonOutput({ success: false, error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return createJsonOutput({ success: false, error: err.toString() });
  }
}

// ===== POST API =====
function doPost(e) {
  try {
    const params = JSON.parse(e.postData.contents);
    const action = params.action;

    if (action === 'uploadHtml') {
      return createJsonOutput(uploadHtmlFlyer(params));
    } else if (action === 'uploadPdf') {
      return createJsonOutput(uploadPdfFile(params));
    } else if (action === 'deleteHtml') {
      return createJsonOutput(deleteHtmlFlyer(params.id));
    } else if (action === 'deletePdf') {
      return createJsonOutput(deletePdfFile(params.id));
    } else {
      return createJsonOutput({ success: false, error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return createJsonOutput({ success: false, error: err.toString() });
  }
}

// ===== HTMLフライヤー取得 =====
function getHtmlFlyers() {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_HTML);
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return []; // ヘッダーのみ

  const flyers = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue; // 空行スキップ
    flyers.push({
      id: row[0],
      file: row[1],
      title: row[2],
      desc: row[3],
      category: row[4],
      orientation: row[5],
      driveUrl: row[6],
      createdAt: row[7]
    });
  }
  return flyers;
}

// ===== PDF取得 =====
function getPdfFiles() {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_PDF);
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  const pdfs = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    pdfs.push({
      id: row[0],
      file: row[1],
      title: row[2],
      desc: row[3],
      size: row[4],
      orientation: row[5],
      htmlFile: row[6],
      driveUrl: row[7],
      createdAt: row[8]
    });
  }
  return pdfs;
}

// ===== HTMLフライヤーアップロード =====
function uploadHtmlFlyer(params) {
  const { fileName, fileData, title, desc, category, orientation } = params;

  // Base64デコードしてDriveに保存
  const blob = Utilities.newBlob(
    Utilities.base64Decode(fileData),
    'text/html',
    fileName
  );
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  // Google DriveのダイレクトリンクURL
  const fileId = file.getId();
  const driveUrl = 'https://drive.google.com/uc?export=view&id=' + fileId;

  // シートに記録
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_HTML);
  const id = Utilities.getUuid();
  const now = new Date().toISOString();
  sheet.appendRow([id, fileName, title, desc, category, orientation, driveUrl, now]);

  return {
    success: true,
    id: id,
    driveUrl: driveUrl,
    message: 'HTMLフライヤーを登録しました: ' + title
  };
}

// ===== PDFアップロード =====
function uploadPdfFile(params) {
  const { fileName, fileData, title, desc, size, orientation, htmlFile } = params;

  const blob = Utilities.newBlob(
    Utilities.base64Decode(fileData),
    'application/pdf',
    fileName
  );
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const fileId = file.getId();
  const driveUrl = 'https://drive.google.com/uc?export=view&id=' + fileId;

  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_PDF);
  const id = Utilities.getUuid();
  const now = new Date().toISOString();
  sheet.appendRow([id, fileName, title, desc, size, orientation, htmlFile, driveUrl, now]);

  return {
    success: true,
    id: id,
    driveUrl: driveUrl,
    message: 'PDFを登録しました: ' + title
  };
}

// ===== HTMLフライヤー削除 =====
function deleteHtmlFlyer(id) {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_HTML);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      // Drive上のファイルも削除試行
      try {
        const driveUrl = data[i][6];
        const driveFileId = driveUrl.match(/id=([^&]+)/);
        if (driveFileId) {
          DriveApp.getFileById(driveFileId[1]).setTrashed(true);
        }
      } catch (e) {
        // ファイルが既に削除済みの場合はスキップ
      }
      sheet.deleteRow(i + 1);
      return { success: true, message: '削除しました' };
    }
  }
  return { success: false, error: '指定されたIDが見つかりません' };
}

// ===== PDF削除 =====
function deletePdfFile(id) {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_PDF);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      try {
        const driveUrl = data[i][7];
        const driveFileId = driveUrl.match(/id=([^&]+)/);
        if (driveFileId) {
          DriveApp.getFileById(driveFileId[1]).setTrashed(true);
        }
      } catch (e) {
        // ファイルが既に削除済みの場合はスキップ
      }
      sheet.deleteRow(i + 1);
      return { success: true, message: '削除しました' };
    }
  }
  return { success: false, error: '指定されたIDが見つかりません' };
}
