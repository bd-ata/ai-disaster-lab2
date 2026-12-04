/**
 * 新北市北大國小｜AI 防災創作實驗室
 * Google Apps Script 雲端自動收件程式（同時接收「純圖檔」與「北大留念套框檔」）
 *
 * 【3 分鐘設定步驟】
 * 1. 在 Google 雲端硬碟建立一個收件資料夾，打開資料夾並複製網址列最後的資料夾 ID，貼到下方 FOLDER_ID。
 * 2. （選填）建立一份 Google 試算表用來記錄收件清單，複製試算表網址 /d/ 後面的 ID，貼到下方 SHEET_ID（留空則不寫入試算表）。
 * 3. 前往 https://script.google.com/ 開啟新專案，將本檔案所有程式碼貼上並儲存。
 * 4. 點右上角「部署」→「新增部署作業」→ 類型選「網路應用程式」：
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 按「部署」並完成授權，複製產生的「網路應用程式網址」（結尾是 /exec）。
 * 6. 將該網址貼到 作品留念室.html 頂端的 gasUrl 欄位（或在網頁「⚙️ 管理員設定」中貼上）即可！
 */

const FOLDER_ID = '請貼上你的Google雲端資料夾ID';
const SHEET_ID  = ''; // 選填：若要同步寫入 Google 試算表收件清單，請貼上試算表 ID

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const rootFolder = DriveApp.getFolderById(FOLDER_ID);

    // 自動建立兩個分類子資料夾，方便現場工作人員直接印製套框版
    const pureFolder   = getOrCreateSubFolder_(rootFolder, '01_純圖檔');
    const framedFolder = getOrCreateSubFolder_(rootFolder, '02_北大留念套框檔_印製用');

    const stamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'MMdd_HHmmss');
    const pureName   = appendStamp_(data.pureFilename   || '作品_純圖.jpg', stamp);
    const framedName = appendStamp_(data.framedFilename || '作品_北大留念框.jpg', stamp);

    const pureBlob   = Utilities.newBlob(Utilities.base64Decode(data.pureBase64),   'image/jpeg', pureName);
    const framedBlob = Utilities.newBlob(Utilities.base64Decode(data.framedBase64), 'image/jpeg', framedName);

    const pureFile   = pureFolder.createFile(pureBlob);
    const framedFile = framedFolder.createFile(framedBlob);

    // 若有設定試算表 ID，自動寫入收件紀錄
    if (SHEET_ID) {
      const ss = SpreadsheetApp.openById(SHEET_ID);
      const sheet = ss.getSheets()[0];
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(['上傳時間', '學校／單位', '設計者姓名', '方向', '純圖檔名', '純圖連結', '套框檔名', '套框連結', '印製狀態']);
      }
      sheet.appendRow([
        Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss'),
        data.unit || '',
        data.name || '',
        data.orientation || '',
        pureName,
        pureFile.getUrl(),
        framedName,
        framedFile.getUrl(),
        '待印製'
      ]);
    }

    return ContentService
      .createTextOutput(JSON.stringify({
        ok: true,
        pureFilename: pureName,
        framedFilename: framedName,
        pureUrl: pureFile.getUrl(),
        framedUrl: framedFile.getUrl()
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getOrCreateSubFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function appendStamp_(filename, stamp) {
  const dot = filename.lastIndexOf('.');
  if (dot === -1) return filename + '_' + stamp;
  return filename.slice(0, dot) + '_' + stamp + filename.slice(dot);
}
