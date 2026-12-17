/**
 * 全時 AI 代理 第 9 節範例：依名單批次產生文件
 *
 * 使用前準備：
 * 1. 建立 Docs 範本，內容含 {{姓名}}、{{公司}}、{{專案名稱}}、{{日期}} 佔位符
 * 2. 建立 Sheets 名單，欄位順序：姓名、公司、專案名稱、日期、文件連結
 * 3. 把下方 TEMPLATE_DOC_ID 換成你的範本文件 ID
 * 4. 先執行 generateOneForTest 測試一筆，確認無誤再執行 generateAll
 */

const TEMPLATE_DOC_ID = '請換成你的範本文件ID';
const SHEET_NAME = '名單'; // 名單工作表名稱，依實際情況修改

function generateOneForTest() {
  generateDocuments_(1); // 只處理第一筆資料列
}

function generateAll() {
  generateDocuments_(null); // 處理全部資料列
}

function generateDocuments_(limit) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const rows = sheet.getDataRange().getValues();
  const header = rows[0];
  const linkCol = header.indexOf('文件連結') + 1; // 回寫連結的欄位（1 起算）
  if (linkCol === 0) throw new Error('名單缺少「文件連結」欄位');

  const template = DriveApp.getFileById(TEMPLATE_DOC_ID);
  let done = 0;

  for (let i = 1; i < rows.length; i++) {
    if (limit !== null && done >= limit) break;
    const [name, company, project, date] = rows[i];
    if (!name) continue; // 跳過空白列

    // 複製範本建立新文件
    const copy = template.makeCopy(`${name}_${project}_文件`);
    const doc = DocumentApp.openById(copy.getId());
    const body = doc.getBody();

    // 替換佔位符
    body.replaceText('{{姓名}}', String(name));
    body.replaceText('{{公司}}', String(company));
    body.replaceText('{{專案名稱}}', String(project));
    body.replaceText('{{日期}}', formatDate_(date));
    doc.saveAndClose();

    // 連結回寫試算表，可追溯每一份文件
    sheet.getRange(i + 1, linkCol).setValue(copy.getUrl());
    done++;
  }

  Logger.log(`完成 ${done} 份文件`);
}

function formatDate_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(value);
}
