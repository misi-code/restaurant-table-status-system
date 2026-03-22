const SHEET_ID = "1J7HFak0sUfQ_eYaP64DHaPwX13Hi62-RYlB_l4-NJP0";
const SHEET_NAME = "table_status";

function doPost(e) {
  try {
    const raw = e.postData.contents;
    const data = JSON.parse(raw);
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(["timestamp", "table_id", "status", "status_label", "image_url"]);
    }

    // AIの判定結果（status）を確実に取得
    let status = "99";
    
    // JSONの中から数字だけを抽出する安全な方法
    if (data.status) {
      // {03} や "03" から数字だけを取り出す
      let match = String(data.status).match(/\d+/);
      if (match) {
        status = match[0].padStart(2, "0");
      }
    } else if (data.result_text) {
      let match = String(data.result_text).match(/\d+/);
      if (match) {
        status = match[0].padStart(2, "0");
      }
    }

    const tableId = data.table_id || "テーブル01";
    const imageUrl = (data.pics && data.pics[0]) ? data.pics[0] : "";
    const labels = {
      "01": "準備済み", 
      "02": "水提供済み",
      "03": "食事中", 
      "04": "片付け待ち", 
      "99": "判定不可"
    };
    const label = labels[status] || "不明";

    // スプレッドシートへ保存
    sheet.appendRow([new Date(), tableId, status, label, imageUrl]);

    return ContentService.createTextOutput("ok").setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    return ContentService.createTextOutput("error: " + err.message).setMimeType(ContentService.MimeType.TEXT);
  }
}

// ダッシュボードへのデータ受け渡し用
function doGet() {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    const latestByTable = {};
    
    // 最新の状態をテーブルごとにまとめる
    for (let i = 1; i < data.length; i++) {
      const [ts, tableId, status, label, imageUrl] = data[i];
      if (!tableId) continue;
      latestByTable[tableId] = {
        table_id: String(tableId),
        status: String(status).padStart(2, "0"),
        status_label: label,
        image_url: imageUrl,
        timestamp: ts ? new Date(ts).toISOString() : null
      };
    }
    
    const result = {
      tables: Object.values(latestByTable),
      updated_at: new Date().toISOString()
    };
    
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (e) {
    return ContentService.createTextOutput(JSON.stringify({error: e.message}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
