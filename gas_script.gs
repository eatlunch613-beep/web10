/**
 * Google Apps Script 雲端後端程式碼
 * 
 * 若要不破壞您現有的 doPost 邏輯，您只需要將「刪除邏輯」放在 doPost 函式的最上方，
 * 當偵測到 action 為 "delete" 時優先處理並結束；其餘情況則會繼續執行您原有的邏輯。
 */

function doGet(e) {
  // 原有的 doGet 邏輯...
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var action = e.parameter.action;
  
  if (action === "read") {
    var data = [];
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
      for (var i = 0; i < values.length; i++) {
        data.push({
          id: values[i][0],
          name: values[i][1],
          email: values[i][2],
          role: values[i][3]
        });
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: "success", data: data }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    
    // 【新增的刪除邏輯判斷】
    // 如果傳入的 JSON 含有 action: "delete" 且包含 id，則優先處理刪除並回傳
    if (data.action === "delete" && data.id) {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
      var idToDelete = data.id;
      var lastRow = sheet.getLastRow();
      var deleted = false;
      
      if (lastRow > 1) {
        var values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        // 從後往前搜尋以安全地刪除列
        for (var i = values.length - 1; i >= 0; i--) {
          if (values[i][0].toString() === idToDelete.toString()) {
            sheet.deleteRow(i + 2); // getValues 是從第二列開始的，所以列索引為 i + 2
            deleted = true;
          }
        }
      }
      
      var result = deleted 
        ? { status: "success", message: "✨ 資料刪除成功" }
        : { status: "error", message: "找不到該 ID 的資料" };
        
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    // ==========================================
    // 【您原有的其他 doPost 邏輯置於此處】
    // 例如：新增資料的 appendRow 邏輯...
    // ==========================================
    
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var id = new Date().getTime().toString();
    var name = data.name;
    var email = data.email;
    var role = data.role;
    
    sheet.appendRow([id, name, email, role]);
    
    return ContentService.createTextOutput(JSON.stringify({ status: "success", message: "✨ 資料新增成功" }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
