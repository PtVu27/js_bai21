function doGet(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var action = e.parameter.action;
    var callback = e.parameter.callback; // Cho JSONP
    
    var result = { success: false, message: "", data: null };
    
    // ===== THÊM SẢN PHẨM =====
    if (action === "add") {
      var id = e.parameter.id;
      var name = e.parameter.name;
      var price = e.parameter.price;
      
      // Validation
      if (!id || !name || !price) {
        result.message = "Thiếu thông tin sản phẩm (id, name, price)";
        return sendResponse(result, callback);
      }
      
      var timestamp = new Date().toLocaleString("vi-VN");
      sheet.appendRow([id, name, price, timestamp]);
      
      result.success = true;
      result.message = "Thêm sản phẩm thành công";
      result.data = { id: id, name: name, price: price, timestamp: timestamp };
      return sendResponse(result, callback);
    }
    
    // ===== LẤY DANH SÁCH SẢN PHẨM =====
    if (action === "list") {
      var data = sheet.getDataRange().getValues();
      var products = [];
      
      // Bỏ qua header (dòng đầu tiên nếu có)
      for (var i = 1; i < data.length; i++) {
        if (data[i][0]) { // Chỉ lấy dòng có ID
          products.push({
            id: data[i][0],
            name: data[i][1],
            price: data[i][2],
            timestamp: data[i][3]
          });
        }
      }
      
      result.success = true;
      result.message = "Lấy danh sách thành công";
      result.data = products;
      return sendResponse(result, callback);
    }
    
    // ===== XÓA SẢN PHẨM =====
    if (action === "delete") {
      var deleteId = e.parameter.id;
      
      if (!deleteId) {
        result.message = "Thiếu ID sản phẩm cần xóa";
        return sendResponse(result, callback);
      }
      
      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(deleteId)) {
          sheet.deleteRow(i + 1); // +1 vì sheet index từ 1
          result.success = true;
          result.message = "Xóa sản phẩm thành công";
          return sendResponse(result, callback);
        }
      }
      
      result.message = "Không tìm thấy sản phẩm với ID: " + deleteId;
      return sendResponse(result, callback);
    }
    
    // ===== CẬP NHẬT SẢN PHẨM =====
    if (action === "update") {
      var updateId = e.parameter.id;
      var updateName = e.parameter.name;
      var updatePrice = e.parameter.price;
      
      if (!updateId || !updateName || !updatePrice) {
        result.message = "Thiếu thông tin cập nhật (id, name, price)";
        return sendResponse(result, callback);
      }
      
      var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(updateId)) {
          var timestamp = new Date().toLocaleString("vi-VN");
          sheet.getRange(i + 1, 2).setValue(updateName);
          sheet.getRange(i + 1, 3).setValue(updatePrice);
          sheet.getRange(i + 1, 4).setValue(timestamp);
          
          result.success = true;
          result.message = "Cập nhật sản phẩm thành công";
          result.data = { id: updateId, name: updateName, price: updatePrice, timestamp: timestamp };
          return sendResponse(result, callback);
        }
      }
      
      result.message = "Không tìm thấy sản phẩm với ID: " + updateId;
      return sendResponse(result, callback);
    }
    
    // Mặc định
    result.message = "API Ready. Actions: add, list, update, delete";
    return sendResponse(result, callback);
    
  } catch (error) {
    Logger.log("Error: " + error.toString());
    var errorResult = { success: false, message: "Lỗi: " + error.toString(), data: null };
    return sendResponse(errorResult, e.parameter.callback);
  }
}

// Hàm trả về response (hỗ trợ JSONP)
function sendResponse(result, callback) {
  var jsonOutput = JSON.stringify(result);
  
  if (callback) {
    // JSONP response
    return ContentService.createTextOutput(callback + "(" + jsonOutput + ")")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  
  // JSON response thông thường
  return ContentService.createTextOutput(jsonOutput)
    .setMimeType(ContentService.MimeType.JSON);
}

// Hàm test
function testAdd() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.appendRow([99, "Test Product", 100000, new Date().toLocaleString("vi-VN")]);
  Logger.log("Done");
}

// Hàm khởi tạo header cho Sheet (chạy 1 lần)
function initSheet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var headers = sheet.getRange(1, 1, 1, 4).getValues()[0];
  
  // Kiểm tra nếu chưa có header thì thêm
  if (!headers[0] || headers[0] !== "ID") {
    sheet.insertRowBefore(1);
    sheet.getRange(1, 1, 1, 4).setValues([["ID", "Tên sản phẩm", "Giá", "Thời gian"]]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold");
  }
  Logger.log("Sheet initialized");
}
