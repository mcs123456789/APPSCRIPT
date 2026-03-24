function doGet() {
  return HtmlService.createHtmlOutputFromFile("Login");
}

function checkLogin(user, pass){
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("ACCOUNTS");
  var data = sheet.getDataRange().getValues();
  for(var i=1; i<data.length; i++){
    var username = data[i][0].toString().trim();
    var password = data[i][1].toString().trim();
    var role     = data[i][2].toString().trim();
    if(username === user.trim() && password === pass.trim()){
      return role; // "admin" or "branch"
    }
  }
  return "INVALID";
}

function getPage(pageName){
  return HtmlService.createHtmlOutputFromFile(pageName).getContent();
}

function getFilteredInventory(filters){
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Inventory");
  var data = sheet.getDataRange().getValues();
  var results = [];

  for (var i = 1; i < data.length; i++) {
    var row = {
      date: data[i][0],
      item: data[i][1],
      brand: data[i][2],
      branch: data[i][3],
      cpu: data[i][4],
      gpu: data[i][5],
      segmentation: data[i][6],
      price: data[i][7],
      stock: data[i][8]
    };

    // Apply filters
    if ((filters.date && row.date != filters.date) ||
        (filters.item && !row.item.toLowerCase().includes(filters.item.toLowerCase())) ||
        (filters.brand && row.brand.toLowerCase() != filters.brand.toLowerCase()) ||
        (filters.branch && row.branch.toLowerCase() != filters.branch.toLowerCase()) ||
        (filters.cpu && row.cpu.toLowerCase() != filters.cpu.toLowerCase()) ||
        (filters.gpu && row.gpu.toLowerCase() != filters.gpu.toLowerCase()) ||
        (filters.segmentation && row.segmentation.toLowerCase() != filters.segmentation.toLowerCase()) ||
        (filters.price && row.price > parseFloat(filters.price))) {
      continue;
    }

    results.push(row);
  }
  return results;
}

// ─── BRANCH REQUEST FUNCTIONS ────────────────────────────────────────────────

/**
 * Appends one branch request row to the BRANCH_REQUESTS sheet.
 * Columns: Timestamp | DateReq | Item | Reason | Justification |
 *          QtyReq | HO Inv | BR Inv | BR SO | DSI | Incoming | Remarks | Status
 */
function submitBranchRequest(dateReq, item, reason, justification, qty,
                              hoInv, brInv, brSo, dsi, incoming, remarks) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("BRANCH_REQUESTS");

  // Auto-create sheet with headers if it doesn't exist
  if (!sheet) {
    sheet = ss.insertSheet("BRANCH_REQUESTS");
    sheet.appendRow([
      "TIMESTAMP","DATE REQ","COMPLETE ITEM DESCRIPTION","REASON","JUSTIFICATION",
      "QTY REQ","HO INV","BR INV","BR SO","DSI","INCOMING","REMARKS","STATUS"
    ]);
  }

  sheet.appendRow([
    new Date(),
    dateReq, item, reason, justification,
    qty, hoInv, brInv, brSo, dsi, incoming, remarks,
    "PENDING"
  ]);
}

/**
 * Returns all rows from BRANCH_REQUESTS as an array of objects.
 */
function getBranchRequests() {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("BRANCH_REQUESTS");
  if (!sheet) return [];

  var data = sheet.getDataRange().getValues();
  var results = [];

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    results.push({
      timestamp:     row[0]  ? Utilities.formatDate(new Date(row[0]), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm") : "",
      date:          row[1]  || "",
      item:          row[2]  || "",
      reason:        row[3]  || "",
      justification: row[4]  || "",
      qty:           row[5]  || "",
      hoinv:         row[6]  || "",
      brinv:         row[7]  || "",
      brso:          row[8]  || "",
      dsi:           row[9]  || "",
      incoming:      row[10] || "",
      remarks:       row[11] || "",
      status:        row[12] || "PENDING"
    });
  }
  return results;
}
