function doGet(e) {
  return HtmlService.createHtmlOutput("API is running");
}

function doPost(e) {
  var action = e.parameter.action;
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Students");
  var data = sheet.getDataRange().getValues();
  
  if (action === 'getResult') {
    var id = e.parameter.id;
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === id) {
        return ContentService.createTextOutput(JSON.stringify({
          "status": "success",
          "data": {
            "name": data[i][1],
            "math": data[i][2],
            "english": data[i][3],
            "biology": data[i][4],
            "civic education": data[i][5],
            "chemistry": data[i][6],
            "physics": data[i][7],
            "computer craft study": data[i][8],
            "agric science": data[i][9],
            "i.r.s": data[i][10],
            "b.b.c": data[i][11],
            "general wood work": data[i][12],
            "basic electricity": data[i][13],
            "total": data[i][14],
            "average": data[i][15],
            "grade": data[i][16]
          }
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({"status": "error"})).setMimeType(ContentService.MimeType.JSON);
  }

function doPost(e) {
  var action = e.parameter.action;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Students");

  // LOGIC FOR FETCHING (from previous step)
  if (action === 'getResult') {
    return handleGetResult(e, sheet); 
  }

  // LOGIC FOR SAVING NEW DATA
  if (action === 'saveScore') {
    try {
      sheet.appendRow([
        e.parameter.id,
        e.parameter.name,
        e.parameter.math,
        e.parameter.english,
        e.parameter.science,
        // The columns below will use Sheet formulas if you prefer, 
        // or we can send the raw math from JS
        e.parameter.total,
        e.parameter.average,
        e.parameter.grade
      ]);
      return ContentService.createTextOutput(JSON.stringify({"status": "success"}))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (f) {
      return ContentService.createTextOutput(JSON.stringify({"status": "error", "message": f.toString()}))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }
}

}