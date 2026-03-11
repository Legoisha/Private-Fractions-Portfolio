function Otkat() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var dataRange = sheet.getRange("F:F");
  var dataValues = dataRange.getValues();
  var lastFilledRow = -1;

  for (var i = 0; i < dataValues.length; i++) {
    if (dataValues[i][0].toString().toLowerCase() === "откат") {
      var startRow = i + 1;
      sheet.getRange(startRow, 2, 1, 8).clearContent();

      var numRows = sheet.getLastRow() - startRow;

      if (numRows > 0) {
        sheet.getRange(startRow + 1, 2, numRows, 7).copyTo(sheet.getRange(startRow, 2), {contentsOnly:false});
      }

    if (lastFilledRow !== -1){
    Logger.log("удалена строка "+ lastFilledRow);
    sheet.deleteRow(lastFilledRow);
    }

    var lastRow = sheet.getLastRow();
    for (var row = lastRow; row > 0; row--){
      var value = sheet.getRange(row, 2).getValue();
      if (value != ""){
        lastFilledRow = row;
        Logger.log("Удалена последняя заполненная строка: "+ lastFilledRow);
        sheet.deleteRow(lastFilledRow);
        break;
      }
    }
    }
  }
}

function convertToF4InMillions() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var rangeValues = ["F4", "M4", "M5", "M6", "M7", "M8"];
  
  rangeValues.forEach(function(rangeValue) {
    var value = sheet.getRange(rangeValue).getValue();
    
    if (value === "") {
      return; 
    }
    if (isNaN(value)) {
      return; 
    }
    
    var isMillion = value.toString().includes("000000");
    if (!isMillion) {
      sheet.getRange(rangeValue).setValue(value * 1000000);
    }
  });
}

function runOtkatAndConvert(e) {
  convertToF4InMillions();
  Otkat();
  Utilities.sleep(3000);
  Immunity(e);
}
