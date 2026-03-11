function onEditPodstanovka(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Частные фракции");
  var range = sheet.getRange("B3:H2000");
  var values = range.getValues();
  var row = e.range.getRow();
  var col = e.range.getColumn();

  Logger.log("[onEditPodstanovka] Событие редактирования: row = " + row + ", col = " + col);

  if (col == 2 && row >= 3 && row <= 4) {
    if (values[row - 3][0] != "" && values[row - 3][1] == "") {
      Logger.log("[onEditPodstanovka] Выполнение подстановки данных для строки " + (row - 2));

      switch (values[row - 3][0]) {
        case "SFFM":
          values[row - 3][1] = sheet.getRange("K16").getValue();
          values[row - 3][2] = sheet.getRange("L16").getValue();
          break;
        case "LVFM":
          values[row - 3][1] = sheet.getRange("K17").getValue();
          values[row - 3][2] = sheet.getRange("L17").getValue();
          break;
        case "Insurance company":
          values[row - 3][1] = sheet.getRange("K18").getValue();
          values[row - 3][2] = sheet.getRange("L18").getValue();
          break;
        case "MCSF":
          values[row - 3][1] = sheet.getRange("K19").getValue();
          values[row - 3][2] = sheet.getRange("L19").getValue();
          break;
        case "MC Jefferson":
          values[row - 3][1] = sheet.getRange("K20").getValue();
          values[row - 3][2] = sheet.getRange("L20").getValue();
          break;
        default:
          values[row - 3][1] = "Select fraction";
          values[row - 3][2] = "Select fraction";
      }

      values[row - 3][6] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd.MM.yyyy HH:mm:ss");
      range.setValues(values);

      Logger.log("[onEditPodstanovka] Подстановка данных завершена для строки " + (row - 2));
    }
  }

  if (col == 2 && row == 3) {
    Logger.log("[onEditPodstanovka] Выполнение специальной операции для строки 3");

    var lastRowB = range.getLastRow();
    if (lastRowB > 4) {
      var sourceRange = sheet.getRange(4, 2, lastRowB - 4, 7);
      sourceRange.copyTo(sheet.getRange(5, 2));
    }
    var sourceRange = sheet.getRange(3, 2, 1, 7);
    sourceRange.copyTo(sheet.getRange(4, 2));
    sourceRange.clearContent();

    sheet.getRange("F4").setFormula('="*"');

    Logger.log("[onEditPodstanovka] Специальная операция завершена для строки 3");
  }
}
