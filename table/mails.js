function Emails_Redactors() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var permissions = DriveApp.getFileById(ss.getId()).getEditors();
  var editorEmails = [];
  
  for (var i = 0; i < permissions.length; i++) {
    editorEmails.push(permissions[i].getEmail());
  }

  editorEmails.sort();

  var emailList = "Редакторы таблицы (от A до Z):\n" + editorEmails.join("\n");
  Logger.log(emailList);
}

function getEmail() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Частные фракции");
  var email = sheet.getRange("K12").getValue();
  if (email != "") {
    var action = sheet.getRange("J12").getValue();
    if (action == "Выдать" || action == "Снять") {
      changeAccess(email, sheet, action);
    }
  }
}

function changeAccess(email, sheet, action) {
  var fileId = SpreadsheetApp.getActiveSpreadsheet().getId();
  var file = DriveApp.getFileById(fileId);
  try {
    if (action == "Выдать") {
      file.addEditor(email);
    } else if (action == "Снять") {
      file.removeEditor(email);
    }
    sheet.getRange("L12").setValue("Успешно");
    sheet.getRange("J12:K12").clearContent();
    clearCells(sheet, 15);
  } catch (e) {
    sheet.getRange("L12").setValue("Ошибка: " + e.message);
    sheet.getRange("J12:K12").clearContent();
    clearCells(sheet, 15);
  }
}

function onEdit(event) {
  var range = event.range;
  if (range.getA1Notation() == "K12" && range.getSheet().getName() == "Частные фракции") {
    getEmail();
  }
}

function clearCells(sheet, seconds) {
  SpreadsheetApp.flush();
  var timer = seconds;
  while (timer > 0) {
    var value = sheet.getRange("L12").getValue().replace(/\s\(\d+\)/, "");
    sheet.getRange("L12").setValue(value + " (" + timer + ")");
    Utilities.sleep(1000);
    timer--;
  }
  sheet.getRange("L12").clearContent();
}
