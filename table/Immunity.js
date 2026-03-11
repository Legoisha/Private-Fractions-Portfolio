function Immunity(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var b4Value = sheet.getRange("B4").getValue();
  var f4Value = sheet.getRange("F4").getValue();
  
  if (!e || !e.range || e.range.getA1Notation() !== "F4") {
    Logger.log("Работа скрипта была завершена, изменения было не в F4");
    return;
  }

  if (f4Value === "") {
    Logger.log("Ячейка F4 пустая. Скрипт отключается.");
    return;
  }
  
  var f4Note = sheet.getRange("F4").getNote();
  if (f4Note !== "") {
    Logger.log("В ячейке F4 уже есть примечание. Скрипт отключается.");
    return;
  }

  var m4Cell = sheet.getRange("M4");
  var m5Cell = sheet.getRange("M5");
  var m6Cell = sheet.getRange("M6");
  var m7Cell = sheet.getRange("M7");
  var m8Cell = sheet.getRange("M8");

  var organizationValue;
  if (b4Value === "SFFM") {
    organizationValue = m4Cell.getValue();
  } else if (b4Value === "LVFM") {
    organizationValue = m5Cell.getValue();
  } else if (b4Value === "Insurance company") {
    organizationValue = m6Cell.getValue();
  } else if (b4Value === "MCSF") {
    organizationValue = m7Cell.getValue();
  } else if (b4Value === "MC Jefferson") {
    organizationValue = m8Cell.getValue();
  } else {
    Logger.log("Неверное значение ячейки B4");
    return;
  }

  var stringOrganizationValue = organizationValue.toString();
  var cleanedOrganizationValue = stringOrganizationValue.replace(/\$| |,/g, "");
  var numericOrganizationValue = parseFloat(cleanedOrganizationValue);

  if (!isNaN(numericOrganizationValue)) {
    var subtractedValue;
    var noteMessage;

    if (f4Value >= numericOrganizationValue) {
      subtractedValue = numericOrganizationValue;
      noteMessage = "Иммунитет на " + subtractedValue.toLocaleString().replace(/,/g, ".") + "$";
      f4Value -= numericOrganizationValue;
      organizationValue = "";
    } else {
      subtractedValue = f4Value;
      noteMessage = "Иммунитет на " + subtractedValue.toLocaleString().replace(/,/g, ".") + "$";
      f4Value = 0;
      organizationValue = numericOrganizationValue - subtractedValue;
    }

    if (b4Value === "SFFM") {
      m4Cell.setValue(organizationValue);
    } else if (b4Value === "LVFM") {
      m5Cell.setValue(organizationValue);
    } else if (b4Value === "Insurance company") {
      m6Cell.setValue(organizationValue);
    } else if (b4Value === "MCSF") {
      m7Cell.setValue(organizationValue);
    } else if (b4Value === "MC Jefferson") {
      m8Cell.setValue(organizationValue);
    }

    sheet.getRange("F4").setValue(f4Value);
    sheet.getRange("F4").setNote(noteMessage);

    Logger.log("Операция успешно завершена. Новое значение в F4: " + f4Value);
    Logger.log("Новое значение в ячейке организации: " + organizationValue);
    Logger.log("Примечание (note): " + noteMessage);
  } else {
    Logger.log("Значение для выбранной организации не является числом");
  }
  
  if (f4Value === 0) {
    sheet.getRange("G4").setValue("-");
  }
}
