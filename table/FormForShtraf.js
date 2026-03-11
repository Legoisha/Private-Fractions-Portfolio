function I22() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  var i22Value = sheet.getRange("I22").getValue();
  if (i22Value !== true) {
    return;
  }

  sheet.getRange("I22").setValue(false);
  SpreadsheetApp.flush();

  var name = sheet.getRange("B4").getValue();
  var penalty = sheet.getRange("F4").getValue().toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  var reason = sheet.getRange("E4").getValue();
  var note = sheet.getRange("E4").getNote();
  var noteF4 = sheet.getRange("F4").getNote();

  var excludedWords = ["Ранга", "ранга", "Ранге", "ранге", "Ранг", "ранг"];
  excludedWords.forEach(function(word) {
    if (reason.includes(word)) {
      reason = reason.replace(new RegExp(word, "g"), "");
    }
  });

  var rankList = [
    "7", "8", "9", "10",
    "лидер", "Лидер", "лидера", "Лидера", "лидеру", "Лидеру", "лидера", "Лидера", "лидером", "Лидером", "лидере", "Лидере", "лидеры", "Лидеры", "лидеров", "Лидеров", "лидерам", "Лидерам", "лидеров", "Лидеров", "лидерами", "Лидерами", "лидерах", "Лидерах", 'лид', 'Лид',
    'заместитель', 'Заместитель', 'заместителя', 'Заместителя', 'заместителю', 'Заместителю', 'заместителя', 'Заместителя', 'заместителем', 'Заместителем', 'заместителе', 'Заместителе',
    'заместители', 'Заместители', 'заместителей', 'Заместителей', 'заместителям', 'Заместителям', 'заместителей', 'Заместителей', 'заместителями', 'Заместителями', 'заместителях', 'Заместителях',
    'зама', 'Зама'
  ];

  var reasonArray = reason.split(" ");
  var rank = "";

  if (rankList.includes(reasonArray[1].toLowerCase())) {
    rank = reasonArray[1];
    reason = reason.replace(rank, "");
  } else {
    Logger.log("Ранг не найден");
  }

  var rankText = "";

  if (rank) {
    if (rank == '7' || rank == '8') {
      rankText = ' от ' + rank + '-го ранга';
    }
    else if (rank == '9') {
      rankText = ' от заместителя';
    }
    else if (rank == '10') {
      rankText = ' от лидера';
    }
    else if (rank == 'зам' || rank == 'зама' || rank == 'Зама' || rank == 'заместитель' || rank == 'заместителя' || rank == 'заместителем' || rank == 'заместителе' || rank == 'заместители' || rank == 'заместителей' || rank == 'заместителям' || rank == 'заместителями' || rank == 'заместителях') {
      rankText = ' от заместителя';
    } else if (rank == 'лидера' || rank == 'лидер' || rank == 'лидере' || rank == 'лидером' || rank == 'лидеры' || rank == 'лидеров' || rank == 'лидерам' || rank == 'лидерах' || rank == 'лид' || rank == 'Лид') {
      rankText = ' от лидера';
    }
  }

  var noteText = "";
  if (noteF4){
    noteText = " [" + noteF4.trim() + "]";
  }

  var balance = getBalanceForName(sheet, name);
  var balanceText = "";

  if (noteF4) {
    balance = balance.replace(/\s/g, "").replace(/\B(?=(\d{3})+(?!\d))/g, ".");
    balanceText = " || Остаток: " + balance + "$]";
  }
  

  var text = "#" + name + ", +штраф в размере " + penalty + "$. Причина: Нарушение правил сервера" + rankText + " (" + reason.trim() + ", " + note.trim() + ")" + noteText;
  if (balance !== "") {
    text += balanceText;
  }

  text = text.replace(/]\s\|\|/g, " ||");

  text = text.trim();

  sheet.getRange("J22").setValue(text);
  SpreadsheetApp.flush();

  Utilities.sleep(10000);

  sheet.getRange("J22").clearContent();
}

function getBalanceForName(sheet, name) {
  var nameToBalanceMap = {
    "SFFM": "M4",
    "LVFM": "M5",
    "Insurance company": "M6",
    "MCSF": "M7",
    "MC Jefferson": "M8"
  };

  var balanceCell = sheet.getRange(nameToBalanceMap[name]);
  return balanceCell.getValue().toString();
}
