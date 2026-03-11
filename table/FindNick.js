function onOpen() {
  var ui = SpreadsheetApp.getUi();

  ui.createMenu("Панель инструментов")
    .addItem("Поиск по никнейму", "showInputDialog")
    .addToUi();
}

function showInputDialog() {
  var ui = SpreadsheetApp.getUi();
  var dialogTitle = "Поиск по никнейму";
  var dialogMessage = "Введите никнейм. Если несколько никнеймов, разделите их запятой.";

  var htmlOutput = HtmlService.createHtmlOutput(
  '<style>' +
    'body { ' +
      'display: flex; ' +
      'flex-direction: column; ' +
      'justify-content: center; ' +
      'align-items: center; ' +
      'text-align: center; ' +
      'height: 100vh; ' +
      'margin-top: -8px; ' +
      'animation: fade-in 1s ease-in; ' +
      'background-position: center; ' +
      'background-repeat: no-repeat; ' +
      'background-size: cover; ' +
    '}' +
    '@keyframes fade-in { from { opacity: 0; } to { opacity: 1; } }' +
    '.input-container { margin-bottom: 10px; animation: slide-up 1s ease-in; }' +
    '@keyframes slide-up { from { transform: translateY(20px); opacity: 0; } to { transform: translateY(0); opacity: 1; } }' +
    '.input-container input { font-size: 10px; width: 300px; padding: 8px; border: 1px solid #ccc; border-radius: 4px; animation: fade-in 1s ease-in; }' +
    '.button-container { margin-top: 20px; animation: slide-up 1s ease-in; }' +
    '.button-container button { font-size: 12px; width: 150px; padding: 12px; background-color: #4CAF50; color: white; border: none; border-radius: 4px; cursor: pointer; transition: background-color 0.3s; animation: fade-in 1s ease-in; }' +
    '.button-container button:hover { background-color: #45a049; }' +
    '</style>' +
    '<h3 style="font-family: \'Tahoma\', sans-serif; color: black;">' + dialogMessage + '</h3>' +
    '<div class="input-container">' +
    '<input type="text" id="nicknamesInput">' +
    '</div>' +
    '<div class="button-container">' +
    '<button onclick="findNicknames()" id="findButton">Найти</button>' +
    '</div>' +
    '<script>' +
    'function findNicknames() { ' +
    'var nicknamesInput = document.getElementById(\'nicknamesInput\').value; ' +
    'var findButton = document.getElementById(\'findButton\'); ' +
    'findButton.disabled = true; ' +
    'findButton.innerHTML = \'Поиск...\'; ' +
    'google.script.run.withFailureHandler(function () { ' +
    'findButton.disabled = false; ' +
    'findButton.innerHTML = \'Найти\'; ' +
    '}).highlightRows(nicknamesInput); ' +
    'google.script.host.close(); ' +
    '} </script>'
  );

  ui.showModalDialog(htmlOutput, dialogTitle);
}


function highlightRows(nicknames) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

  var targetValues = nicknames.split(",");
  for (var i = 0; i < targetValues.length; i++) {
    targetValues[i] = targetValues[i].trim();
  }

  var notesRange = sheet.getRange("E:E");
  var notes = notesRange.getNotes();

  for (var i = 0; i < notes.length; i++) {
    var note = notes[i][0];
    var row = i + 1;
    var rangeToHighlight = sheet.getRange("B" + row + ":H" + row);

    if (targetValues.indexOf(note) !== -1) {
      rangeToHighlight.setBackground("#9ddba2");
    }
  }

  var trigger = ScriptApp.newTrigger("resetColor")
    .timeBased()
    .after(30000)
    .create();

  var scriptProperties = PropertiesService.getScriptProperties();
  scriptProperties.setProperty("triggerId", trigger.getUniqueId());
  scriptProperties.setProperty("targetValues", JSON.stringify(targetValues));
}

function resetColor() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

  var range = sheet.getRange("B:H");
  var backgrounds = range.getBackgrounds();

  var notesRange = sheet.getRange("E:E");
  var notes = notesRange.getNotes();

  var scriptProperties = PropertiesService.getScriptProperties();
  var targetValues = JSON.parse(scriptProperties.getProperty("targetValues"));

  for (var i = 0; i < backgrounds.length; i++) {
    var note = notes[i][0];
    var row = i + 1;
    var background = backgrounds[i][0];

    if (targetValues.indexOf(note) !== -1 && background === "#9ddba2") {
      var rangeToReset = sheet.getRange("B" + row + ":H" + row);
      rangeToReset.setBackground(null);
    }
  }

  var triggerId = scriptProperties.getProperty("triggerId");
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getUniqueId() === triggerId) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  scriptProperties.deleteProperty("triggerId");
  scriptProperties.deleteProperty("targetValues");
}
