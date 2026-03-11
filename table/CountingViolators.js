function getMostFrequentValues() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var columnE = sheet.getRange("E2:E").getNotes();
  var columnB = sheet.getRange("B2:B").getValues();
  
  var frequencyCounter = {};
  columnE.forEach(function(row, index) {
    var note = row[0];
    var organization = columnB[index][0];
    
    if (note.trim() !== '') {
      note = note.replace(/\s+/g, '');
      if (frequencyCounter[note]) {
        frequencyCounter[note].count++;
        frequencyCounter[note].organizations.push(organization);
      } else {
        frequencyCounter[note] = {
          count: 1,
          organizations: [organization]
        };
      }
    }
  });
  
  var results = [];
  for (var key in frequencyCounter) {
    results.push([key, frequencyCounter[key].count, frequencyCounter[key].organizations.join(", ")]);
  }
  results.sort(function(a, b) {
    return b[1] - a[1];
  });
  
  return results;
}

function outputMostFrequentValues() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var results = getMostFrequentValues();
  
  var outputRangeStartRow = 2;
  var outputRange = sheet.getRange(outputRangeStartRow, 16, results.length, 3); // столбцы P, Q, R
  outputRange.setValues(results);
}
