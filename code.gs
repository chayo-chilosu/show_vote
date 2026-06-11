function doGet(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var data = sheet.getDataRange().getValues();

  var header = data.shift();
  var results = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var candidate = {
      name: row[0],
      score: row[1],
      image: row[2]
    };
    results.push(candidate);
  }

  // เรียงลำดับคะแนนจากมากไปน้อย
  results.sort(function(a, b) {
    return b.score - a.score;
  });

  var output = ContentService.createTextOutput(JSON.stringify(results));
  output.setMimeType(ContentService.MimeType.JSON);
  return output;
}