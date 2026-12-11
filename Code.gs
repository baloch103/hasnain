function doGet(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var data = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    result.push({
      id: data[i][0],
      so: data[i][1],
      retailer: data[i][2],
      bvs: data[i][3],
      telenor: data[i][4],
      name: data[i][5],
      cnic: data[i][6],
      address: data[i][7],
      filledBy: data[i][8]
    });
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['ID', 'SO', 'Retailer', "BVS User I'd", 'TELENOR LOAD', 'NAME', 'CNIC', 'ADRESS', 'Filled By', 'Updated At']);
  }
  var item = JSON.parse(e.postData.contents);
  var data = sheet.getDataRange().getValues();
  var rowIdx = -1;
  for (var i = 1; i < data.length; i++) {
    if (Number(data[i][0]) === Number(item.id)) {
      rowIdx = i + 1;
      break;
    }
  }
  var rowValues = [
    item.id,
    item.so,
    item.retailer,
    item.bvs,
    item.telenor,
    item.name,
    item.cnic,
    item.address,
    item.filledBy || '',
    item.updatedAt || ''
  ];
  if (rowIdx > 0) {
    sheet.getRange(rowIdx, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }
  return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
}
