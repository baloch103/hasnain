const ALLOWED_SHEETS = ["FAIZAN1", "IMAM BUX", "MANSOOR", "OFFICE", "RAZA"];

function doGet(e) {
  const sheetName = (e && e.parameter && e.parameter.sheet) ? e.parameter.sheet : "FAIZAN1";
  if (!ALLOWED_SHEETS.includes(sheetName)) {
    return jsonResponse({ status: "error", message: "Invalid sheet name" });
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    return jsonResponse({ status: "error", message: "Sheet not found: " + sheetName });
  }

  const data = sheet.getDataRange().getValues();
  const rows = [];

  for (let i = 1; i < data.length; i++) {
    rows.push({
      rowNumber: i + 1,
      so: String(data[i][0] || ""),
      retailer: String(data[i][1] || ""),
      bvsId: String(data[i][2] || ""),
      telenorLoad: String(data[i][3] || ""),
      imei: String(data[i][4] || ""),
      name: String(data[i][5] || ""),
      cnic: String(data[i][6] || ""),
      address: String(data[i][7] || "")
    });
  }

  return jsonResponse({ status: "success", sheet: sheetName, data: rows });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ status: "error", message: "No payload received" });
    }

    const payload = JSON.parse(e.postData.contents);
    const sheetName = payload.sheet;
    const rowNumber = Number(payload.rowNumber);

    if (!ALLOWED_SHEETS.includes(sheetName) || !Number.isInteger(rowNumber) || rowNumber < 2) {
      return jsonResponse({ status: "error", message: "Invalid parameters" });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return jsonResponse({ status: "error", message: "Sheet not found: " + sheetName });
    }

    // Column C (3) se H (8) tak data update karna
    const values = [[
      payload.bvsId || "",
      payload.telenorLoad || "",
      payload.imei || "",
      payload.name || "",
      payload.cnic || "",
      payload.address || ""
    ]];

    sheet.getRange(rowNumber, 3, 1, 6).setValues(values);
    return jsonResponse({ status: "success", message: "Saved successfully!" });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
