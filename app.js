
const ALLOWED_SHEETS = [
  "FAIZAN1",
  "IMAM BUX",
  "MANSOOR",
  "OFFICE",
  "RAZA"
];

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile("Index")
    .setTitle("Retailer Data Portal - UFRDAH0004")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

// Load Google Sheet records
function getSheetData(sheetName) {
  try {
    if (!ALLOWED_SHEETS.includes(sheetName)) {
      throw new Error("Invalid sheet name");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      throw new Error("Sheet not found: " + sheetName);
    }

    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      return { status: "success", data: [] };
    }

    const data = sheet.getRange(2, 1, lastRow - 1, 8).getDisplayValues();

    const rows = data.map((r, index) => ({
      rowNumber: index + 2,
      so: r[0],
      retailer: r[1],
      bvsId: r[2],
      telenorLoad: r[3],
      imei: r[4],
      name: r[5],
      cnic: r[6],
      address: r[7]
    }));

    return {
      status: "success",
      data: rows
    };

  } catch (error) {
    return {
      status: "error",
      message: error.message
    };
  }
}

// Save retailer record
function saveRecord(payload) {
  try {
    if (!payload || !ALLOWED_SHEETS.includes(payload.sheet)) {
      throw new Error("Invalid sheet");
    }

    const rowNumber = Number(payload.rowNumber);

    if (!Number.isInteger(rowNumber) || rowNumber < 2) {
      throw new Error("Invalid row number");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(payload.sheet);

    if (!sheet || rowNumber > sheet.getLastRow()) {
      throw new Error("Record not found");
    }

    const values = [[
      String(payload.bvsId || ""),
      String(payload.telenorLoad || ""),
      String(payload.imei || ""),
      String(payload.name || ""),
      String(payload.cnic || ""),
      String(payload.address || "")
    ]];

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    try {
      sheet.getRange(rowNumber, 3, 1, 6).setValues(values);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }

    return {
      status: "success",
      message: "Record saved successfully!"
    };

  } catch (error) {
    return {
      status: "error",
      message: error.message
    };
  }
}
