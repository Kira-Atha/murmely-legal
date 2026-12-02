function doPost(event) {
  const email = String(event?.parameter?.email ?? "").trim();
  const emailPattern = /^[a-z0-9.!#$%&'*+/=?^`{|}~_-]+@[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?)*$/i;
  if (email.length > 254 || !emailPattern.test(email)) {
    return signupResponse_(false);
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return signupResponse_(false);
  }

  try {
    const properties = PropertiesService.getScriptProperties();
    const spreadsheetId = properties.getProperty("ALPHA_SIGNUP_SPREADSHEET_ID");
    const sheetId = properties.getProperty("ALPHA_SIGNUP_SHEET_ID");
    if (!spreadsheetId || !sheetId || !/^\d+$/.test(sheetId)) {
      throw new Error("Missing alpha signup spreadsheet or sheet ID.");
    }

    const sheet = SpreadsheetApp.openById(spreadsheetId).getSheetById(Number(sheetId));
    if (!sheet) {
      throw new Error("Alpha signup sheet not found.");
    }

    registerAlphaEmail_(sheet, email);
    return signupResponse_(true);
  } catch (error) {
    console.error(error);
    return signupResponse_(false);
  } finally {
    lock.releaseLock();
  }
}

function registerAlphaEmail_(sheet, email) {
  const [[timestampHeader, emailHeader]] = sheet.getRange(1, 1, 1, 2).getDisplayValues();
  if (!/^(horodateur|timestamp)$/i.test(timestampHeader.trim()) ||
      !/^adresse (gmail|e-mail)$/i.test(emailHeader.trim())) {
    throw new Error("Unexpected columns in the alpha signup sheet.");
  }

  const lastRow = sheet.getLastRow();
  const data = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()) : null;
  const rows = data ? data.getDisplayValues() : [];
  const emailKey = email.toLowerCase();
  if (rows.some(([, storedEmail]) => storedEmail.trim().toLowerCase() === emailKey)) {
    return;
  }

  const formulas = data ? data.getFormulas() : [];
  const firstFreeIndex = rows.findIndex((row, index) =>
    row.every(value => value === "") && formulas[index].every(formula => formula === "")
  );
  const targetRow = firstFreeIndex === -1 ? lastRow + 1 : firstFreeIndex + 2;
  const maxRows = sheet.getMaxRows();
  if (targetRow > maxRows) {
    sheet.insertRowsAfter(maxRows, targetRow - maxRows);
  }

  // Keep the address as text even if its first character can be interpreted by Sheets.
  const emailCellValue = /^[=']/.test(email) ? "'" + email : email;
  sheet.getRange(targetRow, 1, 1, 2).setValues([[new Date(), emailCellValue]]);
  SpreadsheetApp.flush();
}

function signupResponse_(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok }))
    .setMimeType(ContentService.MimeType.JSON);
}
