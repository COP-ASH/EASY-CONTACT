/**
 * Easy Contact - Google Apps Script Backend
 * ------------------------------------------
 * Google Sheet Columns (Row 1):
 *   ID | Zone | Range | District | Name | Mobile
 *
 * Deployment settings:
 *   - Execute as: Me
 *   - Who has access: Anyone
 *
 * Note on CORS:
 *   Browser fetch() requests send JSON as Content-Type "text/plain;charset=utf-8"
 *   so no CORS preflight (OPTIONS) is triggered. doPost parses e.postData.contents.
 */

const SHEET_NAME = "Contacts";
const HEADERS = ["ID", "Zone", "Range", "District", "Name", "Mobile"];
const LAST_UPDATED_PROP_KEY = "DB_LAST_UPDATED";

/**
 * Handle HTTP GET requests.
 * Supports:
 *   ?action=list (default) -> Returns all contact rows as JSON.
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "list";

    if (action === "list") {
      const contacts = getAllContacts_();
      const dbLastUpdated = PropertiesService.getScriptProperties().getProperty(LAST_UPDATED_PROP_KEY) || "";
      return jsonResponse_({
        status: "success",
        count: contacts.length,
        dbLastUpdated: dbLastUpdated,
        data: contacts
      });
    }

    return jsonResponse_({
      status: "error",
      message: "Unsupported GET action: " + action
    });
  } catch (err) {
    return jsonResponse_({
      status: "error",
      message: err.message || "Unexpected server error"
    });
  }
}

/**
 * Handle HTTP POST requests for Create, Update, Delete, and Bulk Upload.
 * Expected JSON body:
 *   { action: "create", data: { Zone, Range, District, Name, Mobile } }
 *   { action: "update", data: { ID, Zone, Range, District, Name, Mobile } }
 *   { action: "delete", id: "123" }
 *   { action: "bulk",   mode: "upsert" | "replace", rows: [ { ID?, Zone, Range, District, Name, Mobile }, ... ] }
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const payload = parsePayload_(e);
    const action = String(payload.action || "").toLowerCase();

    if (action === "create" || action === "insert") {
      const created = createContact_(payload.data || {});
      return jsonResponse_({
        status: "success",
        message: "Contact added successfully",
        data: created
      });
    }

    if (action === "update") {
      const updated = updateContact_(payload.data || {});
      return jsonResponse_({
        status: "success",
        message: "Contact updated successfully",
        data: updated
      });
    }

    if (action === "delete") {
      const targetId = payload.id || (payload.data && payload.data.ID);
      deleteContact_(targetId);
      return jsonResponse_({
        status: "success",
        message: "Contact deleted successfully",
        id: String(targetId)
      });
    }

    if (action === "bulk") {
      const rows = Array.isArray(payload.rows) ? payload.rows : [];
      const mode = payload.mode === "replace" ? "replace" : "upsert";
      const summary = bulkUpsertContacts_(rows, mode);
      return jsonResponse_({
        status: "success",
        message: "Bulk operation completed",
        summary: summary
      });
    }

    if (action === "setlastupdated") {
      const markedDate = cleanText_(payload.date);
      if (!markedDate) {
        throw new Error("Date value is required.");
      }
      PropertiesService.getScriptProperties().setProperty(LAST_UPDATED_PROP_KEY, markedDate);
      return jsonResponse_({
        status: "success",
        message: "DB Last Updated date saved",
        dbLastUpdated: markedDate
      });
    }

    return jsonResponse_({
      status: "error",
      message: "Unsupported POST action: " + action
    });
  } catch (err) {
    return jsonResponse_({
      status: "error",
      message: err.message || "Unexpected server error"
    });
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * Sheet Access & CRUD Helpers
 * ========================================================================== */

/**
 * Returns the Contacts sheet, creating it and setting headers if needed.
 */
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  // Fall back to the first sheet if "Contacts" doesn't exist yet and rename/use it
  if (!sheet) {
    const allSheets = ss.getSheets();
    if (allSheets.length > 0 && allSheets[0].getLastRow() === 0) {
      sheet = allSheets[0];
      sheet.setName(SHEET_NAME);
    } else if (allSheets.length > 0 && hasExpectedHeaders_(allSheets[0])) {
      sheet = allSheets[0];
    } else {
      sheet = ss.insertSheet(SHEET_NAME);
    }
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/**
 * Checks if row 1 of a sheet already matches the expected headers.
 */
function hasExpectedHeaders_(sheet) {
  if (sheet.getLastColumn() < HEADERS.length) return false;
  const firstRow = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  return HEADERS.every(function (h, idx) {
    return String(firstRow[idx]).trim().toLowerCase() === h.toLowerCase();
  });
}

/**
 * Reads all contact rows from the sheet and returns an array of objects.
 */
function getAllContacts_() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getDisplayValues();
  const contacts = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    // Skip completely blank rows
    if (!row[0] && !row[4] && !row[5]) continue;

    contacts.push({
      ID: String(row[0]).trim(),
      Zone: String(row[1]).trim(),
      Range: String(row[2]).trim(),
      District: String(row[3]).trim(),
      Name: String(row[4]).trim(),
      Mobile: String(row[5]).trim()
    });
  }

  return contacts;
}

/**
 * Inserts a new contact row with an auto-generated sequential ID (unless supplied).
 */
function createContact_(input) {
  validateContactInput_(input);
  const sheet = getSheet_();
  const nextId = input.ID ? String(input.ID).trim() : generateNextId_(sheet);

  const rowValues = [
    nextId,
    cleanText_(input.Zone),
    cleanText_(input.Range),
    cleanText_(input.District),
    cleanText_(input.Name),
    cleanMobile_(input.Mobile)
  ];

  const targetRow = sheet.getLastRow() + 1;
  // Format ID and Mobile as plain text so leading '+' or '0' is preserved
  sheet.getRange(targetRow, 1).setNumberFormat("@");
  sheet.getRange(targetRow, 6).setNumberFormat("@");
  sheet.getRange(targetRow, 1, 1, HEADERS.length).setValues([rowValues]);

  return {
    ID: rowValues[0],
    Zone: rowValues[1],
    Range: rowValues[2],
    District: rowValues[3],
    Name: rowValues[4],
    Mobile: rowValues[5]
  };
}

/**
 * Updates an existing contact row matched by ID.
 */
function updateContact_(input) {
  const targetId = cleanText_(input.ID);
  if (!targetId) {
    throw new Error("Contact ID is required for update.");
  }
  validateContactInput_(input);

  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, targetId);
  if (rowIndex === -1) {
    throw new Error("Contact not found for ID: " + targetId);
  }

  const rowValues = [
    targetId,
    cleanText_(input.Zone),
    cleanText_(input.Range),
    cleanText_(input.District),
    cleanText_(input.Name),
    cleanMobile_(input.Mobile)
  ];

  sheet.getRange(rowIndex, 1).setNumberFormat("@");
  sheet.getRange(rowIndex, 6).setNumberFormat("@");
  sheet.getRange(rowIndex, 1, 1, HEADERS.length).setValues([rowValues]);

  return {
    ID: rowValues[0],
    Zone: rowValues[1],
    Range: rowValues[2],
    District: rowValues[3],
    Name: rowValues[4],
    Mobile: rowValues[5]
  };
}

/**
 * Deletes an existing contact row matched by ID.
 */
function deleteContact_(id) {
  const targetId = cleanText_(id);
  if (!targetId) {
    throw new Error("Contact ID is required for delete.");
  }

  const sheet = getSheet_();
  const rowIndex = findRowIndexById_(sheet, targetId);
  if (rowIndex === -1) {
    throw new Error("Contact not found for ID: " + targetId);
  }

  sheet.deleteRow(rowIndex);
}

/**
 * Bulk inserts or updates rows from uploaded Excel/CSV JSON.
 * mode = "upsert": updates rows matching an existing ID; appends rows without a matching ID.
 * mode = "replace": clears existing rows and writes all uploaded rows cleanly.
 */
function bulkUpsertContacts_(rows, mode) {
  if (!rows || rows.length === 0) {
    throw new Error("No rows provided for bulk upload.");
  }

  const sheet = getSheet_();
  let inserted = 0;
  let updated = 0;
  let skipped = 0;

  if (mode === "replace") {
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.deleteRows(2, lastRow - 1);
    }

    const batch = [];
    let seq = 1;

    for (var i = 0; i < rows.length; i++) {
      var item = rows[i] || {};
      var name = cleanText_(item.Name);
      var mobile = cleanMobile_(item.Mobile);
      if (!name || !mobile) {
        skipped++;
        continue;
      }

      var rowId = cleanText_(item.ID) || String(seq++);
      batch.push([
        rowId,
        cleanText_(item.Zone),
        cleanText_(item.Range),
        cleanText_(item.District),
        name,
        mobile
      ]);
      inserted++;
    }

    if (batch.length > 0) {
      sheet.getRange(2, 1, batch.length, 1).setNumberFormat("@");
      sheet.getRange(2, 6, batch.length, 1).setNumberFormat("@");
      sheet.getRange(2, 1, batch.length, HEADERS.length).setValues(batch);
    }

    return { inserted: inserted, updated: updated, skipped: skipped };
  }

  // Upsert mode: build an ID -> sheet row index map for O(1) lookup
  const lastRow = sheet.getLastRow();
  const existingMap = {};
  let maxNumericId = 0;

  if (lastRow > 1) {
    const idValues = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    for (var r = 0; r < idValues.length; r++) {
      var existingId = String(idValues[r][0]).trim();
      if (existingId) {
        existingMap[existingId] = r + 2;
        var num = Number(existingId);
        if (!isNaN(num) && num > maxNumericId) {
          maxNumericId = num;
        }
      }
    }
  }

  const newBatch = [];

  for (var j = 0; j < rows.length; j++) {
    var record = rows[j] || {};
    var recName = cleanText_(record.Name);
    var recMobile = cleanMobile_(record.Mobile);
    if (!recName || !recMobile) {
      skipped++;
      continue;
    }

    var recId = cleanText_(record.ID);
    if (recId && existingMap[recId]) {
      var targetIdx = existingMap[recId];
      var updateRow = [
        recId,
        cleanText_(record.Zone),
        cleanText_(record.Range),
        cleanText_(record.District),
        recName,
        recMobile
      ];
      sheet.getRange(targetIdx, 1).setNumberFormat("@");
      sheet.getRange(targetIdx, 6).setNumberFormat("@");
      sheet.getRange(targetIdx, 1, 1, HEADERS.length).setValues([updateRow]);
      updated++;
    } else {
      var assignedId = recId || String(++maxNumericId);
      newBatch.push([
        assignedId,
        cleanText_(record.Zone),
        cleanText_(record.Range),
        cleanText_(record.District),
        recName,
        recMobile
      ]);
      inserted++;
    }
  }

  if (newBatch.length > 0) {
    var startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, newBatch.length, 1).setNumberFormat("@");
    sheet.getRange(startRow, 6, newBatch.length, 1).setNumberFormat("@");
    sheet.getRange(startRow, 1, newBatch.length, HEADERS.length).setValues(newBatch);
  }

  return { inserted: inserted, updated: updated, skipped: skipped };
}

/* ============================================================================
 * Utility Helpers
 * ========================================================================== */

function findRowIndexById_(sheet, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === targetId) {
      return i + 2;
    }
  }
  return -1;
}

function generateNextId_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return "1";

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  let maxId = 0;
  for (var i = 0; i < ids.length; i++) {
    var num = Number(String(ids[i][0]).trim());
    if (!isNaN(num) && num > maxId) {
      maxId = num;
    }
  }
  return String(maxId + 1);
}

function validateContactInput_(input) {
  if (!cleanText_(input.Name)) {
    throw new Error("Contact Name is required.");
  }
  if (!cleanMobile_(input.Mobile)) {
    throw new Error("Contact Mobile number is required.");
  }
}

function cleanText_(val) {
  if (val === null || val === undefined) return "";
  return String(val).trim();
}

function cleanMobile_(val) {
  if (val === null || val === undefined) return "";
  return String(val).trim();
}

function parsePayload_(e) {
  if (e && e.postData && e.postData.contents) {
    return JSON.parse(e.postData.contents);
  }
  if (e && e.parameter && e.parameter.payload) {
    return JSON.parse(e.parameter.payload);
  }
  throw new Error("Empty request payload.");
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
