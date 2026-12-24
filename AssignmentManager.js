/**
 * Personnel assignment = free text typed after the reg in the AC REG cell (column B) of a
 * Normal / Other / STO row, e.g. "VN-A321 Long/Hung". On every "Update A/C Schedules" the
 * text is harvested by PJID (column AL) before the redraw and written back after it.
 *
 * The text is kept in one spreadsheet-wide hidden sheet keyed by PJID (not per roster sheet),
 * so it survives a revision rename and carries over to the next month's sheet for WPs that
 * span the month change. Parsing / edit-detection rules are in AssignmentText.js.
 */

var ASSIGNMENTS_SHEET_NAME = "_Assignments";
var ASSIGNMENTS_HEADER = ["PJID", "Assignee", "AC Reg", "Updated", "Sheet"];

/**
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function ensureAssignmentsSheet(spreadsheet) {
  var sheet = spreadsheet.getSheetByName(ASSIGNMENTS_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(ASSIGNMENTS_SHEET_NAME);
    sheet.hideSheet();
    sheet.getRange(1, 1, 1, ASSIGNMENTS_HEADER.length).setValues([ASSIGNMENTS_HEADER]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {Object<string, {assignee: string, acReg: string, updated: *, sheet: string}>} by PJID
 */
function readAssignments(sheet) {
  var map = {};
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return map;
  var values = sheet.getRange(2, 1, lastRow - 1, ASSIGNMENTS_HEADER.length).getValues();
  for (var i = 0; i < values.length; i++) {
    var pjid = (values[i][0] + "").trim();
    if (pjid === "") continue;
    map[pjid] = { assignee: values[i][1] + "", acReg: values[i][2] + "", updated: values[i][3], sheet: values[i][4] + "" };
  }
  return map;
}

/**
 * Rewrites the whole store. A cleared assignment stays as an entry with an empty assignee so it
 * isn't resurrected from an older snapshot.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Object<string, {assignee: string, acReg: string, updated: *, sheet: string}>} map
 */
function writeAssignments(sheet, map) {
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, ASSIGNMENTS_HEADER.length).clearContent();
  var values = Object.keys(map).map(function (pjid) {
    var e = map[pjid];
    return [pjid, e.assignee, e.acReg, e.updated, e.sheet];
  });
  if (values.length === 0) return;
  var range = sheet.getRange(2, 1, values.length, ASSIGNMENTS_HEADER.length);
  range.setNumberFormat("@"); // keep PJIDs / free text exactly as typed (no date/number coercion)
  sheet.getRange(2, 4, values.length, 1).setNumberFormat("dd/MM/yyyy HH:mm");
  range.setValues(values);
}

/** Rows of the schedule drawing area that exist on this tab (at most MAX_DRAW_ROWS). */
function drawAreaRowCount(sheet) {
  return Math.min(CONFIG.LAYOUT.MAX_DRAW_ROWS, sheet.getMaxRows() - (CONFIG.ROSTER.LOWER_ROW + 3) + 1);
}

/**
 * Reads what is currently in the AC REG cells, keyed by the PJID on the same row.
 * Phase rows carry no PJID in column AL, so they are naturally left out.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {Object<string, string>} PJID -> column-B text
 */
function harvestRegCellsByPJID(sheet) {
  var startRow = CONFIG.ROSTER.LOWER_ROW + 3;
  var numRows = drawAreaRowCount(sheet);
  if (numRows <= 0) return {};
  var regValues = sheet.getRange(startRow, CONFIG.ROSTER.LEFT_COL - 1, numRows, 1).getDisplayValues();
  var pjidValues = sheet.getRange(startRow, 38, numRows, 1).getDisplayValues();
  var map = {};
  for (var i = 0; i < numRows; i++) {
    var pjid = (pjidValues[i][0] + "").trim();
    if (pjid !== "") map[pjid] = regValues[i][0] + "";
  }
  return map;
}
