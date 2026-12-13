/**
 * Free-text personnel assignment typed into the AC REG cell (column B), e.g. "VN-A321 Long/Hung".
 * The text after the reg is the assignee; it is keyed by PJID so it survives redraws, revision
 * renames and the move to a new month's sheet. Pure helpers, no SpreadsheetApp dependency
 * (see test/assignmentText.test.js); the Sheets I/O lives in AssignmentManager.js.
 */

/**
 * Pulls the assignee text out of an AC REG cell by stripping the reg (and a following "NS")
 * from the front. If the cell no longer starts with the reg (the user retyped it), the whole
 * text is taken as the assignee.
 * @param {*} cellText - current column-B value
 * @param {string} acReg - reg the cell was drawn with
 * @returns {string} trimmed assignee text ("" when only the reg is there)
 */
function extractAssigneeText(cellText, acReg) {
  var text = String(cellText == null ? "" : cellText).replace(/\s+/g, " ").trim();
  var reg = String(acReg == null ? "" : acReg).trim();
  if (text === "") return "";
  if (reg !== "" && text.toUpperCase().indexOf(reg.toUpperCase()) === 0) {
    var rest = text.slice(reg.length);
    // The reg must end at a word boundary ("VN-A321" must not eat "VN-A3210").
    if (rest === "" || /^[\s\-:,;\/|·]/.test(rest)) {
      rest = rest.replace(/^[\s\-:,;\/|·]+/, "");
      rest = rest.replace(/^NS(?=$|[\s\-:,;\/|·])[\s\-:,;\/|·]*/i, "");
      return rest.trim();
    }
  }
  return text;
}

/**
 * @param {string} regLabel - reg as drawn (may carry " NS")
 * @param {string} assignee
 * @returns {string} "REG[ NS] assignee", or just the reg label when unassigned
 */
function buildRegCellText(regLabel, assignee) {
  var a = String(assignee == null ? "" : assignee).trim();
  return a ? regLabel + " " + a : String(regLabel);
}

/**
 * Decides the assignee for one WP before a redraw.
 * @param {{cellText: (string|undefined), drawnText: string, drawnReg: string, reg: (string|undefined), stored: (string|undefined), legacy: string}} opts
 *   cellText: column-B text found on the sheet now (undefined if the WP has no row there);
 *   drawnText: what the last run wrote into that cell ("" if unknown, e.g. an older snapshot);
 *   drawnReg: reg the cell was drawn with; reg: reg it will be drawn with now; stored: value in the
 *   PJID store (undefined if none);
 *   legacy: assignedPerson from the sheet's snapshot (sidebar-era names), used if nothing is stored.
 * @returns {{assignee: string, edited: boolean}} edited = the user changed the cell since the last run
 */
function resolveAssignee(opts) {
  var current = opts.stored !== undefined ? String(opts.stored) : String(opts.legacy || "");
  // A name saved while the reg was blank may start with the reg now drawn in front of it.
  var withoutReg = function (s) { return opts.reg ? extractAssigneeText(s, opts.reg) : s; };
  if (opts.cellText === undefined) return { assignee: withoutReg(current), edited: false };

  var typed = extractAssigneeText(opts.cellText, opts.drawnReg);
  var norm = function (s) { return String(s == null ? "" : s).replace(/\s+/g, " ").trim(); };
  var edited = opts.drawnText
    ? norm(opts.cellText) !== norm(opts.drawnText)
    : typed !== "" && typed !== current; // no record of what was drawn: only a non-empty, different text counts

  return edited
    ? { assignee: withoutReg(typed), edited: typed !== current }
    : { assignee: withoutReg(current), edited: false };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    extractAssigneeText: extractAssigneeText,
    buildRegCellText: buildRegCellText,
    resolveAssignee: resolveAssignee
  };
}
