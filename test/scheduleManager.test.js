/** node test/scheduleManager.test.js */
var assert = require("assert");
var fs = require("fs");
var path = require("path");
var vm = require("vm");

var DEFAULT_WPS = [["A350", "D-AIXT", "C1", 15, 17, 3, "D-AIXT_H-26"]]; // type, reg, check, from, to, TAT, PJID

// Runs runUpdateACSchedules() against a stubbed spreadsheet; returns the ranges cleared, the values
// written and the row-group operations. `stored` is the assignee already saved for the first WP.
function run(stored, opts) {
  opts = opts || {};
  var wps = opts.wps || DEFAULT_WPS;
  var maxRows = opts.maxRows || 1000;
  var groups = [];
  var collapsed = [];
  var shown = [];
  var cleared = [];
  var written = [];
  var context;
  var sheet = function (name) {
    return {
      getName: function () { return name; },
      getLastRow: function () { return name === "_Assignments" && stored ? 2 : 0; },
      hideSheet: function () {},
      setFrozenRows: function () {},
      insertRowsBefore: function () {},
      setRowHeights: function () {},
      getMaxRows: function () { return maxRows; },
      showRows: function (row, n) { shown.push([row, n]); },
      setRowGroupControlPosition: function () {},
      getRowGroup: function (row) { return { collapse: function () { collapsed.push(row); } }; },
      getRange: function (a, b, rows, cols) {
        var r = new Proxy({}, { get: function (_, p) {
          if (p === "shiftRowGroupDepth") return function (delta) { groups.push([a, rows, delta]); return r; };
          if (p === "getValue") return function () { return vm.runInContext("new Date(2026, 11, 1)", context); };
          if (p === "getDisplayValues") return function () {
            return Array.from({ length: rows }, function () { return Array(cols).fill(""); });
          };
          if (p === "getValues") return function () { return [["D-AIXT_H-26", stored, "", "", ""]]; };
          if (p === "setValue") return function (v) { written.push([a, b, v]); return r; };
          if (p === "clearContent") return function () { cleared.push([a, b, rows, cols]); return r; };
          return function () { return r; };
        } });
        return r;
      }
    };
  };
  var sheets = stored ? { _Assignments: sheet("_Assignments") } : {};
  var roster = sheet("DEC26 R0");
  var spreadsheet = {
    getActiveSheet: function () { return roster; },
    getSpreadsheetTimeZone: function () { return "Asia/Bangkok"; },
    getSheetByName: function (n) { return sheets[n]; },
    insertSheet: function (n) { return (sheets[n] = sheet(n)); }
  };
  context = {
    console: console,
    SpreadsheetApp: { getActive: function () { return spreadsheet; }, BorderStyle: {}, WrapStrategy: {}, GroupControlTogglePosition: {} },
    Session: { getScriptTimeZone: function () { return "Asia/Bangkok"; }, getActiveUser: function () { return { getEmail: function () { return ""; } }; } },
    Utilities: { formatDate: function () { return ""; } },
    PropertiesService: { getDocumentProperties: function () { return { setProperty: function () {} }; } }
  };
  vm.createContext(context);
  ["Config.js", "Utils.js", "ShiftUtils.js", "ScheduleStyle.js", "ScheduleLayout.js", "ScheduleManager.js",
    "ChangeTracker.js", "AssignmentText.js", "AssignmentManager.js"].forEach(function (f) {
    vm.runInContext(fs.readFileSync(path.join(__dirname, "..", f), "utf8"), context);
  });
  context.getExternalSourceValues = function () {
    return vm.runInContext('[[]].concat(' + JSON.stringify(wps) + '.map(function (w) { return [w[0], w[1], w[2], ' +
      'new Date(Date.UTC(2026, 11, w[3], 3)), new Date(Date.UTC(2026, 11, w[4], 9)), w[5], "HAN", "", w[6]]; }))', context);
  };
  context.runUpdateACSchedules();
  return { cleared: cleared, written: written, groups: groups, collapsed: collapsed, shown: shown,
    config: vm.runInContext("CONFIG", context) };
}

// A previous, taller schedule may have used every supported row: the redraw has to wipe all of them.
var result = run();
var drawArea = result.cleared.filter(function (c) { return c[0] === result.config.ROSTER.LOWER_ROW + 3; });
assert.strictEqual(drawArea.length, 1, "draw area cleared once, got " + JSON.stringify(result.cleared));
assert.strictEqual(drawArea[0][2], result.config.LAYOUT.MAX_DRAW_ROWS, "rows cleared");

// An assignee saved while the reg was blank may start with the reg: don't write it twice.
var regCell = run("D-AIXT Long").written.filter(function (w) { return w[1] === 2 && /D-AIXT/.test(w[2]); });
assert.deepStrictEqual(regCell.map(function (w) { return w[2]; }), ["D-AIXT Long"]);
// Folding: Phase, Normal and starred (CHK) rows stay open; unstarred Other and STO rows are folded.
var folded = run("", { wps: [
  ["A350", "VN-A886", "CHK", 2, 2, 1, "A886_CHK"],            // Phase
  ["A350", "VN-A887", "C1", 3, 9, 7, "A887_CHK"],             // Normal
  ["A350", "VN-A888", "AOG", 4, 4, 1, "A888_AOG"],            // Other, unstarred
  ["A350", "VN-A889", "TOW", 20, 20, 1, "A889_TOW_CHK"],      // Other, starred (later day)
  ["A350", "VN-A890", "WASH", 5, 5, 1, "A890_WASH"],          // Other, unstarred
  ["A350", "VN-A891", "STO", 6, 12, 7, "A891_STO"]            // STO
] });
var rowOf = function (pjid) { return folded.written.filter(function (w) { return w[2] === pjid; })[0][0]; };
var added = folded.groups.filter(function (g) { return g[2] > 0; });
assert.deepStrictEqual(added, [[rowOf("A888_AOG"), 2, 1], [rowOf("A891_STO"), 1, 1]], "folded rows");
assert.strictEqual(rowOf("A889_TOW_CHK"), rowOf("A888_AOG") - 1, "starred Other row sits above the fold");
assert.deepStrictEqual(folded.collapsed, [rowOf("A888_AOG"), rowOf("A891_STO")], "folded by default");

// Old groups and hidden rows are removed before the redraw, over the whole drawing area.
var top = result.config.ROSTER.LOWER_ROW + 3;
assert.deepStrictEqual(folded.groups[0], [top, result.config.LAYOUT.MAX_DRAW_ROWS, -8]);
assert.deepStrictEqual(folded.shown, [[top, result.config.LAYOUT.MAX_DRAW_ROWS]]);

// A short tab only limits the area to what exists; it fails, clearly, when the schedule won't fit.
var short = run("", { maxRows: top + 99 });
assert.strictEqual(short.cleared.filter(function (c) { return c[0] === top; })[0][2], 100);
assert.throws(function () { run("", { maxRows: top + 3 }); }, /Add at least \d+ rows/);

// More than 250 rows of work packages is supported.
var many = [];
for (var n = 0; n < 263; n++) many.push(["A350", "VN-A" + n, "AOG", 4, 4, 1, "W" + n + "_AOG"]);
run("", { wps: many });
console.log("scheduleManager: all passed");
