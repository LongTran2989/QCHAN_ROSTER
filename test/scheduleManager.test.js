/** node test/scheduleManager.test.js */
var assert = require("assert");
var fs = require("fs");
var path = require("path");
var vm = require("vm");

// Runs runUpdateACSchedules() with one WP against a stubbed spreadsheet; returns the ranges cleared
// and the values written. `stored` is the assignee already saved for that WP.
function run(stored) {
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
      getRange: function (a, b, rows, cols) {
        var r = new Proxy({}, { get: function (_, p) {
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
    SpreadsheetApp: { getActive: function () { return spreadsheet; }, BorderStyle: {}, WrapStrategy: {} },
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
    return vm.runInContext('[[], ["A350", "D-AIXT", "C1", new Date(Date.UTC(2026, 11, 15, 12)), ' +
      'new Date(Date.UTC(2026, 11, 17, 22)), 3, "HAN", "", "D-AIXT_H-26"]]', context);
  };
  context.runUpdateACSchedules();
  return { cleared: cleared, written: written, config: vm.runInContext("CONFIG", context) };
}

// A previous, taller schedule may have used every supported row: the redraw has to wipe all of them.
var result = run();
var drawArea = result.cleared.filter(function (c) { return c[0] === result.config.ROSTER.LOWER_ROW + 3; });
assert.strictEqual(drawArea.length, 1, "draw area cleared once, got " + JSON.stringify(result.cleared));
assert.strictEqual(drawArea[0][2], result.config.LAYOUT.MAX_DRAW_ROWS, "rows cleared");

// An assignee saved while the reg was blank may start with the reg: don't write it twice.
var regCell = run("D-AIXT Long").written.filter(function (w) { return w[1] === 2 && /D-AIXT/.test(w[2]); });
assert.deepStrictEqual(regCell.map(function (w) { return w[2]; }), ["D-AIXT Long"]);
console.log("scheduleManager: all passed");
