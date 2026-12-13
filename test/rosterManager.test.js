/** node test/rosterManager.test.js */
var assert = require("assert");
var fs = require("fs");
var path = require("path");
var vm = require("vm");

// Runs doUpdatePublicRoster() against stubbed sheets and records which ranges it wipes.
function publish(maxRows, maxColumns) {
  var wiped = [];
  var range = function (args) {
    var r = {
      getValues: function () { return [[""]]; },
      clear: function () { wiped.push({ op: "clear", args: args }); return r; },
      clearNote: function () { wiped.push({ op: "clearNote", args: args }); return r; },
      clearDataValidations: function () { return r; },
      setBackground: function () { return r; },
      setValues: function () { return r; }
    };
    return r;
  };
  var publicSheet = {
    getName: function () { return "DEC26 R0"; },
    setName: function () {},
    getMaxRows: function () { return maxRows; },
    getMaxColumns: function () { return maxColumns; },
    getDataRange: function () { return range([]); },
    getRange: function () { return range([].slice.call(arguments)); }
  };
  var context = {
    console: console,
    SpreadsheetApp: {
      openById: function () { return { getSheets: function () { return [publicSheet]; }, deleteSheet: function () {} }; },
      getActiveSpreadsheet: function () {
        return { getActiveSheet: function () {
          return { getName: function () { return "DEC26 R0"; }, copyTo: function () { return publicSheet; } };
        } };
      }
    }
  };
  vm.createContext(context);
  ["Config.js", "Utils.js", "RosterManager.js"].forEach(function (f) {
    vm.runInContext(fs.readFileSync(path.join(__dirname, "..", f), "utf8"), context);
  });
  context.doUpdatePublicRoster();
  return wiped;
}

// The A/C schedule (with assignee names) can reach far below row 142; none of it may be published.
var wiped = publish(400, 40);
["clear", "clearNote"].forEach(function (op) {
  assert.ok(wiped.some(function (w) { return w.op === op && JSON.stringify(w.args) === "[43,1,358,40]"; }),
    op + " must cover row 43 to the last row and all columns, got " + JSON.stringify(wiped));
});
console.log("rosterManager: all passed");
