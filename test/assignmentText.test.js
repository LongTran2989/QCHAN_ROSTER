/**
 * node test/assignmentText.test.js
 */
var assert = require("assert");
var m = require("../AssignmentText.js");

var passed = 0;
var failed = [];

function test(name, fn) {
  try {
    fn();
    passed++;
  } catch (err) {
    failed.push({ name: name, error: err });
  }
}

test("extract: text after the reg", function () {
  assert.strictEqual(m.extractAssigneeText("VN-A321 Long/Hung", "VN-A321"), "Long/Hung");
});

test("extract: only the reg -> empty", function () {
  assert.strictEqual(m.extractAssigneeText("VN-A321", "VN-A321"), "");
  assert.strictEqual(m.extractAssigneeText("  VN-A321  ", "VN-A321"), "");
});

test("extract: NS marker is not part of the assignee", function () {
  assert.strictEqual(m.extractAssigneeText("VN-A321 NS Long", "VN-A321"), "Long");
  assert.strictEqual(m.extractAssigneeText("VN-A321 NS", "VN-A321"), "");
});

test("extract: separators after the reg are dropped", function () {
  assert.strictEqual(m.extractAssigneeText("VN-A321 - Long", "VN-A321"), "Long");
  assert.strictEqual(m.extractAssigneeText("VN-A321: Long", "VN-A321"), "Long");
});

test("extract: name starting with NS letters is kept", function () {
  assert.strictEqual(m.extractAssigneeText("VN-A321 Nsang", "VN-A321"), "Nsang");
});

test("extract: reg must end at a word boundary", function () {
  assert.strictEqual(m.extractAssigneeText("VN-A3210 Long", "VN-A321"), "VN-A3210 Long");
});

test("extract: reg removed by the user -> whole text is the assignee", function () {
  assert.strictEqual(m.extractAssigneeText("Long", "VN-A321"), "Long");
});

test("extract: empty cell", function () {
  assert.strictEqual(m.extractAssigneeText("", "VN-A321"), "");
  assert.strictEqual(m.extractAssigneeText(null, "VN-A321"), "");
});

test("build: reg + assignee", function () {
  assert.strictEqual(m.buildRegCellText("VN-A321 NS", "Long"), "VN-A321 NS Long");
  assert.strictEqual(m.buildRegCellText("VN-A321", ""), "VN-A321");
});

test("resolve: typed name on a fresh cell is saved", function () {
  var r = m.resolveAssignee({ cellText: "VN-A321 Long", drawnText: "VN-A321", drawnReg: "VN-A321", stored: undefined, legacy: "" });
  assert.deepStrictEqual(r, { assignee: "Long", edited: true });
});

test("resolve: unchanged cell keeps the stored value (set later on another sheet)", function () {
  var r = m.resolveAssignee({ cellText: "VN-A321 Long", drawnText: "VN-A321 Long", drawnReg: "VN-A321", stored: "Hung", legacy: "Long" });
  assert.deepStrictEqual(r, { assignee: "Hung", edited: false });
});

test("resolve: user cleared the name", function () {
  var r = m.resolveAssignee({ cellText: "VN-A321", drawnText: "VN-A321 Long", drawnReg: "VN-A321", stored: "Long", legacy: "Long" });
  assert.deepStrictEqual(r, { assignee: "", edited: true });
});

test("resolve: user changed the name", function () {
  var r = m.resolveAssignee({ cellText: "VN-A321 Hung", drawnText: "VN-A321 Long", drawnReg: "VN-A321", stored: "Long", legacy: "" });
  assert.deepStrictEqual(r, { assignee: "Hung", edited: true });
});

test("resolve: new month sheet (no row yet) takes the stored value", function () {
  var r = m.resolveAssignee({ cellText: undefined, drawnText: "", drawnReg: "", stored: "Long", legacy: "" });
  assert.deepStrictEqual(r, { assignee: "Long", edited: false });
});

test("resolve: nothing stored falls back to the sidebar-era snapshot name", function () {
  var r = m.resolveAssignee({ cellText: "VN-A321", drawnText: "", drawnReg: "VN-A321", stored: undefined, legacy: "Tran Thanh Long" });
  assert.deepStrictEqual(r, { assignee: "Tran Thanh Long", edited: false });
});

test("resolve: no drawn-text record and a typed name -> saved", function () {
  var r = m.resolveAssignee({ cellText: "VN-A321 Long", drawnText: "", drawnReg: "VN-A321", stored: undefined, legacy: "" });
  assert.deepStrictEqual(r, { assignee: "Long", edited: true });
});

test("resolve: whitespace-only differences are not an edit", function () {
  var r = m.resolveAssignee({ cellText: "VN-A321  Long ", drawnText: "VN-A321 Long", drawnReg: "VN-A321", stored: "Long", legacy: "" });
  assert.deepStrictEqual(r, { assignee: "Long", edited: false });
});

test("resolve: a saved name that starts with the reg now drawn is not repeated", function () {
  var r = m.resolveAssignee({ cellText: "D-AIXT Long", drawnText: "D-AIXT Long", drawnReg: "", reg: "D-AIXT", stored: "D-AIXT Long", legacy: "" });
  assert.deepStrictEqual(r, { assignee: "Long", edited: false });
});

test("resolve: a newly typed cell that repeats a derived reg is stripped", function () {
  var r = m.resolveAssignee({ cellText: "D-AIXT Hung", drawnText: "x", drawnReg: "", reg: "D-AIXT", stored: "", legacy: "" });
  assert.deepStrictEqual(r, { assignee: "Hung", edited: true });
});

console.log(passed + " passed, " + failed.length + " failed");
failed.forEach(function (f) { console.log("FAIL: " + f.name + "\n  " + f.error.message); });
if (failed.length > 0) process.exit(1);
