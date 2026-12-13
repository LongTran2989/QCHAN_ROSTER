/** node test/externalSource.test.js */
var assert = require("assert");
var m = require("../ExternalSource.js");

assert.strictEqual(m.buildDownloadUrl("https://x/a?e=1"), "https://x/a?e=1&download=1");
assert.strictEqual(m.buildDownloadUrl("https://x/a"), "https://x/a?download=1");
assert.strictEqual(m.buildDownloadUrl("https://x/a?download=1"), "https://x/a?download=1");
assert.strictEqual(m.looksLikeXlsx([0x50, 0x4b, 3, 4, 0]), true);
assert.strictEqual(m.looksLikeXlsx([-80, 0x4b, 3, 4, 0]), false);
assert.strictEqual(m.looksLikeXlsx([0x3c, 0x68, 0x74, 0x6d, 0x6c]), false); // "<html"
assert.strictEqual(m.looksLikeXlsx(null), false);
assert.strictEqual(m.mergeCookies("", ["FedAuth=abc; path=/; HttpOnly", "rtFa=x; secure"]), "FedAuth=abc; rtFa=x");
assert.strictEqual(m.mergeCookies("FedAuth=old", "FedAuth=new; path=/"), "FedAuth=new");
assert.strictEqual(m.mergeCookies("a=1", undefined), "a=1");
assert.strictEqual(m.resolveRedirect("https://h.com/x/y?z", "/p/q.xlsx?ga=1"), "https://h.com/p/q.xlsx?ga=1");
assert.strictEqual(m.resolveRedirect("https://h.com/x", "https://o.com/a"), "https://o.com/a");
// convertRawToSchedule: wall-clock date/time cells -> naive-UTC FROM/TO, by header name
var pad = function (n) { return (n < 10 ? "0" : "") + n; };
var fmt = function (d, p) { // fake sheet-zone formatter: read the Date's UTC fields
  return p === "HH:mm" ? pad(d.getUTCHours()) + ":" + pad(d.getUTCMinutes())
    : d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
};
var hdr = ["AC Type", "AC Model", "AC Reg.", "WP No.", "WP Desc.", "WP Status Name", "Start Date", "Start Time", "End Date", "End Time", "Station", "Dept.", "Maint. Center", "AC Opr.", "TAT", "Name"];
var row = ["32S", "A321", "A356", "A356-051226-CHK-EQ03", "EQ03", "In Preparation", new Date(Date.UTC(2026, 11, 1)), new Date(Date.UTC(1899, 11, 30, 11, 0)), new Date(Date.UTC(2026, 11, 2)), new Date(Date.UTC(1899, 11, 30, 23, 30)), "HAN", "NTHN", "H", "HVN", 1, "EA-BASE-HAN"];
var conv = m.convertRawToSchedule([hdr, row, ["32S", "A320", "A1", "", "x", "", "", "", "", "", "HAN", "", "", "", 1, ""]], fmt);
assert.strictEqual(conv.length, 2); // blank WP No. row dropped
assert.strictEqual(conv[1][0], "A321");          // AC_TYPE = AC Model
assert.strictEqual(conv[1][1], "A356");          // AC_REG
assert.strictEqual(conv[1][2], "EQ03");          // AC_CHECK = WP Desc.
assert.strictEqual(conv[1][3].toISOString(), "2026-12-01T11:00:00.000Z");
assert.strictEqual(conv[1][4].toISOString(), "2026-12-02T23:30:00.000Z");
assert.strictEqual(conv[1][5], 1);               // TAT
assert.strictEqual(conv[1][6], "HAN");           // STATION
assert.strictEqual(conv[1][8], "A356-051226-CHK-EQ03"); // PJID
assert.throws(function () { m.convertRawToSchedule([["AC Type"]], fmt); }, /missing column/);
// --- Mixed date cells (dd-mm-yy values pasted into an mm-dd-yy workbook) ---
var time = function (h, m) { return new Date(Date.UTC(1899, 11, 30, h, m || 0)); };
var day = function (y, m, d) { return new Date(Date.UTC(y, m - 1, d)); };
// One export row; `o` overrides cells by header name.
function wp(pjid, o) {
  var cells = {
    "AC Type": "32S", "AC Model": "A321", "AC Reg.": "A507", "WP No.": pjid, "WP Desc.": "EQ04",
    "Start Date": "15-12-26", "Start Time": time(12), "End Date": "15-12-26", "End Time": time(22),
    "Station": "HAN", "TAT": 1
  };
  Object.keys(o || {}).forEach(function (k) { cells[k] = o[k]; });
  return hdr.map(function (h) { return cells[h] === undefined ? "" : cells[h]; });
}
function convert() { return m.convertRawToSchedule([hdr].concat([].slice.call(arguments)), fmt).slice(1); }
function fromTo(r) { return r[3].toISOString() + " " + r[4].toISOString(); }
function fails(rows, pattern) {
  assert.throws(function () { convert.apply(null, rows); }, pattern);
}
// A row whose text date (day > 12) shows the workbook mis-read its dates.
var evidence = wp("EVIDENCE");

// Text dates are dd-mm-yy
assert.strictEqual(fromTo(convert(wp("A507-131226-CHK-EQ04"))[0]), "2026-12-15T12:00:00.000Z 2026-12-15T22:00:00.000Z");

// In such a workbook the real date cells have day and month swapped: 9 Feb 2027 was stored as 2 Sep
var swapped = wp("A625-030227-CHK-EQ04", { "Start Date": day(2027, 9, 2), "End Date": day(2027, 9, 2) });
assert.strictEqual(fromTo(convert(evidence, swapped)[1]), "2027-02-09T12:00:00.000Z 2027-02-09T22:00:00.000Z");
// ... also when the only text date sits in a row the sync does not draw (another station)
assert.strictEqual(fromTo(convert(wp("SGN1", { "Station": "SGN" }), swapped)[1]), "2027-02-09T12:00:00.000Z 2027-02-09T22:00:00.000Z");
// ... and across one text end and one real end
assert.strictEqual(fromTo(convert(wp("A1", { "Start Date": day(2026, 12, 12), "End Date": "13-12-26", "TAT": 2 }))[0]),
  "2026-12-12T12:00:00.000Z 2026-12-13T22:00:00.000Z");

// A workbook with no dd-mm-yy text is left as stored, and TAT is not used to second-guess it
assert.strictEqual(fromTo(convert(wp("A2", { "Start Date": day(2027, 9, 2), "End Date": day(2027, 9, 2), "TAT": 5 }))[0]),
  "2027-09-02T12:00:00.000Z 2027-09-02T22:00:00.000Z");

// Rows the sync would draw must never disappear silently
fails([wp("BAD-DATE", { "Start Date": "15 Dec 26" })], /BAD-DATE: Start Date '15 Dec 26' is not readable/);
// The same day-first order with other separators is read, and is the same evidence of swapped dates
["15/12/26", "15.12.2026"].forEach(function (text) {
  var rows = convert(wp("SEP", { "Start Date": text, "End Date": text }), swapped);
  assert.strictEqual(fromTo(rows[0]), "2026-12-15T12:00:00.000Z 2026-12-15T22:00:00.000Z");
  assert.strictEqual(fromTo(rows[1]), "2027-02-09T12:00:00.000Z 2027-02-09T22:00:00.000Z");
});
// An overnight job counted as TAT 1 is one day off, not a swapped date
assert.strictEqual(convert(evidence, wp("NIGHT", { "Start Time": time(22), "End Date": "16-12-26", "End Time": time(6) })).length, 2);
fails([wp("BAD-CAL", { "End Date": "31-02-27" })], /BAD-CAL: End Date '31-02-27' is not readable/);
fails([wp("NO-DATE", { "Start Date": "" })], /NO-DATE: Start Date is blank/);
fails([wp("PM-TIME", { "Start Time": "10:00 PM" })], /PM-TIME: Start Time '10:00 PM' is not readable/);
fails([wp("NO-TAT", { "TAT": "" })], /NO-TAT: TAT is blank/);
fails([wp("L-LINE", { "Station": "L-HAN", "TAT": "" })], /L-LINE: TAT is blank/);
fails([wp("BACKWARDS", { "End Date": "14-12-26" })], /BACKWARDS: ends before it starts/);
assert.strictEqual(fromTo(convert(wp("TXT-TIME", { "Start Time": "9:05" }))[0]), "2026-12-15T09:05:00.000Z 2026-12-15T22:00:00.000Z");
// A real date with day > 12 cannot be a swapped one, so its meaning is unknown
fails([evidence, wp("ODD-ONE", { "Start Date": day(2026, 12, 14) })], /ODD-ONE: Start Date '2026-12-14' is not readable/);
// In a swapped workbook the dates must agree with TAT (catches a cell someone corrected by hand)
fails([evidence, wp("HAND-FIX", { "Start Date": day(2026, 12, 1), "End Date": day(2026, 12, 1), "TAT": 3 })],
  /HAND-FIX: dates cover 1 day\(s\) but TAT is 3/);
// Every problem is named, the list is capped
var many = [];
for (var n = 1; n <= 13; n++) many.push(wp("WP" + n, { "TAT": "" }));
fails(many, /13 HAN work package\(s\)[\s\S]*Roster was not changed[\s\S]*WP10: TAT is blank\n\.\.\. and 3 more\n/);
// Retyping only the listed cells would remove the evidence that other dates are swapped
fails(many, /re-import the whole date column/);
// Problems on stations the sync does not draw do not block it
assert.strictEqual(convert(wp("SGN2", { "Station": "SGN", "Start Date": "?", "TAT": "" })).length, 1);

// Station is compared exactly downstream, so tidy it here
assert.strictEqual(convert(wp("A3", { "Station": " han " }))[0][6], "HAN");

// D-A aircraft come with a blank AC Reg.; take it from the WP number
assert.strictEqual(convert(wp("D-AIXT-290127-CHK-C01", { "AC Reg.": "" }))[0][1], "D-AIXT");
assert.strictEqual(convert(wp("D-AIXQ_H-26", { "AC Reg.": "" }))[0][1], "D-AIXQ");
assert.strictEqual(convert(wp(" d-aixt LINE-MCC", { "AC Reg.": "" }))[0][1], "D-AIXT");
assert.strictEqual(convert(wp("D-AIXTRA-1", { "AC Reg.": "" }))[0][1], "");
assert.strictEqual(convert(wp("COMP-101126-BASE-MCC", { "AC Reg.": "" }))[0][1], "");
console.log("externalSource: all passed");
