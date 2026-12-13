/** node test/webAppUI.test.js */
var assert = require("assert");
var fs = require("fs");
var path = require("path");

var html = fs.readFileSync(path.join(__dirname, "..", "WebAppUI.html"), "utf8");
var source = html.match(/function showStatus\([\s\S]*?\n    }/)[0];
var showStatus = new Function(source + "; return showStatus;")();

// Error text can carry cell values from the external Excel file: shown as text, never as markup.
var el = {};
showStatus(el, false, "WP1: Start Date '<img src=x onerror=alert(1)>'\nWP2: TAT is blank");
assert.strictEqual(el.textContent, "WP1: Start Date '<img src=x onerror=alert(1)>'\nWP2: TAT is blank");
assert.strictEqual(el.innerHTML, undefined);
assert.strictEqual(el.className, "status err");
assert.ok(/\.status\.err\s*{[^}]*white-space:\s*pre-line/.test(html), "error lines must stay on separate lines");

// Success messages are trusted and may hold a link.
var ok = {};
showStatus(ok, true, 'Published. <a href="x">Open</a>');
assert.strictEqual(ok.innerHTML, 'Published. <a href="x">Open</a>');
console.log("webAppUI: all passed");
