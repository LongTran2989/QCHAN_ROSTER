/**
 * Reads the schedule from a SharePoint/OneDrive Excel link: downloads the .xlsx, converts
 * it to a throw-away Google Sheet (Drive advanced service), returns the values, then
 * deletes the temp file.
 *
 * Note: SharePoint's anonymous link sets a session cookie on the first redirect and rejects the
 * file request without it (UrlFetchApp's auto-redirect drops cookies, which produced the HTML
 * "Something went wrong" page), so redirects are followed manually with cookies forwarded.
 * If it ever fails, set CONFIG.EXTERNAL_SOURCE.ENABLED = false to use the SCHEDULE tab.
 */

/** Adds the direct-download flag to a SharePoint sharing link. */
function buildDownloadUrl(url) {
  if (/[?&]download=1(&|$)/.test(url)) return url;
  return url + (url.indexOf("?") === -1 ? "?" : "&") + "download=1";
}

/** True if bytes start with the ZIP magic "PK" (.xlsx is a zip) — false for a login/HTML page. */
function looksLikeXlsx(bytes) {
  return !!bytes && bytes.length > 4 && (bytes[0] & 255) === 0x50 && (bytes[1] & 255) === 0x4b;
}

/**
 * Turns Set-Cookie header value(s) into a "name=value; name2=value2" Cookie header, merged
 * into any cookies already held. SharePoint's anonymous share link issues a session cookie on
 * the first hop and refuses the redirected file request without it; UrlFetchApp's automatic
 * redirect following does not carry cookies across hops.
 */
function mergeCookies(existing, setCookie) {
  var jar = {};
  (existing || "").split(";").forEach(function (c) {
    var i = c.indexOf("=");
    if (i > 0) jar[c.slice(0, i).trim()] = c.slice(i + 1).trim();
  });
  var list = setCookie == null ? [] : (Array.isArray(setCookie) ? setCookie : [setCookie]);
  list.forEach(function (sc) {
    var first = String(sc).split(";")[0];
    var i = first.indexOf("=");
    if (i > 0) jar[first.slice(0, i).trim()] = first.slice(i + 1).trim();
  });
  return Object.keys(jar).map(function (k) { return k + "=" + jar[k]; }).join("; ");
}

/** Resolves a Location header (absolute or root-relative) against the current URL. */
function resolveRedirect(base, location) {
  if (/^https?:\/\//i.test(location)) return location;
  var origin = base.match(/^https?:\/\/[^\/]+/i)[0];
  return location.charAt(0) === "/" ? origin + location : origin + "/" + location;
}

/** Downloads the Excel file as a Blob. Throws a clear error if the link needs sign-in. */
function fetchExternalXlsxBlob() {
  var url = buildDownloadUrl(CONFIG.EXTERNAL_SOURCE.URL);
  var cookies = "";
  var resp, code, bytes;
  // Follow redirects by hand (max 6 hops), forwarding the cookies the server itself issues.
  for (var hop = 0; hop < 6; hop++) {
    var options = { followRedirects: false, muteHttpExceptions: true };
    if (cookies) options.headers = { Cookie: cookies };
    resp = UrlFetchApp.fetch(url, options);
    code = resp.getResponseCode();
    var headers = resp.getAllHeaders();
    cookies = mergeCookies(cookies, headers["Set-Cookie"] || headers["set-cookie"]);
    var loc = headers["Location"] || headers["location"];
    if (code >= 300 && code < 400 && loc) {
      url = resolveRedirect(url, Array.isArray(loc) ? loc[0] : loc);
      continue;
    }
    break;
  }
  bytes = resp.getContent();
  if (code !== 200 || !looksLikeXlsx(bytes)) {
    // Show what came back instead of a generic message: a 200 with a non-xlsx body usually
    // means SharePoint returned an HTML sign-in or viewer page.
    var type = resp.getHeaders()["Content-Type"] || resp.getHeaders()["content-type"] || "unknown";
    var text = resp.getContentText();
    var titleMatch = text.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
    var title = titleMatch ? titleMatch[1].replace(/\s+/g, " ").trim() : "(no title)";
    throw new Error("External source download failed (HTTP " + code + ", type " + type + "), " +
      "not an .xlsx file. Page title: " + title);
  }
  return resp.getBlob().setName("external_source.xlsx");
}

/** Header names of the raw AMOS export (tab "RAW") mapped to what the sync needs. */
var RAW_HEADERS = {
  AC_TYPE: "AC Model", AC_REG: "AC Reg.", AC_CHECK: "WP Desc.", PJID: "WP No.",
  STATION: "Station", TAT: "TAT",
  START_DATE: "Start Date", START_TIME: "Start Time", END_DATE: "End Date", END_TIME: "End Time"
};

/** Stations the sync draws (see the filter in ScheduleManager.js): their rows must all be readable. */
var SYNC_STATIONS = ["HAN", "L-HAN"];

/** Most work packages named in the "can't be read" error. */
var MAX_LISTED_PROBLEMS = 10;

/** "dd-mm-yy" (or "dd-mm-yyyy", "/" or "." separated) text, the way dates are typed in the export. */
function parseDayFirstText(text) {
  var m = String(text).trim().match(/^(\d{1,2})([-\/.])(\d{1,2})\2(\d{2}|\d{4})$/);
  return m ? { y: m[4].length === 2 ? 2000 + +m[4] : +m[4], m: +m[3], d: +m[1] } : null;
}

/**
 * True when the workbook was filled by pasting dd-mm-yy values into an mm-dd-yy Excel: days 13-31
 * can't be a month, so they stay text, while days 1-12 silently become real dates with day and
 * month swapped. A dd-mm-yy text with a day above 12 is the evidence.
 */
function hasDayFirstText(rows, dateColumns) {
  return rows.some(function (r) {
    return dateColumns.some(function (c) {
      var p = typeof r[c] === "string" ? parseDayFirstText(r[c]) : null;
      return !!p && p.d > 12 && p.m <= 12;
    });
  });
}

/**
 * @param {*} cell Date, or "dd-mm-yy" / "yyyy-mm-dd" text
 * @param {boolean} swapped real date cells hold day and month the wrong way round (see hasDayFirstText)
 * @returns {{y: number, m: number, d: number}|null} null when the value can't be trusted
 */
function readDate(cell, swapped, fmt) {
  var isDate = cell instanceof Date;
  var text = isDate ? fmt(cell, "yyyy-MM-dd") : String(cell).trim();
  var iso = text.match(/^(\d{4})-(\d{2})-(\d{2})(?:$|[ T])/);
  var p = iso ? { y: +iso[1], m: +iso[2], d: +iso[3] } : parseDayFirstText(text);
  if (!p) return null;
  if (isDate && swapped) {
    if (p.d > 12) return null; // can't be a swapped date, so we don't know what it means
    p = { y: p.y, m: p.d, d: p.m };
  }
  var check = new Date(Date.UTC(p.y, p.m - 1, p.d));
  return check.getUTCMonth() === p.m - 1 && check.getUTCDate() === p.d ? p : null;
}

/** @returns {{h: number, min: number}|null} from a time cell or 24-hour "H:mm[:ss]" text */
function readTime(cell, fmt) {
  var text = cell instanceof Date ? fmt(cell, "HH:mm") : String(cell).trim();
  var m = text.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  return m && +m[1] < 24 && +m[2] < 60 ? { h: +m[1], min: +m[2] } : null;
}

/** Why a date/time cell was rejected, for the error message. */
function describeBadCell(header, cell, fmt) {
  if (cell === "" || cell == null) return header + " is blank";
  var shown = cell instanceof Date ? fmt(cell, /Time/.test(header) ? "HH:mm" : "yyyy-MM-dd") : String(cell);
  return header + " '" + shown + "' is not readable";
}

/**
 * Converts the raw AMOS export into the 9-column schedule layout the sync reads
 * (see SCHEDULE_INDEX in ScheduleManager.js): [AC_TYPE, AC_REG, AC_CHECK, FROM, TO, TAT,
 * STATION, NOTE, PJID]. Columns are found by header name so reordering doesn't break it.
 * FROM/TO are naive UTC Dates: the export's date + time wall-clock (which is UTC) read as UTC.
 * Throws, naming the work packages, if any row at a synced station can't be read reliably.
 * @param {Array<Array>} values 2D values of the RAW tab (first row = headers).
 * @param {function(Date,string):string} fmt formats a Date's wall clock in the sheet's zone
 *   ("yyyy-MM-dd" / "HH:mm"); in Apps Script: function (d, p) { return Utilities.formatDate(d, tz, p); }
 */
function convertRawToSchedule(values, fmt) {
  if (!values || !values.length) throw new Error("External source tab is empty.");
  var header = values[0].map(function (h) { return String(h).trim(); });
  var col = {};
  Object.keys(RAW_HEADERS).forEach(function (k) {
    var idx = header.indexOf(RAW_HEADERS[k]);
    if (idx === -1) {
      throw new Error("External source is missing column '" + RAW_HEADERS[k] + "'. Found: " + header.join(", "));
    }
    col[k] = idx;
  });

  var rows = values.slice(1);
  var swapped = hasDayFirstText(rows, [col.START_DATE, col.END_DATE]);

  /** Naive-UTC Date from a date cell + time cell; records why in `bad` and returns "" if it can't. */
  function wallClock(r, dateKey, timeKey, bad) {
    var date = readDate(r[col[dateKey]], swapped, fmt);
    var time = readTime(r[col[timeKey]], fmt);
    if (!date) bad.push(describeBadCell(RAW_HEADERS[dateKey], r[col[dateKey]], fmt));
    if (!time) bad.push(describeBadCell(RAW_HEADERS[timeKey], r[col[timeKey]], fmt));
    return date && time ? new Date(Date.UTC(date.y, date.m - 1, date.d, time.h, time.min)) : "";
  }

  var out = [["AC_TYPE", "AC_REG", "AC_CHECK", "FROM", "TO", "TAT", "STATION", "NOTE", "PJID"]];
  var problems = [];
  rows.forEach(function (r) {
    var pjid = r[col.PJID];
    if (pjid === "" || pjid == null) return;

    var bad = [];
    var from = wallClock(r, "START_DATE", "START_TIME", bad);
    var to = wallClock(r, "END_DATE", "END_TIME", bad);
    var tat = r[col.TAT];
    if (tat === "" || tat == null) bad.push(RAW_HEADERS.TAT + " is blank");
    if (from && to) {
      // Calendar days covered, start and end included: what TAT counts in the export.
      var days = Math.floor(to.getTime() / 86400000) - Math.floor(from.getTime() / 86400000) + 1;
      if (to < from) {
        bad.push("ends before it starts");
      } else if (swapped && Math.abs(days - Number(tat)) > 1) {
        // One day of slack for overnight work; a swapped day/month is weeks out.
        bad.push("dates cover " + days + " day(s) but TAT is " + tat);
      }
    }

    var station = String(r[col.STATION]).trim().toUpperCase();
    if (bad.length && SYNC_STATIONS.indexOf(station) !== -1) problems.push(pjid + ": " + bad.join(", "));

    var reg = r[col.AC_REG];
    if (reg === "" || reg == null) {
      // The export leaves AC Reg. blank for D-A aircraft; their WP number starts with the reg.
      var daReg = String(pjid).trim().toUpperCase().match(/^D-A[A-Z]{3}(?![A-Z0-9])/);
      reg = daReg ? daReg[0] : "";
    }

    out.push([r[col.AC_TYPE], reg, r[col.AC_CHECK], from, to, tat, station, "", pjid]);
  });

  if (problems.length) {
    var listed = problems.slice(0, MAX_LISTED_PROBLEMS);
    if (problems.length > listed.length) listed.push("... and " + (problems.length - listed.length) + " more");
    throw new Error("External source has " + problems.length + " HAN work package(s) that can't be read " +
      "reliably. Roster was not changed.\n" + listed.join("\n") +
      "\nIf dates are wrong in the Excel file, re-import the whole date column as dd-mm-yy: retyping only " +
      "some cells can leave others with day and month swapped.");
  }
  return out;
}

/**
 * Downloads and reads the external workbook.
 * @param {string} [sheetName] Tab to read; empty = first tab.
 * @param {string} [timeZone] Time zone used to read date cells (pass the roster spreadsheet's
 *   zone so dates come out exactly as the old in-spreadsheet source did).
 * @returns {Array<Array>} the tab converted to the 9-column schedule layout
 */
function getExternalSourceValues(sheetName, timeZone) {
  var blob = fetchExternalXlsxBlob();
  var temp = Drive.Files.create(
    { name: "tmp_external_source", mimeType: MimeType.GOOGLE_SHEETS },
    blob
  );
  try {
    var ss = SpreadsheetApp.openById(temp.id);
    if (timeZone) ss.setSpreadsheetTimeZone(timeZone);
    var sh = sheetName ? ss.getSheetByName(sheetName) : ss.getSheets()[0];
    if (!sh) throw new Error("Tab '" + sheetName + "' not found in external source.");
    var tz = ss.getSpreadsheetTimeZone();
    return convertRawToSchedule(sh.getDataRange().getValues(), function (d, p) {
      return Utilities.formatDate(d, tz, p);
    });
  } finally {
    Drive.Files.remove(temp.id);
  }
}

if (typeof module !== "undefined") {
  module.exports = { buildDownloadUrl: buildDownloadUrl, looksLikeXlsx: looksLikeXlsx, convertRawToSchedule: convertRawToSchedule, mergeCookies: mergeCookies, resolveRedirect: resolveRedirect };
}
