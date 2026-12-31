/**
 * Kasota Salt Driver Reports - Google Apps Script
 *
 * Redeploy the EXISTING web app so the URL does not change:
 * Deploy → Manage deployments → pencil → Version: New version → Deploy
 * Execute as: Me
 * Who has access: Anyone
 *
 * Sheet: https://docs.google.com/spreadsheets/d/1OHXFJnWhBVfzG0h_Wx5DT4wGGx1r2QHwR0TDNOeuRYw/edit
 */

const SHEET_ID = '1OHXFJnWhBVfzG0h_Wx5DT4wGGx1r2QHwR0TDNOeuRYw';
const SHEET_NAME = 'Driver Reports';
const HEADERS = [
  "Timestamp", "Date", "Driver", "Route", "Start", "Finish",
  "Account", "Place", "Route Notes", "Completed",
  "Amount Over Standard", "Driver Notes", "Saved Comments",
  "Last Updated", "Updated By"
];

function getReportSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    return sheet;
  }
  const width = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, width).getValues()[0].map(function (h) {
    return String(h || "");
  });
  while (header.length && !header[header.length - 1]) header.pop();
  if (!header[0]) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    return sheet;
  }
  ["Last Updated", "Updated By"].forEach(function (name) {
    if (header.indexOf(name) === -1) {
      sheet.getRange(1, header.length + 1).setValue(name);
      header.push(name);
    }
  });
  const completedAtIdx = header.indexOf("Completed At");
  if (completedAtIdx !== -1) {
    sheet.deleteColumn(completedAtIdx + 1);
  }
  return sheet;
}

function pad(n) {
  return (n < 10 ? "0" : "") + n;
}

function formatTimestamp(d) {
  if (!(d instanceof Date) || isNaN(d.getTime())) d = new Date();
  return (d.getMonth() + 1) + "/" + d.getDate() + "/" + d.getFullYear() + " " +
         pad(d.getHours()) + ":" + pad(d.getMinutes()) + ":" + pad(d.getSeconds());
}

function normDate(value) {
  if (Object.prototype.toString.call(value) === "[object Date]" && !isNaN(value.getTime())) {
    return value.getFullYear() + "-" + pad(value.getMonth() + 1) + "-" + pad(value.getDate());
  }
  const s = String(value == null ? "" : value).trim();
  const iso = s.match(/(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return iso[1] + "-" + iso[2] + "-" + iso[3];
  const mdy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (mdy) return mdy[3] + "-" + pad(Number(mdy[1])) + "-" + pad(Number(mdy[2]));
  return s.toLowerCase();
}

function keyPart(name, value) {
  if (name === "Date") return normDate(value);
  return String(value == null ? "" : value).trim().toLowerCase();
}

function recordKey(row, headers) {
  return ["Date", "Driver", "Route", "Account", "Place"].map(function (name) {
    const i = headers.indexOf(name);
    return keyPart(name, i < 0 ? "" : row[i]);
  }).join("|");
}

function incomingKey(data) {
  return ["Date", "Driver", "Route", "Account", "Place"].map(function (name) {
    const map = {
      Date: data.date,
      Driver: data.driver,
      Route: data.route,
      Account: data.account,
      Place: data.place
    };
    return keyPart(name, map[name]);
  }).join("|");
}

function removeDuplicateRows(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 3) return;
  const headers = values[0].map(function (h) { return String(h || ""); });
  const keep = {};
  const drop = [];
  for (let r = 1; r < values.length; r++) {
    if (values[r].join("").trim() === "") continue;
    const key = recordKey(values[r], headers);
    if (!key.replace(/\|/g, "")) continue;
    if (keep[key] == null) keep[key] = r + 1;
    else {
      drop.push(keep[key]);
      keep[key] = r + 1;
    }
  }
  drop.sort(function (a, b) { return b - a; });
  drop.forEach(function (rowNumber) { sheet.deleteRow(rowNumber); });
}

function writeItems(sheet, items) {
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function (h) { return String(h || ""); });
  const now = new Date();
  const nowFormatted = formatTimestamp(now);
  const index = {};
  for (let r = 1; r < values.length; r++) {
    if (values[r].join("").trim() === "") continue;
    index[recordKey(values[r], headers)] = r;
  }
  const updates = [];
  const appends = [];
  const pending = {};
  items.forEach(function (data) {
    const wanted = incomingKey(data);
    const existing = index[wanted] != null ? values[index[wanted]] : null;
    function col(name, fallback) {
      const i = headers.indexOf(name);
      if (!existing || i < 0 || existing[i] == null || existing[i] === "") return fallback;
      return existing[i];
    }
    const isNew = !existing;
    const record = {
      "Timestamp": isNew ? nowFormatted : col("Timestamp", nowFormatted),
      "Date": data.date || "",
      "Driver": data.driver || "",
      "Route": data.route || "",
      "Start": data.start || "",
      "Finish": data.finish || "",
      "Account": data.account || "",
      "Place": data.place || "",
      "Route Notes": data.notes || "",
      "Completed": data.completed ? "Yes" : "No",
      "Amount Over Standard": data.overAmount || "",
      "Driver Notes": data.driverNotes || "",
      "Saved Comments": data.savedComments || "",
      "Last Updated": nowFormatted,
      "Updated By": data.updatedBy || ""
    };
    const line = headers.map(function (name) {
      if (Object.prototype.hasOwnProperty.call(record, name)) return record[name];
      return existing ? existing[headers.indexOf(name)] : "";
    });
    if (index[wanted] != null) {
      updates.push({ rowNumber: index[wanted] + 1, line: line });
      values[index[wanted]] = line;
    } else if (pending[wanted] != null) {
      appends[pending[wanted]] = line;
    } else {
      pending[wanted] = appends.length;
      appends.push(line);
    }
  });
  updates.forEach(function (update) {
    sheet.getRange(update.rowNumber, 1, 1, update.line.length).setValues([update.line]);
  });
  if (appends.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, appends.length, appends[0].length).setValues(appends);
  }
}

function routeSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName("Route List");
  if (!sheet) sheet = ss.insertSheet("Route List");
  return sheet;
}

function writeRouteCatalog(catalog) {
  const sheet = routeSheet();
  const rows = [["Route Key", "Account", "Place", "Notes", "Amount"]];
  Object.keys(catalog || {}).forEach(function (key) {
    (catalog[key] || []).forEach(function (stop) {
      if (!stop || (!stop.place && !stop.account)) return;
      rows.push([key, stop.account || "", stop.place || "", stop.notes || "", stop.amt || ""]);
    });
  });
  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, 5).setValues(rows);
}

function readRouteCatalog() {
  const sheet = routeSheet();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(function (row) {
    return String(row[0] || "") && (row[1] || row[2]);
  }).map(function (row) {
    return {
      route: String(row[0] || ""),
      account: String(row[1] || ""),
      place: String(row[2] || ""),
      notes: String(row[3] || ""),
      amt: String(row[4] || "")
    };
  });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.action === "saveRoutes") {
      writeRouteCatalog(body.routes || {});
      return ContentService
        .createTextOutput(JSON.stringify({ status: "ok" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const items = Array.isArray(body.rows) ? body.rows : [body];
    const sheet = getReportSheet();
    removeDuplicateRows(sheet);
    writeItems(sheet, items);
    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", count: items.length }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function cellValue(value) {
  if (value instanceof Date) return formatTimestamp(value);
  if (value == null) return '';
  return value;
}

function readRows() {
  const sheet = getReportSheet();
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(function (h) { return String(h || ''); });
  return values.slice(1).filter(function (row) {
    return row.join('').trim() !== '';
  }).map(function (row) {
    const obj = {};
    headers.forEach(function (header, i) {
      if (!header) return;
      obj[header] = cellValue(row[i]);
    });
    return obj;
  });
}

function doGet(e) {
  const callback = e && e.parameter && e.parameter.callback
    ? String(e.parameter.callback).replace(/[^\w$]/g, '')
    : '';
  const payload = { status: 'ok', rows: readRows(), routes: readRouteCatalog() };
  const body = callback
    ? callback + '(' + JSON.stringify(payload) + ')'
    : JSON.stringify(payload);
  return ContentService
    .createTextOutput(body)
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}
