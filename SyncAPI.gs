/**
 * 12-Week Study Tracker — 2-Way Sync API (SyncAPI.gs)
 * ---------------------------------------------------
 * Dán file này thành một tệp script riêng (vd: SyncAPI.gs) trong
 * Google Sheets -> Tiện ích mở rộng (Extensions) -> Apps Script
 * để KHÔNG ảnh hưởng tới script onEdit hiện có của bạn.
 *
 * Cách Deploy:
 * 1. Bấm "Triển khai" (Deploy) -> "Tạo triển khai mới" (New deployment)
 * 2. Chọn loại: "Ứng dụng web" (Web app)
 * 3. Thực thi với tư cách (Execute as): "Tôi" (Me)
 * 4. Ai có quyền truy cập (Who has access): "Bất kỳ ai" (Anyone)
 * 5. Copy URL Web App (dạng https://script.google.com/macros/s/.../exec) dán vào mục Kết nối Sheet trên web!
 */

// Tùy chọn bảo mật: Đặt mã PIN/mật khẩu nếu muốn chặn người lạ truy cập URL Web App.
// Để trống "" nếu chỉ dùng cá nhân và muốn kết nối nhanh không cần nhập PIN.
var SYNC_SECRET = "";

var TRACKER_SHEET_NAME = "12-Week Tracker";
var GOAL_RANGES = {
  g1: { startRow: 3, endRow: 10 },
  g2: { startRow: 11, endRow: 18 },
  g3: { startRow: 19, endRow: 26 }
};

var STATUS_TO_SHEET = {
  done: "Hoàn Thành",
  moved: "Dời",
  missed: "Bỏ Lỡ",
  "": ""
};

var STATUS_FROM_SHEET = {
  "Hoàn Thành": "done",
  "Dời": "moved",
  "Dời lịch": "moved",
  "Bỏ Lỡ": "missed"
};

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkSecret_(token) {
  if (!SYNC_SECRET) return true;
  return String(token || "") === String(SYNC_SECRET);
}

function formatDateISO_(val, tz) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, "yyyy-MM-dd");
  }
  if (typeof val === "string") {
    var m = val.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) {
      return m[3] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[1]).slice(-2);
    }
    var mIso = val.trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (mIso) return val.trim();
  }
  return "";
}

function inferGoalId_(text) {
  var t = String(text || "").toLowerCase();
  if (/(cv|ats|portfolio|công ty|ứng tuyển|apply|cover letter|interview|phỏng vấn|logistics|excel|offer|tổng kết tuần)/.test(t)) {
    return "g2";
  }
  if (/(thể thao|chạy|gym|cầu lông|ngủ|ăn|2l nước|nước|healthy)/.test(t)) {
    return "g3";
  }
  return "g1";
}

function parseHabitsCell_(raw, dateIso) {
  if (!raw) return [];
  var lines = String(raw).split(/\r?\n/);
  var habits = [];
  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line) continue;
    var done = false;
    if (/^(✓|✔|\[x\]|\[X\])\s*/.test(line)) {
      done = true;
      line = line.replace(/^(✓|✔|\[x\]|\[X\])\s*/, "").trim();
    } else {
      line = line.replace(/^(•|-|\*|\[\s?\])\s*/, "").trim();
    }
    if (!line) continue;
    habits.push({
      id: "sh-" + dateIso + "-" + i,
      text: line,
      goalId: inferGoalId_(line),
      done: done
    });
  }
  return habits;
}

function formatHabitsCell_(habits) {
  if (!habits || !habits.length) return "";
  return habits
    .filter(function (h) { return h && String(h.text || "").trim(); })
    .map(function (h) {
      var prefix = h.done ? "✓ " : "• ";
      return prefix + String(h.text).trim();
    })
    .join("\n\n");
}

function parseLinksCell_(raw) {
  if (!raw) return [];
  var lines = String(raw).split(/\r?\n/);
  var out = [];
  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line) continue;
    if (line.indexOf("|") !== -1) {
      var parts = line.split("|");
      var label = parts[0].trim();
      var url = parts.slice(1).join("|").trim();
      if (url) out.push({ label: label || url, url: url });
    } else if (/^https?:\/\//i.test(line)) {
      out.push({ label: line.replace(/^https?:\/\//i, "").slice(0, 36), url: line });
    } else {
      out.push({ label: line, url: "https://" + line });
    }
  }
  return out;
}

function formatLinksCell_(links) {
  if (!links || !links.length) return "";
  return links
    .filter(function (l) { return l && String(l.url || "").trim(); })
    .map(function (l) {
      var label = String(l.label || "").trim();
      var url = String(l.url).trim();
      return label && label !== url ? (label + " | " + url) : url;
    })
    .join("\n");
}

function parseFinalMeasure_(raw) {
  var res = { g1: "", g2: "", g3: "" };
  var text = String(raw || "");
  var m1 = text.match(/Goal 1[^:]*:\s*(.*)/i);
  var m2 = text.match(/Goal 2[^:]*:\s*(.*)/i);
  var m3 = text.match(/Goal 3[^:]*:\s*(.*)/i);
  if (m1 && m1[1].trim() !== "...") res.g1 = m1[1].trim();
  if (m2 && m2[1].trim() !== "...") res.g2 = m2[1].trim();
  if (m3 && m3[1].trim() !== "...") res.g3 = m3[1].trim();
  return res;
}

function formatFinalMeasure_(fm) {
  fm = fm || {};
  return [
    "Kết quả thực tế cuối 12 tuần:",
    "- Goal 1 (Tiếng Anh & Ống kính): " + (fm.g1 ? String(fm.g1).trim() : "..."),
    "- Goal 2 (Thực tập): " + (fm.g2 ? String(fm.g2).trim() : "..."),
    "- Goal 3 (Sống Healthy): " + (fm.g3 ? String(fm.g3).trim() : "...")
  ].join("\n");
}

function getMonthlySheets_(ss) {
  return ss.getSheets().filter(function (sh) {
    return /^Tháng\s+\d+/i.test(sh.getName().trim());
  });
}

function sanitizeSheetName_(rawName) {
  var name = String(rawName || "")
    .replace(/[:\\\/\?\*\[\]]+/g, " ")
    .replace(/\s+/g, " ")
    .replace(/^'+|'+$/g, "")
    .trim();
  if (!name) name = "Đợt mới 12W";
  if (name.length > 80) name = name.slice(0, 80).trim();
  return name;
}

function makeUniqueSheetName_(ss, baseName) {
  var existing = {};
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    existing[sheets[i].getName().trim().toLowerCase()] = true;
  }
  if (!existing[baseName.toLowerCase()]) return baseName;
  for (var n = 2; n <= 99; n++) {
    var candidate = baseName + " (" + n + ")";
    if (!existing[candidate.toLowerCase()]) return candidate;
  }
  return baseName + " " + String(Date.now()).slice(-4);
}

function isTrackerSheet_(sh, tz) {
  var name = sh.getName().trim();
  if (name === TRACKER_SHEET_NAME) return true;
  if (/^Tháng\s+\d+/i.test(name)) return false;
  if (sh.getLastRow() < 26 || sh.getLastColumn() < 27) return false;
  var b1 = formatDateISO_(sh.getRange("B1").getValue(), tz);
  if (!b1) return false;
  var a28 = String(sh.getRange("A28").getValue() || "");
  if (/Goal\s*1|Kết quả thực tế/i.test(a28)) return true;
  var headerRow = sh.getRange(2, 2, 1, 6).getValues()[0].join(" ");
  return /(Action|Due|Plan|Reality|W1|Đầu việc)/i.test(headerRow);
}

function getTrackerSheets_(ss, tz) {
  var sheets = ss.getSheets();
  var out = [];
  for (var i = 0; i < sheets.length; i++) {
    if (isTrackerSheet_(sheets[i], tz)) out.push(sheets[i]);
  }
  return out;
}

function resolveTrackerSheet_(ss, sheetName) {
  var targetName = String(sheetName || "").trim() || TRACKER_SHEET_NAME;
  var sh = ss.getSheetByName(targetName);
  if (!sh) throw new Error("Không tìm thấy tab '" + targetName + "' trên Google Sheet.");
  return sh;
}

function readTrackerSheetData_(tracker, tz) {
  var startDateVal = tracker.getRange("B1").getValue();
  var startDate = formatDateISO_(startDateVal, tz) || "2026-12-14";

  // Read rows 3..26, cols B..AA (2..27)
  var matrixVals = tracker.getRange(3, 2, 24, 26).getValues();
  var actions = [];
  for (var i = 0; i < matrixVals.length; i++) {
    var rowNum = 3 + i;
    var title = String(matrixVals[i][0] || "").trim();
    if (!title) continue;
    var due = String(matrixVals[i][1] || "Each week").trim();
    var goalId = rowNum <= 10 ? "g1" : (rowNum <= 18 ? "g2" : "g3");
    var weeks = [];
    for (var w = 0; w < 12; w++) {
      weeks.push({
        plan: matrixVals[i][2 + w * 2] === true,
        reality: matrixVals[i][3 + w * 2] === true
      });
    }
    actions.push({
      id: "row-" + rowNum,
      sheetRow: rowNum,
      goalId: goalId,
      title: title,
      due: due,
      weeks: weeks
    });
  }

  var finalMeasure = parseFinalMeasure_(tracker.getRange("A28").getValue());
  return {
    startDate: startDate,
    actions: actions,
    finalMeasure: finalMeasure
  };
}

function createNewCycle_(ss, payload) {
  var tz = ss.getSpreadsheetTimeZone() || "Asia/Ho_Chi_Minh";
  var rawStart = String(payload.startDate || "").trim();
  var parts = rawStart.split("-").map(Number);
  if (parts.length !== 3 || isNaN(parts[0]) || isNaN(parts[1]) || isNaN(parts[2])) {
    throw new Error("Ngày bắt đầu không hợp lệ (cần định dạng YYYY-MM-DD).");
  }
  var startDateObj = new Date(parts[0], parts[1] - 1, parts[2]);
  if (isNaN(startDateObj.getTime())) {
    throw new Error("Ngày bắt đầu không hợp lệ.");
  }

  var sourceName = String(payload.sourceSheetName || "").trim();
  var templateSheet = (sourceName && ss.getSheetByName(sourceName)) || ss.getSheetByName(TRACKER_SHEET_NAME);
  if (!templateSheet) {
    throw new Error("Không tìm thấy tab mẫu '" + TRACKER_SHEET_NAME + "' để nhân bản đợt mới.");
  }

  var desiredBase = sanitizeSheetName_(payload.name);
  var targetSheetName = makeUniqueSheetName_(ss, desiredBase);
  var copyActions = payload.copyActions !== false;

  var newSheet = templateSheet.copyTo(ss);
  try {
    newSheet.setName(targetSheetName);
  } catch (renameErr) {
    try { ss.deleteSheet(newSheet); } catch (ignore) {}
    throw new Error("Không thể đặt tên tab '" + targetSheetName + "': " + String(renameErr && renameErr.message ? renameErr.message : renameErr));
  }

  // Place new cycle tab right after existing tracker tabs
  try {
    var existingTrackers = getTrackerSheets_(ss, tz);
    var insertPos = Math.min(ss.getSheets().length, existingTrackers.length + 1);
    ss.setActiveSheet(newSheet);
    ss.moveActiveSheet(insertPos);
  } catch (ignoreMove) {}

  newSheet.getRange("B1").setValue(startDateObj);

  // Reset all Plan/Reality checkboxes D3:AA26 to false
  var falseGrid = [];
  for (var r = 0; r < 24; r++) {
    var rowArr = [];
    for (var c = 0; c < 24; c++) rowArr.push(false);
    falseGrid.push(rowArr);
  }
  newSheet.getRange(3, 4, 24, 24).setValues(falseGrid);

  if (!copyActions) {
    newSheet.getRange(3, 2, 24, 2).clearContent();
  }

  newSheet.getRange("A28").setValue(formatFinalMeasure_({ g1: "", g2: "", g3: "" }));
  SpreadsheetApp.flush();

  var parsed = readTrackerSheetData_(newSheet, tz);
  return {
    sheetName: targetSheetName,
    cycle: {
      id: "sheet-" + targetSheetName,
      name: targetSheetName,
      sheetName: targetSheetName,
      isPrimarySync: true,
      startDate: parsed.startDate,
      actions: parsed.actions,
      days: {},
      finalMeasure: parsed.finalMeasure,
      studyMinutesByDate: {}
    }
  };
}

function readAllState_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone() || "Asia/Ho_Chi_Minh";
  var tracker = ss.getSheetByName(TRACKER_SHEET_NAME);
  if (!tracker) throw new Error("Không tìm thấy sheet '" + TRACKER_SHEET_NAME + "'");

  var primaryData = readTrackerSheetData_(tracker, tz);

  // Read all monthly tabs (Tháng 12, Tháng 1, Tháng 2, ...)
  var days = {};
  var monthlySheets = getMonthlySheets_(ss);
  for (var s = 0; s < monthlySheets.length; s++) {
    var sh = monthlySheets[s];
    var lastRow = Math.min(sh.getLastRow(), 60);
    if (lastRow < 12) continue;
    var vals = sh.getRange(1, 1, lastRow, 8).getValues();
    for (var r = 0; r < vals.length; r++) {
      if (String(vals[r][0] || "").trim().toUpperCase() !== "NGÀY") continue;
      if (r + 4 >= vals.length) continue;
      for (var c = 1; c <= 7; c++) {
        var iso = formatDateISO_(vals[r][c], tz);
        if (!iso) continue;
        var habitsRaw = vals[r + 1][c];
        var linksRaw = vals[r + 2][c];
        var statusRaw = String(vals[r + 3][c] || "").trim();
        var journalRaw = String(vals[r + 4][c] || "").trim();

        var hasContent = Boolean(String(habitsRaw || "").trim() || String(linksRaw || "").trim() || statusRaw || journalRaw);
        if (!days[iso] || hasContent) {
          days[iso] = {
            habits: parseHabitsCell_(habitsRaw, iso),
            links: parseLinksCell_(linksRaw),
            status: STATUS_FROM_SHEET[statusRaw] || "",
            journal: journalRaw,
            journalHint: ""
          };
        }
      }
    }
  }

  // Discover all cycle tracker tabs
  var trackerSheets = getTrackerSheets_(ss, tz);
  var cycles = [];
  for (var t = 0; t < trackerSheets.length; t++) {
    var tSh = trackerSheets[t];
    var tName = tSh.getName().trim();
    var isDefault = tName === TRACKER_SHEET_NAME;
    var tData = isDefault ? primaryData : readTrackerSheetData_(tSh, tz);
    cycles.push({
      id: isDefault ? "cycle-1" : ("sheet-" + tName),
      name: isDefault ? "Đợt 1 · 12W" : tName,
      sheetName: tName,
      isPrimarySync: true,
      startDate: tData.startDate,
      actions: tData.actions,
      finalMeasure: tData.finalMeasure
    });
  }

  return {
    spreadsheetName: ss.getName(),
    startDate: primaryData.startDate,
    actions: primaryData.actions,
    days: days,
    finalMeasure: primaryData.finalMeasure,
    cycles: cycles
  };
}

function updateDayInMonthlySheets_(ss, payload) {
  var tz = ss.getSpreadsheetTimeZone() || "Asia/Ho_Chi_Minh";
  var targetIso = String(payload.dateIso || "").trim();
  if (!targetIso) throw new Error("Thiếu dateIso");

  var habitsText = formatHabitsCell_(payload.habits || []);
  var linksText = formatLinksCell_(payload.links || []);
  var statusText = STATUS_TO_SHEET[String(payload.status || "")] || "";
  var journalText = String(payload.journal || "");

  var monthlySheets = getMonthlySheets_(ss);
  var updatedCells = 0;

  for (var s = 0; s < monthlySheets.length; s++) {
    var sh = monthlySheets[s];
    var lastRow = Math.min(sh.getLastRow(), 60);
    if (lastRow < 12) continue;
    var vals = sh.getRange(1, 1, lastRow, 8).getValues();
    for (var r = 0; r < vals.length; r++) {
      if (String(vals[r][0] || "").trim().toUpperCase() !== "NGÀY") continue;
      if (r + 4 >= vals.length) continue;
      for (var c = 1; c <= 7; c++) {
        var iso = formatDateISO_(vals[r][c], tz);
        if (iso === targetIso) {
          var sheetRowBase = r + 2; // 1-indexed row for THÓI QUEN NHỎ
          var sheetCol = c + 1;     // 1-indexed col B..H
          sh.getRange(sheetRowBase, sheetCol, 4, 1).setValues([
            [habitsText],
            [linksText],
            [statusText],
            [journalText]
          ]);
          updatedCells++;
        }
      }
    }
  }
  return updatedCells;
}

function doGet(e) {
  try {
    var params = (e && e.parameter) || {};
    if (!checkSecret_(params.secret)) {
      return jsonResponse_({ ok: false, error: "Sai mã PIN đồng bộ (secret)." });
    }
    if (params.action === "ping") {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      return jsonResponse_({ ok: true, spreadsheetName: ss.getName(), serverTime: new Date().toISOString() });
    }
    var data = readAllState_();
    return jsonResponse_({ ok: true, serverTime: new Date().toISOString(), data: data });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    var payload = JSON.parse(raw);
    if (!checkSecret_(payload.secret)) {
      return jsonResponse_({ ok: false, error: "Sai mã PIN đồng bộ (secret)." });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var action = payload.action;

    if (action === "ping") {
      return jsonResponse_({ ok: true, spreadsheetName: ss.getName(), serverTime: new Date().toISOString() });
    }

    if (action === "createNewCycle") {
      var created = createNewCycle_(ss, payload);
      return jsonResponse_({
        ok: true,
        action: action,
        sheetName: created.sheetName,
        cycle: created.cycle,
        serverTime: new Date().toISOString()
      });
    }

    if (action === "deleteCycle") {
      var targetDelName = String(payload.sheetName || "").trim();
      if (!targetDelName || targetDelName === TRACKER_SHEET_NAME) {
        throw new Error("Không thể xóa tab gốc '" + TRACKER_SHEET_NAME + "'.");
      }
      var delSh = ss.getSheetByName(targetDelName);
      if (delSh) {
        ss.deleteSheet(delSh);
        SpreadsheetApp.flush();
      }
      return jsonResponse_({ ok: true, action: action, sheetName: targetDelName, serverTime: new Date().toISOString() });
    }

    if (action === "updateDay") {
      var count = updateDayInMonthlySheets_(ss, payload);
      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, action: action, updatedSheets: count, serverTime: new Date().toISOString() });
    }

    var tracker = resolveTrackerSheet_(ss, payload.sheetName);

    if (action === "toggleMatrix") {
      var row = Number(payload.sheetRow);
      var wi = Number(payload.weekIdx);
      var field = payload.field === "reality" ? "reality" : "plan";
      var val = Boolean(payload.value);
      if (row < 3 || row > 26 || wi < 0 || wi > 11) {
        throw new Error("Tọa độ ô ma trận không hợp lệ.");
      }
      var planCol = 4 + wi * 2;
      var realityCol = 5 + wi * 2;
      if (field === "reality") {
        tracker.getRange(row, realityCol).setValue(val);
        if (val && tracker.getRange(row, planCol).getValue() !== true) {
          tracker.getRange(row, planCol).setValue(true);
        }
      } else {
        tracker.getRange(row, planCol).setValue(val);
      }
      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, action: action, sheetName: tracker.getName(), serverTime: new Date().toISOString() });
    }

    if (action === "addAction") {
      var goalId = payload.goalId || "g1";
      var rangeDef = GOAL_RANGES[goalId] || GOAL_RANGES.g1;
      var colB = tracker.getRange(rangeDef.startRow, 2, rangeDef.endRow - rangeDef.startRow + 1, 1).getValues();
      var freeRow = -1;
      for (var i = 0; i < colB.length; i++) {
        if (!String(colB[i][0] || "").trim()) {
          freeRow = rangeDef.startRow + i;
          break;
        }
      }
      if (freeRow === -1) {
        throw new Error("Nhóm mục tiêu này trên Sheet đã kín 8/8 dòng. Hãy xóa bớt dòng trống hoặc mở rộng trên Sheet.");
      }
      tracker.getRange(freeRow, 2).setValue(String(payload.title || "").trim());
      tracker.getRange(freeRow, 3).setValue(String(payload.due || "Each week").trim());
      tracker.getRange(freeRow, 4, 1, 24).setValue(false);
      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, action: action, sheetName: tracker.getName(), sheetRow: freeRow, serverTime: new Date().toISOString() });
    }

    if (action === "deleteAction") {
      var delRow = Number(payload.sheetRow);
      if (delRow < 3 || delRow > 26) throw new Error("Dòng cần xóa không hợp lệ.");
      tracker.getRange(delRow, 2, 1, 2).clearContent();
      tracker.getRange(delRow, 4, 1, 24).setValue(false);
      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, action: action, sheetName: tracker.getName(), serverTime: new Date().toISOString() });
    }

    if (action === "updateStartDate") {
      var parts = String(payload.startDate || "").split("-").map(Number);
      if (parts.length !== 3) throw new Error("Ngày bắt đầu không hợp lệ.");
      tracker.getRange("B1").setValue(new Date(parts[0], parts[1] - 1, parts[2]));
      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, action: action, sheetName: tracker.getName(), serverTime: new Date().toISOString() });
    }

    if (action === "updateFinalMeasure") {
      tracker.getRange("A28").setValue(formatFinalMeasure_(payload.finalMeasure));
      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, action: action, sheetName: tracker.getName(), serverTime: new Date().toISOString() });
    }

    throw new Error("Action không được hỗ trợ: " + action);
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}
