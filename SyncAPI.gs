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
var GUIDE_SHEET_NAME = "Hướng Dẫn Sử Dụng";
var PRIMARY_MONTH_SHEETS = ["Tháng 12", "Tháng 1", "Tháng 2"];
var CYCLE_MONTHS_PROP_KEY = "EDUTRACK_CYCLE_MONTHS_V1";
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

function sheetExistsCaseInsensitive_(ss, name) {
  var target = String(name || "").trim().toLowerCase();
  if (!target) return false;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().trim().toLowerCase() === target) return true;
  }
  return false;
}

function isPrimaryMonthSheetName_(name) {
  var lower = String(name || "").trim().toLowerCase();
  for (var i = 0; i < PRIMARY_MONTH_SHEETS.length; i++) {
    if (PRIMARY_MONTH_SHEETS[i].toLowerCase() === lower) return true;
  }
  return false;
}

function isProtectedSheetName_(name) {
  var lower = String(name || "").trim().toLowerCase();
  if (!lower) return true;
  if (lower === TRACKER_SHEET_NAME.toLowerCase()) return true;
  if (lower === GUIDE_SHEET_NAME.toLowerCase()) return true;
  if (isPrimaryMonthSheetName_(lower)) return true;
  return false;
}

function loadCycleMonthsMap_() {
  try {
    var raw = PropertiesService.getDocumentProperties().getProperty(CYCLE_MONTHS_PROP_KEY);
    if (!raw) return {};
    var parsed = JSON.parse(raw);
    return (parsed && typeof parsed === "object" && !Array.isArray(parsed)) ? parsed : {};
  } catch (e) {
    return {};
  }
}

function saveCycleMonthsMap_(map) {
  try {
    PropertiesService.getDocumentProperties().setProperty(CYCLE_MONTHS_PROP_KEY, JSON.stringify(map || {}));
  } catch (e) {}
}

function registerCycleMonths_(cycleSheetName, monthSheetNames) {
  var key = String(cycleSheetName || "").trim();
  if (!key) return;
  var map = loadCycleMonthsMap_();
  var seen = {};
  var clean = [];
  for (var i = 0; i < (monthSheetNames || []).length; i++) {
    var n = String(monthSheetNames[i] || "").trim();
    if (!n || seen[n.toLowerCase()]) continue;
    seen[n.toLowerCase()] = true;
    clean.push(n);
  }
  map[key] = clean;
  saveCycleMonthsMap_(map);
}

function unregisterCycleMonths_(cycleSheetName) {
  var key = String(cycleSheetName || "").trim();
  if (!key) return;
  var map = loadCycleMonthsMap_();
  if (Object.prototype.hasOwnProperty.call(map, key)) {
    delete map[key];
    saveCycleMonthsMap_(map);
  }
}

function getThreeConsecutiveMonths_(startDateIso) {
  var parts = String(startDateIso || "").trim().split("-").map(Number);
  if (parts.length !== 3 || isNaN(parts[0]) || isNaN(parts[1])) {
    var now = new Date();
    parts = [now.getFullYear(), now.getMonth() + 1, 1];
  }
  var baseYear = parts[0];
  var baseMonth = parts[1];
  var out = [];
  for (var i = 0; i < 3; i++) {
    var d = new Date(baseYear, baseMonth - 1 + i, 1);
    out.push({ year: d.getFullYear(), month: d.getMonth() + 1 });
  }
  return out;
}

function getMonthWeeksDates_(year, month1) {
  var first = new Date(year, month1 - 1, 1);
  var last = new Date(year, month1, 0);
  var dow = first.getDay(); // 0=Sun..6=Sat
  var offset = dow === 0 ? -6 : 1 - dow;
  var cursor = new Date(year, month1 - 1, 1 + offset);
  var weeks = [];
  while (cursor <= last || weeks.length < 4) {
    var row = [];
    for (var i = 0; i < 7; i++) {
      row.push(new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate()));
      cursor.setDate(cursor.getDate() + 1);
    }
    weeks.push(row);
    if (cursor > last) break;
  }
  return weeks;
}

function extractShortCycleTag_(cycleName) {
  var clean = String(cycleName || "").trim();
  var dotMatch = clean.match(/(Đợt\s*\d+)/i);
  if (dotMatch) return dotMatch[1].replace(/\s+/g, " ");
  var beforeSep = clean.split(/[·\-–—|]/)[0].trim();
  var safe = sanitizeSheetName_(beforeSep || clean);
  return safe.slice(0, 18).trim() || "Đợt mới";
}

function buildMonthTabName_(ss, monthNum, cycleName) {
  var plain = "Tháng " + monthNum;
  if (!sheetExistsCaseInsensitive_(ss, plain)) {
    return plain;
  }
  var tag = extractShortCycleTag_(cycleName);
  var tagged = sanitizeSheetName_("Tháng " + monthNum + " (" + tag + ")");
  return makeUniqueSheetName_(ss, tagged);
}

function pickMonthlyTemplateSheet_(ss) {
  var preferred = ["Tháng 1", "Tháng 2", "Tháng 12"];
  for (var i = 0; i < preferred.length; i++) {
    var sh = ss.getSheetByName(preferred[i]);
    if (sh) return sh;
  }
  var allMonthly = getMonthlySheets_(ss);
  return allMonthly.length ? allMonthly[0] : null;
}

function inspectSheetPrimaryYearMonth_(sh, tz) {
  var lastRow = Math.min(sh.getLastRow(), 65);
  if (lastRow < 6) return null;
  var vals = sh.getRange(1, 1, lastRow, 8).getValues();
  var counts = {};
  for (var r = 0; r < vals.length; r++) {
    if (String(vals[r][0] || "").trim().toUpperCase() !== "NGÀY") continue;
    for (var c = 1; c <= 7; c++) {
      var iso = formatDateISO_(vals[r][c], tz);
      if (!iso) continue;
      var ym = iso.slice(0, 7);
      counts[ym] = (counts[ym] || 0) + 1;
    }
  }
  var bestYm = "";
  var bestCount = 0;
  for (var k in counts) {
    if (counts[k] > bestCount) {
      bestCount = counts[k];
      bestYm = k;
    }
  }
  if (!bestYm) return null;
  var p = bestYm.split("-").map(Number);
  return { year: p[0], month: p[1], key: bestYm };
}

function rewriteTrackerFormulaRef_(formula, oldTrackerName, newTrackerName) {
  if (!formula || formula.charAt(0) !== "=") return formula;
  var escapedNew = "'" + String(newTrackerName).replace(/'/g, "''") + "'";
  var namesToReplace = [TRACKER_SHEET_NAME];
  if (oldTrackerName && oldTrackerName !== TRACKER_SHEET_NAME) {
    namesToReplace.push(oldTrackerName);
  }
  var out = formula;
  for (var i = 0; i < namesToReplace.length; i++) {
    var oldN = namesToReplace[i];
    var escOld = oldN.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    var quotedRe = new RegExp("'" + escOld + "'!", "g");
    var bareRe = new RegExp("(^|[^A-Za-z0-9_'])" + escOld + "!", "g");
    out = out.replace(quotedRe, escapedNew + "!");
    out = out.replace(bareRe, "$1" + escapedNew + "!");
  }
  return out;
}

function createMonthTabFromTemplate_(ss, templateSheet, targetTabName, year, month1, cycleSheetName, sourceTrackerName, tz) {
  var newSh = templateSheet.copyTo(ss);
  try {
    newSh.setName(targetTabName);
  } catch (renameErr) {
    try { ss.deleteSheet(newSh); } catch (ignore) {}
    throw new Error("Không thể đặt tên tab tháng '" + targetTabName + "': " + String(renameErr && renameErr.message ? renameErr.message : renameErr));
  }

  var maxRow = Math.min(Math.max(newSh.getLastRow(), 45), 75);
  var maxCol = Math.min(Math.max(newSh.getLastColumn(), 8), 16);
  var fullRange = newSh.getRange(1, 1, maxRow, maxCol);
  var vals = fullRange.getValues();
  var formulas = fullRange.getFormulas();

  // 1. Locate all "NGÀY" rows
  var ngayRows = []; // 0-indexed row indices
  for (var r = 0; r < vals.length; r++) {
    if (String(vals[r][0] || "").trim().toUpperCase() === "NGÀY") {
      ngayRows.push(r);
    }
  }
  var headerLimitRow = ngayRows.length ? ngayRows[0] : Math.min(4, vals.length);

  // 2. Rewrite formulas pointing to '12-Week Tracker' -> new cycleSheetName, and update header month/year labels
  for (var rr = 0; rr < vals.length; rr++) {
    for (var cc = 0; cc < maxCol; cc++) {
      var f = formulas[rr][cc];
      if (f) {
        var rewritten = rewriteTrackerFormulaRef_(f, sourceTrackerName, cycleSheetName);
        if (rewritten !== f) {
          newSh.getRange(rr + 1, cc + 1).setFormula(rewritten);
        }
        continue;
      }
      if (rr < headerLimitRow) {
        var cellVal = vals[rr][cc];
        if (cellVal instanceof Date && !isNaN(cellVal.getTime())) {
          newSh.getRange(rr + 1, cc + 1).setValue(new Date(year, month1 - 1, 1));
        } else if (typeof cellVal === "string" && cellVal.trim()) {
          var updatedText = cellVal;
          if (/tháng\s*\d{1,2}/i.test(updatedText)) {
            updatedText = updatedText.replace(/(THÁNG|Tháng|tháng)\s*\d{1,2}(\s*[\/\-–—·]\s*20\d{2})?/g, function (match, word, yrPart) {
              var replaced = word + " " + month1;
              if (yrPart) {
                replaced += yrPart.replace(/20\d{2}/, String(year));
              }
              return replaced;
            });
            if (/20\d{2}/.test(updatedText)) {
              updatedText = updatedText.replace(/20\d{2}/g, String(year));
            }
          } else if (/^\s*20\d{2}\s*$/.test(updatedText)) {
            updatedText = String(year);
          }
          if (updatedText !== cellVal) {
            newSh.getRange(rr + 1, cc + 1).setValue(updatedText);
          }
        }
      }
    }
  }

  // 3. Populate Mon-Sun week dates & clear old habits/links/status/journal
  var weeks = getMonthWeeksDates_(year, month1);

  // If the calendar month needs 6 week blocks and template only has 5, clone the last block cleanly
  if (ngayRows.length > 0 && weeks.length > ngayRows.length) {
    var stride = ngayRows.length >= 2 ? (ngayRows[1] - ngayRows[0]) : 6;
    if (stride < 5) stride = 5;
    while (ngayRows.length < weeks.length) {
      var lastNgayIdx = ngayRows[ngayRows.length - 1];
      var hasTopLabel = lastNgayIdx > 0 && /TUẦN|WEEK/i.test(String(vals[lastNgayIdx - 1] ? vals[lastNgayIdx - 1][0] : ""));
      var srcStartRow = (hasTopLabel ? lastNgayIdx - 1 : lastNgayIdx) + 1; // 1-indexed
      var blockHeight = hasTopLabel ? 6 : 5;
      var dstStartRow = srcStartRow + stride;
      if (newSh.getMaxRows() < dstStartRow + blockHeight) {
        newSh.insertRowsAfter(newSh.getMaxRows(), (dstStartRow + blockHeight) - newSh.getMaxRows() + 2);
      }
      newSh.getRange(srcStartRow, 1, blockHeight, Math.min(maxCol, 8))
        .copyTo(newSh.getRange(dstStartRow, 1, blockHeight, Math.min(maxCol, 8)));
      if (hasTopLabel) {
        var newWeekNum = ngayRows.length + 1;
        var labelCell = newSh.getRange(dstStartRow, 1);
        var oldLabel = String(labelCell.getValue() || "");
        if (/\d+/.test(oldLabel)) {
          labelCell.setValue(oldLabel.replace(/\d+/, String(newWeekNum)));
        }
      }
      ngayRows.push((hasTopLabel ? dstStartRow : dstStartRow - 1));
    }
  }

  for (var w = 0; w < ngayRows.length; w++) {
    var sheetNgayRow = ngayRows[w] + 1; // 1-indexed
    // Clear 4 data rows: THÓI QUEN NHỎ, LINK TÀI LIỆU, TRẠNG THÁI, NHẬT KÝ (cols B..H)
    newSh.getRange(sheetNgayRow + 1, 2, 4, 7).clearContent();
    if (w < weeks.length) {
      newSh.getRange(sheetNgayRow, 2, 1, 7).setValues([weeks[w]]);
    } else {
      newSh.getRange(sheetNgayRow, 2, 1, 7).clearContent();
    }
  }

  return newSh;
}

function createMonthTabsForCycle_(ss, cycleSheetName, startDateIso, reuseExistingForSameCycle) {
  var tz = ss.getSpreadsheetTimeZone() || "Asia/Ho_Chi_Minh";
  var templateMonth = pickMonthlyTemplateSheet_(ss);
  var warnings = [];
  if (!templateMonth) {
    warnings.push("Không tìm thấy tab tháng mẫu (Tháng 12 / Tháng 1 / Tháng 2) để nhân bản.");
    return { monthSheets: [], createdSheets: [], reusedSheets: [], warnings: warnings };
  }

  var months3 = getThreeConsecutiveMonths_(startDateIso);
  var registry = loadCycleMonthsMap_();
  var otherOwned = {};
  for (var cKey in registry) {
    if (cKey === cycleSheetName) continue;
    var arr = registry[cKey] || [];
    for (var j = 0; j < arr.length; j++) {
      otherOwned[String(arr[j] || "").trim().toLowerCase()] = cKey;
    }
  }

  var existingForThis = Array.isArray(registry[cycleSheetName]) ? registry[cycleSheetName] : [];
  var monthSheets = [];
  var createdSheets = [];
  var reusedSheets = [];
  var cycleTag = extractShortCycleTag_(cycleSheetName).toLowerCase();

  // Keep newly created month tabs ordered right after the cycle tracker sheet
  var anchorSh = ss.getSheetByName(cycleSheetName);

  for (var i = 0; i < months3.length; i++) {
    var targetYm = months3[i];
    var matchedExistingName = "";

    if (reuseExistingForSameCycle) {
      // 1) Check already-registered tabs for this cycle
      for (var eIdx = 0; eIdx < existingForThis.length; eIdx++) {
        var regSh = ss.getSheetByName(existingForThis[eIdx]);
        if (!regSh) continue;
        var info = inspectSheetPrimaryYearMonth_(regSh, tz);
        if (info && info.year === targetYm.year && info.month === targetYm.month) {
          matchedExistingName = regSh.getName().trim();
          break;
        }
      }
      // 2) Check unowned existing month tab matching this cycle's tag or plain "Tháng M" with matching year/month
      if (!matchedExistingName) {
        var allMonthly = getMonthlySheets_(ss);
        for (var mIdx = 0; mIdx < allMonthly.length; mIdx++) {
          var cand = allMonthly[mIdx];
          var cName = cand.getName().trim();
          var cLower = cName.toLowerCase();
          if (isPrimaryMonthSheetName_(cName) || otherOwned[cLower]) continue;
          var isTaggedForThis = cLower.indexOf("(" + cycleTag + ")") !== -1;
          var isPlainMatch = cLower === ("tháng " + targetYm.month);
          if (!isTaggedForThis && !isPlainMatch) continue;
          var cInfo = inspectSheetPrimaryYearMonth_(cand, tz);
          if (cInfo && cInfo.year === targetYm.year && cInfo.month === targetYm.month) {
            matchedExistingName = cName;
            break;
          }
        }
      }
    }

    if (matchedExistingName) {
      monthSheets.push(matchedExistingName);
      reusedSheets.push(matchedExistingName);
      var reusedSh = ss.getSheetByName(matchedExistingName);
      if (reusedSh) anchorSh = reusedSh;
      continue;
    }

    var newTabName = buildMonthTabName_(ss, targetYm.month, cycleSheetName);
    var createdSh = createMonthTabFromTemplate_(
      ss,
      templateMonth,
      newTabName,
      targetYm.year,
      targetYm.month,
      cycleSheetName,
      TRACKER_SHEET_NAME,
      tz
    );
    try {
      if (anchorSh) {
        var anchorIdx = anchorSh.getIndex();
        var createdIdx = createdSh.getIndex();
        var targetPos = createdIdx < anchorIdx ? anchorIdx : Math.min(ss.getSheets().length, anchorIdx + 1);
        ss.setActiveSheet(createdSh);
        ss.moveActiveSheet(targetPos);
      }
    } catch (ignoreMove) {}
    anchorSh = createdSh;

    monthSheets.push(newTabName);
    createdSheets.push(newTabName);
  }

  registerCycleMonths_(cycleSheetName, monthSheets);
  return {
    monthSheets: monthSheets,
    createdSheets: createdSheets,
    reusedSheets: reusedSheets,
    warnings: warnings
  };
}

function readDaysFromSheets_(sheets, tz) {
  var days = {};
  for (var s = 0; s < (sheets || []).length; s++) {
    var sh = sheets[s];
    if (!sh) continue;
    var lastRow = Math.min(sh.getLastRow(), 75);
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
  return days;
}

function resolveCycleMonthlySheets_(ss, cycleSheetName, startDateIso, tz, registryMap) {
  var map = registryMap || loadCycleMonthsMap_();
  var targetName = String(cycleSheetName || "").trim() || TRACKER_SHEET_NAME;
  var isPrimary = targetName === TRACKER_SHEET_NAME;

  // Build lookup of tabs explicitly registered to OTHER cycles
  var ownedByOther = {};
  for (var k in map) {
    if (k === targetName) continue;
    var list = map[k] || [];
    for (var j = 0; j < list.length; j++) {
      var n = String(list[j] || "").trim();
      if (n && ss.getSheetByName(n)) {
        ownedByOther[n.toLowerCase()] = k;
      }
    }
  }

  var resolved = [];
  var seen = {};
  function pushSheet(sh) {
    if (!sh) return;
    var n = sh.getName().trim();
    if (seen[n.toLowerCase()]) return;
    seen[n.toLowerCase()] = true;
    resolved.push(sh);
  }

  // 1. Registered sheets for this cycle
  var registered = Array.isArray(map[targetName]) ? map[targetName] : [];
  for (var i = 0; i < registered.length; i++) {
    var regSh = ss.getSheetByName(registered[i]);
    if (regSh) pushSheet(regSh);
  }

  // 2. Primary cycle defaults strictly to Đợt 1's monthly sheets (Tháng 12, Tháng 1, Tháng 2)
  if (isPrimary) {
    for (var p = 0; p < PRIMARY_MONTH_SHEETS.length; p++) {
      var pName = PRIMARY_MONTH_SHEETS[p];
      if (ownedByOther[pName.toLowerCase()]) continue;
      var pSh = ss.getSheetByName(pName);
      if (pSh) pushSheet(pSh);
    }
    if (resolved.length > 0) return resolved;
  }

  // 3. Fallback discovery for non-primary cycles (or custom primary) without EVER leaking Đợt 1's tabs
  if (resolved.length < 3) {
    var months3 = getThreeConsecutiveMonths_(startDateIso);
    var ymSet = {};
    var monthNumSet = {};
    for (var m = 0; m < months3.length; m++) {
      ymSet[months3[m].year + "-" + ("0" + months3[m].month).slice(-2)] = true;
      monthNumSet[months3[m].month] = true;
    }
    var tagLower = extractShortCycleTag_(targetName).toLowerCase();
    var allMonthly = getMonthlySheets_(ss);
    for (var a = 0; a < allMonthly.length; a++) {
      var cand = allMonthly[a];
      var cName = cand.getName().trim();
      var cLower = cName.toLowerCase();
      if (seen[cLower] || ownedByOther[cLower]) continue;
      if (!isPrimary && isPrimaryMonthSheetName_(cName)) continue;

      if (!isPrimary && cLower.indexOf("(" + tagLower + ")") !== -1) {
        pushSheet(cand);
        continue;
      }

      var mMatch = cName.match(/^Tháng\s+(\d{1,2})/i);
      if (mMatch && monthNumSet[Number(mMatch[1])]) {
        var info = inspectSheetPrimaryYearMonth_(cand, tz);
        if (info && ymSet[info.key]) {
          pushSheet(cand);
        }
      }
    }
  }

  return resolved;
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

  var parsed = readTrackerSheetData_(newSheet, tz);
  var monthRes = createMonthTabsForCycle_(ss, targetSheetName, parsed.startDate, false);
  SpreadsheetApp.flush();

  return {
    sheetName: targetSheetName,
    monthSheets: monthRes.monthSheets,
    warnings: monthRes.warnings,
    cycle: {
      id: "sheet-" + targetSheetName,
      name: targetSheetName,
      sheetName: targetSheetName,
      monthSheets: monthRes.monthSheets,
      isPrimarySync: true,
      startDate: parsed.startDate,
      actions: parsed.actions,
      days: {},
      finalMeasure: parsed.finalMeasure,
      studyMinutesByDate: {}
    }
  };
}

/**
 * Hàm chạy tay 1 lần trong Apps Script Editor để tạo bù ngay 3 tab tháng (vd: Tháng 3, Tháng 4, Tháng 5)
 * cho tab "Đợt 2 · 12W" đang có sẵn mà không cần xóa tạo lại.
 */
function createMissingMonthTabsForDot2() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone() || "Asia/Ho_Chi_Minh";

  var tracker = ss.getSheetByName("Đợt 2 · 12W");
  if (!tracker) {
    var trackers = getTrackerSheets_(ss, tz);
    for (var i = 0; i < trackers.length; i++) {
      var n = trackers[i].getName().trim();
      if (n !== TRACKER_SHEET_NAME && /Đợt\s*2/i.test(n)) {
        tracker = trackers[i];
        break;
      }
    }
  }
  if (!tracker) {
    throw new Error("Không tìm thấy tab 'Đợt 2 · 12W' trên Google Sheet.");
  }

  var cycleSheetName = tracker.getName().trim();
  var startDateIso = formatDateISO_(tracker.getRange("B1").getValue(), tz) || "2027-03-08";
  var res = createMonthTabsForCycle_(ss, cycleSheetName, startDateIso, true);
  SpreadsheetApp.flush();

  Logger.log(
    "Đã tạo bù tab tháng cho '%s' (startDate=%s) -> monthSheets=%s | created=%s | reused=%s",
    cycleSheetName,
    startDateIso,
    JSON.stringify(res.monthSheets),
    JSON.stringify(res.createdSheets),
    JSON.stringify(res.reusedSheets)
  );
  return res;
}

function deleteCycle_(ss, payload) {
  var tz = ss.getSpreadsheetTimeZone() || "Asia/Ho_Chi_Minh";
  var targetDelName = String(payload.sheetName || "").trim();
  if (!targetDelName) {
    throw new Error("Thiếu tên tab đợt cần xóa (sheetName).");
  }
  if (isProtectedSheetName_(targetDelName)) {
    throw new Error("Không thể xóa tab được bảo vệ '" + targetDelName + "'.");
  }

  var allTrackers = getTrackerSheets_(ss, tz);
  if (allTrackers.length <= 1) {
    throw new Error("Không thể xóa khi chỉ còn duy nhất 1 đợt trên Google Sheet.");
  }

  var delSh = ss.getSheetByName(targetDelName);
  if (!delSh) {
    throw new Error("Không tìm thấy tab '" + targetDelName + "' trên Google Sheet.");
  }
  if (!isTrackerSheet_(delSh, tz)) {
    throw new Error("Tab '" + targetDelName + "' không phải tab đợt 12 tuần hợp lệ.");
  }

  var targetStartDate = formatDateISO_(delSh.getRange("B1").getValue(), tz);
  var registry = loadCycleMonthsMap_();
  var registeredForTarget = Array.isArray(registry[targetDelName]) ? registry[targetDelName] : [];
  var requestedMonths = Array.isArray(payload.monthSheets) ? payload.monthSheets : [];

  // Build ownership & month-range sets of ALL other cycles to prevent deleting shared tabs
  var ownedByOther = {};
  for (var key in registry) {
    if (key === targetDelName) continue;
    var list = registry[key] || [];
    for (var j = 0; j < list.length; j++) {
      var nm = String(list[j] || "").trim();
      if (nm) ownedByOther[nm.toLowerCase()] = key;
    }
  }

  var otherCycleYmOwners = {};
  for (var t = 0; t < allTrackers.length; t++) {
    var oSh = allTrackers[t];
    var oName = oSh.getName().trim();
    if (oName === targetDelName) continue;
    var oStart = formatDateISO_(oSh.getRange("B1").getValue(), tz);
    var oMonths = getThreeConsecutiveMonths_(oStart);
    for (var om = 0; om < oMonths.length; om++) {
      var oYmKey = oMonths[om].year + "-" + ("0" + oMonths[om].month).slice(-2);
      otherCycleYmOwners[oYmKey] = oName;
    }
  }

  // Collect candidate monthly sheets (registered + explicitly associated)
  var candidateNames = [];
  var candSeen = {};
  function addCandidate(name) {
    var clean = String(name || "").trim();
    if (!clean || candSeen[clean.toLowerCase()]) return;
    candSeen[clean.toLowerCase()] = true;
    candidateNames.push(clean);
  }
  for (var rIdx = 0; rIdx < registeredForTarget.length; rIdx++) addCandidate(registeredForTarget[rIdx]);
  var resolvedForTarget = resolveCycleMonthlySheets_(ss, targetDelName, targetStartDate, tz, registry);
  for (var resIdx = 0; resIdx < resolvedForTarget.length; resIdx++) addCandidate(resolvedForTarget[resIdx].getName());
  for (var reqIdx = 0; reqIdx < requestedMonths.length; reqIdx++) addCandidate(requestedMonths[reqIdx]);

  var regSet = {};
  for (var rs = 0; rs < registeredForTarget.length; rs++) {
    regSet[String(registeredForTarget[rs] || "").trim().toLowerCase()] = true;
  }
  var tagLower = extractShortCycleTag_(targetDelName).toLowerCase();

  var deletedSheets = [];
  var skippedSheets = [];
  var warnings = [];

  for (var c = 0; c < candidateNames.length; c++) {
    var mName = candidateNames[c];
    var mLower = mName.toLowerCase();
    var mSh = ss.getSheetByName(mName);
    if (!mSh) continue;

    if (isProtectedSheetName_(mName)) {
      skippedSheets.push(mName);
      warnings.push("Giữ lại tab được bảo vệ '" + mName + "'.");
      continue;
    }
    if (ownedByOther[mLower]) {
      skippedSheets.push(mName);
      warnings.push("Giữ lại tab '" + mName + "' vì đang thuộc đợt '" + ownedByOther[mLower] + "'.");
      continue;
    }

    var isRegisteredToThis = Boolean(regSet[mLower]);
    var hasThisCycleTag = mLower.indexOf("(" + tagLower + ")") !== -1;

    if (!isRegisteredToThis && !hasThisCycleTag) {
      skippedSheets.push(mName);
      warnings.push("Bỏ qua tab '" + mName + "' vì chưa xác định chắc chắn là tab riêng của đợt này.");
      continue;
    }

    if (!hasThisCycleTag) {
      var info = inspectSheetPrimaryYearMonth_(mSh, tz);
      if (info && otherCycleYmOwners[info.key]) {
        skippedSheets.push(mName);
        warnings.push("Giữ lại tab '" + mName + "' vì có thể dùng chung với đợt '" + otherCycleYmOwners[info.key] + "'.");
        continue;
      }
    }

    ss.deleteSheet(mSh);
    deletedSheets.push(mName);
  }

  // Delete the cycle tracker sheet itself
  ss.deleteSheet(delSh);
  deletedSheets.unshift(targetDelName);
  unregisterCycleMonths_(targetDelName);
  SpreadsheetApp.flush();

  return {
    sheetName: targetDelName,
    deletedSheets: deletedSheets,
    skippedSheets: skippedSheets,
    warnings: warnings
  };
}

function readAllState_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone() || "Asia/Ho_Chi_Minh";
  var tracker = ss.getSheetByName(TRACKER_SHEET_NAME);
  if (!tracker) throw new Error("Không tìm thấy sheet '" + TRACKER_SHEET_NAME + "'");

  var primaryData = readTrackerSheetData_(tracker, tz);
  var registry = loadCycleMonthsMap_();

  // Discover all cycle tracker tabs & isolate each cycle's own monthly tabs and days
  var trackerSheets = getTrackerSheets_(ss, tz);
  var cycles = [];
  var primaryDays = {};

  for (var t = 0; t < trackerSheets.length; t++) {
    var tSh = trackerSheets[t];
    var tName = tSh.getName().trim();
    var isDefault = tName === TRACKER_SHEET_NAME;
    var tData = isDefault ? primaryData : readTrackerSheetData_(tSh, tz);
    var cycleMonthShs = resolveCycleMonthlySheets_(ss, tName, tData.startDate, tz, registry);
    var cycleMonthNames = cycleMonthShs.map(function (sh) { return sh.getName().trim(); });
    var cycleDays = readDaysFromSheets_(cycleMonthShs, tz);

    if (isDefault) {
      primaryDays = cycleDays;
    }

    cycles.push({
      id: isDefault ? "cycle-1" : ("sheet-" + tName),
      name: isDefault ? "Đợt 1 · 12W" : tName,
      sheetName: tName,
      monthSheets: cycleMonthNames,
      isPrimarySync: true,
      startDate: tData.startDate,
      actions: tData.actions,
      days: cycleDays,
      finalMeasure: tData.finalMeasure
    });
  }

  return {
    spreadsheetName: ss.getName(),
    startDate: primaryData.startDate,
    actions: primaryData.actions,
    days: primaryDays,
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

  var targetCycleSheetName = String(payload.sheetName || "").trim() || TRACKER_SHEET_NAME;
  var tracker = ss.getSheetByName(targetCycleSheetName);
  var cycleStartDate = tracker ? formatDateISO_(tracker.getRange("B1").getValue(), tz) : "";
  var registry = loadCycleMonthsMap_();

  // Strictly resolve ONLY the monthly sheets belonging to this cycle
  var monthlySheets = resolveCycleMonthlySheets_(ss, targetCycleSheetName, cycleStartDate, tz, registry);

  // If client passed explicit monthSheets hints for this cycle, include only non-protected sheets not owned by another cycle
  if (monthlySheets.length === 0 && Array.isArray(payload.monthSheets) && payload.monthSheets.length > 0) {
    var isPrimary = targetCycleSheetName === TRACKER_SHEET_NAME;
    for (var h = 0; h < payload.monthSheets.length; h++) {
      var hName = String(payload.monthSheets[h] || "").trim();
      if (!hName) continue;
      if (!isPrimary && isPrimaryMonthSheetName_(hName)) continue;
      var hSh = ss.getSheetByName(hName);
      if (hSh) monthlySheets.push(hSh);
    }
  }

  var updatedCells = 0;

  for (var s = 0; s < monthlySheets.length; s++) {
    var sh = monthlySheets[s];
    var lastRow = Math.min(sh.getLastRow(), 75);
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
        monthSheets: created.monthSheets || [],
        warnings: created.warnings || [],
        cycle: created.cycle,
        serverTime: new Date().toISOString()
      });
    }

    if (action === "deleteCycle") {
      var delResult = deleteCycle_(ss, payload);
      return jsonResponse_({
        ok: true,
        action: action,
        sheetName: delResult.sheetName,
        deletedSheets: delResult.deletedSheets,
        skippedSheets: delResult.skippedSheets,
        warnings: delResult.warnings,
        serverTime: new Date().toISOString()
      });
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
