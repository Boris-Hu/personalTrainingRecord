const WORKOUT_SHEET_ALIASES = ["重訓明細", "重訓紀錄", "重訓"];
const WEIGHT_SHEET_ALIASES = ["體重紀錄", "體重明細", "體重"];
const LEGACY_COMBINED_SHEET = "體重與有氧";

const WORKOUT_HEADERS = ["日期時間", "課表", "動作", "重量(kg)", "次數", "組數", "單項總量(kg)", "備註"];
const WEIGHT_HEADERS = ["日期", "體重(kg)", "備註"];

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function findOrCreateSheet(ss, aliases, headers) {
  for (let i = 0; i < aliases.length; i++) {
    const existing = ss.getSheetByName(aliases[i]);
    if (existing) {
      if (existing.getLastRow() === 0) {
        existing.appendRow(headers);
        existing.setFrozenRows(1);
      }
      return existing;
    }
  }
  const sheet = ss.insertSheet(aliases[0]);
  sheet.appendRow(headers);
  sheet.setFrozenRows(1);
  return sheet;
}

function formatCellDate(val, includeTime) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    const tz = Session.getScriptTimeZone() || "Asia/Taipei";
    return Utilities.formatDate(val, tz, includeTime ? "yyyy-MM-dd HH:mm" : "yyyy-MM-dd");
  }
  return val === null || val === undefined ? "" : String(val);
}

function normalizeDateOnly(val) {
  const str = formatCellDate(val, false).trim();
  const m = str.match(/^(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
  if (!m) return str.slice(0, 10);
  const mm = String(m[2]).padStart(2, "0");
  const dd = String(m[3]).padStart(2, "0");
  return `${m[1]}-${mm}-${dd}`;
}

// 若舊資料仍在「體重與有氧」分頁且「體重紀錄」還是空的，自動匯入體重資料一次
function migrateLegacyWeightIfNeeded(ss, weightSheet) {
  if (weightSheet.getLastRow() > 1) return;
  const legacySheet = ss.getSheetByName(LEGACY_COMBINED_SHEET);
  if (!legacySheet || legacySheet.getLastRow() <= 1) return;

  const values = legacySheet.getDataRange().getValues().slice(1);
  const weightRows = [];

  values.forEach(row => {
    if (!row.some(cell => cell !== "" && cell !== null)) return;
    const typeStr = String(row[1] ?? "").trim();
    if (typeStr.indexOf("體重") === -1) return;

    const dateStr = formatCellDate(row[0], false);
    const valStr = row[2] ?? "";
    const detailStr = String(row[3] ?? "").trim();
    const noteStr = String(row[4] ?? "").trim();
    const mergedNote = [typeStr !== "晨間空腹體重" ? typeStr : "", detailStr, noteStr]
      .filter(Boolean)
      .join(" / ");
    weightRows.push([dateStr, valStr, mergedNote]);
  });

  if (weightRows.length > 0) {
    weightSheet.getRange(2, 1, weightRows.length, WEIGHT_HEADERS.length).setValues(weightRows);
  }
}

function buildWorkoutRow(item) {
  const w = parseFloat(item.weight);
  const r = parseFloat(item.reps);
  const s = parseFloat(item.sets);
  const totalVolume = (!isNaN(w) && !isNaN(r) && !isNaN(s)) ? Math.round(w * r * s * 100) / 100 : "-";

  return {
    totalVolume,
    row: [
      item.date || formatCellDate(new Date(), true),
      item.split || "",
      item.exercise || "",
      item.weight ?? "",
      item.reps ?? "",
      item.sets ?? "",
      totalVolume,
      item.note || ""
    ]
  };
}

function readWorkouts(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  return values.slice(1)
    .filter(row => row.some(cell => cell !== "" && cell !== null))
    .map(row => ({
      date: formatCellDate(row[0], true),
      split: String(row[1] ?? ""),
      exercise: String(row[2] ?? ""),
      weight: String(row[3] ?? ""),
      reps: String(row[4] ?? ""),
      sets: String(row[5] ?? ""),
      totalVolume: row[6] ?? "-",
      note: String(row[7] ?? "")
    }))
    .reverse();
}

function readWeights(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  const header1 = String(values[0][1] ?? "");
  const isLegacy5Col = header1.indexOf("類型") !== -1 || header1.indexOf("項目") !== -1;

  return values.slice(1)
    .filter(row => row.some(cell => cell !== "" && cell !== null))
    .map(row => {
      const col1Num = parseFloat(row[1]);
      const col2Num = parseFloat(row[2]);
      const useCol2 = isLegacy5Col || (isNaN(col1Num) && !isNaN(col2Num));

      if (useCol2) {
        const mergedNote = [String(row[3] ?? "").trim(), String(row[4] ?? "").trim()]
          .filter(Boolean)
          .join(" / ");
        return {
          date: formatCellDate(row[0], false),
          weight: String(row[2] ?? ""),
          note: mergedNote
        };
      }

      return {
        date: formatCellDate(row[0], false),
        weight: String(row[1] ?? ""),
        note: String(row[2] ?? "")
      };
    })
    .reverse();
}

// 讀取所有重訓與體重紀錄
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const workoutSheet = findOrCreateSheet(ss, WORKOUT_SHEET_ALIASES, WORKOUT_HEADERS);
    const weightSheet = findOrCreateSheet(ss, WEIGHT_SHEET_ALIASES, WEIGHT_HEADERS);

    migrateLegacyWeightIfNeeded(ss, weightSheet);

    return jsonResponse({
      status: "success",
      serverTime: formatCellDate(new Date(), true),
      sheets: {
        workout: workoutSheet.getName(),
        weight: weightSheet.getName()
      },
      workouts: readWorkouts(workoutSheet),
      weights: readWeights(weightSheet)
    });
  } catch (err) {
    return jsonResponse({
      status: "error",
      message: err.message
    });
  }
}

// 寫入新紀錄（支援單筆重訓、批次重訓、體重）
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ status: "error", message: "未收到請求資料。" });
    }

    const payload = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (payload.target === "workout") {
      const sheet = findOrCreateSheet(ss, WORKOUT_SHEET_ALIASES, WORKOUT_HEADERS);
      const { row, totalVolume } = buildWorkoutRow(payload);
      sheet.appendRow(row);
      return jsonResponse({ status: "success", target: "workout", totalVolume });
    }

    if (payload.target === "workout_batch") {
      const records = Array.isArray(payload.records) ? payload.records : [];
      if (records.length === 0) {
        return jsonResponse({ status: "error", message: "批次寫入的紀錄為空。" });
      }

      const sheet = findOrCreateSheet(ss, WORKOUT_SHEET_ALIASES, WORKOUT_HEADERS);
      const rows = records.map(item => buildWorkoutRow(item).row);
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rows.length, WORKOUT_HEADERS.length).setValues(rows);

      return jsonResponse({ status: "success", target: "workout_batch", count: rows.length });
    }

    // 覆蓋指定日期的重訓紀錄（先刪除該日既有列，再寫入最新資料）
    if (payload.target === "workout_replace_date") {
      const targetDate = normalizeDateOnly(payload.date || "");
      const records = Array.isArray(payload.records) ? payload.records : [];
      if (!targetDate) {
        return jsonResponse({ status: "error", message: "缺少要覆蓋的日期。" });
      }

      const sheet = findOrCreateSheet(ss, WORKOUT_SHEET_ALIASES, WORKOUT_HEADERS);
      const lastRow = sheet.getLastRow();
      let deleted = 0;

      if (lastRow > 1) {
        const dateValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        // 由下往上刪除，避免列號位移
        for (let i = dateValues.length - 1; i >= 0; i--) {
          if (normalizeDateOnly(dateValues[i][0]) === targetDate) {
            sheet.deleteRow(i + 2);
            deleted++;
          }
        }
      }

      if (records.length > 0) {
        const rows = records.map(item => buildWorkoutRow(item).row);
        const startRow = sheet.getLastRow() + 1;
        sheet.getRange(startRow, 1, rows.length, WORKOUT_HEADERS.length).setValues(rows);
      }

      return jsonResponse({
        status: "success",
        target: "workout_replace_date",
        date: targetDate,
        deleted,
        inserted: records.length
      });
    }

    if (payload.target === "weight") {
      const sheet = findOrCreateSheet(ss, WEIGHT_SHEET_ALIASES, WEIGHT_HEADERS);
      sheet.appendRow([
        payload.date || formatCellDate(new Date(), false),
        payload.weight ?? "",
        payload.note || ""
      ]);
      return jsonResponse({ status: "success", target: "weight" });
    }

    return jsonResponse({ status: "error", message: "不支援的 target 類型。" });
  } catch (err) {
    return jsonResponse({
      status: "error",
      message: err.message
    });
  }
}
