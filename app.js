const WORKOUT_SHEET = "重訓明細";
const WEIGHT_SHEET = "體重紀錄";
const CARDIO_SHEET = "有氧紀錄";

const WORKOUT_HEADERS = ["日期時間", "課表", "動作", "重量(kg)", "次數", "組數", "單項總量(kg)", "備註"];
const WEIGHT_HEADERS = ["日期", "體重(kg)", "備註"];
const CARDIO_HEADERS = ["日期", "類型", "距離／數值", "時間／強度", "備註"];

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function formatCellDate(val, includeTime) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    const tz = Session.getScriptTimeZone() || "Asia/Taipei";
    return Utilities.formatDate(val, tz, includeTime ? "yyyy-MM-dd HH:mm" : "yyyy-MM-dd");
  }
  return val === null || val === undefined ? "" : String(val);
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

  return values.slice(1)
    .filter(row => row.some(cell => cell !== "" && cell !== null))
    .map(row => ({
      date: formatCellDate(row[0], false),
      weight: String(row[1] ?? ""),
      note: String(row[2] ?? "")
    }))
    .reverse();
}

function readCardio(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  return values.slice(1)
    .filter(row => row.some(cell => cell !== "" && cell !== null))
    .map(row => ({
      date: formatCellDate(row[0], false),
      type: String(row[1] ?? ""),
      value: String(row[2] ?? ""),
      detail: String(row[3] ?? ""),
      note: String(row[4] ?? "")
    }))
    .reverse();
}

// 讀取所有重訓、體重、有氧紀錄
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const workoutSheet = getOrCreateSheet(ss, WORKOUT_SHEET, WORKOUT_HEADERS);
    const weightSheet = getOrCreateSheet(ss, WEIGHT_SHEET, WEIGHT_HEADERS);
    const cardioSheet = getOrCreateSheet(ss, CARDIO_SHEET, CARDIO_HEADERS);

    return jsonResponse({
      status: "success",
      serverTime: formatCellDate(new Date(), true),
      workouts: readWorkouts(workoutSheet),
      weights: readWeights(weightSheet),
      cardio: readCardio(cardioSheet)
    });
  } catch (err) {
    return jsonResponse({
      status: "error",
      message: err.message
    });
  }
}

// 寫入新紀錄（支援單筆重訓、批次重訓、體重、有氧）
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ status: "error", message: "未收到請求資料。" });
    }

    const payload = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (payload.target === "workout") {
      const sheet = getOrCreateSheet(ss, WORKOUT_SHEET, WORKOUT_HEADERS);
      const { row, totalVolume } = buildWorkoutRow(payload);
      sheet.appendRow(row);
      return jsonResponse({ status: "success", target: "workout", totalVolume });
    }

    if (payload.target === "workout_batch") {
      const records = Array.isArray(payload.records) ? payload.records : [];
      if (records.length === 0) {
        return jsonResponse({ status: "error", message: "批次寫入的紀錄為空。" });
      }

      const sheet = getOrCreateSheet(ss, WORKOUT_SHEET, WORKOUT_HEADERS);
      const rows = records.map(item => buildWorkoutRow(item).row);
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rows.length, WORKOUT_HEADERS.length).setValues(rows);

      return jsonResponse({ status: "success", target: "workout_batch", count: rows.length });
    }

    if (payload.target === "weight") {
      const sheet = getOrCreateSheet(ss, WEIGHT_SHEET, WEIGHT_HEADERS);
      sheet.appendRow([
        payload.date || formatCellDate(new Date(), false),
        payload.weight ?? "",
        payload.note || ""
      ]);
      return jsonResponse({ status: "success", target: "weight" });
    }

    if (payload.target === "cardio") {
      const sheet = getOrCreateSheet(ss, CARDIO_SHEET, CARDIO_HEADERS);
      sheet.appendRow([
        payload.date || formatCellDate(new Date(), false),
        payload.type || "",
        payload.value ?? "",
        payload.detail || "",
        payload.note || ""
      ]);
      return jsonResponse({ status: "success", target: "cardio" });
    }

    return jsonResponse({ status: "error", message: "不支援的 target 類型。" });
  } catch (err) {
    return jsonResponse({
      status: "error",
      message: err.message
    });
  }
}
