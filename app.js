const WORKOUT_SHEET = "重訓明細";
const CARDIO_SHEET = "體重與有氧";

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 讀取所有重訓與體重／有氧紀錄（供前端載入與電腦端檢視）
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const workoutSheet = ss.getSheetByName(WORKOUT_SHEET);
    const cardioSheet = ss.getSheetByName(CARDIO_SHEET);

    if (!workoutSheet || !cardioSheet) {
      return jsonResponse({
        status: "error",
        message: "找不到工作表，請確認分頁名稱為「重訓明細」與「體重與有氧」。"
      });
    }

    return jsonResponse({
      status: "success",
      workouts: readRowsAsObjects(workoutSheet),
      cardio: readRowsAsObjects(cardioSheet)
    });
  } catch (err) {
    return jsonResponse({
      status: "error",
      message: err.message
    });
  }
}

// 寫入新紀錄（供前端手機送出時呼叫）
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ status: "error", message: "未收到請求資料。" });
    }

    const payload = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (payload.target === "workout") {
      const sheet = ss.getSheetByName(WORKOUT_SHEET);
      if (!sheet) {
        return jsonResponse({ status: "error", message: "找不到「重訓明細」分頁。" });
      }

      const w = parseFloat(payload.weight);
      const r = parseFloat(payload.reps);
      const s = parseFloat(payload.sets);
      const totalVolume = (!isNaN(w) && !isNaN(r) && !isNaN(s)) ? w * r * s : "-";

      sheet.appendRow([
        payload.date || "",
        payload.split || "",
        payload.exercise || "",
        payload.weight ?? "",
        payload.reps ?? "",
        payload.sets ?? "",
        totalVolume,
        payload.note || ""
      ]);

      return jsonResponse({ status: "success", target: "workout", totalVolume });
    }

    if (payload.target === "cardio") {
      const sheet = ss.getSheetByName(CARDIO_SHEET);
      if (!sheet) {
        return jsonResponse({ status: "error", message: "找不到「體重與有氧」分頁。" });
      }

      sheet.appendRow([
        payload.date || "",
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

function readRowsAsObjects(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];

  const headers = values[0];
  return values.slice(1)
    .filter(row => row.some(cell => cell !== "" && cell !== null))
    .map(row => {
      const record = {};
      headers.forEach((header, idx) => {
        record[header] = row[idx];
      });
      return record;
    })
    .reverse();
}