// ============================================================
// Google Apps Script - วางในไฟล์ Code.gs
// โดยครูสุรพล วงษ์ธัญการ
// ============================================================

const SHEET_NAME = "คณิตคิดเร็ว";

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);

    // สร้าง sheet และ header ถ้ายังไม่มี
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.getRange(1, 1, 1, 11).setValues([[
        "วันที่-เวลา", "ชื่อนักเรียน", "ชั้น", "เลขที่",
        "ประเภท", "ระดับ", "คะแนน(%)", "ถูก", "ทั้งหมด", "เวลา(วินาที)", "สถานะ"
      ]]);
      // จัดรูปแบบ header
      const headerRange = sheet.getRange(1, 1, 1, 11);
      headerRange.setBackground("#0f3460");
      headerRange.setFontColor("#ffffff");
      headerRange.setFontWeight("bold");
      sheet.setFrozenRows(1);
    }

    const opNames = { add:"บวก", sub:"ลบ", mul:"คูณ", div:"หาร", mix:"ผสม" };
    const d = new Date(data.date);
    const thaiDate = Utilities.formatDate(d, "Asia/Bangkok", "dd/MM/yyyy HH:mm:ss");

    const levelNames = { easy:"ง่าย", medium:"ปานกลาง", hard:"ยาก" };
    const row = [
      thaiDate,
      data.student?.name || "",
      data.student?.class || "",
      data.student?.no || "",
      opNames[data.mode] || data.mode,
      levelNames[data.level] || data.level || "ปานกลาง",
      data.pct,
      data.score,
      data.total,
      data.timeSec || 0,
      data.pct >= 70 ? "ผ่าน" : "ไม่ผ่าน"
    ];

    sheet.appendRow(row);

    // สีแถวตามผล
    const lastRow = sheet.getLastRow();
    const statusCell = sheet.getRange(lastRow, 11);
    if (data.pct >= 80) {
      statusCell.setBackground("#d4edda").setFontColor("#155724");
    } else if (data.pct >= 70) {
      statusCell.setBackground("#d1ecf1").setFontColor("#0c5460");
    } else {
      statusCell.setBackground("#f8d7da").setFontColor("#721c24");
    }

    // ปรับความกว้างคอลัมน์อัตโนมัติ
    sheet.autoResizeColumns(1, 11);

    return ContentService.createTextOutput(
      JSON.stringify({ status: "ok", row: lastRow })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: "error", message: err.toString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet || sheet.getLastRow() <= 1) {
      return ContentService.createTextOutput(
        JSON.stringify({ status: "ok", records: [] })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const records = data.slice(1).map(row => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = row[i]);
      return obj;
    });

    return ContentService.createTextOutput(
      JSON.stringify({ status: "ok", records })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: "error", message: err.toString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}
