/**
 * Google Apps Script สำหรับระบบจัดการยอดคงเหลือกล้าไม้ แม่นาไทร
 * แผ่นงานเป้าหมาย: การดำเนินการ
 * คอลัมน์ (A-I): 1:วันที่, 2:รายการ, 3:ประเภท, 4:การดำเนินการ, 5:สถานที่, 6:จำนวน, 7:หน่วย, 8:หมายเหตุ, 9:ปี
 */

const SPREADSHEET_ID = '1lmDXN0g82xiGz8I330g22LflkowER_5SCQPkOOTe_Uo';
const TARGET_SHEET_NAME = 'การดำเนินการ';
const REF_SHEET_NAME = 'ref';

/**
 * เชื่อมต่อกับ Spreadsheet (รองรับทั้งแบบผูกกับชีตและแบบ Standalone)
 */
function getTargetSheet(sheetName) {
  let ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (e) {
    ss = null;
  }
  if (!ss) {
    ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  return ss.getSheetByName(sheetName || TARGET_SHEET_NAME);
}

/**
 * จัดรูปแบบข้อมูลให้อยู่ในโครงสร้าง 9 คอลัมน์มาตรฐานของแผ่นงาน "การดำเนินการ"
 */
function normalizeColumnValues(values) {
  return [
    values[0] !== undefined ? values[0] : '', // A: วันที่
    values[1] !== undefined ? values[1] : '', // B: รายการ (ชนิดไม้)
    values[2] !== undefined ? values[2] : '', // C: ประเภท
    values[3] !== undefined ? values[3] : '', // D: การดำเนินการ
    values[4] !== undefined ? values[4] : '', // E: สถานที่
    Number(values[5]) || 0,                   // F: จำนวน
    values[6] || 'ต้น',                       // G: หน่วย
    values[7] !== undefined ? values[7] : '', // H: หมายเหตุ
    values[8] !== undefined ? values[8] : ''  // I: ปี
  ];
}

/**
 * ทดสอบสถานะการทำงานของ Web App เมื่อเปิดผ่าน URL (GET)
 */
function doGet(e) {
  try {
    const sheet = getTargetSheet();
    if (!sheet) {
      return createJsonResponse({
        status: 'error',
        message: 'ไม่พบแผ่นงานชื่อ "' + TARGET_SHEET_NAME + '"'
      });
    }
    return createJsonResponse({
      status: 'ok',
      service: 'maenathai-seedling-api',
      sheet: TARGET_SHEET_NAME,
      lastRow: sheet.getLastRow()
    });
  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: err && err.message ? err.message : String(err)
    });
  }
}

/**
 * รับคำสั่ง เพิ่ม (create), แก้ไข (update) และ ลบ (delete) ข้อมูลจากหน้าเว็บ (POST)
 */
function doPost(e) {
  // ใช้ LockService ป้องกันข้อมูลชนกันกรณีมีผู้ใช้หลายคนบันทึกพร้อมกัน
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (lockErr) {
    return createJsonResponse({
      status: 'error',
      message: 'ระบบกำลังประมวลผลรายการอื่นอยู่ กรุณาลองกดบันทึกใหม่อีกครั้ง'
    });
  }

  try {
    let rawBody = '{}';
    if (e && e.postData && e.postData.contents) {
      rawBody = e.postData.contents;
    } else if (e && e.parameter && e.parameter.payload) {
      rawBody = e.parameter.payload;
    }

    const data = JSON.parse(rawBody);
    const operation = data.operation || 'create';

    // ---------------------------------------------------------
    // 0. จัดการรายชื่อชนิดกล้าไม้ในแผ่นงาน "ref" คอลัมน์ B
    // ---------------------------------------------------------
    if (operation === 'add_ref_species' || operation === 'delete_ref_species') {
      const refSheet = getTargetSheet(data.sheetName || REF_SHEET_NAME);
      if (!refSheet) {
        return createJsonResponse({
          status: 'error',
          message: 'ไม่พบแผ่นงานชื่อ "' + (data.sheetName || REF_SHEET_NAME) + '"'
        });
      }

      const speciesName = String(data.species || '').trim();
      if (!speciesName) {
        return createJsonResponse({
          status: 'error',
          message: 'กรุณาระบุชื่อชนิดกล้าไม้'
        });
      }

      const lastRefRow = refSheet.getLastRow();
      const colBValues = lastRefRow >= 1
        ? refSheet.getRange(1, 2, lastRefRow, 1).getValues()
        : [];

      if (operation === 'add_ref_species') {
        let lastNonEmptyRow = 0;
        for (let r = 0; r < colBValues.length; r++) {
          const val = String(colBValues[r][0] || '').trim();
          if (val !== '') {
            lastNonEmptyRow = r + 1;
            if (val === speciesName) {
              return createJsonResponse({
                status: 'success',
                operation: 'add_ref_species',
                message: 'มีชนิดกล้าไม้ "' + speciesName + '" อยู่ในแผ่นงาน ref แล้ว'
              });
            }
          }
        }

        const insertRow = lastNonEmptyRow + 1;
        refSheet.getRange(insertRow, 2).setValue(speciesName);
        SpreadsheetApp.flush();

        return createJsonResponse({
          status: 'success',
          operation: 'add_ref_species',
          rowIndex: insertRow,
          message: 'เพิ่ม "' + speciesName + '" ลงในแผ่นงาน ref คอลัมน์ B แถวที่ ' + insertRow + ' เรียบร้อยแล้ว'
        });
      }

      if (operation === 'delete_ref_species') {
        let deletedCount = 0;
        for (let r = colBValues.length - 1; r >= 0; r--) {
          const val = String(colBValues[r][0] || '').trim();
          if (val === speciesName) {
            refSheet.deleteRow(r + 1);
            deletedCount++;
          }
        }
        SpreadsheetApp.flush();

        return createJsonResponse({
          status: 'success',
          operation: 'delete_ref_species',
          deletedCount: deletedCount,
          message: deletedCount > 0
            ? 'ลบ "' + speciesName + '" ออกจากแผ่นงาน ref เรียบร้อยแล้ว'
            : 'ไม่พบรายการ "' + speciesName + '" ในแผ่นงาน ref'
        });
      }
    }

    const sheet = getTargetSheet(TARGET_SHEET_NAME);
    if (!sheet) {
      return createJsonResponse({
        status: 'error',
        message: 'ไม่พบแผ่นงานชื่อ "' + TARGET_SHEET_NAME + '"'
      });
    }

    // ---------------------------------------------------------
    // 1. กรณีแก้ไขรายการเดิมตามหมายเลขแถว (update)
    // ---------------------------------------------------------
    if (operation === 'update') {
      const rowIndex = Number(data.rowIndex);
      if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getMaxRows()) {
        return createJsonResponse({
          status: 'error',
          message: 'หมายเลขแถวสำหรับแก้ไขไม่ถูกต้อง (rowIndex: ' + rowIndex + ')'
        });
      }

      const rowValues = normalizeColumnValues([
        data.date || '',
        data.species || '',
        data.category || '',
        data.action || '',
        data.location || '',
        Number(data.qty) || 0,
        data.unit || 'ต้น',
        data.note || '',
        data.year || ''
      ]);

      sheet.getRange(rowIndex, 1, 1, 9).setValues([rowValues]);
      SpreadsheetApp.flush();

      return createJsonResponse({
        status: 'success',
        operation: 'update',
        rowIndex: rowIndex,
        message: 'แก้ไขข้อมูลแถวที่ ' + rowIndex + ' เรียบร้อยแล้ว'
      });
    }

    // ---------------------------------------------------------
    // 2. กรณีลบรายการเดิมตามหมายเลขแถว (delete)
    // ---------------------------------------------------------
    if (operation === 'delete') {
      const rowIndex = Number(data.rowIndex);
      if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getMaxRows()) {
        return createJsonResponse({
          status: 'error',
          message: 'หมายเลขแถวสำหรับลบไม่ถูกต้อง (rowIndex: ' + rowIndex + ')'
        });
      }

      sheet.deleteRow(rowIndex);
      SpreadsheetApp.flush();

      return createJsonResponse({
        status: 'success',
        operation: 'delete',
        rowIndex: rowIndex,
        message: 'ลบข้อมูลแถวที่ ' + rowIndex + ' เรียบร้อยแล้ว'
      });
    }

    // ---------------------------------------------------------
    // 3. กรณีเพิ่มรายการใหม่ (create)
    // ---------------------------------------------------------
    const lastRow = sheet.getLastRow();
    let lastDataRow = 1;
    if (lastRow >= 2) {
      // ตรวจสอบจากคอลัมน์ B (รายการชนิดไม้) เพื่อหาแถวข้อมูลจริงล่าสุด
      const colBValues = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
      for (let r = colBValues.length - 1; r >= 0; r--) {
        if (String(colBValues[r][0] || '').trim() !== '') {
          lastDataRow = r + 2;
          break;
        }
      }
    }

    const nextRow = lastDataRow + 1;
    const rowsToInsert = [];

    if (Array.isArray(data.items) && data.items.length > 0) {
      for (let i = 0; i < data.items.length; i++) {
        const item = data.items[i];
        if (!item || !String(item.species || '').trim()) continue;

        rowsToInsert.push(normalizeColumnValues([
          data.date || '',
          String(item.species).trim(),
          item.category || data.category || '',
          data.action || '',
          data.location || '',
          Number(item.qty) || 0,
          item.unit || data.unit || 'ต้น',
          data.note || '',
          data.year || ''
        ]));
      }
    } else if (String(data.species || '').trim() !== '') {
      rowsToInsert.push(normalizeColumnValues([
        data.date || '',
        String(data.species).trim(),
        data.category || '',
        data.action || '',
        data.location || '',
        Number(data.qty) || 0,
        data.unit || 'ต้น',
        data.note || '',
        data.year || ''
      ]));
    }

    if (rowsToInsert.length === 0) {
      return createJsonResponse({
        status: 'error',
        message: 'ไม่พบรายการชนิดไม้ที่ถูกต้องสำหรับบันทึก'
      });
    }

    sheet.getRange(nextRow, 1, rowsToInsert.length, 9).setValues(rowsToInsert);
    SpreadsheetApp.flush();

    return createJsonResponse({
      status: 'success',
      operation: 'create',
      startRow: nextRow,
      insertedCount: rowsToInsert.length,
      message: 'บันทึกรายการใหม่จำนวน ' + rowsToInsert.length + ' แถวเรียบร้อยแล้ว'
    });
  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: err && err.message ? err.message : String(err)
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * สร้าง Response รูปแบบ JSON
 */
function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}