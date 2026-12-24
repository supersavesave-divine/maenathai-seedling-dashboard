/**
 * Google Apps Script สำหรับระบบจัดการยอดคงเหลือกล้าไม้ แม่นาไทร
 * แผ่นงานเป้าหมาย: การดำเนินการ
 * คอลัมน์ (A-K):
 *  1:วันที่, 2:รายการ, 3:ประเภท, 4:การดำเนินการ, 5:สถานที่, 6:จำนวน, 7:หน่วย, 8:หมายเหตุ, 9:ปี,
 *  10:ผู้บันทึก (LINE displayName), 11:LINE User ID
 */

const SPREADSHEET_ID = '1lmDXN0g82xiGz8I330g22LflkowER_5SCQPkOOTe_Uo';
const TARGET_SHEET_NAME = 'การดำเนินการ';
const REF_SHEET_NAME = 'ref';
const ALLOWED_SHEET_NAME = 'users'; // ทางเลือก: หากมีชีต users คอลัมน์ A = lineUserId เพื่อจำกัดสิทธิ์
const LINE_CHANNEL_ID = '2013415526';

// ใส่ LINE Login Channel Secret จากหน้า Basic settings ใน LINE Developers Console
// หรือเก็บไว้ใน Project Settings -> Script Properties ชื่อ LINE_CHANNEL_SECRET (แนะนำ)
const LINE_CHANNEL_SECRET_FALLBACK = '';

function getLineChannelSecret() {
  try {
    const prop = PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_SECRET');
    if (prop && prop.trim()) return prop.trim();
  } catch (e) {}
  return LINE_CHANNEL_SECRET_FALLBACK;
}

/**
 * แลก authorization code จาก LINE Login v2.1 เป็น id_token และข้อมูลผู้ใช้
 */
function exchangeLineCodeForToken(code, redirectUri, clientId) {
  const secret = getLineChannelSecret();
  if (!secret) {
    return {
      status: 'error',
      message: 'ยังไม่ได้ตั้งค่า LINE_CHANNEL_SECRET ใน Script Properties ของ Apps Script'
    };
  }
  try {
    const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/token', {
      method: 'post',
      payload: {
        grant_type: 'authorization_code',
        code: String(code),
        redirect_uri: String(redirectUri),
        client_id: String(clientId || LINE_CHANNEL_ID),
        client_secret: secret
      },
      muteHttpExceptions: true
    });
    const statusCode = res.getResponseCode();
    const json = JSON.parse(res.getContentText() || '{}');
    if (statusCode !== 200 || !json.id_token) {
      return {
        status: 'error',
        message: json.error_description || json.error || 'แลก LINE Token ไม่สำเร็จ'
      };
    }
    const verified = verifyLineIdToken(json.id_token, clientId || LINE_CHANNEL_ID);
    if (!verified.valid) {
      return { status: 'error', message: verified.error };
    }
    return {
      status: 'success',
      idToken: json.id_token,
      userId: verified.userId,
      displayName: verified.name || 'เจ้าหน้าที่ LINE',
      pictureUrl: json.picture || '',
      exp: Math.floor(Date.now() / 1000) + (Number(json.expires_in) || 3600)
    };
  } catch (err) {
    return {
      status: 'error',
      message: 'เกิดข้อผิดพลาดขณะแลก LINE Token: ' + (err && err.message ? err.message : String(err))
    };
  }
}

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
 * ตรวจสอบสิทธิ์ผู้ใช้งานผ่าน LINE ID Token (OpenID Connect verify endpoint)
 * คืนค่า { valid: true, userId, name } หรือ { valid: false, error }
 */
function verifyLineIdToken(idToken, expectedClientId) {
  if (!idToken) {
    return { valid: false, error: 'ไม่พบ LINE ID Token กรุณาเข้าสู่ระบบด้วย LINE ก่อนทำรายการ' };
  }
  try {
    const payload = { id_token: String(idToken) };
    if (expectedClientId) {
      payload.client_id = String(expectedClientId);
    }
    const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
      method: 'post',
      payload: payload,
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const json = JSON.parse(res.getContentText() || '{}');
    if (code !== 200 || !json.sub) {
      return { valid: false, error: json.error_description || 'การยืนยันตัวตน LINE Login ไม่สำเร็จหรือ Token หมดอายุ' };
    }
    return {
      valid: true,
      userId: String(json.sub),
      name: String(json.name || '')
    };
  } catch (err) {
    return { valid: false, error: 'ไม่สามารถตรวจสอบ LINE Token ได้: ' + (err && err.message ? err.message : String(err)) };
  }
}

/**
 * ตรวจสอบว่า userId อยู่ในรายชื่อเจ้าหน้าที่ที่อนุญาตหรือไม่ (ถ้ามีชีต users)
 */
function isUserAllowed(userId) {
  const ss = getTargetSheet(ALLOWED_SHEET_NAME);
  if (!ss) return true; // ถ้ายังไม่ได้สร้างชีต users ให้ผ่านได้
  const lastRow = ss.getLastRow();
  if (lastRow < 2) return true;
  const values = ss.getRange(2, 1, lastRow - 1, 1).getValues();
  const allowedIds = values.map(r => String(r[0] || '').trim()).filter(Boolean);
  if (allowedIds.length === 0) return true;
  return allowedIds.indexOf(String(userId).trim()) !== -1;
}

/**
 * จัดรูปแบบข้อมูลให้อยู่ในโครงสร้าง 11 คอลัมน์มาตรฐานของแผ่นงาน "การดำเนินการ"
 */
function normalizeColumnValues(values, actorInfo) {
  const actorName = (actorInfo && actorInfo.displayName) ? String(actorInfo.displayName).trim() : '';
  const actorUserId = (actorInfo && actorInfo.userId) ? String(actorInfo.userId).trim() : '';
  return [
    values[0] !== undefined ? values[0] : '', // A: วันที่
    values[1] !== undefined ? values[1] : '', // B: รายการ (ชนิดไม้)
    values[2] !== undefined ? values[2] : '', // C: ประเภท
    values[3] !== undefined ? values[3] : '', // D: การดำเนินการ
    values[4] !== undefined ? values[4] : '', // E: สถานที่
    Number(values[5]) || 0,                   // F: จำนวน
    values[6] || 'ต้น',                       // G: หน่วย
    values[7] !== undefined ? values[7] : '', // H: หมายเหตุ
    values[8] !== undefined ? values[8] : '', // I: ปี
    actorName,                                // J: ผู้บันทึก (LINE displayName)
    actorUserId                               // K: LINE User ID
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
 * รับคำสั่ง เพิ่ม (create), แก้ไข (update), ลบ (delete) และจัดการ ref (POST)
 */
function doPost(e) {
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
    // แลก LINE Authorization Code เป็น id_token (ไม่ต้องล็อกอินล่วงหน้า)
    // ---------------------------------------------------------
    if (operation === 'line_token_exchange') {
      const result = exchangeLineCodeForToken(
        data.code,
        data.redirectUri,
        data.clientId || LINE_CHANNEL_ID
      );
      return createJsonResponse(result);
    }

    // ---------------------------------------------------------
    // ตรวจสอบตัวตนผู้บันทึกผ่าน LINE Login (ถ้าส่ง lineIdToken มาให้ verify กับ LINE)
    // ---------------------------------------------------------
    let actorInfo = {
      displayName: String(data.actorName || '').trim(),
      userId: String(data.actorUserId || '').trim()
    };

    if (data.lineIdToken) {
      const verified = verifyLineIdToken(data.lineIdToken, data.lineChannelId || '');
      if (!verified.valid) {
        return createJsonResponse({
          status: 'error',
          message: verified.error
        });
      }
      actorInfo.userId = verified.userId;
      if (verified.name) {
        actorInfo.displayName = verified.name;
      }
      if (!isUserAllowed(verified.userId)) {
        return createJsonResponse({
          status: 'error',
          message: 'บัญชี LINE นี้ยังไม่ได้รับสิทธิ์บันทึกข้อมูลในระบบ'
        });
      }
    } else if (!actorInfo.displayName && !actorInfo.userId) {
      return createJsonResponse({
        status: 'error',
        message: 'กรุณาเข้าสู่ระบบด้วย LINE ก่อนทำรายการบันทึก/แก้ไข/ลบ'
      });
    }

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
        if (actorInfo.displayName) {
          refSheet.getRange(insertRow, 3).setValue(actorInfo.displayName);
        }
        SpreadsheetApp.flush();

        return createJsonResponse({
          status: 'success',
          operation: 'add_ref_species',
          rowIndex: insertRow,
          actorName: actorInfo.displayName,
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
          actorName: actorInfo.displayName,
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
      ], actorInfo);

      sheet.getRange(rowIndex, 1, 1, 11).setValues([rowValues]);
      SpreadsheetApp.flush();

      return createJsonResponse({
        status: 'success',
        operation: 'update',
        rowIndex: rowIndex,
        actorName: actorInfo.displayName,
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
        actorName: actorInfo.displayName,
        message: 'ลบข้อมูลแถวที่ ' + rowIndex + ' เรียบร้อยแล้ว'
      });
    }

    // ---------------------------------------------------------
    // 3. กรณีเพิ่มรายการใหม่ (create)
    // ---------------------------------------------------------
    const lastRow = sheet.getLastRow();
    let lastDataRow = 1;
    if (lastRow >= 2) {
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
        ], actorInfo));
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
      ], actorInfo));
    }

    if (rowsToInsert.length === 0) {
      return createJsonResponse({
        status: 'error',
        message: 'ไม่พบรายการชนิดไม้ที่ถูกต้องสำหรับบันทึก'
      });
    }

    sheet.getRange(nextRow, 1, rowsToInsert.length, 11).setValues(rowsToInsert);
    SpreadsheetApp.flush();

    return createJsonResponse({
      status: 'success',
      operation: 'create',
      startRow: nextRow,
      insertedCount: rowsToInsert.length,
      actorName: actorInfo.displayName,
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
