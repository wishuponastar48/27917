/**
 * ============================================================================
 * ระบบหลังบ้าน (Backend) สำหรับเว็บแอปพลิเคชันแจ้งของหายในโรงเรียน
 * School Lost & Found - Google Apps Script (Code.gs)
 * ============================================================================
 * วิธีติดตั้งและใช้งาน:
 * 1. นำโค้ดทั้งหมดนี้ไปวางในไฟล์ Code.gs ในโปรเจกต์ Google Apps Script ของคุณ
 * 2. กดเลือกฟังก์ชัน "setupDatabase" ด้านบน แล้วกด "Run (เรียกใช้)" 1 ครั้งเพื่ออนุญาตสิทธิ์ (Authorize)
 * 3. กด "Deploy (การทำให้ใช้งานได้)" > "Manage deployments (จัดการการทำให้ใช้งานได้)"
 * 4. กดรูปดินสอแก้ไข Deployment เดิม (AKfycby...5MZg) > เลือก Version เป็น "New version"
 * 5. ตรวจสอบให้แน่ใจว่า:
 *    - Execute as: Me (ตัวฉัน)
 *    - Who has access: Anyone (ทุกคน)
 * 6. กด Deploy เพื่อบันทึกการอัปเดต
 * ============================================================================
 */

// การตั้งค่าฐานข้อมูลหลักตามรหัสที่กำหนด
const CONFIG = {
  SHEET_ID: '1SWD9lPyX1kev1no7PGAYBJfpXMiKuSjOcxqKilm5usQ',
  FOLDER_ID: '1mAEShfPGeglHXg1vTskI780LQNR58eUZ',
  SHEET_NAME: 'LostAndFound',
  TIMEZONE: 'Asia/Bangkok',
  HEADERS: [
    'id',
    'type',
    'title',
    'category',
    'location',
    'date',
    'description',
    'reporterName',
    'reporterClass',
    'contact',
    'imageUrl',
    'status',
    'returnNote',
    'createdAt'
  ]
};

/**
 * ฟังก์ชันสำหรับทดสอบและตั้งค่าเริ่มต้น (รัน 1 ครั้งในหน้า Editor เพื่อขอสิทธิ์เข้าถึง Sheet และ Drive)
 */
function setupDatabase() {
  const sheet = getOrCreateSheet(CONFIG.SHEET_ID);
  const folder = DriveApp.getFolderById(CONFIG.FOLDER_ID);
  Logger.log('เชื่อมต่อสำเร็จ!');
  Logger.log('ชื่อชีต: ' + sheet.getName() + ' (จำนวนแถวปัจจุบัน: ' + sheet.getLastRow() + ')');
  Logger.log('ชื่อโฟลเดอร์เก็บรูปภาพ: ' + folder.getName());
}

/**
 * ดึงชีตฐานข้อมูล หากยังไม่มีหัวตารางจะสร้างให้อัตโนมัติและจัดรูปแบบให้อ่านง่าย
 * @param {string} customSheetId - รหัส Google Sheet (ไม่บังคับ)
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrCreateSheet(customSheetId) {
  const sheetId = customSheetId || CONFIG.SHEET_ID;
  const ss = SpreadsheetApp.openById(sheetId);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  // หากไม่พบชีตชื่อ LostAndFound ให้สร้างใหม่ หรือใช้ชีตแรกหากชีตแรกยังว่างอยู่
  if (!sheet) {
    const firstSheet = ss.getSheets()[0];
    if (firstSheet.getLastRow() === 0) {
      sheet = firstSheet;
      sheet.setName(CONFIG.SHEET_NAME);
    } else {
      sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    }
  }

  // สร้างหัวตารางในแถวที่ 1 หากชีตยังว่างเปล่า
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(CONFIG.HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, CONFIG.HEADERS.length);
    headerRange
      .setFontWeight('bold')
      .setBackground('#4f46e5')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/**
 * จัดการคำขอแบบ GET (ดึงรายการของหายและพบของหายทั้งหมดส่งกลับเป็น JSON)
 * @param {Object} e - Event object จาก Web App
 */
function doGet(e) {
  try {
    const sheet = getOrCreateSheet(CONFIG.SHEET_ID);
    const values = sheet.getDataRange().getValues();

    // กรณีมีแค่หัวตารางหรือยังไม่มีข้อมูล
    if (values.length <= 1) {
      return createJsonResponse({
        status: 'success',
        count: 0,
        data: []
      });
    }

    const headers = values[0].map(function (h) {
      return String(h).trim();
    });

    const items = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      // ข้ามแถวที่ว่างเปล่า (ไม่มีทั้ง id และ title)
      if (!row[0] && !row[2]) continue;

      const item = {};
      for (let col = 0; col < headers.length; col++) {
        const key = headers[col];
        let val = row[col];

        // แปลงข้อมูลชนิด Date จาก Google Sheets ให้เป็นรูปแบบสตริงที่หน้าเว็บใช้งานได้ถูกต้อง
        if (val instanceof Date) {
          if (key === 'date') {
            val = Utilities.formatDate(val, CONFIG.TIMEZONE, 'yyyy-MM-dd');
          } else {
            val = val.toISOString();
          }
        } else if (val === null || val === undefined) {
          val = '';
        }

        item[key] = val;
      }
      items.push(item);
    }

    return createJsonResponse({
      status: 'success',
      count: items.length,
      data: items
    });
  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: 'ไม่สามารถดึงข้อมูลได้: ' + err.toString()
    });
  }
}

/**
 * จัดการคำขอแบบ POST (เพิ่มรายการ, อัปเดตสถานะส่งคืน, ลบรายการ)
 * ใช้ LockService เพื่อป้องกันปัญหาข้อมูลชนกันเมื่อมีผู้ใช้งานบันทึกพร้อมกันหลายคน
 * @param {Object} e - Event object จาก Web App
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    // รอคิวการเขียนข้อมูลสูงสุด 15 วินาที
    lock.waitLock(15000);

    if (!e || !e.postData || !e.postData.contents) {
      return createJsonResponse({
        status: 'error',
        message: 'ไม่พบข้อมูลที่ส่งมา (Empty request body)'
      });
    }

    const payload = JSON.parse(e.postData.contents);
    const action = payload.action || 'addItem';
    const sheet = getOrCreateSheet(payload.sheetId || CONFIG.SHEET_ID);

    // 1. เพิ่มรายการของหาย / พบของหายใหม่
    if (action === 'addItem') {
      return handleAddItem(sheet, payload);
    }

    // 2. อัปเดตสถานะ (เช่น ส่งคืนเจ้าของแล้ว)
    if (action === 'updateStatus') {
      return handleUpdateStatus(sheet, payload);
    }

    // 3. ลบรายการ
    if (action === 'deleteItem') {
      return handleDeleteItem(sheet, payload);
    }

    return createJsonResponse({
      status: 'error',
      message: 'ไม่รองรับคำสั่ง (Unknown action): ' + action
    });
  } catch (err) {
    return createJsonResponse({
      status: 'error',
      message: 'เกิดข้อผิดพลาดที่เซิร์ฟเวอร์: ' + err.toString()
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึกรายการใหม่ลง Google Sheets พร้อมอัปโหลดรูปภาพลง Google Drive (ถ้ามี)
 */
function handleAddItem(sheet, payload) {
  const id = payload.id || ('LF-' + Date.now());
  const createdAt = payload.createdAt || new Date().toISOString();
  let imageUrl = payload.imageUrl || '';

  // หากมีการแนบไฟล์รูปภาพแบบ Base64 ให้บันทึกเข้า Google Drive Folder ที่กำหนด
  if (payload.imageBase64) {
    imageUrl = uploadImageToDrive(
      payload.imageBase64,
      payload.imageMimeType || 'image/jpeg',
      id + '_' + (payload.imageName || 'item.jpg'),
      payload.folderId || CONFIG.FOLDER_ID
    );
  }

  // เตรียมข้อมูลแถวใหม่ตามลำดับหัวตาราง CONFIG.HEADERS
  const newRow = [
    id,
    payload.type || 'lost',
    payload.title || '',
    payload.category || 'อื่นๆ',
    payload.location || '',
    payload.date ? ("'" + String(payload.date)) : '', // เก็บเป็นข้อความ YYYY-MM-DD เพื่อไม่ให้ Sheet เปลี่ยนรูปแบบ
    payload.description || '',
    payload.reporterName || '',
    payload.reporterClass || '',
    payload.contact ? ("'" + String(payload.contact)) : '', // ป้องกันเลข 0 นำหน้าเบอร์โทรหาย
    imageUrl,
    payload.status || 'active',
    payload.returnNote || '',
    createdAt
  ];

  sheet.appendRow(newRow);

  return createJsonResponse({
    status: 'success',
    message: 'บันทึกข้อมูลสำเร็จ',
    id: id,
    imageUrl: imageUrl
  });
}

/**
 * อัปเดตสถานะของรายการ (เช่น เปลี่ยนเป็น returned พร้อมหมายเหตุผู้รับคืน)
 */
function handleUpdateStatus(sheet, payload) {
  const targetId = String(payload.id || '').trim();
  if (!targetId) {
    return createJsonResponse({ status: 'error', message: 'ไม่ได้ระบุรหัสรายการ (id)' });
  }

  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const statusCol = headers.indexOf('status') + 1 || 12;
  const returnNoteCol = headers.indexOf('returnNote') + 1 || 13;

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === targetId) {
      const rowIndex = i + 1;
      sheet.getRange(rowIndex, statusCol).setValue(payload.status || 'returned');
      sheet.getRange(rowIndex, returnNoteCol).setValue(payload.returnNote || '');
      return createJsonResponse({
        status: 'success',
        message: 'อัปเดตสถานะเรียบร้อยแล้ว',
        id: targetId
      });
    }
  }

  return createJsonResponse({
    status: 'error',
    message: 'ไม่พบรายการรหัส: ' + targetId
  });
}

/**
 * ลบรายการออกจาก Google Sheets (และย้ายรูปภาพใน Drive ลงถังขยะหากมี)
 */
function handleDeleteItem(sheet, payload) {
  const targetId = String(payload.id || '').trim();
  if (!targetId) {
    return createJsonResponse({ status: 'error', message: 'ไม่ได้ระบุรหัสรายการ (id)' });
  }

  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const imageColIdx = headers.indexOf('imageUrl') !== -1 ? headers.indexOf('imageUrl') : 10;

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === targetId) {
      // พยายามลบรูปภาพใน Google Drive (ย้ายไปถังขยะ) เพื่อประหยัดพื้นที่
      const imageUrl = String(values[i][imageColIdx] || '');
      trashDriveFileByUrl(imageUrl);

      // ลบแถวออกจาก Google Sheets
      sheet.deleteRow(i + 1);

      return createJsonResponse({
        status: 'success',
        message: 'ลบรายการเรียบร้อยแล้ว',
        id: targetId
      });
    }
  }

  return createJsonResponse({
    status: 'error',
    message: 'ไม่พบรายการที่ต้องการลบ: ' + targetId
  });
}

/**
 * อัปโหลดรูปภาพ Base64 ไปเก็บในโฟลเดอร์ Google Drive และเปิดสิทธิ์การดูแบบสาธารณะ
 * @returns {string} URL รูปภาพแบบ Thumbnail ที่พร้อมแสดงผลบนหน้าเว็บ
 */
function uploadImageToDrive(base64Data, mimeType, fileName, customFolderId) {
  const folderId = customFolderId || CONFIG.FOLDER_ID;
  const folder = DriveApp.getFolderById(folderId);

  // ตัดส่วนหัว data:image/...;base64, ออกหากถูกส่งมาด้วย
  const cleanBase64 = base64Data.indexOf(',') !== -1 ? base64Data.split(',')[1] : base64Data;
  const decodedBytes = Utilities.base64Decode(cleanBase64);
  const blob = Utilities.newBlob(decodedBytes, mimeType, fileName);

  const file = folder.createFile(blob);
  // ตั้งสิทธิ์ให้ทุกคนที่มีลิงก์สามารถดูรูปภาพได้ เพื่อให้แสดงผลในเว็บแอปได้
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
}

/**
 * ย้ายไฟล์รูปภาพใน Google Drive ลงถังขยะจาก URL (ไม่ทำให้การลบแถวล้มเหลวหากไฟล์ถูกลบไปแล้ว)
 */
function trashDriveFileByUrl(url) {
  if (!url) return;
  try {
    const match = url.match(/(?:\/file\/d\/|[?&]id=)([a-zA-Z0-9_-]{20,})/);
    if (match && match[1]) {
      const file = DriveApp.getFileById(match[1]);
      file.setTrashed(true);
    }
  } catch (err) {
    // ข้ามข้อผิดพลาดหากไม่พบไฟล์หรือไม่มีสิทธิ์ลบไฟล์
    Logger.log('ไม่สามารถย้ายไฟล์ลงถังขยะได้: ' + err.toString());
  }
}

/**
 * สร้างผลลัพธ์รูปแบบ JSON ส่งกลับไปยังหน้าเว็บ
 */
function createJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}