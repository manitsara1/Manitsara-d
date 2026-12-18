/**
 * ระบบหลังบ้าน (Backend) สำหรับ School Lost & Found Web App
 * เชื่อมต่อกับ Google Sheets และ Google Drive
 */

const SHEET_ID = '114IhgRSQ4AVKUNHaMytILk_ZSc2jQbw0bRToXD83qSk';
const FOLDER_ID = '1h6oUce8LfGlVFjKRDNHfq4uEuDOzSzHNSAVdrx_E97Y';
const SHEET_NAME = 'Items'; // ชื่อแท็บใน Google Sheet (สร้างอัตโนมัติหากยังไม่มี)

/**
 * จัดการคำขอ GET เช่น ?action=getItems
 */
function doGet(e) {
  try {
    const action = e.parameter.action || 'getItems';

    if (action === 'getItems') {
      const sheet = getOrCreateSheet();
      const rows = sheet.getDataRange().getValues();
      const items = [];

      // ข้ามแถวที่ 1 ซึ่งเป็น Header
      for (let i = 1; i < rows.length; i++) {
        const row = rows[i];
        if (!row[0]) continue; // ข้ามแถวว่าง

        items.push({
          id: String(row[0]),
          timestamp: row[1] ? String(row[1]) : '',
          type: String(row[2]),
          status: String(row[3]),
          name: String(row[4]),
          category: String(row[5]),
          date: row[6] instanceof Date ? Utilities.formatDate(row[6], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(row[6]),
          location: String(row[7]),
          description: String(row[8]),
          reporter: String(row[9]),
          grade: String(row[10]),
          contact: String(row[11]),
          imageUrl: String(row[12] || ''),
          returnedTo: String(row[13] || '')
        });
      }

      return jsonResponse({ status: 'success', data: items });
    }

    return jsonResponse({ status: 'error', message: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

/**
 * จัดการคำขอ POST (เพิ่มรายการ, อัปเดตสถานะ, ลบรายการ)
 */
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    const sheet = getOrCreateSheet();

    // 1. เพิ่มรายการใหม่ + อัปโหลดรูปลง Google Drive
    if (action === 'addItem') {
      const id = 'LF-' + new Date().getTime();
      const timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
      let imageUrl = '';

      // อัปโหลดรูปภาพ (ถ้ามีส่ง Base64 มา)
      if (data.imageBase64 && data.imageName) {
        try {
          const folder = DriveApp.getFolderById(FOLDER_ID);
          const decoded = Utilities.base64Decode(data.imageBase64);
          const blob = Utilities.newBlob(decoded, data.imageMime || 'image/jpeg', `${id}_${data.imageName}`);
          const file = folder.createFile(blob);
          file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          // สร้าง URL สำหรับแสดงรูปภาพได้โดยตรง
          imageUrl = `https://drive.google.com/thumbnail?id=${file.getId()}&sz=w1000`;
        } catch (uploadErr) {
          Logger.log('Upload image error: ' + uploadErr.toString());
        }
      }

      sheet.appendRow([
        id,
        timestamp,
        data.type || 'lost',
        data.status || data.type || 'lost',
        data.name || '',
        data.category || '',
        data.date || '',
        data.location || '',
        data.description || '',
        data.reporter || '',
        data.grade || '',
        data.contact || '',
        imageUrl,
        '' // returnedTo
      ]);

      return jsonResponse({ status: 'success', id: id, imageUrl: imageUrl });
    }

    // 2. อัปเดตสถานะเป็น "ส่งคืนแล้ว"
    if (action === 'updateStatus') {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(data.id)) {
          sheet.getRange(i + 1, 4).setValue(data.status || 'returned'); // คอลัมน์ status
          sheet.getRange(i + 1, 14).setValue(data.returnedTo || '');       // คอลัมน์ returnedTo
          return jsonResponse({ status: 'success', message: 'Updated successfully' });
        }
      }
      return jsonResponse({ status: 'error', message: 'Item not found' });
    }

    // 3. ลบรายการ
    if (action === 'deleteItem') {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(data.id)) {
          sheet.deleteRow(i + 1);
          return jsonResponse({ status: 'success', message: 'Deleted successfully' });
        }
      }
      return jsonResponse({ status: 'error', message: 'Item not found' });
    }

    return jsonResponse({ status: 'error', message: 'Unknown POST action' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

/**
 * ฟังก์ชันช่วยดึง Sheet หรือสร้างใหม่พร้อมหัวตารางอัตโนมัติ
 */
function getOrCreateSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'ID', 'Timestamp', 'Type', 'Status', 'Name', 'Category',
      'Date', 'Location', 'Description', 'Reporter', 'Grade',
      'Contact', 'ImageUrl', 'ReturnedTo'
    ]);
    sheet.getRange(1, 1, 1, 14).setFontWeight('bold').setBackground('#e2e8f0');
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/**
 * ส่งผลลัพธ์กลับในรูปแบบ JSON
 */
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
