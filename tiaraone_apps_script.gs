// ═══════════════════════════════════════════════════════════════
//  TiaraOne — Google Apps Script Web App
//  รับข้อมูลจาก Salepage → บันทึกลง Google Sheets + Google Drive
//
//  วิธีติดตั้ง (ทำครั้งเดียว):
//  1. เปิด https://script.google.com → New Project
//  2. วางโค้ดนี้ทั้งหมดแทนที่โค้ดเดิม
//  3. แก้ไข SHEET_ID และ FOLDER_ID ด้านล่าง
//  4. Deploy → New Deployment → Web App
//     - Execute as: Me
//     - Who has access: Anyone
//  5. คัดลอก URL ที่ได้ไปวางใน salepage ที่บรรทัด APPS_SCRIPT_URL
// ═══════════════════════════════════════════════════════════════

// ── ตั้งค่าตรงนี้ ────────────────────────────────────────────
const SHEET_ID  = 'YOUR_GOOGLE_SHEET_ID_HERE';
// เปิด Google Sheet ที่ต้องการ → URL จะเป็น
// https://docs.google.com/spreadsheets/d/[SHEET_ID]/edit
// คัดลอก SHEET_ID มาวาง

const FOLDER_ID = 'YOUR_GOOGLE_DRIVE_FOLDER_ID_HERE';
// เปิด Google Drive Folder ที่ต้องการเก็บสลิป → URL จะเป็น
// https://drive.google.com/drive/folders/[FOLDER_ID]
// คัดลอก FOLDER_ID มาวาง

const SHEET_NAME = 'Registrations'; // ชื่อ sheet tab
// ──────────────────────────────────────────────────────────────


// ── HEADER COLUMNS ───────────────────────────────────────────
const HEADERS = [
  'Timestamp',
  'ชื่อ-นามสกุล',
  'Email',
  'โทรศัพท์',
  'ช่องทางที่รู้จัก',
  'MT4 Account ID',
  'ยอมรับข้อตกลง',
  'ชื่อไฟล์สลิป',
  'Link ไฟล์สลิป'
];


// ── HANDLE GET (Health Check) ─────────────────────────────────
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', message: 'TiaraOne API is running' }))
    .setMimeType(ContentService.MimeType.JSON);
}


// ── HANDLE POST (รับข้อมูลจาก Form) ─────────────────────────
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // 1. อัปโหลดไฟล์สลิปไปยัง Google Drive
    let fileUrl = '—';
    if (data.fileBase64 && data.fileName) {
      fileUrl = uploadFileToDrive(data.fileBase64, data.fileName, data.fileType);
    }

    // 2. บันทึกข้อมูลลง Google Sheets
    saveToSheet({
      timestamp: data.timestamp,
      fullname:  data.fullname,
      email:     data.email,
      phone:     data.phone,
      source:    data.source,
      mt4id:     data.mt4id,
      agreed:    data.agreed,
      fileName:  data.fileName || '—',
      fileUrl:   fileUrl
    });

    return jsonResponse({ status: 'ok', message: 'บันทึกข้อมูลสำเร็จ' });

  } catch (err) {
    console.error('doPost error:', err);
    return jsonResponse({ status: 'error', message: err.toString() }, 500);
  }
}


// ── อัปโหลดไฟล์ → Drive ──────────────────────────────────────
function uploadFileToDrive(base64Data, fileName, mimeType) {
  // ตัด prefix เช่น "data:image/jpeg;base64," ออก
  const base64 = base64Data.split(',')[1];
  const decoded = Utilities.base64Decode(base64);
  const blob = Utilities.newBlob(decoded, mimeType, fileName);

  const folder = DriveApp.getFolderById(FOLDER_ID);

  // ตั้งชื่อไฟล์ให้ unique ด้วย timestamp
  const ts = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
  const ext = fileName.split('.').pop();
  const safeFileName = `slip_${ts}.${ext}`;

  const file = folder.createFile(blob.setName(safeFileName));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return file.getUrl();
}


// ── บันทึก Row ลง Sheet ──────────────────────────────────────
function saveToSheet(row) {
  const ss     = SpreadsheetApp.openById(SHEET_ID);
  let   sheet  = ss.getSheetByName(SHEET_NAME);

  // สร้าง Sheet ใหม่ถ้ายังไม่มี
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);

    // จัดสไตล์ header row
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setBackground('#0F2540');
    headerRange.setFontColor('#C8A94F');
    headerRange.setFontWeight('bold');
    headerRange.setFontSize(11);
    sheet.setFrozenRows(1);

    // ปรับความกว้างคอลัมน์
    sheet.setColumnWidth(1, 160);  // Timestamp
    sheet.setColumnWidth(2, 180);  // ชื่อ
    sheet.setColumnWidth(3, 200);  // Email
    sheet.setColumnWidth(4, 130);  // โทร
    sheet.setColumnWidth(5, 140);  // ช่องทาง
    sheet.setColumnWidth(6, 130);  // MT4 ID
    sheet.setColumnWidth(7, 120);  // ยอมรับ
    sheet.setColumnWidth(8, 160);  // ชื่อไฟล์
    sheet.setColumnWidth(9, 300);  // Link
  }

  // เพิ่ม Row ข้อมูล
  sheet.appendRow([
    row.timestamp,
    row.fullname,
    row.email,
    row.phone,
    row.source,
    row.mt4id,
    row.agreed,
    row.fileName,
    row.fileUrl
  ]);

  // Hyperlink ที่ Link ไฟล์สลิป
  if (row.fileUrl && row.fileUrl !== '—') {
    const lastRow  = sheet.getLastRow();
    const linkCell = sheet.getRange(lastRow, 9);
    linkCell.setFormula(`=HYPERLINK("${row.fileUrl}", "ดูสลิป")`);
    linkCell.setFontColor('#1A7A4A');
  }
}


// ── Helper: JSON Response ─────────────────────────────────────
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
