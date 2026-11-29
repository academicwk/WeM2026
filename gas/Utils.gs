// ==========================================
// ฟังก์ชันกลางที่ทุกระบบย่อยใช้ร่วมกัน
// ==========================================

// ---------- Google Drive ----------

// หาโฟลเดอร์ตามชื่อ ถ้าไม่มีให้สร้าง และตั้งให้ "ทุกคนที่มีลิงก์ดูได้"
function getFolder_(name, share) {
  const it = DriveApp.getFoldersByName(name);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(name);
  if (share !== false) {
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  }
  return folder;
}

const fileViewUrl_ = (id) => 'https://drive.google.com/file/d/' + id + '/view';

// รับได้ทั้ง base64 ล้วน และแบบ data URL (data:application/pdf;base64,....)
function base64Data_(value) {
  const s = String(value);
  const i = s.indexOf('base64,');
  return i === -1 ? s : s.substring(i + 7);
}

// ชนิดไฟล์จาก data URL ถ้าไม่มีให้ใช้ค่าที่กำหนด
function base64Mime_(value, fallback) {
  const s = String(value);
  return s.indexOf('base64,') === -1 ? fallback : s.substring(s.indexOf(':') + 1, s.indexOf(';'));
}

// บันทึกไฟล์ base64 ลงโฟลเดอร์ แล้วคืนค่าไฟล์ที่สร้าง
function saveBase64File_(folder, base64, mime, filename) {
  return folder.createFile(Utilities.newBlob(Utilities.base64Decode(base64Data_(base64)), mime, filename));
}

// คัดลอก Google Docs เทมเพลต → ให้ fill() เติมข้อมูล → แปลงเป็น PDF → ทิ้งไฟล์ Docs
// คืนค่าลิงก์ PDF
function templateToPdf_(templateId, folder, copyName, fill, pdfName) {
  const docFile = DriveApp.getFileById(templateId).makeCopy(copyName, folder);
  const doc = DocumentApp.openById(docFile.getId());
  fill(doc.getBody());
  doc.saveAndClose();
  const pdfBlob = docFile.getAs(MimeType.PDF);
  if (pdfName) pdfBlob.setName(pdfName);
  const pdfFile = folder.createFile(pdfBlob);
  docFile.setTrashed(true);
  return fileViewUrl_(pdfFile.getId());
}

// แทนที่ {{key}} ในเอกสารด้วยค่าใน values (ค่าว่างใช้ '-')
function fillTags_(body, values) {
  Object.keys(values).forEach(key => body.replaceText('{{' + key + '}}', values[key] || '-'));
}

// ---------- วันที่และตัวเลขไทย ----------

const THAI_MONTHS = ["มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"];

// เช่น "29 พฤศจิกายน 2569"
function thaiDate_(date) {
  return `${date.getDate()} ${THAI_MONTHS[date.getMonth()]} ${date.getFullYear() + 543}`;
}

// เปลี่ยนเลขอารบิกทั้งเอกสารเป็นเลขไทย
function toThaiDigits_(body) {
  ['๐', '๑', '๒', '๓', '๔', '๕', '๖', '๗', '๘', '๙'].forEach((thai, i) => body.replaceText(String(i), thai));
}

// ---------- Google Sheets ----------

// คืนชีตตามชื่อ ถ้าไม่มีและส่ง headers มา จะสร้างชีตพร้อมหัวตาราง
// headerColor: ใส่สีพื้นหัวตาราง + ตัวหนา + ตรึงแถวแรก
function getSheet_(ss, name, headers, headerColor) {
  let sheet = ss.getSheetByName(name);
  if (!sheet && headers) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    if (headerColor) {
      sheet.getRange(1, 1, 1, headers.length).setBackground(headerColor).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

// หาแถวแรกที่ match(row) เป็นจริง (ข้ามหัวตาราง) คืน { row: เลขแถวในชีต, values } หรือ null
function findRow_(sheet, match) {
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (match(rows[i])) return { row: i + 1, values: rows[i] };
  }
  return null;
}

const sameId_ = (a, b) => String(a) === String(b);

// แปลงแถวเป็นออบเจกต์ตามรายชื่อฟิลด์ (ลำดับเดียวกับคอลัมน์)
function rowToObject_(row, fields) {
  const obj = {};
  fields.forEach((f, i) => { obj[f] = row[i]; });
  return obj;
}

// อ่านทุกแถวโดยหาคอลัมน์จากชื่อหัวตาราง
// columns = { ชื่อฟิลด์: 'ชื่อหัวตาราง' } คอลัมน์ที่ไม่มีจะได้ค่า ""
// คืน { has: (ฟิลด์) => มีคอลัมน์นี้ไหม, rows: [{ ฟิลด์: ค่า }] }
function readByHeaders_(sheetData, columns) {
  const headers = sheetData[0].map(h => String(h).trim());
  const idx = {};
  Object.keys(columns).forEach(k => { idx[k] = headers.indexOf(columns[k]); });
  const rows = sheetData.slice(1).map(r => {
    const obj = {};
    Object.keys(columns).forEach(k => { obj[k] = idx[k] !== -1 ? r[idx[k]] : ""; });
    return obj;
  });
  return { has: (k) => idx[k] !== -1, rows: rows };
}

// ลบแถวตาม id (คอลัมน์แรก) ใช้ร่วมกันทุกระบบที่มีปุ่มลบ
function deleteById_(ss, sheetName, id) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { status: 'error', message: 'ไม่พบฐานข้อมูล' };
  const found = findRow_(sheet, r => sameId_(r[0], id));
  if (!found) return { status: 'error', message: 'ไม่พบข้อมูลที่ต้องการลบ' };
  sheet.deleteRow(found.row);
  return { status: 'success', message: 'ลบข้อมูลสำเร็จ' };
}
