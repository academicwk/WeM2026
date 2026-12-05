// ==========================================
// ระบบตั้งค่า: เปิด-ปิดเมนู, เวอร์ชัน, ภาพพื้นหลังหน้าเข้าสู่ระบบ (ชีต Settings)
// ==========================================

// คืนค่าทุกการตั้งค่า { menuId: ค่า } (ค่าเป็นได้ทั้ง true/false และข้อความ)
function handleGetSettings(ss) {
  const sheet = ss.getSheetByName('Settings');
  const settings = {};
  if (sheet) sheet.getDataRange().getValues().slice(1).forEach(r => { settings[r[0]] = r[1]; });
  return { status: 'success', settings: settings };
}

function handleSaveSetting(data, ss) {
  const sheet = getSheet_(ss, 'Settings', ['menuId', 'isEnabled/Value']);
  const found = findRow_(sheet, r => sameId_(r[0], data.menuId));
  if (found) sheet.getRange(found.row, 2).setValue(data.isEnabled);
  else sheet.appendRow([data.menuId, data.isEnabled]);
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

// ภาพพื้นหลังหน้าเข้าสู่ระบบ: หน้า login เรียกได้ก่อนเข้าสู่ระบบ จึงส่งกลับเฉพาะลิงก์ภาพ
function handleGetLoginBackground(ss) {
  const sheet = ss.getSheetByName('Settings');
  const found = sheet && findRow_(sheet, r => r[0] === 'loginBackground');
  return { status: 'success', url: found ? String(found.values[1] || '') : '' };
}

function handleUploadBackground(data) {
  const file = saveBase64File_(getFolder_('WeM_System_Files'), data.base64, MimeType.JPEG, data.filename);
  // ลิงก์แบบ thumbnail ใช้แสดงผลเป็นรูปบนหน้าเว็บได้โดยตรง
  return { status: 'success', imageUrl: "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1920" };
}

// ---------- ตราโรงเรียน (ใช้ร่วมกันหลายระบบ เช่น ปกเล่มรายงานโครงการ) ----------
// ค่า schoolLogo ในชีต Settings = ลิงก์ภาพใน Drive ถ้ายังไม่ได้ตั้ง ใช้ตราเดิมของระบบ
const SCHOOL_LOGO_DEFAULT_ID = '1FegkyIt6MAFgQhd62G2YJoRwvaGa9OCB';   // logo.png (ช้างใต้ต้นไม้)

// คืนรหัสไฟล์ Drive ของตราโรงเรียน
function apSchoolLogoId_(ss) {
  const sheet = ss.getSheetByName('Settings');
  const found = sheet && findRow_(sheet, r => r[0] === 'schoolLogo');
  const v = found ? String(found.values[1] || '') : '';
  const m = v.match(/[?&]id=([\w-]{20,})/) || v.match(/\/d\/([\w-]{20,})/);
  return m ? m[1] : SCHOOL_LOGO_DEFAULT_ID;
}

// ตราโรงเรียนเป็น data URL (ใช้วาดบนหน้าเว็บ/ใส่ในเอกสาร) คืน '' ถ้าอ่านไม่ได้
function apSchoolLogo_(ss) {
  try {
    const blob = DriveApp.getFileById(apSchoolLogoId_(ss)).getBlob();
    return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) {
    console.warn('ตราโรงเรียน: ' + e);
    return '';
  }
}

// อัปโหลดตราโรงเรียน (PNG พื้นใส / JPG) → คืนลิงก์ภาพ แล้วหน้าเว็บบันทึกเป็นค่า schoolLogo ผ่าน saveSetting
function handleUploadSchoolLogo(data) {
  const mime = /^data:image\/png/.test(String(data.base64)) ? MimeType.PNG : MimeType.JPEG;
  const file = saveBase64File_(getFolder_('WeM_System_Files'), data.base64, mime,
    'SchoolLogo_' + Date.now() + (mime === MimeType.PNG ? '.png' : '.jpg'));
  return { status: 'success', imageUrl: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w600' };
}
