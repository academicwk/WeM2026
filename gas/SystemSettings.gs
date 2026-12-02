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
