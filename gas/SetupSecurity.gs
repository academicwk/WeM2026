// ==========================================
// ตั้งค่าความปลอดภัยครั้งแรก (รันครั้งเดียวจากหน้า Apps Script)
// ------------------------------------------
// วิธีใช้: เลือกฟังก์ชัน setupSecurity ที่แถบด้านบน แล้วกด "เรียกใช้"
// สิ่งที่ฟังก์ชันนี้ทำ:
//   1. เพิ่มคอลัมน์ Role ในชีต Users (ถ้ายังไม่มี) และกำหนดสิทธิ์เริ่มต้นตาม INITIAL_ROLES
//   2. เข้ารหัสรหัสผ่านทุกคนที่ยังเป็นตัวอักษรธรรมดา
//   3. สร้างกุญแจลับสำหรับออก token
// รันซ้ำได้ ไม่เกิดผลเสีย (รหัสที่เข้ารหัสแล้วจะไม่ถูกแตะ และไม่ทับสิทธิ์ที่มีอยู่แล้ว)
// ==========================================

// สิทธิ์เริ่มต้น อ้างอิงจากรายชื่อที่เคยเขียนไว้ในหน้าเว็บแต่ละหน้า
// หลังจากนี้แก้ไขสิทธิ์ได้จากหน้าเว็บ เมนู "การตั้งค่าผู้ใช้งาน"
const INITIAL_ROLES = {
  'นายพีระศิน ไชยศร': 'admin',
  'นางสาวจิณณานิจ ไพโรจน์ณรงค์': 'salary',
  'นางสันทนี บุญจิ่ม': 'salary',
  'นางสาววรรณธการ ศรประสิทธิ์': 'plc'
};

function setupSecurity() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const info = getUserSheetInfo(ss);
  const colRole = ensureUserColumn_(info, 'Role');
  let hashed = 0, rolesSet = 0;

  for (let i = 1; i < info.dataRange.length; i++) {
    const row = i + 1;
    const pass = info.dataRange[i][info.colPass];
    if (pass !== '' && pass !== null && !isHashedPassword_(pass)) {
      info.sheet.getRange(row, info.colPass + 1).setValue(hashPassword_(pass));
      hashed++;
    }
    const name = String(info.dataRange[i][info.colName]).trim();
    const currentRole = info.dataRange[i][colRole];
    if (INITIAL_ROLES[name] && (currentRole === undefined || String(currentRole).trim() === '')) {
      info.sheet.getRange(row, colRole + 1).setValue(INITIAL_ROLES[name]);
      rolesSet++;
    }
  }
  getSecret_();
  Logger.log('เข้ารหัสรหัสผ่าน ' + hashed + ' คน, กำหนดสิทธิ์ ' + rolesSet + ' คน เรียบร้อย');
}

// ใช้กรณีฉุกเฉิน: ทำให้ token ทุกใบใช้ไม่ได้ ทุกคนต้องเข้าสู่ระบบใหม่
function logoutEveryone() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('WEM_SECRET', Utilities.getUuid() + Utilities.getUuid());
  Logger.log('ออกจากระบบทุกคนแล้ว');
}
