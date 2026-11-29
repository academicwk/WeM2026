function handleGetSettings(ss) {
  let sheetSettings = ss.getSheetByName('Settings');
  let settingsData = {};
  if (sheetSettings) {
    const range = sheetSettings.getDataRange().getValues();
    for (let i = 1; i < range.length; i++) {
      settingsData[range[i][0]] = (range[i][1] === true || range[i][1] === 'true');
    }
  }
  return { status: 'success', settings: settingsData };
}

// ==========================================
// ฟังก์ชันสำหรับระบบตั้งค่า (เปิด-ปิดเมนู และ เวอร์ชัน)
// ==========================================

// 1. ดึงการตั้งค่าทั้งหมดจาก Sheet
function handleGetSettings(ss) {
  try {
    let sheet = ss.getSheetByName('Settings');
    if (!sheet) return { status: 'success', settings: {} };
    
    const data = sheet.getDataRange().getValues();
    let settings = {};
    
    // เริ่มที่ i=1 เพื่อข้ามหัวตาราง
    for (let i = 1; i < data.length; i++) {
      settings[data[i][0]] = data[i][1]; // โหลดข้อมูลมาทั้ง True/False และ ข้อความ (เวอร์ชัน)
    }
    
    return { status: 'success', settings: settings };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

// 2. บันทึกการตั้งค่าลง Sheet (รองรับทั้งเปิด-ปิด และ การพิมพ์ข้อความ)
function handleSaveSetting(data, ss) {
  try {
    let sheet = ss.getSheetByName('Settings'); 
    
    // ถ้ายังไม่มีชีท Settings ให้สร้างใหม่
    if (!sheet) {
      sheet = ss.insertSheet('Settings');
      sheet.appendRow(['menuId', 'isEnabled/Value']);
    }
    
    const range = sheet.getDataRange().getValues();
    let found = false;
    
    for (let i = 1; i < range.length; i++) {
      // ค้นหาว่ามี ID นี้อยู่ในตารางหรือยัง (เช่น sys_version หรือ menu-acad-1)
      if (String(range[i][0]) === String(data.menuId)) {
        // อัปเดตค่าใหม่ทับลงไป
        sheet.getRange(i + 1, 2).setValue(data.isEnabled);
        found = true;
        break;
      }
    }
    
    // ถ้ายังไม่เคยมี ID นี้ ให้เพิ่มบรรทัดใหม่
    if (!found) {
      sheet.appendRow([data.menuId, data.isEnabled]);
    }
    
    return { status: 'success', message: 'บันทึกสำเร็จ' };
  } catch (error) {
    return { status: 'error', message: error.toString() };
  }
}