// ==========================================
// ระบบบริหารงานงบประมาณ: แผนพัฒนาการศึกษาของสถานศึกษา
// ------------------------------------------
// จัดเก็บไฟล์ PDF แผนพัฒนาการศึกษา พร้อมช่วงปีงบประมาณ (พ.ศ.)
// ทุกคนที่เข้าสู่ระบบดูได้ / เพิ่ม แก้ไข ลบ ได้เฉพาะสิทธิ์ budget หรือ admin
// ลบรายการ = ลบแถวในชีตเท่านั้น ไฟล์ใน Drive ยังอยู่
// ชีต: DevPlan  โฟลเดอร์: WeM_DevPlans
// ==========================================

const DEVPLAN_HEADERS = ['ID', 'ชื่อแผน', 'ปีงบประมาณเริ่มต้น', 'ปีงบประมาณสิ้นสุด', 'ไฟล์ PDF', 'ผู้บันทึก', 'วันที่บันทึก'];

function handleGetDevPlans(data, ss) {
  const sheet = ss.getSheetByName('DevPlan');
  if (!sheet) return { status: 'success', data: [] };
  const rows = sheet.getDataRange().getValues().slice(1).filter(r => r[0] !== '' && r[1] !== '');
  const list = rows.map(r => ({
    id: r[0], title: r[1], startYear: r[2], endYear: r[3], pdfUrl: r[4] || '', updatedBy: r[5] || '', updatedAt: r[6] || ''
  }));
  // ใหม่สุดขึ้นก่อน (ตามปีงบประมาณเริ่มต้น)
  list.sort((a, b) => (Number(b.startYear) || 0) - (Number(a.startYear) || 0));
  return { status: 'success', data: list };
}

function handleSaveDevPlan(data, ss) {
  const title = String(data.title || '').trim();
  const startYear = parseInt(data.startYear), endYear = parseInt(data.endYear);
  if (!title) return { status: 'error', message: 'กรุณาระบุชื่อแผน' };
  if (!(startYear >= 2500 && startYear <= 2700) || !(endYear >= 2500 && endYear <= 2700)) return { status: 'error', message: 'กรุณาระบุปีงบประมาณเป็น พ.ศ.' };
  if (endYear < startYear) return { status: 'error', message: 'ปีสิ้นสุดต้องไม่น้อยกว่าปีเริ่มต้น' };

  const sheet = getSheet_(ss, 'DevPlan', DEVPLAN_HEADERS);
  let fileUrl = '';
  if (data.base64 && String(data.base64).trim() !== '') {
    const name = data.filename || `แผนพัฒนาการศึกษา_${startYear}-${endYear}.pdf`;
    fileUrl = fileViewUrl_(saveBase64File_(getFolder_('WeM_DevPlans'), data.base64, MimeType.PDF, name).getId());
  }
  const timestamp = new Date().toISOString();

  if (data.id) {
    const found = findRow_(sheet, r => sameId_(r[0], data.id));
    if (!found) return { status: 'error', message: 'ไม่พบแผนที่ต้องการแก้ไข' };
    sheet.getRange(found.row, 2, 1, 3).setValues([[title, startYear, endYear]]);
    if (fileUrl) sheet.getRange(found.row, 5).setValue(fileUrl);
    sheet.getRange(found.row, 6, 1, 2).setValues([[data.editor || '', timestamp]]);
  } else {
    if (!fileUrl) return { status: 'error', message: 'กรุณาแนบไฟล์ PDF' };
    sheet.appendRow([Utilities.getUuid(), title, startYear, endYear, fileUrl, data.editor || '', timestamp]);
  }
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

function handleDeleteDevPlan(data, ss) {
  return deleteById_(ss, 'DevPlan', data.id);
}
