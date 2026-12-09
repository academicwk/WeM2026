// ==========================================
// ระบบผลการพิจารณาเลื่อนเงินเดือน (ชีต SalaryReview)
// ผู้จัดการ = บทบาท salary (แสดงชื่อว่า "งานบุคคล")
// ==========================================
const SALARY_FIELDS = ['id', 'name', 'term', 'year', 'pdfUrl', 'timestamp', 'status']; // term = ครึ่งปีแรก / ครึ่งปีหลัง, year = ปีงบประมาณ, status = "ซ่อน" หรือว่าง
const SALARY_STATUS_COL = 7;

function handleGetSalaryReview(data, ss, session) {
  const sheet = ss.getSheetByName('SalaryReview');
  if (!sheet) return { status: 'success', data: [] };
  const seeAll = hasRole_(session, 'salary'); // ผู้ไม่มีสิทธิ์ salary เห็นเฉพาะของตัวเอง
  const rows = sheet.getDataRange().getValues().slice(1);
  return { status: 'success', data: rows
    .filter(r => seeAll || (String(r[1]) === String(session.name) && String(r[6] || '') !== 'ซ่อน'))
    .map(r => rowToObject_(r, SALARY_FIELDS)) };
}

function handleSaveSalaryReview(data, ss) {
  const sheet = getSheet_(ss, 'SalaryReview', SALARY_FIELDS);

  let fileUrl = data.existingPdfUrl || "";
  if (data.fileBase64) {
    const file = saveBase64File_(getFolder_('WeM_SalaryReview_Files'), data.fileBase64, data.fileMimeType, `Salary_${data.year}_${data.term}_${data.name}.pdf`);
    fileUrl = fileViewUrl_(file.getId());
  }
  const values = [data.name, data.term, data.year, fileUrl, new Date().toISOString()];

  if (data.id) {
    const found = findRow_(sheet, r => sameId_(r[0], data.id));
    if (found) sheet.getRange(found.row, 2, 1, values.length).setValues([values]);
  } else {
    sheet.appendRow([Utilities.getUuid()].concat(values));
  }
  return { status: 'success', message: 'บันทึกข้อมูลสำเร็จ' };
}

// ซ่อน/แสดงรายการ (ไม่ลบแถว) — รายการที่ซ่อน ครูจะไม่เห็น ผู้มีบทบาท salary ยังเห็นและแสดงกลับได้
function handleToggleSalaryReview(data, ss, session) {
  const sheet = ss.getSheetByName('SalaryReview');
  if (!sheet) return { status: 'error', message: 'ไม่พบฐานข้อมูล' };
  const found = findRow_(sheet, r => sameId_(r[0], data.id));
  if (!found) return { status: 'error', message: 'ไม่พบข้อมูล' };
  const head = sheet.getRange(1, SALARY_STATUS_COL).getValues()[0][0];
  if (!String(head || '').trim()) sheet.getRange(1, SALARY_STATUS_COL).setValue('status'); // เติมหัวคอลัมน์ให้ชีตเดิม
  const hide = !!data.hidden;
  sheet.getRange(found.row, SALARY_STATUS_COL).setValue(hide ? 'ซ่อน' : '');
  return { status: 'success', message: hide ? 'ซ่อนรายการแล้ว' : 'แสดงรายการแล้ว' };
}
