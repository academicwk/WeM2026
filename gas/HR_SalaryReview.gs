// ==========================================
// ระบบผลการพิจารณาเลื่อนเงินเดือน (ชีต SalaryReview)
// ผู้จัดการ = บทบาท salary (แสดงชื่อว่า "งานบุคคล") / admin — ไม่มีการลบ ใช้ "ซ่อน" แทน
// ครูเห็นเฉพาะของตนเองที่ไม่ได้ซ่อน
// ผู้ต้องมีผลการพิจารณา = เกณฑ์เดียวกับ PA3 (pa3Staff_ ใน HR_PA3.gs) ผู้ดูแลระบบเลือก 14 ธ.ค. 2569
// ==========================================
const SALARY_FIELDS = ['id', 'name', 'term', 'year', 'pdfUrl', 'timestamp', 'status']; // term = ครึ่งปีแรก / ครึ่งปีหลัง, year = ปีงบประมาณ, status = "ซ่อน" หรือว่าง
const SALARY_STATUS_COL = 7;
const SALARY_TERMS = ['ครึ่งปีแรก', 'ครึ่งปีหลัง'];
const SALARY_MAX_BYTES = 5 * 1024 * 1024;

function salaryRows_(ss) {
  const sheet = ss.getSheetByName('SalaryReview');
  if (!sheet) return [];
  return sheet.getDataRange().getValues().slice(1).filter(r => String(r[1] || '').trim()).map(r => ({
    id: String(r[0] || '').trim(), name: String(r[1] || '').trim(), term: String(r[2] || '').trim(),
    year: String(r[3] || '').trim(), pdfUrl: String(r[4] || ''),
    timestamp: r[5] instanceof Date ? r[5].toISOString() : String(r[5] || ''), status: String(r[6] || '').trim()
  }));
}

// หาแถวจาก id — ไม่รับ id ว่าง และหยุดถ้า id ซ้ำหลายแถว (กันแก้/ซ่อนผิดแถว)
function salaryFindRow_(sheet, id) {
  id = String(id || '').trim();
  if (!id) return { error: 'รายการนี้ไม่มีรหัส (id) กรุณาแจ้งผู้ดูแลระบบ' };
  const rows = sheet.getDataRange().getValues();
  const hits = [];
  for (let i = 1; i < rows.length; i++) if (sameId_(String(rows[i][0]).trim(), id)) hits.push({ row: i + 1, values: rows[i] });
  if (hits.length > 1) return { error: 'พบรหัส ' + id + ' ซ้ำกัน ' + hits.length + ' แถวในชีต SalaryReview กรุณาแจ้งผู้ดูแลระบบ' };
  return hits[0] || null;
}

// งานบุคคลได้ทุกรายการ + รายชื่อผู้ต้องมีผล (ชื่อ, ตำแหน่ง) / ครูได้เฉพาะของตนเองที่ไม่ได้ซ่อน
function handleGetSalaryReview(data, ss, session) {
  const rows = salaryRows_(ss);
  if (hasRole_(session, 'salary')) return { status: 'success', manager: true, data: rows, staff: pa3Staff_(ss) };
  return { status: 'success', manager: false,
    data: rows.filter(r => r.name === String(session.name) && r.status !== 'ซ่อน') };
}

function handleSaveSalaryReview(data, ss) {
  const name = String(data.name || '').trim();
  const term = String(data.term || '').trim();
  const year = String(data.year || '').trim();
  if (SALARY_TERMS.indexOf(term) < 0) return { status: 'error', message: 'กรุณาเลือกครั้งที่ (ครึ่งปีแรก / ครึ่งปีหลัง)' };
  if (!/^25\d\d$/.test(year)) return { status: 'error', message: 'กรุณาระบุปีงบประมาณ พ.ศ. 4 หลัก' };
  const sheet = getSheet_(ss, 'SalaryReview', SALARY_FIELDS);

  let found = null;
  if (data.id) {
    found = salaryFindRow_(sheet, data.id);
    if (found && found.error) return { status: 'error', message: found.error };
    if (!found) return { status: 'error', message: 'ไม่พบรายการที่ต้องการแก้ไข' };
  }
  // ชื่อต้องอยู่ในรายชื่อผู้ต้องมีผล — รายการเดิมของผู้ที่ไม่อยู่ใน Users แล้ว แก้ได้ถ้าไม่เปลี่ยนชื่อ
  const known = pa3Staff_(ss).some(u => u.name === name) || (found && String(found.values[1]).trim() === name);
  if (!name || !known) return { status: 'error', message: 'ไม่พบชื่อนี้ในรายชื่อผู้ต้องมีผลการพิจารณา' };

  const self = found ? String(found.values[0]).trim() : null;   // รายการที่กำลังแก้ (แถวที่ id ว่างไม่นับเป็นตัวเอง)
  const dup = salaryRows_(ss).filter(r => r.name === name && r.term === term && r.year === year && !(self && r.id === self))[0];
  if (dup) return { status: 'error', message: `${name} มีผล${term} ปีงบประมาณ ${year} แล้ว${dup.status === 'ซ่อน' ? ' (ซ่อนอยู่)' : ''} ให้แก้ไขรายการเดิมแทน` };

  let fileUrl = found ? String(found.values[4] || '') : '';
  if (data.fileBase64) {
    if (String(data.fileBase64).length * 0.75 > SALARY_MAX_BYTES) return { status: 'error', message: 'ไฟล์ต้องไม่เกิน 5 MB' };
    const file = saveBase64File_(getFolder_('WeM_SalaryReview_Files'), data.fileBase64, data.fileMimeType || 'application/pdf', `Salary_${year}_${term}_${name}.pdf`);
    fileUrl = fileViewUrl_(file.getId());
  }
  if (!fileUrl) return { status: 'error', message: 'กรุณาแนบไฟล์ผลการพิจารณา (PDF)' };

  const values = [name, term, year, fileUrl, new Date().toISOString()];
  if (found) sheet.getRange(found.row, 2, 1, values.length).setValues([values]);   // ไม่แตะคอลัมน์สถานะ
  else sheet.appendRow([Utilities.getUuid()].concat(values));
  return { status: 'success', message: 'บันทึกข้อมูลสำเร็จ' };
}

// ซ่อน/แสดงรายการ (ไม่ลบแถว) — รายการที่ซ่อน ครูจะไม่เห็น ผู้มีบทบาท salary ยังเห็นและแสดงกลับได้
function handleToggleSalaryReview(data, ss, session) {
  const sheet = ss.getSheetByName('SalaryReview');
  if (!sheet) return { status: 'error', message: 'ไม่พบฐานข้อมูล' };
  const found = salaryFindRow_(sheet, data.id);
  if (found && found.error) return { status: 'error', message: found.error };
  if (!found) return { status: 'error', message: 'ไม่พบข้อมูล' };
  const head = sheet.getRange(1, SALARY_STATUS_COL).getValues()[0][0];
  if (!String(head || '').trim()) sheet.getRange(1, SALARY_STATUS_COL).setValue('status'); // เติมหัวคอลัมน์ให้ชีตเดิม
  const hide = !!data.hidden;
  sheet.getRange(found.row, SALARY_STATUS_COL).setValue(hide ? 'ซ่อน' : '');
  return { status: 'success', message: hide ? 'ซ่อนรายการแล้ว' : 'แสดงรายการแล้ว' };
}
