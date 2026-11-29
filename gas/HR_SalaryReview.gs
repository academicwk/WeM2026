// ==========================================
// ระบบผลการพิจารณาเลื่อนเงินเดือน (ชีต SalaryReview)
// ==========================================
const SALARY_FIELDS = ['id', 'name', 'term', 'year', 'pdfUrl', 'timestamp']; // term = ครึ่งปีแรก / ครึ่งปีหลัง, year = ปีงบประมาณ

function handleGetSalaryReview(data, ss, session) {
  const sheet = ss.getSheetByName('SalaryReview');
  if (!sheet) return { status: 'success', data: [] };
  const seeAll = hasRole_(session, 'salary'); // ผู้ไม่มีสิทธิ์ salary เห็นเฉพาะของตัวเอง
  const rows = sheet.getDataRange().getValues().slice(1);
  return { status: 'success', data: rows.filter(r => seeAll || String(r[1]) === String(session.name)).map(r => rowToObject_(r, SALARY_FIELDS)) };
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

function handleDeleteSalaryReview(data, ss) {
  return deleteById_(ss, 'SalaryReview', data.id);
}
