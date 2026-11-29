// ==========================================
// ระบบคลังข้อสอบ (ชีต TestBank)
// ==========================================
const TESTBANK_HEADERS = ['รหัสอ้างอิง', 'ครูประจำวิชา', 'รหัสวิชา', 'รายวิชา', 'ชั้น', 'ประเภทการจัดสอบ', 'รูปแบบข้อสอบ', 'จำนวนข้อ', 'ไฟล์ข้อสอบ', 'จำนวนหน้า', 'สถานะการกลั่นกรอง', 'ความคิดเห็นกรรมการ', 'อัพเดตล่าสุด'];
const TESTBANK_COLUMNS = {
  id: 'รหัสอ้างอิง', grade: 'ชั้น', subjectName: 'รายวิชา', subjectCode: 'รหัสวิชา', examType: 'ประเภทการจัดสอบ',
  examFormat: 'รูปแบบข้อสอบ', questionCount: 'จำนวนข้อ', teacherName: 'ครูประจำวิชา', date: 'อัพเดตล่าสุด', pdfUrl: 'ไฟล์ข้อสอบ',
  pageCount: 'จำนวนหน้า', reviewStatus: 'สถานะการกลั่นกรอง', reviewComment: 'ความคิดเห็นกรรมการ', answerKey: 'เฉลยคำตอบ'
};

const getTestBankSheet = (ss) => getSheet_(ss, 'TestBank', TESTBANK_HEADERS, '#f0fdf4');

// อ่านสวิตช์เปิด-ปิดจากชีต Settings (ไม่มี = เปิด)
function readSwitch_(settingsRows, key) {
  const row = settingsRows.find(r => r[0] === key);
  return row ? (row[1] === true || String(row[1]).toUpperCase() === 'TRUE') : true;
}

function handleGetTestBank(data, ss) {
  const sheet = ss.getSheetByName("TestBank");
  if (!sheet) return { status: 'error', message: "ไม่พบชีท TestBank" };

  // สถานะ "ส่งข้อสอบ" และ "ส่งเฉลย" แยกกัน
  const settingsSheet = ss.getSheetByName("Settings");
  const settingsRows = settingsSheet ? settingsSheet.getDataRange().getValues() : [];
  const testbankStatus = readSwitch_(settingsRows, 'sys_testbank_status');
  const answerkeyStatus = readSwitch_(settingsRows, 'sys_answerkey_status');

  const sheetData = sheet.getDataRange().getValues();
  if (sheetData.length < 2) return { status: 'success', data: [], testbankStatus, answerkeyStatus };

  const table = readByHeaders_(sheetData, TESTBANK_COLUMNS);
  const result = !table.has('id') ? [] : table.rows.filter(r => r.id).map(r => {
    r.reviewStatus = r.reviewStatus || "กำลังกลั่นกรอง";
    return r;
  });
  return { status: 'success', data: result, testbankStatus, answerkeyStatus };
}

function handleUploadTestBankFile(data, ss) {
  const { id, teacherName, base64, pageCount } = data;
  const sheet = getTestBankSheet(ss);
  const file = saveBase64File_(getFolder_('WeM_TestBank'), base64, base64Mime_(base64, 'application/pdf'), `Exam_${teacherName}_${new Date().getTime()}.pdf`);
  const url = fileViewUrl_(file.getId());

  const found = findRow_(sheet, r => sameId_(r[0], id));
  if (!found) return { status: 'error', message: 'ไม่พบรายการข้อสอบ' };
  sheet.getRange(found.row, 9, 1, 3).setValues([[url, pageCount, 'กำลังกลั่นกรอง']]); // ไฟล์, จำนวนหน้า, รีเซ็ตสถานะ
  sheet.getRange(found.row, 13).setValue(new Date());
  return { status: 'success', fileUrl: url, pageCount: pageCount };
}

function handleReviewTestBank(data, ss) {
  const sheet = getTestBankSheet(ss);
  const found = findRow_(sheet, r => sameId_(r[0], data.id));
  if (!found) return { status: 'error', message: 'ไม่พบรายการข้อสอบ' };
  sheet.getRange(found.row, 11, 1, 3).setValues([[data.reviewStatus, data.reviewComment, new Date()]]);
  return { status: 'success' };
}

function handleSaveAnswerKey(data, ss) {
  const sheet = ss.getSheetByName("TestBank");
  if (!sheet) return { status: 'error', message: "ไม่พบชีท TestBank" };

  // หาคอลัมน์ "เฉลยคำตอบ" ถ้ายังไม่มีให้เพิ่มต่อท้าย
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  let col = headers.indexOf("เฉลยคำตอบ");
  if (col === -1) {
    col = headers.length;
    sheet.getRange(1, col + 1).setValue("เฉลยคำตอบ");
  }

  // เทียบรหัสแบบตัดช่องว่างหน้า-หลัง
  const searchId = String(data.id).trim();
  const found = findRow_(sheet, r => String(r[0]).trim() === searchId);
  if (!found) return { status: 'error', message: "ไม่พบข้อมูลข้อสอบรหัส: " + searchId };
  sheet.getRange(found.row, col + 1).setValue(data.answerKeyJson);
  return { status: 'success', message: 'บันทึกเฉลยสำเร็จ' };
}
