// ==========================================
// ระบบที่อ่านข้อมูลอย่างเดียว: หลักสูตรสถานศึกษา, รายงานการเยี่ยมบ้าน, บริหารโครงการ
// ข้อมูลกรอกในชีตโดยตรง ระบบหาคอลัมน์จากชื่อหัวตาราง (สลับลำดับคอลัมน์ได้)
// ==========================================

// อ่านชีตตามชื่อหัวตาราง แล้วคัดเฉพาะแถวที่ keep(row) เป็นจริง
function readReport_(ss, sheetName, columns, keep) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { status: 'error', message: `ไม่พบชีท ${sheetName} ในฐานข้อมูล` };
  const sheetData = sheet.getDataRange().getValues();
  if (sheetData.length < 2) return { status: 'success', data: [] };
  const table = readByHeaders_(sheetData, columns);
  return { status: 'success', data: table.rows.filter(r => keep(r, table)) };
}

function handleGetCurriculumData(data, ss) {
  return readReport_(ss, 'Curriculum',
    { name: 'ชื่อหลักสูตร', level: 'ระดับการศึกษา', year: 'พุทธศักราช', pdfUrl: 'ไฟล์หลักสูตร' },
    (r, t) => t.has('name') && r.name);
}

// เฉพาะนักเรียนที่ครูผู้ใช้งานเป็นผู้เยี่ยม
function handleGetSiteVisit(data, ss) {
  const result = readReport_(ss, 'SiteVisit', {
    studentId: 'รหัสนักเรียน', studentNumber: 'เลขที่', prefix: 'คำนำหน้า', firstName: 'ชื่อ', lastName: 'นามสกุล',
    visitFormat: 'รูปแบบการเยี่ยมบ้าน', pdfUrl: 'ลิงก์ไฟล์ PDF', teacher: 'ชื่อ-สกุล ครูผู้เยี่ยม'
  }, (r, t) => t.has('teacher') && r.teacher === data.teacherName);
  if (result.data) result.data.forEach(r => delete r.teacher);
  return result;
}

// เฉพาะโครงการที่ผู้ใช้งานเป็นผู้รับผิดชอบ
function handleGetProjectData(data, ss) {
  const result = readReport_(ss, 'Project', {
    group: 'กลุ่มบริหารงาน', projectName: 'โครงการ/กิจกรรม', reportUrl: 'ไฟล์รายงาน', evalUrl: 'ผลการประเมิน', owner: 'ผู้รับผิดชอบโครงการ'
  }, (r, t) => t.has('owner') && String(r.owner).trim() === String(data.teacherName).trim());
  if (result.data) result.data.forEach(r => delete r.owner);
  return result;
}
