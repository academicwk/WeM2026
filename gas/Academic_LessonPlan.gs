// ==========================================
// ระบบแผนการสอนและบันทึกหลังสอน (ชีต SubjectData, LessonPlans)
// ==========================================
const LESSON_HEADERS = ['รหัสอ้างอิง', 'ชื่อ-สกุล', 'รายวิชา', 'ระดับชั้น', 'หน่วยที่', 'สัปดาห์ที่', 'ลิงก์แผนการสอน', 'ลิงก์บันทึกหลังสอน', 'ชื่อหน่วยการเรียนรู้', 'ชื่อเรื่อง', 'วันเวลาที่บันทึก'];

// ---------- รายวิชา / ระดับชั้น ของครู ----------

function handleSaveSubjectHeader(data, ss) {
  const sheet = getSheet_(ss, 'SubjectData', ['ชื่อ-สกุล', 'รายวิชา', 'ระดับชั้น']);
  const found = findRow_(sheet, r => sameId_(r[0], data.name));
  if (found) sheet.getRange(found.row, 2, 1, 2).setValues([[data.subject, data.grade]]);
  else sheet.appendRow([data.name, data.subject, data.grade]);
  return { status: 'success' };
}

function handleGetSubjectHeader(data, ss) {
  const sheet = ss.getSheetByName('SubjectData');
  const found = sheet && findRow_(sheet, r => sameId_(r[0], data.name));
  return found
    ? { status: 'success', subject: found.values[1], grade: found.values[2] }
    : { status: 'success', subject: '', grade: '' };
}

// ---------- แผนการสอน ----------

// คืนค่าเป็น { unit_1_week_2_plan: ลิงก์, ..._log, ..._unitName, ..._title }
function handleGetLessonPlans(data, ss) {
  let sheet = ss.getSheetByName('LessonPlans');
  if (!sheet) {
    getSheet_(ss, 'LessonPlans', LESSON_HEADERS);
    return { status: 'success', data: {} };
  }
  const uploads = {};
  sheet.getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[1]) !== String(data.name)) return;
    const key = `unit_${r[4]}_week_${r[5]}`;
    uploads[key + '_plan'] = r[6] || '';
    uploads[key + '_log'] = r[7] || '';
    uploads[key + '_unitName'] = r[8] || '';
    uploads[key + '_title'] = r[9] || '';
  });
  return { status: 'success', data: uploads };
}

function handleUploadLessonPlan(data, ss) {
  try {
    const { name, subject, grade, unit, week, fileType, base64, unitName, lessonTitle } = data;
    let sheet = ss.getSheetByName('LessonPlans');
    if (!sheet) {
      sheet = getSheet_(ss, 'LessonPlans', LESSON_HEADERS);
      SpreadsheetApp.flush();
    }

    const isPlan = fileType === 'plan';
    const filename = `Unit${unit}_Week${week}_${isPlan ? 'Plan' : 'Log'}_${name}.pdf`;
    const file = saveBase64File_(getFolder_('WeM_LessonPlans'), base64, base64Mime_(base64, 'application/pdf'), filename);
    const url = fileViewUrl_(file.getId());
    const rowKey = `${name}_${unit}_${week}`;

    const found = findRow_(sheet, r => r[0] === rowKey);
    if (found) {
      sheet.getRange(found.row, 3, 1, 2).setValues([[subject, grade]]);
      if (isPlan) {
        sheet.getRange(found.row, 7).setValue(url);
        sheet.getRange(found.row, 9, 1, 2).setValues([[unitName, lessonTitle]]);
      } else {
        sheet.getRange(found.row, 8).setValue(url);
      }
      sheet.getRange(found.row, 11).setValue(new Date());
    } else {
      sheet.appendRow([rowKey, name, subject, grade, unit, week,
        isPlan ? url : '', fileType === 'log' ? url : '', isPlan ? unitName : '', isPlan ? lessonTitle : '', new Date()]);
    }
    return { status: 'success', fileUrl: url, unitName, lessonTitle };
  } catch (e) {
    return { status: 'error', message: 'ไม่สามารถอัปโหลดไฟล์ได้: ' + e.toString() };
  }
}
