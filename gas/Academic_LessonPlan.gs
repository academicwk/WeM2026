function handleSaveSubjectHeader(data, ss) {
  const { name, subject, grade } = data;
  let sheetHeader = ss.getSheetByName('SubjectData');
  if(!sheetHeader) sheetHeader = ss.insertSheet('SubjectData').appendRow(['ชื่อ-สกุล', 'รายวิชา', 'ระดับชั้น']);
  
  const range = sheetHeader.getDataRange().getValues();
  let found = false;
  for(let i=1; i<range.length; i++) {
    if(String(range[i][0]) === String(name)) {
      sheetHeader.getRange(i+1, 2).setValue(subject);
      sheetHeader.getRange(i+1, 3).setValue(grade);
      found = true; break;
    }
  }
  if(!found) sheetHeader.appendRow([name, subject, grade]);
  return { status: 'success' };
}

function handleGetSubjectHeader(data, ss) {
  const { name } = data;
  let sheetHeader = ss.getSheetByName('SubjectData');
  if(sheetHeader) {
    const range = sheetHeader.getDataRange().getValues();
    for(let i=1; i<range.length; i++) {
      if(String(range[i][0]) === String(name)) {
        return { status: 'success', subject: range[i][1], grade: range[i][2] };
      }
    }
  }
  return { status: 'success', subject: '', grade: '' };
}

function handleGetLessonPlans(data, ss) {
  const { name } = data;
  let sheetPlans = ss.getSheetByName('LessonPlans');
  
  if (!sheetPlans) {
    sheetPlans = ss.insertSheet('LessonPlans');
    sheetPlans.appendRow(['รหัสอ้างอิง', 'ชื่อ-สกุล', 'รายวิชา', 'ระดับชั้น', 'หน่วยที่', 'สัปดาห์ที่', 'ลิงก์แผนการสอน', 'ลิงก์บันทึกหลังสอน', 'ชื่อหน่วยการเรียนรู้', 'ชื่อเรื่อง', 'วันเวลาที่บันทึก']);
    return { status: 'success', data: {} };
  }
  
  const plansRange = sheetPlans.getDataRange().getValues();
  let userUploads = {};
  
  for (let i = 1; i < plansRange.length; i++) {
    if (String(plansRange[i][1]) === String(name)) {
      const unit = plansRange[i][4]; 
      const week = plansRange[i][5]; 
      userUploads[`unit_${unit}_week_${week}_plan`] = plansRange[i][6] || '';
      userUploads[`unit_${unit}_week_${week}_log`] = plansRange[i][7] || '';
      userUploads[`unit_${unit}_week_${week}_unitName`] = plansRange[i][8] || '';
      userUploads[`unit_${unit}_week_${week}_title`] = plansRange[i][9] || '';
    }
  }
  return { status: 'success', data: userUploads };
}

function handleUploadLessonPlan(data, ss) {
  try {
    const { name, subject, grade, unit, week, fileType, base64, unitName, lessonTitle } = data;
    let sheetPlans = ss.getSheetByName('LessonPlans');
    
    if (!sheetPlans) {
      sheetPlans = ss.insertSheet('LessonPlans');
      sheetPlans.appendRow(['รหัสอ้างอิง', 'ชื่อ-สกุล', 'รายวิชา', 'ระดับชั้น', 'หน่วยที่', 'สัปดาห์ที่', 'ลิงก์แผนการสอน', 'ลิงก์บันทึกหลังสอน', 'ชื่อหน่วยการเรียนรู้', 'ชื่อเรื่อง', 'วันเวลาที่บันทึก']);
      SpreadsheetApp.flush();
    }

    const folderIterator = DriveApp.getFoldersByName("WeM_LessonPlans");
    let folder = folderIterator.hasNext() ? folderIterator.next() : DriveApp.createFolder("WeM_LessonPlans");
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}

    const typeStr = fileType === 'plan' ? 'Plan' : 'Log';
    const sysFilename = `Unit${unit}_Week${week}_${typeStr}_${name}.pdf`;

    // 🌟 ส่วนที่แก้ไข: ดักจับและทำความสะอาด Base64 ให้ถูกต้องเสมอ
    let mimeType = 'application/pdf';
    let base64Data = base64;
    if (base64.indexOf('base64,') !== -1) {
      mimeType = base64.substring(base64.indexOf(':') + 1, base64.indexOf(';'));
      base64Data = base64.split('base64,')[1];
    }
    
    // แปลงไฟล์และบันทึกลง Drive
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, sysFilename);
    const file = folder.createFile(blob);
    
    const directUrl = "https://drive.google.com/file/d/" + file.getId() + "/view";
    const rowKey = `${name}_${unit}_${week}`;
    const plansRange = sheetPlans.getDataRange().getValues();
    let foundIndex = -1;

    for (let i = 1; i < plansRange.length; i++) {
      if (plansRange[i][0] === rowKey) {
        foundIndex = i + 1;
        break;
      }
    }

    if (foundIndex !== -1) {
      sheetPlans.getRange(foundIndex, 3).setValue(subject);
      sheetPlans.getRange(foundIndex, 4).setValue(grade);
      
      if (fileType === 'plan') {
        sheetPlans.getRange(foundIndex, 7).setValue(directUrl);
        sheetPlans.getRange(foundIndex, 9).setValue(unitName);
        sheetPlans.getRange(foundIndex, 10).setValue(lessonTitle);
      } else {
        sheetPlans.getRange(foundIndex, 8).setValue(directUrl);
      }
      sheetPlans.getRange(foundIndex, 11).setValue(new Date()); 
    } else {
      sheetPlans.appendRow([
        rowKey, name, subject, grade, unit, week, 
        fileType === 'plan' ? directUrl : '', 
        fileType === 'log' ? directUrl : '', 
        fileType === 'plan' ? unitName : '', 
        fileType === 'plan' ? lessonTitle : '', 
        new Date()
      ]);
    }

    return { status: 'success', fileUrl: directUrl, unitName, lessonTitle };
  } catch (e) {
    return { status: 'error', message: 'ไม่สามารถอัปโหลดไฟล์ได้: ' + e.toString() };
  }
}