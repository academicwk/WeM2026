// ==========================================
// ระบบคลังข้อสอบ (Test Bank)
// ==========================================
function getTestBankSheet(ss) {
  let sheet = ss.getSheetByName('TestBank');
  if (!sheet) {
    sheet = ss.insertSheet('TestBank');
    sheet.appendRow(['รหัสอ้างอิง', 'ครูประจำวิชา', 'รหัสวิชา', 'รายวิชา', 'ชั้น', 'ประเภทการจัดสอบ', 'รูปแบบข้อสอบ', 'จำนวนข้อ', 'ไฟล์ข้อสอบ', 'จำนวนหน้า', 'สถานะการกลั่นกรอง', 'ความคิดเห็นกรรมการ', 'อัพเดตล่าสุด']);
    sheet.getRange("A1:M1").setBackground("#f0fdf4").setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function handleGetTestBank(data, ss) {
  try {
    const sheet = ss.getSheetByName("TestBank");
    if (!sheet) return { status: 'error', message: "ไม่พบชีท TestBank" };
    
    // 🌟 ดึงสถานะแยกกัน ระหว่าง "ส่งข้อสอบ" และ "ส่งเฉลย"
    const settingsSheet = ss.getSheetByName("Settings");
    let testbankStatus = true; 
    let answerkeyStatus = true; 
    if (settingsSheet) {
      const sData = settingsSheet.getDataRange().getValues();
      const statusRow = sData.find(r => r[0] === 'sys_testbank_status');
      if (statusRow) testbankStatus = (statusRow[1] === true || String(statusRow[1]).toUpperCase() === 'TRUE');
      
      const ansRow = sData.find(r => r[0] === 'sys_answerkey_status');
      if (ansRow) answerkeyStatus = (ansRow[1] === true || String(ansRow[1]).toUpperCase() === 'TRUE');
    }

    const sheetData = sheet.getDataRange().getValues();
    if (sheetData.length < 2) return { status: 'success', data: [], testbankStatus: testbankStatus, answerkeyStatus: answerkeyStatus };
    
    const headers = sheetData[0].map(h => String(h).trim());
    const rows = sheetData.slice(1);
    
    const idxId = headers.indexOf("รหัสอ้างอิง");
    const idxUploader = headers.indexOf("ครูประจำวิชา");
    const idxSubjectCode = headers.indexOf("รหัสวิชา");
    const idxSubject = headers.indexOf("รายวิชา");
    const idxGrade = headers.indexOf("ชั้น");
    const idxType = headers.indexOf("ประเภทการจัดสอบ");
    const idxFormat = headers.indexOf("รูปแบบข้อสอบ");
    const idxQCount = headers.indexOf("จำนวนข้อ");
    const idxPdf = headers.indexOf("ไฟล์ข้อสอบ");
    const idxPages = headers.indexOf("จำนวนหน้า");
    const idxStatus = headers.indexOf("สถานะการกลั่นกรอง");
    const idxComment = headers.indexOf("ความคิดเห็นกรรมการ");
    const idxDate = headers.indexOf("อัพเดตล่าสุด");
    const idxAnsKey = headers.indexOf("เฉลยคำตอบ");

    let result = [];
    rows.forEach(row => {
      if (idxId !== -1 && row[idxId]) {
        result.push({
          id: row[idxId],
          grade: idxGrade !== -1 ? row[idxGrade] : "",
          subjectName: idxSubject !== -1 ? row[idxSubject] : "",
          subjectCode: idxSubjectCode !== -1 ? row[idxSubjectCode] : "",
          examType: idxType !== -1 ? row[idxType] : "",
          examFormat: idxFormat !== -1 ? row[idxFormat] : "",
          questionCount: idxQCount !== -1 ? row[idxQCount] : "",
          teacherName: idxUploader !== -1 ? row[idxUploader] : "",
          date: idxDate !== -1 ? row[idxDate] : "",
          pdfUrl: idxPdf !== -1 ? row[idxPdf] : "",
          pageCount: idxPages !== -1 ? row[idxPages] : "",
          reviewStatus: idxStatus !== -1 && row[idxStatus] ? row[idxStatus] : "กำลังกลั่นกรอง",
          reviewComment: idxComment !== -1 ? row[idxComment] : "",
          answerKey: idxAnsKey !== -1 ? row[idxAnsKey] : "" 
        });
      }
    });
    
    // ส่งสถานะกลับไปหน้าเว็บด้วย
    return { status: 'success', data: result, testbankStatus: testbankStatus, answerkeyStatus: answerkeyStatus };
  } catch (error) {
    return { status: 'error', message: error.toString() };
  }
}

function handleUploadTestBankFile(data, ss) {
  try {
    const { id, teacherName, base64, filename, pageCount } = data;
    const sheet = getTestBankSheet(ss);
    
    // จัดการ Base64
    let mimeType = 'application/pdf';
    let base64Data = base64;
    if (base64.indexOf('base64,') !== -1) {
      mimeType = base64.substring(base64.indexOf(':') + 1, base64.indexOf(';'));
      base64Data = base64.split('base64,')[1];
    }
    
    const folderIterator = DriveApp.getFoldersByName("WeM_TestBank");
    let folder = folderIterator.hasNext() ? folderIterator.next() : DriveApp.createFolder("WeM_TestBank");
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}
    
    const sysFilename = `Exam_${teacherName}_${new Date().getTime()}.pdf`;
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, sysFilename);
    const file = folder.createFile(blob);
    const directUrl = "https://drive.google.com/file/d/" + file.getId() + "/view";
    
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sheet.getRange(i + 1, 9).setValue(directUrl); // อัปเดตไฟล์
        sheet.getRange(i + 1, 10).setValue(pageCount); // อัปเดตจำนวนหน้า
        sheet.getRange(i + 1, 11).setValue('กำลังกลั่นกรอง'); // รีเซ็ตสถานะเมื่ออัปโหลดใหม่
        sheet.getRange(i + 1, 13).setValue(new Date()); // อัปเดตเวลา
        return { status: 'success', fileUrl: directUrl, pageCount: pageCount };
      }
    }
    return { status: 'error', message: 'ไม่พบรายการข้อสอบ' };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleReviewTestBank(data, ss) {
  try {
    const sheet = getTestBankSheet(ss);
    const { id, reviewStatus, reviewComment } = data;
    
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sheet.getRange(i + 1, 11).setValue(reviewStatus);
        sheet.getRange(i + 1, 12).setValue(reviewComment);
        sheet.getRange(i + 1, 13).setValue(new Date());
        return { status: 'success' };
      }
    }
    return { status: 'error', message: 'ไม่พบรายการข้อสอบ' };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

// 🌟 ฟังก์ชันบันทึกเฉลยข้อสอบ (อัปเดตป้องกันหา ID ไม่เจอ)
function handleSaveAnswerKey(data, ss) {
  try {
    const sheet = ss.getSheetByName("TestBank");
    if (!sheet) return { status: 'error', message: "ไม่พบชีท TestBank" };
    
    // ดึง Header เพื่อหาคอลัมน์ "เฉลยคำตอบ"
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    let idxAnsKey = headers.indexOf("เฉลยคำตอบ");
    
    // ถ้ายังไม่มีคอลัมน์เฉลยคำตอบ ให้สร้างใหม่ต่อท้าย
    if (idxAnsKey === -1) {
      idxAnsKey = headers.length;
      sheet.getRange(1, idxAnsKey + 1).setValue("เฉลยคำตอบ");
    }
    
    // 🌟 ดึงค่า ID ในคอลัมน์แรกทั้งหมด แล้วแปลงเป็นข้อความ + ตัดช่องว่างทิ้ง
    const idColValues = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues().flat().map(v => String(v).trim());
    
    // แปลง ID ที่ส่งมาจากหน้าเว็บให้เป็นข้อความ + ตัดช่องว่างทิ้งเหมือนกัน
    const searchId = String(data.id).trim();
    
    // ค้นหาบรรทัด
    const rowIndex = idColValues.indexOf(searchId);
    
    if (rowIndex === -1) return { status: 'error', message: "ไม่พบข้อมูลข้อสอบรหัส: " + searchId };
    
    // บันทึกข้อมูลเฉลยลงในบรรทัดที่เจอ
    sheet.getRange(rowIndex + 2, idxAnsKey + 1).setValue(data.answerKeyJson);
    
    return { status: 'success', message: 'บันทึกเฉลยสำเร็จ' };
  } catch (error) {
    return { status: 'error', message: error.toString() };
  }
}