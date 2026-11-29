// ==========================================
// ระบบผลการพิจารณาเลื่อนเงินเดือน (Salary Review)
// ==========================================
function handleGetSalaryReview(data, ss, session) {
  try {
    let sheet = ss.getSheetByName('SalaryReview');
    if (!sheet) return { status: 'success', data: [] }; // ถ้ายังไม่มีชีทให้ส่งอาเรย์ว่างไปก่อน
    
    const rows = sheet.getDataRange().getValues();
    let records = [];
    const seeAll = hasRole_(session, 'salary'); // ผู้ไม่มีสิทธิ์ salary เห็นเฉพาะของตัวเอง
    
    for (let i = 1; i < rows.length; i++) {
      if (!seeAll && String(rows[i][1]) !== String(session.name)) continue;
      records.push({
        id: rows[i][0],
        name: rows[i][1],
        term: rows[i][2], // ครึ่งปีแรก / ครึ่งปีหลัง
        year: rows[i][3], // ปีงบประมาณ
        pdfUrl: rows[i][4],
        timestamp: rows[i][5]
      });
    }
    return { status: 'success', data: records };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleSaveSalaryReview(data, ss) {
  try {
    let sheet = ss.getSheetByName('SalaryReview');
    if (!sheet) {
      sheet = ss.insertSheet('SalaryReview');
      sheet.appendRow(['id', 'name', 'term', 'year', 'pdfUrl', 'timestamp']);
    }

    let fileUrl = data.existingPdfUrl || "";

    // 🌟 ระบบจัดการอัปโหลดไฟล์ PDF ลง Google Drive
    if (data.fileBase64) {
      const folderIterator = DriveApp.getFoldersByName("WeM_SalaryReview_Files");
      let folder = folderIterator.hasNext() ? folderIterator.next() : DriveApp.createFolder("WeM_SalaryReview_Files");
      try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}
      
      let decodedData = Utilities.base64Decode(data.fileBase64);
      let blob = Utilities.newBlob(decodedData, data.fileMimeType, `Salary_${data.year}_${data.term}_${data.name}.pdf`);
      let file = folder.createFile(blob);
      fileUrl = "https://drive.google.com/file/d/" + file.getId() + "/view";
    }

    const timestamp = new Date().toISOString();

    if (data.id) { // กรณีอัปเดต
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(data.id)) {
          sheet.getRange(i + 1, 2, 1, 5).setValues([[ data.name, data.term, data.year, fileUrl, timestamp ]]);
          break;
        }
      }
    } else { // กรณีเพิ่มใหม่
      const newId = Utilities.getUuid();
      sheet.appendRow([ newId, data.name, data.term, data.year, fileUrl, timestamp ]);
    }
    return { status: 'success', message: 'บันทึกข้อมูลสำเร็จ' };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleDeleteSalaryReview(data, ss) {
  try {
    let sheet = ss.getSheetByName('SalaryReview');
    if (!sheet) return { status: 'error', message: 'ไม่พบฐานข้อมูล' };
    
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(data.id)) {
        sheet.deleteRow(i + 1);
        return { status: 'success', message: 'ลบข้อมูลสำเร็จ' };
      }
    }
    return { status: 'error', message: 'ไม่พบข้อมูลที่ต้องการลบ' };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}