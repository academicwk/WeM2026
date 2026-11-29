// ==========================================
// ระบบวิจัยเชิงปฏิบัติการในชั้นเรียน
// ==========================================

function handleGetResearch(data, ss) {
  try {
    let sheet = ss.getSheetByName('Research');
    if (!sheet) return { status: 'success', data: [] };
    
    const rows = sheet.getDataRange().getValues();
    let userResearch = [];
    
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][1] === data.name) {
        userResearch.push({
          id: rows[i][0],
          name: rows[i][1],
          semester: rows[i][2],
          year: rows[i][3],
          title: rows[i][4],
          pdfUrl: rows[i][5],
          timestamp: rows[i][6]
        });
      }
    }
    return { status: 'success', data: userResearch };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

function handleSaveResearch(data, ss) {
  try {
    let sheet = ss.getSheetByName('Research');
    if (!sheet) {
      sheet = ss.insertSheet('Research');
      sheet.appendRow(['id', 'name', 'semester', 'year', 'title', 'pdfUrl', 'timestamp']);
    }

    let fileUrl = data.existingPdfUrl || "";
    
    // ถ้ามีการแนบไฟล์มาใหม่ ให้บันทึกลง Drive
    if (data.base64 && data.base64.trim() !== "") {
      const folderIterator = DriveApp.getFoldersByName("WeM_Research");
      let folder = folderIterator.hasNext() ? folderIterator.next() : DriveApp.createFolder("WeM_Research");
      try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}
      
      const blob = Utilities.newBlob(Utilities.base64Decode(data.base64.split(',')[1]), MimeType.PDF, data.filename);
      const file = folder.createFile(blob);
      fileUrl = "https://drive.google.com/file/d/" + file.getId() + "/view";
    }

    const timestamp = new Date().toISOString();
    
    if (data.id) {
      // โหมดแก้ไข
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(data.id)) {
          sheet.getRange(i + 1, 3).setValue(data.semester);
          sheet.getRange(i + 1, 4).setValue(data.year);
          sheet.getRange(i + 1, 5).setValue(data.title);
          if (fileUrl) sheet.getRange(i + 1, 6).setValue(fileUrl);
          sheet.getRange(i + 1, 7).setValue(timestamp);
          break;
        }
      }
    } else {
      // โหมดเพิ่มใหม่
      const newId = Utilities.getUuid();
      sheet.appendRow([newId, data.name, data.semester, data.year, data.title, fileUrl, timestamp]);
    }

    return { status: 'success', message: 'บันทึกสำเร็จ' };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

// ฟังก์ชันลบข้อมูลวิจัย
function handleDeleteResearch(data, ss) {
  try {
    let sheet = ss.getSheetByName('Research');
    if (!sheet) return { status: 'error', message: 'ไม่พบฐานข้อมูล' };
    
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(data.id)) {
        sheet.deleteRow(i + 1); // ลบบรรทัดนั้นทิ้ง
        return { status: 'success', message: 'ลบข้อมูลสำเร็จ' };
      }
    }
    return { status: 'error', message: 'ไม่พบข้อมูลที่ต้องการลบ' };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}