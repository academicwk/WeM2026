// ==========================================
// ระบบสื่อการเรียนรู้
// ==========================================

function handleGetMedia(data, ss) {
  try {
    let sheet = ss.getSheetByName('Media');
    if (!sheet) return { status: 'success', data: [] };
    
    const rows = sheet.getDataRange().getValues();
    let userMedia = [];
    
    // ข้ามหัวตาราง (เริ่ม i=1)
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][1] === data.name) {
        userMedia.push({
          id: rows[i][0], name: rows[i][1], semester: rows[i][2], year: rows[i][3],
          subject: rows[i][4], grade: rows[i][5], mediaName: rows[i][6], mediaType: rows[i][7],
          unit: rows[i][8], lesson: rows[i][9], obj1: rows[i][10], obj2: rows[i][11], obj3: rows[i][12],
          plcCycle: rows[i][13], problem: rows[i][14], budget: rows[i][15], materials: rows[i][16],
          benefits: rows[i][17], development: rows[i][18], mediaImgUrl: rows[i][19], usageImgUrl: rows[i][20],
          pdfUrl: rows[i][21], timestamp: rows[i][22]
        });
      }
    }
    return { status: 'success', data: userMedia };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleSaveMedia(data, ss) {
  try {
    let sheet = ss.getSheetByName('Media');
    if (!sheet) {
      sheet = ss.insertSheet('Media');
      sheet.appendRow(['id', 'name', 'semester', 'year', 'subject', 'grade', 'mediaName', 'mediaType', 'unit', 'lesson', 'obj1', 'obj2', 'obj3', 'plcCycle', 'problem', 'budget', 'materials', 'benefits', 'development', 'mediaImgUrl', 'usageImgUrl', 'pdfUrl', 'timestamp']);
    }

    const folderIterator = DriveApp.getFoldersByName("WeM_Media_Files");
    let folder = folderIterator.hasNext() ? folderIterator.next() : DriveApp.createFolder("WeM_Media_Files");
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}

    let mImgUrl = data.existingMediaImg || "";
    let uImgUrl = data.existingUsageImg || "";

// 1. บันทึกรูปภาพลง Drive (ถ้ามีการแนบมาใหม่)
    if (data.mediaImgBase64) {
      const blob = Utilities.newBlob(Utilities.base64Decode(data.mediaImgBase64.split(',')[1]), MimeType.JPEG, `MediaImg_${data.semester}-${data.year}_${data.name}.jpg`);
      mImgUrl = "https://drive.google.com/uc?export=view&id=" + folder.createFile(blob).getId();
    }
    if (data.usageImgBase64) {
      const blob2 = Utilities.newBlob(Utilities.base64Decode(data.usageImgBase64.split(',')[1]), MimeType.JPEG, `UsageImg_${data.semester}-${data.year}_${data.name}.jpg`);
      uImgUrl = "https://drive.google.com/uc?export=view&id=" + folder.createFile(blob2).getId();
    }

    // 2. สร้าง PDF จาก Template
    let generatedPdfUrl = data.existingPdfUrl || ""; 
    const templateId = '1V5z1TS5XfvfFDhkV539KZTmatLywRxakw5K3HNUSg4E'; // ID เทมเพลตของคุณครู
    
    // สำเนาไฟล์เทมเพลตเพื่อเตรียมเขียนข้อมูล
    const templateDoc = DriveApp.getFileById(templateId);
    const newDocFile = templateDoc.makeCopy(`รายงานสื่อ_${data.semester}-${data.year}_${data.mediaName}_${data.name}`, folder);
    const doc = DocumentApp.openById(newDocFile.getId());
    const body = doc.getBody();

    // แทนที่ข้อความทั้งหมด
    body.replaceText('{{name}}', data.name || '-');
    body.replaceText('{{semester}}', data.semester || '-');
    body.replaceText('{{year}}', data.year || '-');
    body.replaceText('{{subject}}', data.subject || '-');
    body.replaceText('{{grade}}', data.grade || '-');
    body.replaceText('{{mediaName}}', data.mediaName || '-');
    body.replaceText('{{mediaType}}', data.mediaType || '-');
    body.replaceText('{{unit}}', data.unit || '-');
    body.replaceText('{{lesson}}', data.lesson || '-');
    body.replaceText('{{obj1}}', data.obj1 || '-');
    body.replaceText('{{obj2}}', data.obj2 || '-');
    body.replaceText('{{obj3}}', data.obj3 || '-');
    body.replaceText('{{plcCycle}}', data.plcCycle || '-');
    body.replaceText('{{problem}}', data.problem || '-');
    body.replaceText('{{budget}}', data.budget || '0');
    body.replaceText('{{materials}}', data.materials || '-');
    body.replaceText('{{benefits}}', data.benefits || '-');
    body.replaceText('{{development}}', data.development || '-');

    // ฟังก์ชันย่อยสำหรับนำรูปภาพเข้าไปเสียบแทนที่ Tag
    function insertImageToDoc(tag, base64, existingUrl) {
      let blobToInsert = null;
      if (base64) {
        blobToInsert = Utilities.newBlob(Utilities.base64Decode(base64.split(',')[1]), MimeType.JPEG);
      } else if (existingUrl && existingUrl.includes('id=')) {
        try {
          let fileId = existingUrl.split('id=')[1].split('&')[0];
          blobToInsert = DriveApp.getFileById(fileId).getBlob();
        } catch(e) {}
      }

      if (blobToInsert) {
        let next = body.findText(tag);
        if (next) {
          let textElement = next.getElement();
          let parent = textElement.getParent().asParagraph();
          let inlineImg = parent.insertInlineImage(0, blobToInsert);
          // จำกัดความกว้างรูปไม่ให้ล้นหน้ากระดาษ (ประมาณ 450 px)
          let w = inlineImg.getWidth(), h = inlineImg.getHeight();
          if(w > 300) { inlineImg.setWidth(300); inlineImg.setHeight(h * (300/w)); }
          textElement.removeFromParent(); // ลบคำว่า {{tag}} ทิ้ง
        }
      }
    }

    insertImageToDoc('{{mediaImg}}', data.mediaImgBase64, mImgUrl);
    insertImageToDoc('{{usageImg}}', data.usageImgBase64, uImgUrl);

    doc.saveAndClose(); // เซฟ Doc ก่อนแปลง

    // 3. แปลง Doc เป็น PDF และลบ Doc ทิ้ง
    const pdfBlob = newDocFile.getAs('application/pdf');
    const pdfFile = folder.createFile(pdfBlob);
    generatedPdfUrl = "https://drive.google.com/file/d/" + pdfFile.getId() + "/view";
    newDocFile.setTrashed(true); // ทิ้งไฟล์ Doc ต้นทางไว้แค่ PDF

    const timestamp = new Date().toISOString();
    
    // 4. บันทึกลงชีต
    if (data.id) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(data.id)) {
          sheet.getRange(i + 1, 3, 1, 21).setValues([[
            data.semester, data.year, data.subject, data.grade, data.mediaName, data.mediaType,
            data.unit, data.lesson, data.obj1, data.obj2, data.obj3, data.plcCycle, data.problem,
            data.budget, data.materials, data.benefits, data.development, mImgUrl, uImgUrl, generatedPdfUrl, timestamp
          ]]);
          break;
        }
      }
    } else {
      const newId = Utilities.getUuid();
      sheet.appendRow([
        newId, data.name, data.semester, data.year, data.subject, data.grade, data.mediaName, data.mediaType,
        data.unit, data.lesson, data.obj1, data.obj2, data.obj3, data.plcCycle, data.problem, data.budget,
        data.materials, data.benefits, data.development, mImgUrl, uImgUrl, generatedPdfUrl, timestamp
      ]);
    }
    return { status: 'success', message: 'บันทึกและสร้าง PDF สำเร็จ' };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleDeleteMedia(data, ss) {
  try {
    let sheet = ss.getSheetByName('Media');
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