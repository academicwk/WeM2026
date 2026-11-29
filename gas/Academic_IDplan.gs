function handleGetIDPlan(data, ss) {
  try {
    let sheet = ss.getSheetByName('IDPlan');
    if (!sheet) return { status: 'success', data: [] };
    
    const rows = sheet.getDataRange().getValues();
    let userIDPlan = [];
    
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][1] === data.name) {
        userIDPlan.push({
          // ขยับ Index เพราะเพิ่ม group เข้ามา
          id: rows[i][0], name: rows[i][1], year: rows[i][2], position: rows[i][3], group: rows[i][4], expLevel: rows[i][5],
          c1_1: rows[i][6], c1_2: rows[i][7], c1_3: rows[i][8], c1_4: rows[i][9], c1_5: rows[i][10], c1_6: rows[i][11], c1_7: rows[i][12], c1_8: rows[i][13],
          c2_1: rows[i][14], c2_2: rows[i][15], c2_3: rows[i][16], c2_4: rows[i][17],
          c3_1: rows[i][18], c3_2: rows[i][19], c3_3: rows[i][20],
          p1Topic: rows[i][21], p1Method: rows[i][22], p1Source: rows[i][23], p1Start: rows[i][24], p1End: rows[i][25],
          p2Topic: rows[i][26], p2Method: rows[i][27], p2Source: rows[i][28], p2Start: rows[i][29], p2End: rows[i][30],
          p3Topic: rows[i][31], p3Method: rows[i][32], p3Agency: rows[i][33], p3Start: rows[i][34], p3End: rows[i][35],
          pdfUrl: rows[i][36], timestamp: rows[i][37]
        });
      }
    }
    return { status: 'success', data: userIDPlan };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleSaveIDPlan(data, ss) {
  try {
    let sheet = ss.getSheetByName('IDPlan');
    if (!sheet) {
      sheet = ss.insertSheet('IDPlan');
      sheet.appendRow([
        'id', 'name', 'year', 'position', 'group', 'expLevel',
        'c1_1', 'c1_2', 'c1_3', 'c1_4', 'c1_5', 'c1_6', 'c1_7', 'c1_8',
        'c2_1', 'c2_2', 'c2_3', 'c2_4',
        'c3_1', 'c3_2', 'c3_3',
        'p1Topic', 'p1Method', 'p1Source', 'p1Start', 'p1End',
        'p2Topic', 'p2Method', 'p2Source', 'p2Start', 'p2End',
        'p3Topic', 'p3Method', 'p3Agency', 'p3Start', 'p3End', 
        'pdfUrl', 'timestamp'
      ]);
    }

    const folderIterator = DriveApp.getFoldersByName("WeM_IDPlan_Files");
    let folder = folderIterator.hasNext() ? folderIterator.next() : DriveApp.createFolder("WeM_IDPlan_Files");
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}

    let generatedPdfUrl = data.existingPdfUrl || ""; 
    const templateId = '1UzNu4lWdUw4r7-pZQp81FXmMMbhMDmCqdhMY2di9KCk'; 
    
    try {
      const templateDoc = DriveApp.getFileById(templateId);
      const newDocFile = templateDoc.makeCopy(`ID_Plan_${data.year}_${data.name}`, folder);
      const doc = DocumentApp.openById(newDocFile.getId());
      const body = doc.getBody();

      body.replaceText('{{name}}', data.name || '-');
      body.replaceText('{{year}}', data.year || '-');
      body.replaceText('{{position}}', data.position || '-');
      body.replaceText('{{group}}', data.group || '-'); // 🌟 เพิ่ม Tag กลุ่มสาระการเรียนรู้
      body.replaceText('{{expLevel}}', data.expLevel || '-');

      // 15 ตัวชี้วัด
      for(let i=1; i<=8; i++) body.replaceText(`{{c1_${i}}}`, data[`c1_${i}`] || '-');
      for(let i=1; i<=4; i++) body.replaceText(`{{c2_${i}}}`, data[`c2_${i}`] || '-');
      for(let i=1; i<=3; i++) body.replaceText(`{{c3_${i}}}`, data[`c3_${i}`] || '-');
      
      body.replaceText('{{p1Topic}}', data.p1Topic || '-');
      body.replaceText('{{p1Method}}', data.p1Method || '-');
      body.replaceText('{{p1Source}}', data.p1Source || '-');
      body.replaceText('{{p1Start}}', data.p1StartThai || data.p1Start || '-');
      body.replaceText('{{p1End}}', data.p1EndThai || data.p1End || '-');

      body.replaceText('{{p2Topic}}', data.p2Topic || '-');
      body.replaceText('{{p2Method}}', data.p2Method || '-');
      body.replaceText('{{p2Source}}', data.p2Source || '-');
      body.replaceText('{{p2Start}}', data.p2StartThai || data.p2Start || '-');
      body.replaceText('{{p2End}}', data.p2EndThai || data.p2End || '-');

      body.replaceText('{{p3Topic}}', data.p3Topic || '-');
      body.replaceText('{{p3Method}}', data.p3Method || '-');
      body.replaceText('{{p3Agency}}', data.p3Agency || '-');
      body.replaceText('{{p3Start}}', data.p3StartThai || data.p3Start || '-');
      body.replaceText('{{p3End}}', data.p3EndThai || data.p3End || '-');

      doc.saveAndClose();

      const pdfBlob = newDocFile.getAs('application/pdf');
      const pdfFile = folder.createFile(pdfBlob);
      generatedPdfUrl = "https://drive.google.com/file/d/" + pdfFile.getId() + "/view";
      newDocFile.setTrashed(true); 
    } catch(err) { console.log("Template ID Plan Error: " + err); }

    const timestamp = new Date().toISOString();
    
    if (data.id) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(data.id)) {
          sheet.getRange(i + 1, 3, 1, 36).setValues([[ // 🌟 ปรับเป็น 36 คอลัมน์
            data.year, data.position, data.group, data.expLevel,
            data.c1_1, data.c1_2, data.c1_3, data.c1_4, data.c1_5, data.c1_6, data.c1_7, data.c1_8,
            data.c2_1, data.c2_2, data.c2_3, data.c2_4,
            data.c3_1, data.c3_2, data.c3_3,
            data.p1Topic, data.p1Method, data.p1Source, data.p1Start, data.p1End,
            data.p2Topic, data.p2Method, data.p2Source, data.p2Start, data.p2End,
            data.p3Topic, data.p3Method, data.p3Agency, data.p3Start, data.p3End,
            generatedPdfUrl, timestamp
          ]]);
          break;
        }
      }
    } else {
      const newId = Utilities.getUuid();
      sheet.appendRow([
        newId, data.name, data.year, data.position, data.group, data.expLevel,
        data.c1_1, data.c1_2, data.c1_3, data.c1_4, data.c1_5, data.c1_6, data.c1_7, data.c1_8,
        data.c2_1, data.c2_2, data.c2_3, data.c2_4,
        data.c3_1, data.c3_2, data.c3_3,
        data.p1Topic, data.p1Method, data.p1Source, data.p1Start, data.p1End,
        data.p2Topic, data.p2Method, data.p2Source, data.p2Start, data.p2End,
        data.p3Topic, data.p3Method, data.p3Agency, data.p3Start, data.p3End,
        generatedPdfUrl, timestamp
      ]);
    }
    return { status: 'success', message: 'บันทึกสำเร็จ' };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleDeleteIDPlan(data, ss) {
  try {
    let sheet = ss.getSheetByName('IDPlan');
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