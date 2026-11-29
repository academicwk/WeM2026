// ==========================================
// 1. LUNCH PLC
// ==========================================
function handleGetPLCPlanLunch(data, ss) {
  try {
    const { grade } = data;
    let sheet = ss.getSheetByName('PLC_Lunch_Plans');
    if (!sheet) return { status: 'success', data: null };
    
    const range = sheet.getDataRange().getValues();
    let planData = null;
    
    for (let i = range.length - 1; i >= 1; i--) {
      if (String(range[i][2]) === String(grade)) {
        planData = {
          proposer: range[i][1],
          grade: range[i][2],
          members: JSON.parse(range[i][5] || '[]'),
          plans: JSON.parse(range[i][6] || '[]'),
          pdfUrl: range[i][7] || ''
        };
        break;
      }
    }
    return { status: 'success', data: planData };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleSavePLCPlanLunch(data, ss) {
  try {
    const { proposer, grade, members, plans } = data; 
    const TEMPLATE_ID = '1XIEy8rJIlDO0HOof9NS8Dhc8V2DMeagUVwurFiT85ro';

    const folderIterator = DriveApp.getFoldersByName("WeM_PLC_Documents");
    let folder = folderIterator.hasNext() ? folderIterator.next() : DriveApp.createFolder("WeM_PLC_Documents");
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}

    const tempDocFile = DriveApp.getFileById(TEMPLATE_ID).makeCopy(`Temp_${grade}_${proposer}`, folder);
    const tempDoc = DocumentApp.openById(tempDocFile.getId());
    const body = tempDoc.getBody();

    const today = new Date();
    const months = ["มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"];
    const thaiDateStr = `${today.getDate()} ${months[today.getMonth()]} ${today.getFullYear() + 543}`;

    const validMembers = (members || []).filter(m => m && m.trim() !== "");
    let membersText = "";
    validMembers.forEach((m, index) => { membersText += `${index + 1}. ${m}\n`; });

    const safeReplace = (key, value) => {
      const safeValue = (value === null || value === undefined || value === "") ? "-" : String(value);
      body.replaceText(key, safeValue);
    };

    safeReplace('<<DATE>>', thaiDateStr);
    safeReplace('<<PROPOSER>>', proposer);
    safeReplace('<<GRADE>>', grade);
    safeReplace('<<MEMBERS>>', membersText.trim() === "" ? "-" : membersText.trim());

    for (let i = 1; i <= 15; i++) {
      let p = (plans || []).find(x => parseInt(x.week) === i);
      safeReplace(`<<D${i}>>`, p && p.dateThai ? p.dateThai : "-");
      safeReplace(`<<M${i}>>`, p && p.modelTeacher ? p.modelTeacher : "-");
    }

    const arabic = ['0','1','2','3','4','5','6','7','8','9'];
    const thai = ['๐','๑','๒','๓','๔','๕','๖','๗','๘','๙'];
    for (let i = 0; i < arabic.length; i++) { body.replaceText(arabic[i], thai[i]); }

    tempDoc.saveAndClose();

    const pdfBlob = tempDocFile.getAs(MimeType.PDF);
    pdfBlob.setName(`แบบเสนอแผน_Lunch_PLC_${grade}.pdf`); 
    const pdfFile = folder.createFile(pdfBlob);
    const pdfUrl = "https://drive.google.com/file/d/" + pdfFile.getId() + "/view";
    tempDocFile.setTrashed(true);

    let sheet = ss.getSheetByName('PLC_Lunch_Plans');
    if (!sheet) {
      sheet = ss.insertSheet('PLC_Lunch_Plans');
      sheet.appendRow(['วันเวลาที่บันทึก', 'ผู้เสนอคำขอ', 'สายชั้น', 'ผู้บริหาร', 'ผู้เชี่ยวชาญ', 'รายชื่อสมาชิก (JSON)', 'แผนกำหนดการ (JSON)', 'ลิงก์เอกสาร PDF']);
    }
    
    const range = sheet.getDataRange().getValues();
    let foundIndex = -1;
    for (let i = 1; i < range.length; i++) {
      if (String(range[i][2]) === String(grade)) { foundIndex = i + 1; break; }
    }

    if (foundIndex !== -1) {
      sheet.getRange(foundIndex, 1).setValue(new Date());
      sheet.getRange(foundIndex, 2).setValue(proposer);
      sheet.getRange(foundIndex, 6).setValue(JSON.stringify(members));
      sheet.getRange(foundIndex, 7).setValue(JSON.stringify(plans));
      sheet.getRange(foundIndex, 8).setValue(pdfUrl);
    } else {
      sheet.appendRow([ new Date(), proposer, grade, "-", "-", JSON.stringify(members), JSON.stringify(plans), pdfUrl ]);
    }
    return { status: 'success', message: 'สร้าง PDF สำเร็จ', pdfUrl: pdfUrl };
  } catch (error) { return { status: 'error', message: error.toString() }; }
}

// ==========================================
// 2. OPEN CLASS PLC (รูปแบบกลุ่มสาระฯ)
// ==========================================
function handleGetPLCPlanOpenClass(data, ss) {
  try {
    const { proposer } = data; 
    let sheet = ss.getSheetByName('PLC_OpenClass_Plans');
    if (!sheet) return { status: 'success', data: null };
    
    const range = sheet.getDataRange().getValues();
    let planData = null;
    
    for (let i = range.length - 1; i >= 1; i--) {
      if (String(range[i][1]) === String(proposer)) {
        planData = {
          proposer: range[i][1],
          department: range[i][2],
          members: JSON.parse(range[i][3] || '[]'),
          cycles: JSON.parse(range[i][4] || '[]'),
          pdfUrl: range[i][5] || ''
        };
        break;
      }
    }
    return { status: 'success', data: planData };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleSavePLCPlanOpenClass(data, ss) {
  try {
    const { proposer, department, members, cycles } = data; 
    
    // 🌟 ใส่ ID ของ Google Docs Template ตัวใหม่ (สำหรับ Open Class) ตรงนี้ครับ 🌟
    const TEMPLATE_ID = '1Cd6wt9LGqIRgEDD48ATKeC-FaY-ZrEGAZbiggs0fZWA';

    const folderIterator = DriveApp.getFoldersByName("WeM_PLC_Documents");
    let folder = folderIterator.hasNext() ? folderIterator.next() : DriveApp.createFolder("WeM_PLC_Documents");
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}

    const tempDocFile = DriveApp.getFileById(TEMPLATE_ID).makeCopy(`Temp_OC_${department}_${proposer}`, folder);
    const tempDoc = DocumentApp.openById(tempDocFile.getId());
    const body = tempDoc.getBody();

    const today = new Date();
    const months = ["มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"];
    const thaiDateStr = `${today.getDate()} ${months[today.getMonth()]} ${today.getFullYear() + 543}`;

    const validMembers = (members || []).filter(m => m && m.trim() !== "");
    let membersText = "";
    validMembers.forEach((m, index) => { membersText += `${index + 1}. ${m}\n`; });

    const safeReplace = (key, value) => {
      const safeValue = (value === null || value === undefined || value === "") ? "-" : String(value);
      body.replaceText(key, safeValue);
    };

    // แทนที่ข้อมูลส่วนหัว
    safeReplace('<<DATE>>', thaiDateStr);
    safeReplace('<<PROPOSER>>', proposer);
    safeReplace('<<DEPT>>', department);
    safeReplace('<<MEMBERS>>', membersText.trim() === "" ? "-" : membersText.trim());

    // แทนที่ข้อมูล 3 วงรอบ (Cycle)
    for (let i = 1; i <= 3; i++) {
      let c = (cycles || []).find(x => parseInt(x.cycle) === i);
      
      // Plan
      safeReplace(`<<C${i}_P_D>>`, c && c.plan ? c.plan.dateThai : "-");
      safeReplace(`<<C${i}_P_ADMIN>>`, c && c.plan ? c.plan.admin : "-");
      
      // Do
      safeReplace(`<<C${i}_D_D>>`, c && c.do ? c.do.dateThai : "-");
      safeReplace(`<<C${i}_D_PERIOD>>`, c && c.do ? c.do.period : "-");
      safeReplace(`<<C${i}_D_R>>`, c && c.do ? c.do.room : "-");
      safeReplace(`<<C${i}_D_S>>`, c && c.do ? c.do.subject : "-");
      safeReplace(`<<C${i}_D_ADMIN>>`, c && c.do ? c.do.admin : "-");
      
      // See
      safeReplace(`<<C${i}_S_D>>`, c && c.see ? c.see.dateThai : "-");
      safeReplace(`<<C${i}_S_ADMIN>>`, c && c.see ? c.see.admin : "-");
    }

    const arabic = ['0','1','2','3','4','5','6','7','8','9'];
    const thai = ['๐','๑','๒','๓','๔','๕','๖','๗','๘','๙'];
    for (let i = 0; i < arabic.length; i++) { body.replaceText(arabic[i], thai[i]); }

    tempDoc.saveAndClose();

    const pdfBlob = tempDocFile.getAs(MimeType.PDF);
    pdfBlob.setName(`แบบเสนอแผน_OpenClass_${department}_${proposer}.pdf`); 
    const pdfFile = folder.createFile(pdfBlob);
    const pdfUrl = "https://drive.google.com/file/d/" + pdfFile.getId() + "/view";
    tempDocFile.setTrashed(true);

    let sheet = ss.getSheetByName('PLC_OpenClass_Plans');
    if (!sheet) {
      sheet = ss.insertSheet('PLC_OpenClass_Plans');
      sheet.appendRow(['วันเวลาที่บันทึก', 'ผู้เสนอคำขอ', 'กลุ่มสาระฯ', 'รายชื่อสมาชิก (JSON)', 'แผนวงรอบ (JSON)', 'ลิงก์เอกสาร PDF']);
    }
    
    const range = sheet.getDataRange().getValues();
    let foundIndex = -1;
    for (let i = 1; i < range.length; i++) {
      if (String(range[i][1]) === String(proposer)) { foundIndex = i + 1; break; }
    }

    if (foundIndex !== -1) {
      sheet.getRange(foundIndex, 1).setValue(new Date());
      sheet.getRange(foundIndex, 2).setValue(proposer);
      sheet.getRange(foundIndex, 3).setValue(department);
      sheet.getRange(foundIndex, 4).setValue(JSON.stringify(members));
      sheet.getRange(foundIndex, 5).setValue(JSON.stringify(cycles));
      sheet.getRange(foundIndex, 6).setValue(pdfUrl);
    } else {
      sheet.appendRow([ new Date(), proposer, department, JSON.stringify(members), JSON.stringify(cycles), pdfUrl ]);
    }
    return { status: 'success', message: 'สร้าง PDF สำเร็จ', pdfUrl: pdfUrl };
  } catch (error) { return { status: 'error', message: error.toString() }; }
}



// ==========================================
// ระบบบันทึก PLC Logbook
// ==========================================
function handleGetPLCLogbookData(data, ss) {
  try {
    let result = { lunchLogbooks: [], openClassPlans: [], openClassLogbooks: [] };
    
    // ดึงข้อมูล Logbook ของ Lunch
    let lSheet = ss.getSheetByName('Lunch PLC Logbook');
    if (lSheet) {
      let lRows = lSheet.getDataRange().getValues();
      for (let i = 1; i < lRows.length; i++) {
        if (lRows[i][1] === data.grade) {
          result.lunchLogbooks.push({ week: lRows[i][2], pdfUrl: lRows[i][4], imageUrl: lRows[i][5] });
        }
      }
    }

    // ดึงแผนทั้งหมดของกลุ่มสาระ (Open Class)
    let ocSheet = ss.getSheetByName('PLC_OpenClass_Plans');
    if (ocSheet) {
      let ocRows = ocSheet.getDataRange().getValues();
      for (let i = 1; i < ocRows.length; i++) {
        if (ocRows[i][2] === data.department) {
          result.openClassPlans.push({ proposer: ocRows[i][1], cycles: JSON.parse(ocRows[i][4]) });
        }
      }
    }

    // ดึงข้อมูล Logbook ของ Open Class
    let ocLogSheet = ss.getSheetByName('OpenClass PLC Logbook');
    if (ocLogSheet) {
      let ocLogRows = ocLogSheet.getDataRange().getValues();
      for (let i = 1; i < ocLogRows.length; i++) {
        if (ocLogRows[i][1] === data.department) {
          result.openClassLogbooks.push({ proposer: ocLogRows[i][2], cycle: ocLogRows[i][3], step: ocLogRows[i][4], pdfUrl: ocLogRows[i][5], mediaUrl: ocLogRows[i][6] });
        }
      }
    }
    return { status: 'success', data: result };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleSaveLunchLogbook(data, ss) {
  try {
    let sheet = ss.getSheetByName('Lunch PLC Logbook');
    if (!sheet) {
      sheet = ss.insertSheet('Lunch PLC Logbook');
      sheet.appendRow(['ID', 'Grade', 'Week', 'ModelTeacher', 'PdfUrl', 'ImageUrl', 'Timestamp']);
    }

    let folder = DriveApp.getFoldersByName("WeM_PLC_Logbooks").hasNext() ? DriveApp.getFoldersByName("WeM_PLC_Logbooks").next() : DriveApp.createFolder("WeM_PLC_Logbooks");
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}
    
    let pdfUrl = "", imgUrl = "";
    if (data.pdfBase64) {
      let pdfBlob = Utilities.newBlob(Utilities.base64Decode(data.pdfBase64), "application/pdf", `Lunch_${data.grade}_W${data.week}_${data.modelTeacher}.pdf`);
      pdfUrl = "https://drive.google.com/file/d/" + folder.createFile(pdfBlob).getId() + "/view";
    }
    if (data.imgBase64) {
      let imgBlob = Utilities.newBlob(Utilities.base64Decode(data.imgBase64), data.imgMime, `Lunch_${data.grade}_W${data.week}_${data.modelTeacher}.${data.imgMime.split('/')[1]}`);
      imgUrl = "https://drive.google.com/file/d/" + folder.createFile(imgBlob).getId() + "/view";
    }

    const timestamp = new Date().toISOString();
    let rows = sheet.getDataRange().getValues();
    let updated = false;

    for (let i = 1; i < rows.length; i++) {
      if (rows[i][1] === data.grade && String(rows[i][2]) === String(data.week)) {
        sheet.getRange(i + 1, 5, 1, 3).setValues([[ pdfUrl || rows[i][4], imgUrl || rows[i][5], timestamp ]]);
        updated = true; break;
      }
    }

    if (!updated) {
      sheet.appendRow([ Utilities.getUuid(), data.grade, data.week, data.modelTeacher, pdfUrl, imgUrl, timestamp ]);
    }
    return { status: 'success', message: 'บันทึกสำเร็จ' };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleSaveOpenClassLogbook(data, ss) {
  try {
    let sheet = ss.getSheetByName('OpenClass PLC Logbook');
    if (!sheet) {
      sheet = ss.insertSheet('OpenClass PLC Logbook');
      sheet.appendRow(['ID', 'Department', 'Proposer', 'Cycle', 'Step', 'PdfUrl', 'MediaUrl', 'Timestamp']);
    }

    let folder = DriveApp.getFoldersByName("WeM_PLC_Logbooks").hasNext() ? DriveApp.getFoldersByName("WeM_PLC_Logbooks").next() : DriveApp.createFolder("WeM_PLC_Logbooks");
    
    let pdfUrl = "", mediaUrl = data.ytUrl || ""; // ขั้น Do ใช้ Youtube URL
    if (data.pdfBase64) {
      let pdfBlob = Utilities.newBlob(Utilities.base64Decode(data.pdfBase64), "application/pdf", `OC_${data.proposer}_C${data.cycle}_${data.step}.pdf`);
      pdfUrl = "https://drive.google.com/file/d/" + folder.createFile(pdfBlob).getId() + "/view";
    }
    if (data.imgBase64) {
      let imgBlob = Utilities.newBlob(Utilities.base64Decode(data.imgBase64), data.imgMime, `OC_${data.proposer}_C${data.cycle}_${data.step}.${data.imgMime.split('/')[1]}`);
      mediaUrl = "https://drive.google.com/file/d/" + folder.createFile(imgBlob).getId() + "/view";
    }

    const timestamp = new Date().toISOString();
    let rows = sheet.getDataRange().getValues();
    let updated = false;

    for (let i = 1; i < rows.length; i++) {
      if (rows[i][2] === data.proposer && String(rows[i][3]) === String(data.cycle) && rows[i][4] === data.step) {
        sheet.getRange(i + 1, 6, 1, 3).setValues([[ pdfUrl || rows[i][5], mediaUrl || rows[i][6], timestamp ]]);
        updated = true; break;
      }
    }

    if (!updated) {
      sheet.appendRow([ Utilities.getUuid(), data.department, data.proposer, data.cycle, data.step, pdfUrl, mediaUrl, timestamp ]);
    }
    return { status: 'success', message: 'บันทึกสำเร็จ' };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}

function handleGetAllPLCTrackingData(ss) {
  try {
    let lunchPlans = [];
    let lunchLogbooks = [];
    let ocPlans = [];
    let ocLogbooks = [];

    let s1 = ss.getSheetByName('PLC_Lunch_Plans');
    if (s1) {
      let rows = s1.getDataRange().getValues();
      for(let i=1; i<rows.length; i++) {
         lunchPlans.push({
            grade: rows[i][2],
            proposer: rows[i][1],
            plans: JSON.parse(rows[i][6] || "[]")
         });
      }
    }

    let s2 = ss.getSheetByName('Lunch PLC Logbook');
    if (s2) {
      let rows = s2.getDataRange().getValues();
      for(let i=1; i<rows.length; i++) {
         lunchLogbooks.push({
            grade: rows[i][1],
            week: rows[i][2],
            pdfUrl: rows[i][4]
         });
      }
    }

    let s3 = ss.getSheetByName('PLC_OpenClass_Plans');
    if (s3) {
      let rows = s3.getDataRange().getValues();
      for(let i=1; i<rows.length; i++) {
         ocPlans.push({
            department: rows[i][2],
            proposer: rows[i][1],
            cycles: JSON.parse(rows[i][4] || "[]")
         });
      }
    }

    let s4 = ss.getSheetByName('OpenClass PLC Logbook');
    if (s4) {
      let rows = s4.getDataRange().getValues();
      for(let i=1; i<rows.length; i++) {
         ocLogbooks.push({
            department: rows[i][1],
            proposer: rows[i][2],
            cycle: rows[i][3],
            step: rows[i][4],
            pdfUrl: rows[i][5],
            mediaUrl: rows[i][6]
         });
      }
    }

    return { status: 'success', data: { lunchPlans, lunchLogbooks, ocPlans, ocLogbooks } };
  } catch(e) {
    return { status: 'error', message: e.toString() };
  }
}