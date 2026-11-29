// ==========================================
// ระบบ PLC: Lunch PLC (สายชั้น) และ Open Class PLC (กลุ่มสาระฯ)
// ชีต: PLC_Lunch_Plans, PLC_OpenClass_Plans, Lunch PLC Logbook, OpenClass PLC Logbook
// ==========================================
const PLC_LUNCH_TEMPLATE_ID = '1XIEy8rJIlDO0HOof9NS8Dhc8V2DMeagUVwurFiT85ro';
const PLC_OPENCLASS_TEMPLATE_ID = '1Cd6wt9LGqIRgEDD48ATKeC-FaY-ZrEGAZbiggs0fZWA';
const PLC_LUNCH_HEADERS = ['วันเวลาที่บันทึก', 'ผู้เสนอคำขอ', 'สายชั้น', 'ผู้บริหาร', 'ผู้เชี่ยวชาญ', 'รายชื่อสมาชิก (JSON)', 'แผนกำหนดการ (JSON)', 'ลิงก์เอกสาร PDF'];
const PLC_OC_HEADERS = ['วันเวลาที่บันทึก', 'ผู้เสนอคำขอ', 'กลุ่มสาระฯ', 'รายชื่อสมาชิก (JSON)', 'แผนวงรอบ (JSON)', 'ลิงก์เอกสาร PDF'];

// ---------- ส่วนที่ใช้ร่วมกัน ----------

// แทนที่ <<KEY>> ด้วยค่า (ค่าว่างใช้ '-')
function plcReplace_(body, key, value) {
  body.replaceText(key, (value === null || value === undefined || value === "") ? "-" : String(value));
}

// รายชื่อสมาชิกเป็นบรรทัด "1. ชื่อ"
function memberLines_(members) {
  const text = (members || []).filter(m => m && m.trim() !== "").map((m, i) => `${i + 1}. ${m}`).join('\n').trim();
  return text === "" ? "-" : text;
}

// หาแผนล่าสุด (ไล่จากล่างขึ้นบน) ที่คอลัมน์ col ตรงกับ value
function findLatestRow_(sheet, col, value) {
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][col]) === String(value)) return rows[i];
  }
  return null;
}

// สร้าง PDF จากเทมเพลต PLC: เติมข้อมูล + แปลงเลขเป็นเลขไทย
function plcPdf_(templateId, copyName, pdfName, fill) {
  return templateToPdf_(templateId, getFolder_('WeM_PLC_Documents'), copyName, body => {
    fill(body);
    toThaiDigits_(body);
  }, pdfName);
}

// ---------- 1. Lunch PLC ----------

function handleGetPLCPlanLunch(data, ss) {
  const sheet = ss.getSheetByName('PLC_Lunch_Plans');
  const r = sheet && findLatestRow_(sheet, 2, data.grade);
  return { status: 'success', data: !r ? null : {
    proposer: r[1], grade: r[2], members: JSON.parse(r[5] || '[]'), plans: JSON.parse(r[6] || '[]'), pdfUrl: r[7] || ''
  } };
}

function handleSavePLCPlanLunch(data, ss) {
  const { proposer, grade, members, plans } = data;
  const pdfUrl = plcPdf_(PLC_LUNCH_TEMPLATE_ID, `Temp_${grade}_${proposer}`, `แบบเสนอแผน_Lunch_PLC_${grade}.pdf`, body => {
    plcReplace_(body, '<<DATE>>', thaiDate_(new Date()));
    plcReplace_(body, '<<PROPOSER>>', proposer);
    plcReplace_(body, '<<GRADE>>', grade);
    plcReplace_(body, '<<MEMBERS>>', memberLines_(members));
    for (let i = 1; i <= 15; i++) {
      const p = (plans || []).find(x => parseInt(x.week) === i);
      plcReplace_(body, `<<D${i}>>`, p && p.dateThai ? p.dateThai : "-");
      plcReplace_(body, `<<M${i}>>`, p && p.modelTeacher ? p.modelTeacher : "-");
    }
  });

  const sheet = getSheet_(ss, 'PLC_Lunch_Plans', PLC_LUNCH_HEADERS);
  const found = findRow_(sheet, r => sameId_(r[2], grade));
  if (found) {
    sheet.getRange(found.row, 1, 1, 2).setValues([[new Date(), proposer]]);
    sheet.getRange(found.row, 6, 1, 3).setValues([[JSON.stringify(members), JSON.stringify(plans), pdfUrl]]);
  } else {
    sheet.appendRow([new Date(), proposer, grade, "-", "-", JSON.stringify(members), JSON.stringify(plans), pdfUrl]);
  }
  return { status: 'success', message: 'สร้าง PDF สำเร็จ', pdfUrl: pdfUrl };
}

// ---------- 2. Open Class PLC ----------

function handleGetPLCPlanOpenClass(data, ss) {
  const sheet = ss.getSheetByName('PLC_OpenClass_Plans');
  const r = sheet && findLatestRow_(sheet, 1, data.proposer);
  return { status: 'success', data: !r ? null : {
    proposer: r[1], department: r[2], members: JSON.parse(r[3] || '[]'), cycles: JSON.parse(r[4] || '[]'), pdfUrl: r[5] || ''
  } };
}

function handleSavePLCPlanOpenClass(data, ss) {
  const { proposer, department, members, cycles } = data;
  const pdfUrl = plcPdf_(PLC_OPENCLASS_TEMPLATE_ID, `Temp_OC_${department}_${proposer}`, `แบบเสนอแผน_OpenClass_${department}_${proposer}.pdf`, body => {
    plcReplace_(body, '<<DATE>>', thaiDate_(new Date()));
    plcReplace_(body, '<<PROPOSER>>', proposer);
    plcReplace_(body, '<<DEPT>>', department);
    plcReplace_(body, '<<MEMBERS>>', memberLines_(members));
    // 6 วงรอบ (ภาคเรียนที่ 1: วงรอบ 1–3, ภาคเรียนที่ 2: วงรอบ 4–6) แต่ละวงรอบมีขั้น Plan / Do / See
    for (let i = 1; i <= 6; i++) {
      const c = (cycles || []).find(x => parseInt(x.cycle) === i);
      const plan = c && c.plan, act = c && c.do, see = c && c.see;
      plcReplace_(body, `<<C${i}_P_D>>`, plan ? plan.dateThai : "-");
      plcReplace_(body, `<<C${i}_P_ADMIN>>`, plan ? plan.admin : "-");
      plcReplace_(body, `<<C${i}_D_D>>`, act ? act.dateThai : "-");
      plcReplace_(body, `<<C${i}_D_PERIOD>>`, act ? act.period : "-");
      plcReplace_(body, `<<C${i}_D_R>>`, act ? act.room : "-");
      plcReplace_(body, `<<C${i}_D_S>>`, act ? act.subject : "-");
      plcReplace_(body, `<<C${i}_D_ADMIN>>`, act ? act.admin : "-");
      plcReplace_(body, `<<C${i}_S_D>>`, see ? see.dateThai : "-");
      plcReplace_(body, `<<C${i}_S_ADMIN>>`, see ? see.admin : "-");
    }
  });

  const sheet = getSheet_(ss, 'PLC_OpenClass_Plans', PLC_OC_HEADERS);
  const values = [new Date(), proposer, department, JSON.stringify(members), JSON.stringify(cycles), pdfUrl];
  const found = findRow_(sheet, r => sameId_(r[1], proposer));
  if (found) sheet.getRange(found.row, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);
  return { status: 'success', message: 'สร้าง PDF สำเร็จ', pdfUrl: pdfUrl };
}

// ---------- 3. Logbook ----------

// อ่านทุกแถว (ข้ามหัวตาราง) ของชีต ถ้าไม่มีชีตคืน []
function plcRows_(ss, name) {
  const sheet = ss.getSheetByName(name);
  return sheet ? sheet.getDataRange().getValues().slice(1) : [];
}

function handleGetPLCLogbookData(data, ss) {
  return { status: 'success', data: {
    lunchLogbooks: plcRows_(ss, 'Lunch PLC Logbook').filter(r => r[1] === data.grade)
      .map(r => ({ week: r[2], pdfUrl: r[4], imageUrl: r[5] })),
    openClassPlans: plcRows_(ss, 'PLC_OpenClass_Plans').filter(r => r[2] === data.department)
      .map(r => ({ proposer: r[1], cycles: JSON.parse(r[4]) })),
    openClassLogbooks: plcRows_(ss, 'OpenClass PLC Logbook').filter(r => r[1] === data.department)
      .map(r => ({ proposer: r[2], cycle: r[3], step: r[4], pdfUrl: r[5], mediaUrl: r[6] }))
  } };
}

// บันทึกไฟล์ PDF และรูป (ถ้ามี) ของ Logbook คืน { pdfUrl, imgUrl }
function saveLogbookFiles_(data, baseName, share) {
  const folder = getFolder_('WeM_PLC_Logbooks', share);
  const out = { pdfUrl: "", imgUrl: "" };
  if (data.pdfBase64) out.pdfUrl = fileViewUrl_(saveBase64File_(folder, data.pdfBase64, "application/pdf", baseName + '.pdf').getId());
  if (data.imgBase64) out.imgUrl = fileViewUrl_(saveBase64File_(folder, data.imgBase64, data.imgMime, baseName + '.' + data.imgMime.split('/')[1]).getId());
  return out;
}

function handleSaveLunchLogbook(data, ss) {
  const sheet = getSheet_(ss, 'Lunch PLC Logbook', ['ID', 'Grade', 'Week', 'ModelTeacher', 'PdfUrl', 'ImageUrl', 'Timestamp']);
  const files = saveLogbookFiles_(data, `Lunch_${data.grade}_W${data.week}_${data.modelTeacher}`);
  const timestamp = new Date().toISOString();

  const found = findRow_(sheet, r => r[1] === data.grade && sameId_(r[2], data.week));
  if (found) sheet.getRange(found.row, 5, 1, 3).setValues([[files.pdfUrl || found.values[4], files.imgUrl || found.values[5], timestamp]]);
  else sheet.appendRow([Utilities.getUuid(), data.grade, data.week, data.modelTeacher, files.pdfUrl, files.imgUrl, timestamp]);
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

function handleSaveOpenClassLogbook(data, ss) {
  const sheet = getSheet_(ss, 'OpenClass PLC Logbook', ['ID', 'Department', 'Proposer', 'Cycle', 'Step', 'PdfUrl', 'MediaUrl', 'Timestamp']);
  const files = saveLogbookFiles_(data, `OC_${data.proposer}_C${data.cycle}_${data.step}`, false);
  const mediaUrl = files.imgUrl || data.ytUrl || ""; // ขั้น Do ใช้ลิงก์ YouTube
  const timestamp = new Date().toISOString();

  const found = findRow_(sheet, r => r[2] === data.proposer && sameId_(r[3], data.cycle) && r[4] === data.step);
  if (found) sheet.getRange(found.row, 6, 1, 3).setValues([[files.pdfUrl || found.values[5], mediaUrl || found.values[6], timestamp]]);
  else sheet.appendRow([Utilities.getUuid(), data.department, data.proposer, data.cycle, data.step, files.pdfUrl, mediaUrl, timestamp]);
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

// ---------- 4. กำกับติดตาม (ภาพรวมทุกสายชั้น/กลุ่มสาระฯ) ----------

function handleGetAllPLCTrackingData(ss) {
  return { status: 'success', data: {
    lunchPlans: plcRows_(ss, 'PLC_Lunch_Plans').map(r => ({ grade: r[2], proposer: r[1], plans: JSON.parse(r[6] || "[]") })),
    lunchLogbooks: plcRows_(ss, 'Lunch PLC Logbook').map(r => ({ grade: r[1], week: r[2], pdfUrl: r[4] })),
    ocPlans: plcRows_(ss, 'PLC_OpenClass_Plans').map(r => ({ department: r[2], proposer: r[1], cycles: JSON.parse(r[4] || "[]") })),
    ocLogbooks: plcRows_(ss, 'OpenClass PLC Logbook').map(r => ({ department: r[1], proposer: r[2], cycle: r[3], step: r[4], pdfUrl: r[5], mediaUrl: r[6] }))
  } };
}
