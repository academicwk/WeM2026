// ==========================================
// ระบบแผนปฏิบัติการประจำปีการศึกษา และรายงานสรุปผลการดำเนินงานโครงการ
// ------------------------------------------
// ทุกอย่างผูกกับ "ปีการศึกษา" : เตรียมการ → เปิด → ปิด (ปีที่ปิด = อ่านอย่างเดียว)
// ชีต: AP_Years, AP_Projects, AP_Reports, AP_Criteria, AP_Evaluations
// ชีต Project (ระบบเดิม/ระบบอื่นใช้ร่วม) อ่านอย่างเดียว ใช้นำเข้าปี 2568 ครั้งเดียว
// โฟลเดอร์ไฟล์: WeM_ActionPlan
// ==========================================

const AP_STATUS = { PREPARE: 'เตรียมการ', OPEN: 'เปิด', CLOSED: 'ปิด' };

const AP_HEADERS = {
  AP_Years: ['ปีการศึกษา', 'สถานะ', 'เล่มแผนปฏิบัติการ', 'เล่มรวมรายงาน', 'วันที่เปิด', 'วันที่ปิด', 'ผู้แก้ไขล่าสุด', 'วันที่แก้ไข'],
  AP_Projects: ['รหัส', 'ปีการศึกษา', 'กลุ่มงาน', 'ชื่อโครงการ', 'ผู้รับผิดชอบ', 'ตำแหน่งผู้รับผิดชอบ', 'ยุทธศาสตร์', 'กลยุทธ์',
    'รองผู้อำนวยการ', 'ตำแหน่งรองผู้อำนวยการ', 'เดือนเริ่ม', 'ปีเริ่ม', 'เดือนสิ้นสุด', 'ปีสิ้นสุด',
    'หลักการและเหตุผล', 'วัตถุประสงค์', 'เป้าหมายเชิงปริมาณ', 'เป้าหมายเชิงคุณภาพ', 'Plan', 'Do', 'Check', 'Action',
    'งบประมาณ', 'กรรมการ1', 'กรรมการ2', 'กรรมการ3'],
  AP_Reports: ['รหัส', 'ปีการศึกษา', 'ข้อมูลรายงาน (JSON)', 'ไฟล์เล่มรายงาน', 'ไฟล์ผลประเมิน', 'สถานะ', 'วันที่ส่ง', 'ผู้บันทึก', 'วันที่แก้ไข'],
  AP_Criteria: ['ปีการศึกษา', 'เกณฑ์ (JSON)', 'ล็อก', 'ผู้แก้ไข', 'วันที่แก้ไข'],
  AP_Evaluations: ['รหัส', 'ปีการศึกษา', 'กรรมการ', 'ลำดับกรรมการ', 'คะแนน (JSON)', 'ข้อเสนอแนะ', 'วันที่ประเมิน']
};

// สถานะรายงาน (คอลัมน์ "สถานะ" ใน AP_Reports)
const AP_REPORT_STATUS = { DRAFT: 'กำลังกรอก', SUBMITTED: 'ส่งรายงานแล้ว' };

// คืนชีต AP_* พร้อมหัวตาราง: สร้างถ้ายังไม่มี และเติมหัวตารางถ้าชีตว่าง (เช่น ถูกสร้างค้างไว้จากการทำงานที่ถูกตัดกลางคัน)
function apSheet_(ss, name) {
  const headers = AP_HEADERS[name];
  const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sheet;
}

// ปีการศึกษาจากรหัสโครงการ: A6801 → 2568
function apYearFromId_(id) {
  const m = String(id || '').match(/^[A-Za-z]+(\d{2})/);
  return m ? 2500 + parseInt(m[1], 10) : '';
}

// ผู้ใช้เห็นทุกโครงการของปีไหม: สิทธิ์ budget/admin หรือตำแหน่ง ผอ./รอง ผอ.
function apCanSeeAll_(ss, session) {
  if (hasRole_(session, 'budget')) return true;
  const users = ss.getSheetByName('Users');
  if (!users) return false;
  const t = readByHeaders_(users.getDataRange().getValues(), { name: 'Name', position: 'Position' });
  const me = t.rows.find(r => String(r.name).trim() === String(session.name).trim());
  const pos = me ? String(me.position).trim() : '';
  return pos === 'ผู้อำนวยการสถานศึกษา' || pos === 'รองผู้อำนวยการสถานศึกษา';
}

function apRows_(ss, name) {
  const sheet = ss.getSheetByName(name);
  return sheet ? sheet.getDataRange().getValues().slice(1).filter(r => r[0] !== '') : [];
}

// ---------- ปีการศึกษา ----------
function handleGetApYears(data, ss, session) {
  const years = apRows_(ss, 'AP_Years').map(r => ({
    year: Number(r[0]), status: r[1] || AP_STATUS.PREPARE, planPdf: r[2] || '', bookPdf: r[3] || ''
  })).sort((a, b) => b.year - a.year);
  return { status: 'success', data: years, canManage: hasRole_(session, 'budget'), canSeeAll: apCanSeeAll_(ss, session),
    isAdmin: hasRole_(session, 'admin'), legacyImported: apRows_(ss, 'AP_Projects').some(r => Number(r[1]) === 2568) };
}

// เพิ่มปี / เปลี่ยนสถานะ / อัปโหลดเล่มแผนปฏิบัติการ (สิทธิ์ budget)
// ปีที่ปิดแล้ว เปิดกลับได้เฉพาะ admin
function handleSaveApYear(data, ss, session) {
  const year = parseInt(data.year);
  if (!(year >= 2500 && year <= 2700)) return { status: 'error', message: 'กรุณาระบุปีการศึกษาเป็น พ.ศ.' };
  const sheet = apSheet_(ss, 'AP_Years');
  const found = findRow_(sheet, r => Number(r[0]) === year);
  const now = new Date().toISOString();
  const current = found ? (found.values[1] || AP_STATUS.PREPARE) : null;
  const next = data.status || current || AP_STATUS.PREPARE;
  if ([AP_STATUS.PREPARE, AP_STATUS.OPEN, AP_STATUS.CLOSED].indexOf(next) === -1) return { status: 'error', message: 'สถานะไม่ถูกต้อง' };
  if (current === AP_STATUS.CLOSED && next !== AP_STATUS.CLOSED && !hasRole_(session, 'admin')) {
    return { status: 'error', message: 'ปีที่ปิดแล้ว เปิดใหม่ได้เฉพาะผู้ดูแลระบบ' };
  }

  let planUrl = '';
  if (data.base64 && String(data.base64).trim() !== '') {
    planUrl = fileViewUrl_(saveBase64File_(getFolder_('WeM_ActionPlan'), data.base64, MimeType.PDF, `แผนปฏิบัติการประจำปีการศึกษา_${year}.pdf`).getId());
  }

  if (!found) {
    sheet.appendRow([year, next, planUrl, '', next === AP_STATUS.OPEN ? now : '', next === AP_STATUS.CLOSED ? now : '', session.name, now]);
  } else {
    sheet.getRange(found.row, 2).setValue(next);
    if (planUrl) sheet.getRange(found.row, 3).setValue(planUrl);
    if (next !== current && next === AP_STATUS.OPEN) sheet.getRange(found.row, 5).setValue(now);
    if (next !== current && next === AP_STATUS.CLOSED) sheet.getRange(found.row, 6).setValue(now);
    sheet.getRange(found.row, 7, 1, 2).setValues([[session.name, now]]);
  }
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

// ---------- โครงการของปี ----------
// ครู = เฉพาะโครงการที่ตนรับผิดชอบ / budget, admin, ผอ., รอง ผอ. = ทุกโครงการ
function handleGetApProjects(data, ss, session) {
  const year = parseInt(data.year);
  const all = apCanSeeAll_(ss, session);
  const reports = {};
  apRows_(ss, 'AP_Reports').filter(r => Number(r[1]) === year).forEach(r => { reports[String(r[0])] = r; });
  const evalCount = {};
  apRows_(ss, 'AP_Evaluations').filter(r => Number(r[1]) === year).forEach(r => { evalCount[String(r[0])] = (evalCount[String(r[0])] || 0) + 1; });

  const list = apRows_(ss, 'AP_Projects')
    .filter(r => Number(r[1]) === year)
    .filter(r => all || String(r[4]).trim() === String(session.name).trim())
    .map(r => {
      const id = String(r[0]), rep = reports[id], committees = [r[23], r[24], r[25]].filter(String);
      const evaluated = evalCount[id] || 0;
      let status = 'ยังไม่รายงาน';
      if (rep && rep[5] === AP_REPORT_STATUS.DRAFT) status = AP_REPORT_STATUS.DRAFT;
      if (rep && rep[5] === AP_REPORT_STATUS.SUBMITTED) status = AP_REPORT_STATUS.SUBMITTED;
      if (status === AP_REPORT_STATUS.SUBMITTED && evaluated > 0) {
        status = evaluated >= Math.max(committees.length, 1) ? 'ประเมินครบ' : `ประเมินแล้ว ${evaluated}/${committees.length}`;
      }
      return {
        id: id, group: r[2], name: r[3], owner: r[4], budget: r[22], committees: committees,
        status: status, reportUrl: rep ? (rep[3] || '') : '', evalUrl: rep ? (rep[4] || '') : ''
      };
    });
  list.sort((a, b) => a.id.localeCompare(b.id, 'en', { numeric: true }));
  return { status: 'success', data: list, canSeeAll: all };
}

// ---------- เกณฑ์ประเมิน ปีการศึกษา 2568 (ตามแบบประเมินที่ใช้จริง) ----------
function apCriteria2568_() {
  const items = (prefix, texts) => texts.map((t, i) => ({ id: `${prefix}.${i + 1}`, text: t }));
  return {
    scale: 5,
    levels: [
      { min: 4.51, label: 'ดีมาก' }, { min: 3.51, label: 'ดี' }, { min: 2.51, label: 'ปานกลาง' },
      { min: 1.51, label: 'ควรปรับปรุง' }, { min: 0, label: 'ต้องปรับปรุง' }
    ],
    parts: [
      { id: 'p1', title: 'ตอนที่ 1 แบบประเมินโครงการ', summary: 'sum', sections: [
        { id: '1', title: 'ด้านที่ 1 การวางแผน (Plan)', items: items('1', [
          'มีการรวบรวมข้อมูลต่างๆ ประกอบการพิจารณาวางแผน',
          'มีการประชุมวางแผน ปรึกษาหารือในการดำเนินงาน',
          'มีการกำหนดระยะเวลาดำเนินโครงการ/กิจกรรมอย่างชัดเจน',
          'มีการวางแผนการใช้งบประมาณ บุคลากร วัสดุอุปกรณ์ เครื่องมือและเวลาอย่างประหยัดและคุ้มค่าให้บรรลุวัตถุประสงค์และเป้าหมายของโครงการ']) },
        { id: '2', title: 'ด้านที่ 2 การดำเนินงานตามแผน (Do)', items: items('2', [
          'มีการแต่งตั้งคณะกรรมการผู้รับผิดชอบโครงการ/กิจกรรม', 'การดำเนินงานเป็นไปตามขั้นตอน',
          'การดำเนินงานบรรลุวัตถุประสงค์/เป้าหมาย', 'การดำเนินงานตามปฏิทิน', 'การดำเนินงานได้รับความร่วมมือจากทุกฝ่าย',
          'ผู้รับผิดชอบประสานงานกับผู้เกี่ยวข้อง', 'มีการเบิกจ่ายเงินงบประมาณ']) },
        { id: '3', title: 'ด้านที่ 3 การกำกับติดตามตรวจสอบการดำเนินงาน (Check)', items: items('3', [
          'มีการแต่งตั้งคณะกรรมการ/คณะทำงานที่เกี่ยวกับการตรวจสอบ การติดตามและประเมินผล',
          'มีการตรวจสอบ กำกับติดตาม การประเมินผลและรายงานผลการดำเนินโครงการตามระยะเวลาที่กำหนด',
          'มีการกำหนดวิธีการวัด การติดตามและประเมินผลที่เหมาะสมเพื่อนำมาพัฒนาและปรับปรุง',
          'มีการสร้างเครื่องมือการประเมินผลการดำเนินงานที่เหมาะสมและครอบคลุมตัวชี้วัดความสำเร็จ',
          'มีการรวบรวมข้อมูลในการติดตามและประเมินผล', 'มีการวิเคราะห์ผลการดำเนินงาน ปัญหา อุปสรรคเป็นระยะอย่างต่อเนื่อง',
          'มีปฏิทินในการกำกับติดตาม ตรวจสอบงานอย่างชัดเจน']) },
        { id: '4', title: 'ด้านที่ 4 การปรับปรุงแก้ไข (Action)', items: items('4', [
          'มีการรวบรวมข้อมูลเพื่อนำมาปรับปรุงพัฒนาให้ดีขึ้น', 'มีการนำผลการประเมินไปพัฒนาปรับปรุงแก้ไขข้อบกพร่องอย่างต่อเนื่อง']) }
      ] },
      { id: 'p2', title: 'ตอนที่ 2 แบบประเมินความพึงพอใจ', summary: 'mean',
        levels: [{ min: 4.51, label: 'มากที่สุด' }, { min: 3.51, label: 'มาก' }, { min: 2.51, label: 'ปานกลาง' }, { min: 1.51, label: 'น้อย' }, { min: 0, label: 'น้อยที่สุด' }],
        sections: [{ id: 'R', title: 'ความพึงพอใจ', items: items('R', [
          'รูปแบบการดำเนินงานโครงการ/กิจกรรม', 'การประสานงานของผู้รับผิดชอบโครงการกับกลุ่มบริหารงานต่างๆ',
          'ระยะเวลาในการจัดโครงการ/กิจกรรม', 'ใช้งบประมาณ วัสดุอุปกรณ์/เครื่องมืออย่างประหยัดและคุ้มค่า',
          'โครงการ/กิจกรรมก่อให้เกิดประโยชน์ต่อผู้เรียน ครู บุคลากร']) }] }
    ]
  };
}

// ---------- นำเข้าปีการศึกษา 2568 จากชีต Project (อ่านอย่างเดียว) ----------
// รันซ้ำได้: โครงการที่นำเข้าแล้วจะถูกข้าม
function handleImportApLegacy(data, ss, session) {
  // กันกดนำเข้าซ้อนกัน
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { status: 'error', message: 'มีการนำเข้าข้อมูลอยู่ กรุณารอสักครู่แล้วลองใหม่' };
  try {
    return importApLegacy_(ss, session);
  } finally {
    lock.releaseLock();
  }
}

function importApLegacy_(ss, session) {
  // เตรียมชีตทั้ง 5 ก่อน (ซ่อมชีตที่ไม่มีหัวตาราง)
  Object.keys(AP_HEADERS).forEach(name => apSheet_(ss, name));
  const src = ss.getSheetByName('Project');
  if (!src) return { status: 'error', message: 'ไม่พบชีต Project' };
  const values = src.getDataRange().getValues();
  const headers = values[0].map(h => String(h).trim());
  const col = name => headers.indexOf(name);
  const get = (r, name) => { const i = col(name); return i === -1 ? '' : r[i]; };

  const projSheet = apSheet_(ss, 'AP_Projects'), repSheet = apSheet_(ss, 'AP_Reports'), evalSheet = apSheet_(ss, 'AP_Evaluations');
  const existing = {};
  apRows_(ss, 'AP_Projects').forEach(r => { existing[String(r[0])] = true; });
  const now = new Date().toISOString();
  const projRows = [], repRows = [], evalRows = [];

  // คำถามในเกณฑ์ปี 2568 ↔ คอลัมน์คะแนนของระบบเดิม (resultA11 = กรรมการ A ข้อ 1.1, resultAR1 = ความพึงพอใจข้อ 1)
  const crit = apCriteria2568_();
  const itemIds = [];
  crit.parts.forEach(p => p.sections.forEach(s => s.items.forEach(it => itemIds.push(it.id))));
  const legacyKey = (L, itemId) => itemId.charAt(0) === 'R' ? `result${L}R${itemId.split('.')[1]}` : `result${L}${itemId.replace('.', '')}`;

  values.slice(1).forEach(r => {
    const id = String(get(r, 'id')).trim();
    if (!id || existing[id]) return;
    const year = apYearFromId_(id);
    if (year !== 2568) return;
    existing[id] = true;
    projRows.push([id, year, get(r, 'กลุ่มบริหารงาน'), get(r, 'โครงการ/กิจกรรม'), get(r, 'ผู้รับผิดชอบโครงการ'), get(r, 'ตำแหน่งผู้รับผิดชอบ'),
      get(r, 'ยุทธศาสตร์'), get(r, 'กลยุทธ์'), get(r, 'รองผู้อำนวยการ'), get(r, 'ตำแหน่งรองผู้อำนวยการ'),
      get(r, 'เดือนเริ่มต้น'), get(r, 'ปีเริ่มต้น'), get(r, 'เดือนสิ้นสุด'), get(r, 'ปีสิ้นสุด'),
      get(r, 'หลักการและเหตุผล'), get(r, 'วัตถุประสงค์'), get(r, 'เป้าหมายเชิงปริมาณ'), get(r, 'เป้าหมายเชิงคุณภาพ'),
      get(r, 'Plan'), get(r, 'Do'), get(r, 'Check'), get(r, 'Action'), get(r, 'งบประมาณ'),
      get(r, 'คณะกรรมการA'), get(r, 'คณะกรรมการB'), get(r, 'คณะกรรมการC')]);

    const report = {
      legacy: true,
      budgetByYear: [
        { fiscalYear: 2568, planned: get(r, 'งบ68ตั้ง'), used: get(r, 'งบ68ใช้'), remaining: get(r, 'งบ68เหลือ') },
        { fiscalYear: 2569, planned: get(r, 'งบ69ตั้ง'), used: get(r, 'งบ69ใช้'), remaining: get(r, 'งบ69เหลือ') }
      ],
      tools: { quantitative: get(r, 'เครื่องมือเชิงปริมาณ'), qualitative: get(r, 'เครื่องมือเชิงคุณภาพ') },
      analysis: { quantitative: get(r, 'วิเคราะห์เชิงปริมาณ'), qualitative: get(r, 'วิเคราะห์เชิงคุณภาพ') },
      criteria: { quantPass: get(r, 'เกณฑ์บรรลุปริมาณ'), quantFail: get(r, 'เกณฑ์ไม่บรรลุปริมาณ'), qualPass: get(r, 'เกณฑ์บรรลุคุณภาพ'), qualFail: get(r, 'เกณฑ์ไม่บรรลุคุณภาพ') },
      outputs: { quantitative: get(r, 'ผลผลิตเชิงปริมาณ'), qualitative: get(r, 'ผลผลิตเชิงคุณภาพ') },
      problems: get(r, 'ปัญหาและอุปสรรค'), suggestions: get(r, 'ข้อเสนอแนะ'),
      images: [get(r, 'ภาพ1'), get(r, 'ภาพ2'), get(r, 'ภาพ3')].filter(String),
      attachments: { project: get(r, 'สำเนาโครงการ'), order: get(r, 'สำเนาคำสั่ง'), others: get(r, 'เอกสารอื่นๆ'), appendixImage: get(r, 'ภาพผนวก') }
    };
    const submitted = String(get(r, 'สถานะรายงาน')).trim() === 'เสร็จสมบูรณ์' || !!get(r, 'ไฟล์รายงาน');
    repRows.push([id, year, JSON.stringify(report), get(r, 'ไฟล์รายงาน'), get(r, 'ผลการประเมิน'),
      submitted ? AP_REPORT_STATUS.SUBMITTED : '', '', 'นำเข้าจากระบบเดิม', now]);   // ยังไม่ส่ง = สถานะว่าง (ยังไม่รายงาน)

    ['A', 'B', 'C'].forEach((L, i) => {
      const name = String(get(r, 'คณะกรรมการ' + L)).trim();
      const scores = {};
      itemIds.forEach(itemId => { const v = get(r, legacyKey(L, itemId)); if (v !== '' && v !== null) scores[itemId] = Number(v); });
      if (!name || Object.keys(scores).length === 0) return;
      evalRows.push([id, year, name, i + 1, JSON.stringify(scores), get(r, 'Com' + L), '']);
    });
  });

  const append = (sheet, rows) => { if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows); };
  append(projSheet, projRows); append(repSheet, repRows); append(evalSheet, evalRows);

  // เกณฑ์ปี 2568 (ล็อกแล้ว) และปี 2568 = ปิด
  const critSheet = apSheet_(ss, 'AP_Criteria');
  if (!findRow_(critSheet, r => Number(r[0]) === 2568)) critSheet.appendRow([2568, JSON.stringify(crit), true, session.name, now]);
  const yearSheet = apSheet_(ss, 'AP_Years');
  if (!findRow_(yearSheet, r => Number(r[0]) === 2568)) yearSheet.appendRow([2568, AP_STATUS.CLOSED, '', '', '', now, session.name, now]);

  return { status: 'success', message: `นำเข้าโครงการ ${projRows.length} รายการ, ผลประเมิน ${evalRows.length} รายการ`, projects: projRows.length, evaluations: evalRows.length };
}
