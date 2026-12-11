// ==========================================
// ระบบ QA - ประกันคุณภาพภายใน (ชีต Pre-QA)
// ==========================================

function handleSavePreQA(data, ss, session) {
  if (session && !hasRole_(session, 'qa') && !qaSectionOn_(ss, 'preiqa')) return { status: 'error', message: 'Pre-iQA ยังไม่เปิดให้ใช้งาน' };
  const sheet = getSheet_(ss, 'Pre-QA', ['Timestamp', 'Username', 'Name', 'Level', 'Standard_1', 'Standard_2', 'Standard_3'], '#f3e8ff');
  const pick = i => data.selections[i] ? `${data.selections[i].id} ${data.selections[i].text}` : "";
  const values = [new Date().toLocaleString('th-TH'), data.username, data.name, data.level, pick(0), pick(1), pick(2)];

  // เคยส่งแล้วให้ทับข้อมูลเดิม
  const found = findRow_(sheet, r => sameId_(r[1], data.username));
  if (found) sheet.getRange(found.row, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

function handleGetPreQAData(data, ss) {
  const sheet = ss.getSheetByName('Pre-QA');
  const found = sheet && findRow_(sheet, r => sameId_(r[1], data.username));
  return { status: 'success', data: found ? found.values.slice(4, 7).filter(v => v) : [] };
}

// ==========================================
// iQA1 - การออกแบบการจัดเก็บรวบรวมข้อมูล (แยกตามปีการศึกษา)
// ------------------------------------------
// ปีการศึกษา: เตรียมการ → เปิด → ปิด (ปีที่ปิด = อ่านอย่างเดียว)
// ชีต: QA_Years, QA_Indicators (ตัวชี้วัด + ผู้รับผิดชอบ ตัวชี้วัดละ 1 คน), QA_Designs (แบบออกแบบเป็น JSON)
// ผู้จัดการ: บทบาท qa (admin ผ่านทุกบทบาท) — ครูเห็นและกรอกเฉพาะตัวชี้วัดที่ตนรับผิดชอบ
// ไม่ลบแถว: ตัวชี้วัดที่ไม่ใช้ใช้สถานะ "ซ่อน"
// โฟลเดอร์ไฟล์เครื่องมือ: WeM_QA
// ==========================================

const QA_STATUS = { PREPARE: 'เตรียมการ', OPEN: 'เปิด', CLOSED: 'ปิด' };
const QA_DESIGN_STATUS = { DRAFT: 'ร่าง', SUBMITTED: 'ส่งแล้ว' };
const QA_LEVELS = ['ขั้นพื้นฐาน', 'ปฐมวัย'];
const QA_FOLDER = 'WeM_QA';
const QA_HEADERS = {
  QA_Years: ['ปีการศึกษา', 'สถานะ', 'ผู้แก้ไขล่าสุด', 'วันที่แก้ไข'],
  QA_Indicators: ['ปีการศึกษา', 'ระดับ', 'รหัส', 'ตัวชี้วัด', 'ผู้รับผิดชอบ', 'สถานะ', 'ผู้แก้ไขล่าสุด', 'วันที่แก้ไข', 'ประเภท'],
  QA_Designs: ['ปีการศึกษา', 'ระดับ', 'รหัส', 'ข้อมูลแบบออกแบบ (JSON)', 'สถานะ', 'ผู้บันทึก', 'วันที่บันทึก', 'วันที่ส่ง'],
  // โครงสร้างรายวิชาสำหรับมาตรฐานฯ ประเภทผลสัมฤทธิ์ — ไม่ลบแถว วิชาที่นำออกใช้สถานะ "ยกเลิก"
  // ห้อง (คอลัมน์ 9): ว่าง = ทุกห้องของชั้น / "ป.1/1, ป.1/2" = เฉพาะห้องที่ระบุ
  QA_Subjects: ['ปีการศึกษา', 'ชั้น', 'รหัสวิชา', 'ชื่อวิชา', 'มาตรฐาน', 'สถานะ', 'ผู้แก้ไขล่าสุด', 'วันที่แก้ไข', 'ห้อง']
};
// ชื่อมาตรฐานตามระดับ (ใช้แสดงหัวข้อกลุ่ม)
const QA_STANDARDS = {
  'ปฐมวัย': { 1: 'คุณภาพของเด็ก', 2: 'กระบวนการบริหารและการจัดการ', 3: 'กระบวนการจัดการเรียนการสอนที่เน้นเด็กเป็นสำคัญ' },
  'ขั้นพื้นฐาน': { 1: 'คุณภาพของผู้เรียน', 2: 'กระบวนการบริหารและการจัดการ', 3: 'กระบวนการจัดการเรียนการสอนที่เน้นผู้เรียนเป็นสำคัญ' }
};

// ประเภทมาตรฐานฯ: percent = ร้อยละ, score = คะแนน T-Score, quality = เชิงคุณภาพ (เกณฑ์การดำเนินงาน 5 ข้อ)
// achievement = ผลสัมฤทธิ์รายวิชา (ร้อยละของผลการเรียนระดับ 3 ขึ้นไปทุกรายวิชาในกลุ่มสาระ ตามโครงสร้างรายวิชา)
// คอลัมน์ "ประเภท" ว่าง = ระบบเดาจากข้อความ / qa กำหนดเองได้
const QA_TYPES = ['percent', 'score', 'quality', 'achievement'];
const QA_QUALITY_ITEMS = 5;
const QA_SUBJECT_GRADES = ['ป.1', 'ป.2', 'ป.3', 'ป.4', 'ป.5', 'ป.6'];
function qaType_(code, text, set) {
  if (QA_TYPES.indexOf(String(set)) !== -1) return String(set);
  const t = String(text || '');
  if (String(code).split('.')[0] === '1' && /ผลสัมฤทธิ์ทางการเรียน/.test(t)) return 'achievement';
  if (/ร้อยละ/.test(t)) return 'percent';
  if (/T-?Score|คะแนน/i.test(t)) return 'score';
  if (String(code).split('.')[0] === '2' || /ระดับ/.test(t)) return 'quality';
  return 'percent';
}
// ค่าเป้าหมายจากข้อความ เช่น "ร้อยละ 82", "T-Score ตั้งแต่ 50 คะแนนขึ้นไป", "ระดับยอดเยี่ยม"
function qaTarget_(type, text) {
  const t = String(text || '');
  let m;
  if ((type === 'percent' || type === 'achievement') && (m = t.match(/ร้อยละ\s*(\d+(?:\.\d+)?)/))) return 'ร้อยละ ' + m[1];
  if (type === 'score' && (m = t.match(/ตั้งแต่\s*(\d+(?:\.\d+)?)\s*คะแนน/))) return 'T-Score ตั้งแต่ ' + m[1] + ' คะแนนขึ้นไป';
  if (type === 'quality' && (m = t.match(/ระดับ\s*(ยอดเยี่ยม|ดีเลิศ|ดีมาก|ดี)/))) return 'ระดับ' + m[1];
  return '';
}

// กลุ่มเป้าหมายกำหนดตามมาตรฐาน (PR #51): มาตรฐานที่ 1 = ผู้เรียน (ขั้นพื้นฐาน) / เด็ก (ปฐมวัย), มาตรฐานที่ 3 = ครู
// มาตรฐานที่ 2 = ผู้รับผิดชอบพิมพ์เอง (คืน '')
function qaTargetGroup_(level, code, grades) {
  const std = String(code).split('.')[0];
  if (std === '3') return 'ครู';
  if (std !== '1') return '';
  const who = String(level) === 'ปฐมวัย' ? 'เด็ก' : 'ผู้เรียน';
  return (grades || []).length ? who + ' ชั้น ' + grades.join(', ') : who;
}

// คืนชีต QA_* พร้อมหัวตาราง (สร้างถ้ายังไม่มี / เติมหัวตารางถ้าชีตว่าง)
function qaSheet_(ss, name) {
  const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sheet.getLastRow() === 0) sheet.appendRow(QA_HEADERS[name]);
  return sheet;
}
function qaRows_(ss, name) {
  const sheet = ss.getSheetByName(name);
  return sheet ? sheet.getDataRange().getValues().slice(1).filter(r => r[0] !== '') : [];
}
const qaSame_ = (a, b) => String(a).trim() === String(b).trim();
const qaNow_ = () => Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm');
function qaYearStatus_(ss, year) {
  const r = qaRows_(ss, 'QA_Years').find(x => qaSame_(x[0], year));
  return r ? String(r[1]) : '';
}
// รหัสตัวชี้วัดเรียงตามตัวเลข: 1.2.10 อยู่หลัง 1.2.9
function qaCodeKey_(code) {
  return String(code).split('.').map(n => ('000' + (parseInt(n, 10) || 0)).slice(-3)).join('.');
}

// ---------- ปีการศึกษา ----------
function handleGetQaYears(data, ss, session) {
  const years = qaRows_(ss, 'QA_Years').map(r => ({ year: Number(r[0]), status: String(r[1]) }))
    .sort((a, b) => b.year - a.year);
  return { status: 'success', data: years, canManage: hasRole_(session, 'qa'), standards: QA_STANDARDS };
}

// สร้างปีใหม่ / เปลี่ยนสถานะ (qa) — เปิดปีที่ปิดแล้วกลับมาได้เฉพาะ admin
function handleSaveQaYear(data, ss, session) {
  const year = parseInt(data.year, 10);
  const next = String(data.status || QA_STATUS.PREPARE);
  if (!(year >= 2560 && year <= 2700)) return { status: 'error', message: 'ปีการศึกษาไม่ถูกต้อง' };
  if (Object.values(QA_STATUS).indexOf(next) === -1) return { status: 'error', message: 'สถานะไม่ถูกต้อง' };
  const sheet = qaSheet_(ss, 'QA_Years');
  const found = findRow_(sheet, r => qaSame_(r[0], year));
  if (found && String(found.values[1]) === QA_STATUS.CLOSED && next !== QA_STATUS.CLOSED && !hasRole_(session, 'admin')) {
    return { status: 'error', message: 'ปีที่ปิดแล้ว เปิดใหม่ได้เฉพาะผู้ดูแลระบบ' };
  }
  const row = [year, next, session.name, qaNow_()];
  if (found) sheet.getRange(found.row, 1, 1, row.length).setValues([row]);
  else sheet.appendRow(row);
  return { status: 'success', message: 'บันทึกแล้ว' };
}

// ---------- ตัวชี้วัด ----------
// qa: ทุกตัวชี้วัดของปี (รวมที่ซ่อน) / ครู: เฉพาะที่ตนรับผิดชอบและไม่ซ่อน
// แต่ละรายการแนบสถานะแบบออกแบบ (ยังไม่เริ่ม / ร่าง / ส่งแล้ว)
function handleGetQaIndicators(data, ss, session) {
  const year = parseInt(data.year, 10);
  const manage = hasRole_(session, 'qa');
  const designs = {};
  qaRows_(ss, 'QA_Designs').filter(r => qaSame_(r[0], year)).forEach(r => {
    designs[r[1] + '|' + r[2]] = { status: String(r[4]), editor: String(r[5]), savedAt: String(r[6]), submittedAt: String(r[7]) };
  });
  const list = qaRows_(ss, 'QA_Indicators').filter(r => qaSame_(r[0], year))
    .filter(r => manage || (qaSame_(r[4], session.name) && String(r[5]) !== 'ซ่อน'))
    .map(r => {
      const d = designs[r[1] + '|' + r[2]];
      const type = qaType_(r[2], r[3], r[8]);
      return { level: String(r[1]), code: String(r[2]), text: String(r[3]), owner: String(r[4]), hidden: String(r[5]) === 'ซ่อน',
        type: type, typeSet: QA_TYPES.indexOf(String(r[8])) !== -1 ? String(r[8]) : '', target: qaTarget_(type, r[3]),
        design: d ? d.status : '', editor: d ? d.editor : '', savedAt: d ? d.savedAt : '' };
    })
    .sort((a, b) => QA_LEVELS.indexOf(a.level) - QA_LEVELS.indexOf(b.level) || (qaCodeKey_(a.code) < qaCodeKey_(b.code) ? -1 : 1));
  const st = qaYearStatus_(ss, year);
  return { status: 'success', data: list, yearStatus: st, canManage: manage,
    canEditIndicators: manage && !!st && st !== QA_STATUS.CLOSED };
}

// เพิ่ม/แก้ไขตัวชี้วัดหลายรายการ (วางจาก Excel หรือแก้ทีละรายการ) — จับคู่ด้วย ปี + ระดับ + รหัส ไม่ลบรายการเดิม
// rows: [{ level, code, text, owner, hidden }] (ไม่ส่ง text/owner/hidden = คงค่าเดิม)
function handleSaveQaIndicators(data, ss, session) {
  const year = parseInt(data.year, 10);
  const st = qaYearStatus_(ss, year);
  if (!st) return { status: 'error', message: 'ยังไม่ได้สร้างปีการศึกษา ' + year };
  if (st === QA_STATUS.CLOSED) return { status: 'error', message: 'ปีการศึกษานี้ปิดแล้ว แก้ไขไม่ได้' };
  const rows = Array.isArray(data.rows) ? data.rows : [];
  if (!rows.length) return { status: 'error', message: 'ไม่มีรายการ' };
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (QA_LEVELS.indexOf(String(r.level)) === -1) return { status: 'error', message: `แถวที่ ${i + 1}: ระดับต้องเป็น ขั้นพื้นฐาน หรือ ปฐมวัย` };
    if (r.type !== undefined && r.type !== '' && QA_TYPES.indexOf(String(r.type)) === -1) return { status: 'error', message: `แถวที่ ${i + 1}: ประเภทไม่ถูกต้อง` };
    if (!/^\d+(\.\d+)+$/.test(String(r.code || '').trim())) return { status: 'error', message: `แถวที่ ${i + 1}: รหัสมาตรฐานการศึกษาของสถานศึกษาไม่ถูกต้อง` };
  }
  const sheet = qaSheet_(ss, 'QA_Indicators');
  // ชีตที่สร้างก่อนมีคอลัมน์ "ประเภท" → เติมหัวคอลัมน์ท้าย
  if (sheet.getLastColumn() < QA_HEADERS.QA_Indicators.length) sheet.getRange(1, QA_HEADERS.QA_Indicators.length).setValue('ประเภท');
  const all = sheet.getDataRange().getValues();
  const index = {};
  for (let i = 1; i < all.length; i++) if (qaSame_(all[i][0], year)) index[all[i][1] + '|' + all[i][2]] = i + 1;
  const now = qaNow_();
  let added = 0, updated = 0;
  rows.forEach(r => {
    const code = String(r.code).trim(), key = r.level + '|' + code, at = index[key];
    if (at) {
      const old = all[at - 1];
      const row = [old[0], old[1], old[2],
        r.text !== undefined ? String(r.text).trim() : old[3],
        r.owner !== undefined ? String(r.owner).trim() : old[4],
        r.hidden !== undefined ? (r.hidden ? 'ซ่อน' : '') : old[5], session.name, now,
        r.type !== undefined ? String(r.type) : (old[8] || '')];
      sheet.getRange(at, 1, 1, row.length).setValues([row]);
      updated++;
    } else {
      sheet.appendRow([year, r.level, code, String(r.text || '').trim(), String(r.owner || '').trim(), r.hidden ? 'ซ่อน' : '', session.name, now, String(r.type || '')]);
      index[key] = sheet.getLastRow();
      added++;
    }
  });
  return { status: 'success', message: `เพิ่ม ${added} รายการ แก้ไข ${updated} รายการ`, added: added, updated: updated };
}

// ---------- แบบออกแบบการเก็บข้อมูล ----------
// สิทธิ์ต่อหนึ่งตัวชี้วัด: ผู้รับผิดชอบ (หรือ admin) แก้ได้เมื่อปี "เปิด" / qa ดูได้ทุกตัว
function qaDesignCtx_(ss, session, data) {
  const year = parseInt(data.year, 10), level = String(data.level || ''), code = String(data.code || '').trim();
  const ind = qaRows_(ss, 'QA_Indicators').find(r => qaSame_(r[0], year) && qaSame_(r[1], level) && qaSame_(r[2], code));
  if (!ind) return { error: 'ไม่พบมาตรฐานการศึกษาของสถานศึกษานี้' };
  const isOwner = qaSame_(ind[4], session.name);
  if (!isOwner && !hasRole_(session, 'qa')) return { error: 'ดูได้เฉพาะมาตรฐานการศึกษาของสถานศึกษาที่คุณรับผิดชอบ' };
  const st = qaYearStatus_(ss, year);
  const canEdit = st === QA_STATUS.OPEN && String(ind[5]) !== 'ซ่อน' && (isOwner || hasRole_(session, 'admin'));
  return { year: year, level: level, code: code, ind: ind, isOwner: isOwner, canEdit: canEdit, yearStatus: st, type: qaType_(ind[2], ind[3], ind[8]) };
}

function handleGetQaDesign(data, ss, session) {
  const c = qaDesignCtx_(ss, session, data);
  if (c.error) return { status: 'error', message: c.error };
  const row = qaRows_(ss, 'QA_Designs').find(r => qaSame_(r[0], c.year) && qaSame_(r[1], c.level) && qaSame_(r[2], c.code));
  let design = {};
  try { design = row && row[3] ? JSON.parse(row[3]) : {}; } catch (e) { design = {}; }
  return { status: 'success', data: {
    level: c.level, code: c.code, text: String(c.ind[3]), owner: String(c.ind[4]), type: c.type, target: qaTarget_(c.type, c.ind[3]),
    design: design, designStatus: row ? String(row[4]) : '', editor: row ? String(row[5]) : '',
    savedAt: row ? String(row[6]) : '', submittedAt: row ? String(row[7]) : '',
    canEdit: c.canEdit, yearStatus: c.yearStatus,
    // ผลสัมฤทธิ์: รายวิชาของมาตรฐานฯ นี้จากโครงสร้างรายวิชา
    subjects: c.type === 'achievement' ? qaSubjects_(ss, c.year, c.code) : undefined,
    // ตราโรงเรียน (data URL) สำหรับส่งออก PDF — ส่งเฉพาะเมื่อขอ
    logo: data.withLogo ? apSchoolLogo_(ss) : undefined } };
}

// ช่องที่ต้องมีก่อนส่ง
// ร้อยละ: ครบทุกช่อง / T-Score: ไม่บังคับเครื่องมือ เกณฑ์ วิธีคำนวณ แต่ต้องมีแหล่งข้อมูล
// เชิงคุณภาพ: ต้องมีการดำเนินการครบ 5 ข้อ ไม่ใช้เกณฑ์/วิธีคำนวณร้อยละ
// (PR #50) เครื่องมือแนบเองไม่บังคับแล้ว — ระบบสร้างเครื่องมือ Excel ให้จากข้อมูลในฟอร์ม
// ร้อยละ: ต้องมีผู้ถูกประเมิน ชั้นเป้าหมาย (ถ้าเป็นนักเรียน) หัวข้อการประเมิน และเกณฑ์รายบุคคลเป็นตัวเลข
// ผลสัมฤทธิ์: ต้องมีรายวิชาในโครงสร้างรายวิชาอย่างน้อย 1 วิชา (subjectCount)
function qaDesignMissing_(d, type, subjectCount) {
  const miss = [];
  const has = v => !!String(v || '').trim();
  if (type === 'achievement' && !(subjectCount > 0)) miss.push('โครงสร้างรายวิชา (แจ้งผู้ดูแลงานประกันคุณภาพ)');
  if (!has(d.target)) miss.push('กลุ่มเป้าหมาย');
  if (!(d.methods || []).length) miss.push('วิธีเก็บข้อมูล');
  if (type === 'percent') {
    if (d.subject === 'student' && !(d.grades || []).length) miss.push('ชั้นเป้าหมาย');
    if (!(d.cols || []).length) miss.push('หัวข้อการประเมิน');
    else if (d.mode === 'score' && d.cols.some(c => !(Number(c.max) > 0))) miss.push('คะแนนเต็มของหัวข้อการประเมิน');
    if (!(Number(d.pass) > 0)) miss.push('เกณฑ์รายบุคคล');
  }
  if (type === 'score' && !has(d.source)) miss.push('แหล่งข้อมูลผลคะแนน');
  if (type === 'quality') {
    const n = (d.items || []).filter(x => has(x.action)).length;
    if (n < QA_QUALITY_ITEMS) miss.push(`เกณฑ์การดำเนินงาน (กรอกแล้ว ${n}/${QA_QUALITY_ITEMS} ข้อ)`);
  }
  if (!has(d.period)) miss.push('ช่วงเวลาเก็บ');
  return miss;
}

// บันทึกร่าง (submit = false) หรือส่ง (submit = true) — ส่งแล้วแก้ต่อได้ สถานะกลับเป็นร่างจนกว่าจะส่งใหม่
function handleSaveQaDesign(data, ss, session) {
  const c = qaDesignCtx_(ss, session, data);
  if (c.error) return { status: 'error', message: c.error };
  if (!hasRole_(session, 'qa') && !qaSectionOn_(ss, 'iqa1')) return { status: 'error', message: 'iQA-1 ยังไม่เปิดให้ใช้งาน' };
  if (!c.canEdit) return { status: 'error', message: c.yearStatus !== QA_STATUS.OPEN ? 'ปีการศึกษานี้ยังไม่เปิดรับหรือปิดแล้ว' : 'แก้ไขได้เฉพาะผู้รับผิดชอบมาตรฐานการศึกษาของสถานศึกษา' };
  const src = data.design || {};
  const clean = v => String(v || '').trim().slice(0, 2000);
  const d = {
    target: clean(src.target),
    methods: (Array.isArray(src.methods) ? src.methods : []).map(clean).filter(Boolean).slice(0, 12),
    methodOther: clean(src.methodOther),
    tools: (Array.isArray(src.tools) ? src.tools : []).slice(0, 10)
      .map(t => ({ name: clean(t && t.name), url: clean(t && t.url), file: clean(t && t.file) }))
      .filter(t => t.name || t.url),
    criteria: clean(src.criteria),
    period: clean(src.period),
    formula: clean(src.formula),
    evidence: clean(src.evidence),
    source: clean(src.source),
    // ร้อยละ: ผู้ถูกประเมิน (student/teacher), ชั้นเป้าหมาย, รูปแบบคะแนน (score/rating/check), ระดับคุณภาพ 3–5,
    // หัวข้อการประเมิน [{ name, max }] ≤ 10, เกณฑ์ผ่านรายบุคคล (ร้อยละ / ค่าเฉลี่ย / จำนวนข้อ)
    subject: src.subject === 'teacher' ? 'teacher' : 'student',
    grades: (Array.isArray(src.grades) ? src.grades : []).map(clean).filter(g => /^[ปอ]\.\d$/.test(g)).slice(0, 9),
    mode: ['score', 'rating', 'check'].indexOf(src.mode) !== -1 ? src.mode : 'score',
    scale: [3, 4, 5].indexOf(Number(src.scale)) !== -1 ? Number(src.scale) : 4,
    cols: (Array.isArray(src.cols) ? src.cols : []).slice(0, 10)
      .map(c => ({ name: clean(c && c.name).slice(0, 100), max: Number(c && c.max) > 0 ? Number(c.max) : '' }))
      .filter(c => c.name),
    pass: Number(src.pass) > 0 ? Number(src.pass) : '',
    items: (Array.isArray(src.items) ? src.items : []).slice(0, QA_QUALITY_ITEMS)
      .map(x => ({ action: clean(x && x.action), evidence: clean(x && x.evidence) }))
  };
  // ผลสัมฤทธิ์: ชั้นเป้าหมายมาจากโครงสร้างรายวิชา ไม่ใช้ค่าที่ส่งมา
  const subjects = c.type === 'achievement' ? qaSubjects_(ss, c.year, c.code) : [];
  if (c.type === 'achievement') {
    d.subject = 'student';
    d.grades = QA_SUBJECT_GRADES.filter(g => subjects.some(x => x.grade === g));
  }
  // ผู้ถูกประเมินและกลุ่มเป้าหมายมาจากเลขมาตรฐาน (มาตรฐานที่ 2 ใช้ข้อความที่พิมพ์)
  const auto = qaTargetGroup_(c.level, c.code, c.type === 'percent' || c.type === 'achievement' ? d.grades : []);
  if (auto) {
    d.target = auto;
    d.subject = String(c.code).split('.')[0] === '3' ? 'teacher' : 'student';
    if (d.subject === 'teacher') d.grades = [];
  }
  if (data.submit) {
    const miss = qaDesignMissing_(d, c.type, subjects.length);
    if (miss.length) return { status: 'error', message: 'กรอกให้ครบก่อนส่ง: ' + miss.join(', ') };
  }
  const sheet = qaSheet_(ss, 'QA_Designs');
  const found = findRow_(sheet, r => qaSame_(r[0], c.year) && qaSame_(r[1], c.level) && qaSame_(r[2], c.code));
  const now = qaNow_();
  const status = data.submit ? QA_DESIGN_STATUS.SUBMITTED : QA_DESIGN_STATUS.DRAFT;
  const submittedAt = data.submit ? now : (found ? found.values[7] : '');
  const row = [c.year, c.level, c.code, JSON.stringify(d), status, session.name, now, submittedAt];
  if (found) sheet.getRange(found.row, 1, 1, row.length).setValues([row]);
  else sheet.appendRow(row);
  return { status: 'success', message: data.submit ? 'ส่งรายงานการออกแบบเครื่องมือแล้ว' : 'บันทึกร่างแล้ว', designStatus: status, savedAt: now };
}

// แนบไฟล์เครื่องมือ (PDF / Word / Excel / ภาพ ≤ 15 MB) เก็บใน WeM_QA
function handleUploadQaFile(data, ss, session) {
  const c = qaDesignCtx_(ss, session, data);
  if (c.error) return { status: 'error', message: c.error };
  if (!hasRole_(session, 'qa') && !qaSectionOn_(ss, 'iqa1')) return { status: 'error', message: 'iQA-1 ยังไม่เปิดให้ใช้งาน' };
  if (!c.canEdit) return { status: 'error', message: 'แก้ไขรายงานการออกแบบเครื่องมือนี้ไม่ได้' };
  if (!data.base64) return { status: 'error', message: 'ไม่มีไฟล์' };
  if (base64Data_(data.base64).length > 15 * 1024 * 1024 * 4 / 3 + 4) return { status: 'error', message: 'ไฟล์ใหญ่เกิน 15 MB' };
  const ext = String(data.filename || '').split('.').pop().toLowerCase();
  const mimes = { pdf: 'application/pdf', jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png',
    doc: 'application/msword', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xls: 'application/vnd.ms-excel', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
  if (!mimes[ext]) return { status: 'error', message: 'รองรับไฟล์ PDF, Word, Excel และภาพเท่านั้น' };
  const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
  const file = saveBase64File_(getFolder_(QA_FOLDER), data.base64, mimes[ext],
    `iQA1_${c.year}_${c.level}_${c.code}_${stamp}.${ext}`);
  return { status: 'success', url: fileViewUrl_(file.getId()) };
}

// ---------- โครงสร้างรายวิชา (มาตรฐานฯ ประเภทผลสัมฤทธิ์) ----------
// ชีต QA_Subjects: หนึ่งแถว = ปี + ชั้น + รหัสวิชา / qa ตั้งครั้งเดียวต่อปี ใช้ร่วมทุกข้อ (1.5.1–1.5.10)
// รายวิชาที่ใช้อยู่ (สถานะ "ใช้") ของปี กรองตามมาตรฐานฯ ได้ (std ว่าง = ทุกข้อ) เรียงตามชั้นและรหัสวิชา
function qaSubjects_(ss, year, std) {
  return qaRows_(ss, 'QA_Subjects')
    .filter(r => qaSame_(r[0], year) && String(r[5]) !== 'ยกเลิก' && (!std || qaSame_(r[4], std)))
    .map(r => ({ grade: String(r[1]).trim(), code: String(r[2]).trim(), name: String(r[3]).trim(), std: String(r[4]).trim(), rooms: qaRoomList_(r[8]) }))
    .sort((a, b) => QA_SUBJECT_GRADES.indexOf(a.grade) - QA_SUBJECT_GRADES.indexOf(b.grade) || (a.code < b.code ? -1 : a.code > b.code ? 1 : 0));
}

// "ป.1/1, ป.1/2" → ['ป.1/1', 'ป.1/2'] (ว่าง = [] = ทุกห้อง)
const qaRoomKey_ = r => String(r).replace(/\d+/g, n => ('00' + n).slice(-3));
function qaRoomList_(v) {
  return String(v || '').split(/[,\s]+/).map(x => x.trim()).filter(Boolean)
    .sort((a, b) => qaRoomKey_(a) < qaRoomKey_(b) ? -1 : qaRoomKey_(a) > qaRoomKey_(b) ? 1 : 0);
}
// ห้องเรียนของแต่ละชั้น ป.1–ป.6 จากชีต Student (อ่านคอลัมน์ Room อย่างเดียว)
function qaGradeRooms_(ss) {
  const out = {};
  QA_SUBJECT_GRADES.forEach(g => { out[g] = []; });
  const sheet = ss.getSheetByName('Student');
  if (!sheet) return out;
  readByHeaders_(sheet.getDataRange().getValues(), { room: 'Room' }).rows.forEach(r => {
    const room = String(r.room).trim(), g = room.split('/')[0];
    if (out[g] && room.indexOf('/') !== -1 && out[g].indexOf(room) === -1) out[g].push(room);
  });
  Object.keys(out).forEach(g => out[g] = qaRoomList_(out[g].join(',')));
  return out;
}

function handleGetQaSubjects(data, ss, session) {
  const year = parseInt(data.year, 10);
  const st = qaYearStatus_(ss, year);
  return { status: 'success', data: qaSubjects_(ss, year, String(data.std || '').trim()), grades: QA_SUBJECT_GRADES,
    rooms: data.withRooms ? qaGradeRooms_(ss) : undefined,
    canEdit: hasRole_(session, 'qa') && !!st && st !== QA_STATUS.CLOSED };
}

// บันทึกโครงสร้างรายวิชาทั้งปี (rows = รายการทั้งหมดที่ต้องการ) จับคู่ด้วย ปี + ชั้น + รหัสวิชา
// รายวิชาเดิมที่ไม่อยู่ในรายการ → สถานะ "ยกเลิก" (ไม่ลบแถว) / ส่งกลับมาอีกครั้ง → สถานะ "ใช้"
function handleSaveQaSubjects(data, ss, session) {
  const year = parseInt(data.year, 10);
  const st = qaYearStatus_(ss, year);
  if (!st) return { status: 'error', message: 'ยังไม่ได้สร้างปีการศึกษา ' + year };
  if (st === QA_STATUS.CLOSED) return { status: 'error', message: 'ปีการศึกษานี้ปิดแล้ว แก้ไขไม่ได้' };
  const rows = Array.isArray(data.rows) ? data.rows : [];
  if (rows.length > 300) return { status: 'error', message: 'รายวิชามากเกินไป (สูงสุด 300 รายการ)' };
  const seen = {};
  const list = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i] || {};
    const grade = String(r.grade || '').trim(), code = String(r.code || '').replace(/\s+/g, '').slice(0, 20);
    const name = String(r.name || '').trim().slice(0, 100), std = String(r.std || '').trim();
    const rooms = qaRoomList_((Array.isArray(r.rooms) ? r.rooms : []).join(','));
    const at = `รายการที่ ${i + 1} (${grade} ${code})`;
    if (QA_SUBJECT_GRADES.indexOf(grade) === -1) return { status: 'error', message: at + ': ชั้นไม่ถูกต้อง' };
    if (!code) return { status: 'error', message: at + ': ไม่มีรหัสวิชา' };
    if (!/^\d+(\.\d+)+$/.test(std)) return { status: 'error', message: at + ': ยังไม่ได้เลือกมาตรฐานฯ' };
    if (seen[grade + '|' + code]) return { status: 'error', message: at + ': รหัสวิชาซ้ำในชั้นเดียวกัน' };
    if (rooms.some(x => x.indexOf(grade + '/') !== 0)) return { status: 'error', message: at + ': ห้องไม่อยู่ในชั้น ' + grade };
    seen[grade + '|' + code] = true;
    list.push({ grade, code, name, std, rooms: rooms.join(', ') });
  }
  const sheet = qaSheet_(ss, 'QA_Subjects');
  // ชีตที่สร้างก่อนมีคอลัมน์ห้อง → เติมหัวคอลัมน์ที่ 9
  if (sheet.getLastColumn() < QA_HEADERS.QA_Subjects.length) sheet.getRange(1, 9, 1, 1).setValues([['ห้อง']]);
  const all = sheet.getDataRange().getValues();
  const now = qaNow_();
  let added = 0, updated = 0, cancelled = 0;
  const index = {};
  for (let i = 1; i < all.length; i++) if (qaSame_(all[i][0], year)) index[String(all[i][1]).trim() + '|' + String(all[i][2]).trim()] = i;
  list.forEach(x => {
    const i = index[x.grade + '|' + x.code];
    const row = [year, x.grade, x.code, x.name, x.std, 'ใช้', session.name, now, x.rooms];
    if (i === undefined) { sheet.appendRow(row); added++; return; }
    const old = all[i];
    // แก้เฉพาะแถวที่เปลี่ยนจริง
    if (String(old[3]) !== x.name || String(old[4]) !== x.std || String(old[5]) === 'ยกเลิก' || String(old[8] || '') !== x.rooms) {
      sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
      updated++;
    }
  });
  Object.keys(index).forEach(k => {
    const i = index[k];
    if (seen[k] || String(all[i][5]) === 'ยกเลิก') return;
    sheet.getRange(i + 1, 6, 1, 3).setValues([['ยกเลิก', session.name, now]]);
    cancelled++;
  });
  return { status: 'success', message: `บันทึกโครงสร้างรายวิชาแล้ว (เพิ่ม ${added} แก้ไข ${updated} ยกเลิก ${cancelled})`, added, updated, cancelled };
}

// ---------- รายชื่อสำหรับสร้างเครื่องมือ Excel (อ่านอย่างเดียว) ----------
// kind = student: นักเรียนในชั้นที่เลือก (ชีต Student: Room, SNO, Pre, Name, Surname) ส่งเฉพาะห้อง เลขที่ ชื่อ
// kind = teacher: ครูตามระดับ (ชีต Users ตำแหน่งขึ้นต้นด้วย "ครู", ปฐมวัย = กลุ่มสาระ "ปฐมวัย")
function handleGetQaRoster(data, ss, session) {
  if (data.kind === 'teacher') {
    const t = readByHeaders_(ss.getSheetByName('Users').getDataRange().getValues(), { name: 'Name', position: 'Position', group: 'Group' });
    const early = String(data.level) === 'ปฐมวัย';
    const list = t.rows.filter(r => /^ครู/.test(String(r.position).trim()) && (String(r.group).trim() === 'ปฐมวัย') === early)
      .map(r => ({ name: String(r.name).trim(), group: String(r.group).trim() || '-' }))
      .sort((a, b) => a.group.localeCompare(b.group, 'th') || a.name.localeCompare(b.name, 'th'));
    return { status: 'success', data: list };
  }
  const grades = (Array.isArray(data.grades) ? data.grades : []).map(String);
  const sheet = ss.getSheetByName('Student');
  if (!sheet) return { status: 'error', message: 'ไม่พบชีต Student' };
  const t = readByHeaders_(sheet.getDataRange().getValues(), { room: 'Room', no: 'SNO', pre: 'Pre', name: 'Name', sur: 'Surname' });
  const roomKey = r => String(r).replace(/\d+/g, n => ('00' + n).slice(-3));
  const list = t.rows.filter(r => String(r.room).trim() && String(r.name).trim() && grades.indexOf(String(r.room).trim().split('/')[0]) !== -1)
    .map(r => ({ room: String(r.room).trim(), no: Number(r.no) || '', name: (String(r.pre) + String(r.name)).trim() + ' ' + String(r.sur).trim() }))
    .sort((a, b) => (roomKey(a.room) < roomKey(b.room) ? -1 : roomKey(a.room) > roomKey(b.room) ? 1 : (a.no || 999) - (b.no || 999)));
  return { status: 'success', data: list };
}

// ==========================================
// เปิด-ปิดการใช้งานแต่ละส่วนสำหรับผู้ใช้ (PR #52) — เก็บในชีต Settings (คอลัมน์ A = ชื่อค่า, B = TRUE/FALSE)
// ผู้จัดการ (qa / admin) เห็นและใช้ทุกส่วนได้เสมอ
// ==========================================
const QA_SECTIONS = { preiqa: 'qa_sec_preiqa', iqa1: 'qa_sec_iqa1', iqa2: 'qa_sec_iqa2', iqa3: 'qa_sec_iqa3' };
const QA_SECTION_DEFAULT = { preiqa: false, iqa1: true, iqa2: false, iqa3: false };

function qaSections_(ss) {
  const sheet = ss.getSheetByName('Settings');
  const vals = {};
  if (sheet) sheet.getDataRange().getValues().slice(1).forEach(r => { vals[String(r[0])] = r[1]; });
  const out = {};
  Object.keys(QA_SECTIONS).forEach(k => {
    const v = vals[QA_SECTIONS[k]];
    out[k] = v === undefined || v === '' ? QA_SECTION_DEFAULT[k] : (v === true || String(v).toUpperCase() === 'TRUE');
  });
  return out;
}
function qaSectionOn_(ss, key) { return qaSections_(ss)[key]; }

function handleGetQaSections(data, ss, session) {
  return { status: 'success', data: qaSections_(ss), canManage: hasRole_(session, 'qa') };
}

function handleSaveQaSection(data, ss, session) {
  const key = String(data.key || '');
  if (!QA_SECTIONS[key]) return { status: 'error', message: 'ไม่พบส่วนที่ต้องการ' };
  const sheet = getSheet_(ss, 'Settings', ['MenuID', 'Status']);
  const on = data.on === true || String(data.on).toUpperCase() === 'TRUE';
  const found = findRow_(sheet, r => String(r[0]) === QA_SECTIONS[key]);
  if (found) sheet.getRange(found.row, 2).setValue(on);
  else sheet.appendRow([QA_SECTIONS[key], on]);
  return { status: 'success', message: on ? 'เปิดให้ผู้ใช้ใช้งานแล้ว' : 'ปิดการใช้งานของผู้ใช้แล้ว', data: qaSections_(ss) };
}

// ==========================================
// รายงานผลการประเมินตนเองของสถานศึกษา (SAR) — เก็บไฟล์ PDF ต่อปีการศึกษาและระดับ (PR #52)
// ทุกคนที่เข้าสู่ระบบดูได้ / เพิ่ม แก้ไข ซ่อน ได้เฉพาะ qa (ไม่มีลบ ใช้ "ซ่อน")
// ชีต: QA_SAR  โฟลเดอร์: WeM_QA_SAR — ไฟล์ PDF ≤ 1 GB อัปโหลดตรงเข้า Drive (PR #54)
// ==========================================
const QA_SAR_LEVELS = ['ขั้นพื้นฐาน', 'ปฐมวัย', 'รวม'];   // รวม = เล่มเดียวไม่แยกระดับ
const QA_SAR_HEADERS = ['ID', 'ปีการศึกษา', 'ระดับ', 'ชื่อเล่ม', 'ไฟล์ PDF', 'สถานะ', 'ผู้บันทึก', 'วันที่บันทึก'];

function handleGetQaSars(data, ss, session) {
  const manage = hasRole_(session, 'qa');
  const sheet = ss.getSheetByName('QA_SAR');
  const rows = sheet ? sheet.getDataRange().getValues().slice(1).filter(r => r[0] !== '') : [];
  const list = rows.map(r => ({ id: String(r[0]), year: Number(r[1]), level: String(r[2]), title: String(r[3]), url: String(r[4] || ''),
    hidden: String(r[5]) === 'ซ่อน', editor: String(r[6] || ''), savedAt: String(r[7] || '') }))
    .filter(x => manage || !x.hidden)
    .sort((a, b) => b.year - a.year || QA_SAR_LEVELS.indexOf(b.level) - QA_SAR_LEVELS.indexOf(a.level));
  return { status: 'success', data: list, canManage: manage };
}

function handleSaveQaSar(data, ss, session) {
  const year = parseInt(data.year, 10), level = String(data.level || ''), title = String(data.title || '').trim().slice(0, 300);
  if (!(year >= 2500 && year <= 2700)) return { status: 'error', message: 'ปีการศึกษาไม่ถูกต้อง' };
  if (QA_SAR_LEVELS.indexOf(level) === -1) return { status: 'error', message: 'เลือกระดับการศึกษา' };
  if (!title) return { status: 'error', message: 'ใส่ชื่อเล่ม' };
  const sheet = qaSarSheet_(ss);
  let url = '';
  // ไฟล์อัปโหลดตรงเข้า Drive แล้ว (PR #54) → ตรวจว่าอยู่ในโฟลเดอร์ WeM_QA_SAR และเป็น PDF แล้วตั้งชื่อ/แชร์
  if (data.fileId) {
    let file;
    try { file = DriveApp.getFileById(String(data.fileId)); } catch (e) { return { status: 'error', message: 'ไม่พบไฟล์ที่อัปโหลด ลองอัปโหลดใหม่' }; }
    const folderId = getFolder_('WeM_QA_SAR').getId();
    let inFolder = false;
    const parents = file.getParents();
    while (parents.hasNext()) if (parents.next().getId() === folderId) inFolder = true;
    if (!inFolder) return { status: 'error', message: 'ไฟล์ไม่ได้อยู่ในโฟลเดอร์รายงาน SAR' };
    if (file.getMimeType() !== MimeType.PDF) return { status: 'error', message: 'รองรับเฉพาะไฟล์ PDF' };
    const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmm');
    file.setName(`SAR_${year}_${level}_${stamp}.pdf`);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { }
    url = fileViewUrl_(file.getId());
  }
  const now = qaNow_();
  if (data.id) {
    const found = findRow_(sheet, r => sameId_(r[0], data.id));
    if (!found) return { status: 'error', message: 'ไม่พบรายงานที่ต้องการแก้ไข' };
    sheet.getRange(found.row, 2, 1, 3).setValues([[year, level, title]]);
    if (url) sheet.getRange(found.row, 5).setValue(url);         // ไฟล์เก่ายังอยู่ใน Drive
    sheet.getRange(found.row, 7, 1, 2).setValues([[session.name, now]]);
  } else {
    if (!url) return { status: 'error', message: 'แนบไฟล์ PDF' };
    sheet.appendRow([Utilities.getUuid(), year, level, title, url, '', session.name, now]);
  }
  return { status: 'success', message: 'บันทึกแล้ว' };
}

// เปิด "ช่องอัปโหลด" (resumable upload session) ของ Google Drive ให้เบราว์เซอร์ส่งไฟล์ตรงเข้าโฟลเดอร์ WeM_QA_SAR
// รองรับถึง 1 GB โดยไฟล์ไม่ผ่าน Apps Script (ซึ่งรับได้ราว 50 MB) — ส่ง Origin ของหน้าเว็บไปด้วยเพื่อให้เบราว์เซอร์อัปโหลดข้ามโดเมนได้
// ต้องมีสิทธิ์ script.external_request (ผู้ดูแลระบบกด Run setupPermissions ในหน้า Apps Script หนึ่งครั้ง)
const QA_SAR_MAX_BYTES = 1024 * 1024 * 1024;
function handleStartQaSarUpload(data, ss, session) {
  const size = Number(data.size);
  if (!(size > 0)) return { status: 'error', message: 'ไม่มีไฟล์' };
  if (size > QA_SAR_MAX_BYTES) return { status: 'error', message: 'ไฟล์ใหญ่เกิน 1 GB' };
  if (!/\.pdf$/i.test(String(data.filename || ''))) return { status: 'error', message: 'รองรับเฉพาะไฟล์ PDF' };
  const origin = String(data.origin || '');
  if (!/^https:\/\/[\w.-]+(:\d+)?$/.test(origin) && !/^http:\/\/localhost(:\d+)?$/.test(origin)) return { status: 'error', message: 'ที่อยู่หน้าเว็บไม่ถูกต้อง' };
  const folder = getFolder_('WeM_QA_SAR');
  const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
  let res;
  try {
    res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
      method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': 'application/pdf', 'X-Upload-Content-Length': String(size), Origin: origin },
      payload: JSON.stringify({ name: `SAR_upload_${stamp}.pdf`, mimeType: 'application/pdf', parents: [folder.getId()] })
    });
  } catch (e) {
    return { status: 'error', message: 'ระบบยังไม่ได้รับอนุญาตให้อัปโหลดไฟล์ใหญ่ (ผู้ดูแลระบบต้องกด Run setupPermissions ใน Apps Script) — ' + e };
  }
  const h = res.getAllHeaders();
  const url = h.Location || h.location;
  if (res.getResponseCode() !== 200 || !url) return { status: 'error', message: 'เปิดช่องอัปโหลดไม่สำเร็จ (' + res.getResponseCode() + ')' };
  return { status: 'success', uploadUrl: url };
}

function handleToggleQaSar(data, ss, session) {
  const sheet = ss.getSheetByName('QA_SAR');
  const found = sheet && findRow_(sheet, r => sameId_(r[0], data.id));
  if (!found) return { status: 'error', message: 'ไม่พบรายงาน' };
  sheet.getRange(found.row, 6).setValue(data.hidden ? 'ซ่อน' : '');
  sheet.getRange(found.row, 7, 1, 2).setValues([[session.name, qaNow_()]]);
  return { status: 'success', message: data.hidden ? 'ซ่อนแล้ว' : 'แสดงแล้ว' };
}

function qaSarSheet_(ss) {
  const sheet = ss.getSheetByName('QA_SAR') || ss.insertSheet('QA_SAR');
  if (sheet.getLastRow() === 0) sheet.appendRow(QA_SAR_HEADERS);
  return sheet;
}
