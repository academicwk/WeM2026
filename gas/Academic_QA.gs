// ==========================================
// ระบบ QA - ประกันคุณภาพภายใน (ชีต Pre-QA)
// ==========================================

function handleSavePreQA(data, ss) {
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
  QA_Designs: ['ปีการศึกษา', 'ระดับ', 'รหัส', 'ข้อมูลแบบออกแบบ (JSON)', 'สถานะ', 'ผู้บันทึก', 'วันที่บันทึก', 'วันที่ส่ง']
};
// ชื่อมาตรฐานตามระดับ (ใช้แสดงหัวข้อกลุ่ม)
const QA_STANDARDS = {
  'ปฐมวัย': { 1: 'คุณภาพของเด็ก', 2: 'กระบวนการบริหารและการจัดการ', 3: 'กระบวนการจัดการเรียนการสอนที่เน้นเด็กเป็นสำคัญ' },
  'ขั้นพื้นฐาน': { 1: 'คุณภาพของผู้เรียน', 2: 'กระบวนการบริหารและการจัดการ', 3: 'กระบวนการจัดการเรียนการสอนที่เน้นผู้เรียนเป็นสำคัญ' }
};

// ประเภทมาตรฐานฯ: percent = ร้อยละ, score = คะแนน T-Score, quality = เชิงคุณภาพ (เกณฑ์การดำเนินงาน 5 ข้อ)
// คอลัมน์ "ประเภท" ว่าง = ระบบเดาจากข้อความ / qa กำหนดเองได้
const QA_TYPES = ['percent', 'score', 'quality'];
const QA_QUALITY_ITEMS = 5;
function qaType_(code, text, set) {
  if (QA_TYPES.indexOf(String(set)) !== -1) return String(set);
  const t = String(text || '');
  if (/ร้อยละ/.test(t)) return 'percent';
  if (/T-?Score|คะแนน/i.test(t)) return 'score';
  if (String(code).split('.')[0] === '2' || /ระดับ/.test(t)) return 'quality';
  return 'percent';
}
// ค่าเป้าหมายจากข้อความ เช่น "ร้อยละ 82", "T-Score ตั้งแต่ 50 คะแนนขึ้นไป", "ระดับยอดเยี่ยม"
function qaTarget_(type, text) {
  const t = String(text || '');
  let m;
  if (type === 'percent' && (m = t.match(/ร้อยละ\s*(\d+(?:\.\d+)?)/))) return 'ร้อยละ ' + m[1];
  if (type === 'score' && (m = t.match(/ตั้งแต่\s*(\d+(?:\.\d+)?)\s*คะแนน/))) return 'T-Score ตั้งแต่ ' + m[1] + ' คะแนนขึ้นไป';
  if (type === 'quality' && (m = t.match(/ระดับ\s*(ยอดเยี่ยม|ดีเลิศ|ดีมาก|ดี)/))) return 'ระดับ' + m[1];
  return '';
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
    canEdit: c.canEdit, yearStatus: c.yearStatus } };
}

// ช่องที่ต้องมีก่อนส่ง
// ร้อยละ: ครบทุกช่อง / T-Score: ไม่บังคับเครื่องมือ เกณฑ์ วิธีคำนวณ แต่ต้องมีแหล่งข้อมูล
// เชิงคุณภาพ: ต้องมีการดำเนินการครบ 5 ข้อ ไม่ใช้เกณฑ์/วิธีคำนวณร้อยละ
function qaDesignMissing_(d, type) {
  const miss = [];
  const has = v => !!String(v || '').trim();
  if (!has(d.target)) miss.push('กลุ่มเป้าหมาย');
  if (!(d.methods || []).length) miss.push('วิธีเก็บข้อมูล');
  if (type !== 'score' && !(d.tools || []).some(t => has(t.name))) miss.push('เครื่องมือ');
  if (type === 'percent' && !has(d.criteria)) miss.push('เกณฑ์รายบุคคล');
  if (type === 'score' && !has(d.source)) miss.push('แหล่งข้อมูลผลคะแนน');
  if (type === 'quality') {
    const n = (d.items || []).filter(x => has(x.action)).length;
    if (n < QA_QUALITY_ITEMS) miss.push(`เกณฑ์การดำเนินงาน (กรอกแล้ว ${n}/${QA_QUALITY_ITEMS} ข้อ)`);
  }
  if (!has(d.period)) miss.push('ช่วงเวลาเก็บ');
  if (type === 'percent' && !has(d.formula)) miss.push('วิธีคำนวณ');
  return miss;
}

// บันทึกร่าง (submit = false) หรือส่ง (submit = true) — ส่งแล้วแก้ต่อได้ สถานะกลับเป็นร่างจนกว่าจะส่งใหม่
function handleSaveQaDesign(data, ss, session) {
  const c = qaDesignCtx_(ss, session, data);
  if (c.error) return { status: 'error', message: c.error };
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
    items: (Array.isArray(src.items) ? src.items : []).slice(0, QA_QUALITY_ITEMS)
      .map(x => ({ action: clean(x && x.action), evidence: clean(x && x.evidence) }))
  };
  if (data.submit) {
    const miss = qaDesignMissing_(d, c.type);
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
