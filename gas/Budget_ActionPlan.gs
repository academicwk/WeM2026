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
  AP_Evaluations: ['รหัส', 'ปีการศึกษา', 'กรรมการ', 'ลำดับกรรมการ', 'คะแนน (JSON)', 'ข้อเสนอแนะ', 'วันที่ประเมิน'],
  // เล่มแผนปฏิบัติการ "เพิ่มเติม" ต่อปี (กี่ฉบับก็ได้) — ไม่ลบแถว ใช้สถานะ "ซ่อน" แทน
  AP_PlanBooks: ['ปีการศึกษา', 'ลำดับ', 'ชื่อเล่ม', 'ไฟล์', 'สถานะ', 'ผู้บันทึก', 'วันที่บันทึก']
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

// ---------- การมองเห็นโครงการ (ชีต Settings, ใช้ทุกปี) ----------
// ap_teacher_see_all: ครูเห็นทุกโครงการ (ค่าเริ่มต้น ไม่ = เฉพาะของตนเอง)
// ap_deputy_own_group: รอง ผอ. เห็นเฉพาะกลุ่มที่ตนเป็นรอง ผอ. ใน AP_Config ของปีนั้น (ค่าเริ่มต้น ไม่ = ทุกโครงการ)
const AP_VIS_KEYS = { teacherSeeAll: 'ap_teacher_see_all', deputyOwnGroup: 'ap_deputy_own_group' };
function apVisibility_(ss) {
  const sheet = ss.getSheetByName('Settings');
  const vals = {};
  if (sheet) sheet.getDataRange().getValues().slice(1).forEach(r => { vals[String(r[0])] = r[1]; });
  const on = v => v === true || String(v).toUpperCase() === 'TRUE';
  return { teacherSeeAll: on(vals[AP_VIS_KEYS.teacherSeeAll]), deputyOwnGroup: on(vals[AP_VIS_KEYS.deputyOwnGroup]) };
}

function handleSaveApVisibility(data, ss, session) {
  const sheet = getSheet_(ss, 'Settings', ['menuId', 'isEnabled/Value']);
  Object.keys(AP_VIS_KEYS).forEach(k => {
    if (data[k] === undefined) return;
    const v = data[k] === true || String(data[k]).toUpperCase() === 'TRUE';
    const found = findRow_(sheet, r => String(r[0]) === AP_VIS_KEYS[k]);
    if (found) sheet.getRange(found.row, 2).setValue(v);
    else sheet.appendRow([AP_VIS_KEYS[k], v]);
  });
  return { status: 'success', message: 'บันทึกการมองเห็นโครงการแล้ว', data: apVisibility_(ss) };
}

// กลุ่มงานของแถวโครงการ (ไม่มีคำ "กลุ่มบริหารงาน") ช่องว่าง = ดูจากอักษรนำหน้ารหัส
function apRowGroup_(r) {
  const g = apClean_(r[2]).replace(/^กลุ่มบริหารงาน/, '');
  if (g) return g;
  const byPrefix = AP_GROUPS.find(x => String(r[0]).charAt(0).toUpperCase() === x.prefix);
  return byPrefix ? byPrefix.name : '';
}

// ขอบเขตที่ผู้ใช้เห็นในปีนั้น: { all: true } หรือ { all: false, groups: [กลุ่มที่เห็น] } (ของตนเองเห็นเสมอ)
// budget/admin, ผอ. = ทั้งหมด / รอง ผอ. = ทั้งหมด หรือเฉพาะกลุ่มของตน (ตามตัวเลือก) / ครู = ของตนเอง หรือทั้งหมด (ตามตัวเลือก)
function apScope_(ss, session, year) {
  if (hasRole_(session, 'budget')) return { all: true, groups: [] };
  const vis = apVisibility_(ss);
  const users = ss.getSheetByName('Users');
  let pos = '';
  if (users) {
    const t = readByHeaders_(users.getDataRange().getValues(), { name: 'Name', position: 'Position' });
    const me = t.rows.find(r => String(r.name).trim() === String(session.name).trim());
    pos = me ? String(me.position).trim() : '';
  }
  if (pos === 'ผู้อำนวยการสถานศึกษา' || vis.teacherSeeAll) return { all: true, groups: [] };
  if (pos === 'รองผู้อำนวยการสถานศึกษา') {
    if (!vis.deputyOwnGroup) return { all: true, groups: [] };
    const deps = (apReadConfig_(ss, year) || {}).deputies || {};
    const groups = Object.keys(deps).filter(g => apClean_((deps[g] || {}).name) === apClean_(session.name));
    return { all: false, groups: groups };
  }
  return { all: false, groups: [] };
}
const apScopeSees_ = (scope, row) => scope.all || scope.groups.indexOf(apRowGroup_(row)) !== -1;

// เห็นทุกโครงการ (ไม่ระบุปี) — ใช้ตัดสินมุมมองหน้าเว็บ
function apCanSeeAll_(ss, session, year) {
  const sc = apScope_(ss, session, year || 0);
  return sc.all || sc.groups.length > 0;
}

function apRows_(ss, name) {
  const sheet = ss.getSheetByName(name);
  return sheet ? sheet.getDataRange().getValues().slice(1).filter(r => r[0] !== '') : [];
}

// ---------- ปีการศึกษา ----------
function handleGetApYears(data, ss, session) {
  const canManage = hasRole_(session, 'budget');
  const extras = apRows_(ss, 'AP_PlanBooks')
    .map(r => ({ year: Number(r[0]), no: Number(r[1]), title: String(r[2] || ''), url: r[3] || '', hidden: r[4] === 'ซ่อน' }))
    .filter(b => canManage || !b.hidden).sort((a, b) => a.no - b.no);
  const years = apRows_(ss, 'AP_Years').map(r => ({
    year: Number(r[0]), status: r[1] || AP_STATUS.PREPARE, planPdf: r[2] || '', bookPdf: r[3] || '',
    extraBooks: extras.filter(b => b.year === Number(r[0]))
  })).sort((a, b) => b.year - a.year);
  return { status: 'success', data: years, canManage: hasRole_(session, 'budget'), canSeeAll: apCanSeeAll_(ss, session, years.length ? years[0].year : 0),
    visibility: apVisibility_(ss),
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

// เพิ่ม/แก้เล่มแผนเพิ่มเติม (สิทธิ์ budget): ต้องมีเล่มหลักแล้ว และปีไม่ปิด
// data: { year, no? (ไม่มี = เพิ่มใหม่), title, base64? (PDF), hidden? }
function handleSaveApPlanBook(data, ss, session) {
  const year = parseInt(data.year);
  const yr = findRow_(apSheet_(ss, 'AP_Years'), r => Number(r[0]) === year);
  if (!yr) return { status: 'error', message: 'ไม่พบปีการศึกษา' };
  if (yr.values[1] === AP_STATUS.CLOSED) return { status: 'error', message: 'ปีที่ปิดแล้ว แก้ไขเล่มแผนไม่ได้' };
  if (!yr.values[2]) return { status: 'error', message: 'ต้องมีเล่มแผนหลักของปีก่อน จึงจะเพิ่มเล่มเพิ่มเติมได้' };
  const title = String(data.title || '').trim();
  const hasFile = data.base64 && String(data.base64).trim() !== '';
  const sheet = apSheet_(ss, 'AP_PlanBooks');
  const now = new Date().toISOString();
  const no = data.no ? parseInt(data.no) : apRows_(ss, 'AP_PlanBooks').filter(r => Number(r[0]) === year)
    .reduce((m, r) => Math.max(m, Number(r[1]) || 0), 0) + 1;
  const found = data.no ? findRow_(sheet, r => Number(r[0]) === year && Number(r[1]) === no) : null;
  if (data.no && !found) return { status: 'error', message: 'ไม่พบเล่มเพิ่มเติมนี้' };
  if (!found && (!title || !hasFile)) return { status: 'error', message: 'กรุณาระบุชื่อเล่มและเลือกไฟล์ PDF' };
  const url = hasFile ? fileViewUrl_(saveBase64File_(getFolder_('WeM_ActionPlan'), data.base64, MimeType.PDF,
    `แผนปฏิบัติการเพิ่มเติม_${year}_ฉบับที่${no}.pdf`).getId()) : '';
  if (!found) {
    sheet.appendRow([year, no, title, url, '', session.name, now]);
    return { status: 'success', message: 'เพิ่มเล่มเพิ่มเติมแล้ว', no: no };
  }
  if (title) sheet.getRange(found.row, 3).setValue(title);
  if (url) sheet.getRange(found.row, 4).setValue(url);
  if (data.hidden !== undefined) sheet.getRange(found.row, 5).setValue(data.hidden === true || data.hidden === 'true' ? 'ซ่อน' : '');
  sheet.getRange(found.row, 6, 1, 2).setValues([[session.name, now]]);
  return { status: 'success', message: 'บันทึกสำเร็จ', no: no };
}

// ---------- โครงการของปี ----------
// ขอบเขตตาม apScope_: ทั้งหมด / เฉพาะกลุ่ม (รอง ผอ.) / เฉพาะของตนเอง (ครู) — ของตนเองเห็นเสมอ
function handleGetApProjects(data, ss, session) {
  const year = parseInt(data.year);
  const scope = apScope_(ss, session, year);
  const all = scope.all || scope.groups.length > 0;   // มุมมองแบบผู้บริหาร (การ์ดโครงการหลัก + สรุปทุกโครงการที่เห็น)
  const reports = {};
  apRows_(ss, 'AP_Reports').filter(r => Number(r[1]) === year).forEach(r => { reports[String(r[0])] = r; });
  const evalCount = {};
  apRows_(ss, 'AP_Evaluations').filter(r => Number(r[1]) === year).forEach(r => { evalCount[String(r[0])] = (evalCount[String(r[0])] || 0) + 1; });

  const manage = hasRole_(session, 'budget');
  const yearRows = apRows_(ss, 'AP_Projects').filter(r => Number(r[1]) === year);
  const mains = apMainMap_(yearRows);   // โครงการหลักที่มีกิจกรรมย่อย
  const list = yearRows
    .filter(r => manage || String(r[26] || '').trim() !== AP_CANCELLED)   // โครงการที่ยกเลิก: เห็นเฉพาะงานงบประมาณ
    .filter(r => apScopeSees_(scope, r) || (all ? String(r[4]).trim() === String(session.name).trim()
      : (String(r[4]).trim() === String(session.name).trim() && !mains[String(r[0])])))   // ครู: เฉพาะรายการที่ต้องรายงาน
    .map(r => {
      const id = String(r[0]), rep = reports[id], committees = [r[23], r[24], r[25]].filter(String);
      const main = mains[id], parent = mains[apBaseId_(id)] && apBaseId_(id) !== id ? mains[apBaseId_(id)] : null;
      if (main) {
        return { id: id, group: r[2], name: r[3], owner: r[4], budget: r[22], committees: [], status: 'โครงการหลัก',
          reportUrl: '', evalUrl: '', strategy: r[6], tactic: r[7], cancelled: String(r[26] || '').trim() === AP_CANCELLED,
          reportStatus: '', isMain: true, subCount: main.subs };
      }
      const evaluated = evalCount[id] || 0;
      let status = 'ยังไม่รายงาน';
      if (rep && rep[5] === AP_REPORT_STATUS.DRAFT) status = AP_REPORT_STATUS.DRAFT;
      if (rep && rep[5] === AP_REPORT_STATUS.SUBMITTED) status = AP_REPORT_STATUS.SUBMITTED;
      if (status === AP_REPORT_STATUS.SUBMITTED && evaluated > 0) {
        status = evaluated >= Math.max(committees.length, 1) ? 'ประเมินครบ' : `ประเมินแล้ว ${evaluated}/${committees.length}`;
      }
      return {
        id: id, group: r[2], name: r[3], owner: r[4], budget: r[22], committees: committees,
        status: status, reportUrl: rep ? (rep[3] || '') : '', evalUrl: rep ? (rep[4] || '') : '',
        strategy: r[6], tactic: r[7], cancelled: String(r[26] || '').trim() === AP_CANCELLED, reportStatus: rep ? (rep[5] || '') : '',
        // กิจกรรมย่อยที่ใช้งบรวมของโครงการหลัก
        parentId: parent ? apBaseId_(id) : '', parentName: parent ? parent.name : '', parentBudget: parent ? parent.budget : ''
      };
    });
  list.sort((a, b) => a.id.localeCompare(b.id, 'en', { numeric: true }));
  return { status: 'success', data: list, canSeeAll: all, scopeGroups: scope.all ? [] : scope.groups,
    canEdit: manage && apCanEditProjects_(ss, session, year) };
}

// ==========================================
// ตั้งค่าปี + จัดการโครงการ (งานงบประมาณ)
// ------------------------------------------
// - ยุทธศาสตร์/กลยุทธ์ และรอง ผอ. ประจำกลุ่มงาน เก็บต่อปีในชีต AP_Config
// - โครงการ/กิจกรรมย่อย 1 แถว = 1 รหัส (กิจกรรมย่อยใช้รหัส .1 .2 แยกผู้รับผิดชอบ งบ และรายงาน เหมือนปี 2568)
// - 7 ช่องที่อนุมัติ (รหัส กลุ่มงาน ชื่อ ผู้รับผิดชอบ ยุทธศาสตร์ กลยุทธ์ งบประมาณ) แก้ได้ตอน "เตรียมการ"
//   เมื่อเปิดปีแล้วแก้ได้เฉพาะ admin, ปีที่ปิดแล้วแก้ไม่ได้
// - ไม่ลบแถว: ยกเลิกโครงการ = เขียน "ยกเลิก" ในคอลัมน์ "สถานะโครงการ" (คอลัมน์ที่ 27 ต่อท้าย AP_Projects)
// ==========================================
const AP_GROUPS = [
  { name: 'วิชาการ', prefix: 'A' }, { name: 'งบประมาณ', prefix: 'B' },
  { name: 'บริหารทั่วไป', prefix: 'G' }, { name: 'บุคคล', prefix: 'P' }
];
const AP_CONFIG_HEADERS = ['ปีการศึกษา', 'ยุทธศาสตร์ (JSON)', 'รองผู้อำนวยการตามกลุ่มงาน (JSON)', 'ผู้แก้ไข', 'วันที่แก้ไข'];
const AP_PROJECT_STATUS_COL = 27;
const AP_CANCELLED = 'ยกเลิก';
const AP_ID_RE = /^([A-Za-z])(\d{2})(\d{2,})(\.\d+)?$/;

function apConfigSheet_(ss) {
  const sheet = ss.getSheetByName('AP_Config') || ss.insertSheet('AP_Config');
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, AP_CONFIG_HEADERS.length).setValues([AP_CONFIG_HEADERS]);
  return sheet;
}

// ชีต AP_Projects + เติมหัวคอลัมน์ "สถานะโครงการ" ต่อท้าย (คอลัมน์เดิมไม่เปลี่ยน)
function apProjectsSheet_(ss) {
  const sheet = apSheet_(ss, 'AP_Projects');
  if (String(sheet.getRange(1, AP_PROJECT_STATUS_COL).getValues()[0][0]).trim() === '') {
    sheet.getRange(1, AP_PROJECT_STATUS_COL).setValue('สถานะโครงการ');
  }
  return sheet;
}

const apClean_ = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
const apBaseId_ = id => String(id).split('.')[0];
const apIsSub_ = id => String(id).indexOf('.') !== -1;

// โครงการหลัก = แถวรหัสไม่มีจุด (A6911) ที่มีกิจกรรมย่อย (A6911.1, .2) ในปีเดียวกัน
// งบรวมเก็บที่โครงการหลัก กิจกรรมย่อยเว้นช่องงบไว้ และรายงาน/ประเมินแยกกัน
// (ปี 2568 ไม่มีแถวโครงการหลัก กิจกรรมย่อยจึงยังใช้งบของตัวเองตามเดิม)
function apMainMap_(yearRows) {
  const ids = {};
  yearRows.forEach(r => { ids[String(r[0])] = r; });
  const mains = {};
  yearRows.forEach(r => {
    const id = String(r[0]), base = apBaseId_(id);
    if (base !== id && ids[base]) {
      mains[base] = mains[base] || { name: ids[base][3], budget: ids[base][22], subs: 0 };
      mains[base].subs++;
    }
  });
  return mains;
}
// "1 การพัฒนา..." / "ยุทธศาสตร์ที่ 1 การพัฒนา..." → { no: '1', name: 'การพัฒนา...' }
function apSplitNo_(text) {
  const t = apClean_(text).replace(/^(ยุทธศาสตร์|กลยุทธ์)(ที่)?\s*/, '');
  const m = t.match(/^(\d+(?:\.\d+)*)\.?\s*(.*)$/);
  return m ? { no: m[1], name: m[2].trim() } : { no: '', name: t };
}
const apJoinNo_ = x => [x.no, x.name].filter(String).join(' ');

function apYearStatus_(ss, year) {
  const r = apRows_(ss, 'AP_Years').find(x => Number(x[0]) === year);
  return r ? (r[1] || AP_STATUS.PREPARE) : null;
}

// แก้ข้อมูลที่อนุมัติของโครงการได้ไหม: เตรียมการ = budget, เปิด = admin, ปิด = ไม่ได้
function apCanEditProjects_(ss, session, year) {
  const st = apYearStatus_(ss, year);
  if (!st || st === AP_STATUS.CLOSED) return false;
  if (st === AP_STATUS.OPEN) return hasRole_(session, 'admin');
  return hasRole_(session, 'budget');
}
function apEditDenied_(ss, year) {
  const st = apYearStatus_(ss, year);
  if (!st) return `ยังไม่มีปีการศึกษา ${year}`;
  if (st === AP_STATUS.CLOSED) return `ปีการศึกษา ${year} ปิดแล้ว แก้ไขไม่ได้`;
  return `ปีการศึกษา ${year} เปิดแล้ว ข้อมูลโครงการแก้ได้เฉพาะผู้ดูแลระบบ`;
}

function apReadConfig_(ss, year) {
  const r = apRows_(ss, 'AP_Config').find(x => Number(x[0]) === year);
  if (!r) return null;
  const parse = (s, d) => { try { return JSON.parse(s) || d; } catch (e) { return d; } };
  return { strategies: parse(r[1], []), deputies: parse(r[2], {}) };
}

// สร้างชุดตั้งค่าจากข้อมูลโครงการของปีนั้น (ใช้กับปี 2568 ที่นำเข้ามาโดยยังไม่มี AP_Config)
function apDeriveConfig_(ss, year) {
  const rows = apRows_(ss, 'AP_Projects').filter(r => Number(r[1]) === year);
  if (!rows.length) return null;
  const strategies = [], byNo = {}, deputies = {};
  rows.forEach(r => {
    const s = apSplitNo_(r[6]), t = apSplitNo_(r[7]);
    if (s.no && !byNo[s.no]) { byNo[s.no] = { no: s.no, name: s.name, tactics: [] }; strategies.push(byNo[s.no]); }
    if (s.no && t.no && !byNo[s.no].tactics.some(x => x.no === t.no)) byNo[s.no].tactics.push({ no: t.no, name: t.name });
    const g = apClean_(r[2]);
    if (g && !deputies[g] && apClean_(r[8])) deputies[g] = { name: apClean_(r[8]), position: apClean_(r[9]) };
  });
  const num = a => a.split('.').map(Number);
  const cmp = (a, b) => { const x = num(a.no), y = num(b.no); for (let i = 0; i < Math.max(x.length, y.length); i++) { if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) - (y[i] || 0); } return 0; };
  strategies.sort(cmp).forEach(s => s.tactics.sort(cmp));
  return { strategies: strategies, deputies: deputies };
}

// รายชื่อจากชีต Users (ชื่อ + ตำแหน่งเท่านั้น)
function apUsers_(ss) {
  const sheet = ss.getSheetByName('Users');
  if (!sheet) return [];
  const t = readByHeaders_(sheet.getDataRange().getValues(), { name: 'Name', position: 'Position' });
  const seen = {};
  return t.rows.map(r => ({ name: apClean_(r.name), position: apClean_(r.position) }))
    .filter(u => u.name && !seen[u.name] && (seen[u.name] = true));
}

// ตั้งค่าของปี + ชุดที่คัดลอกได้จากปีก่อน + รายชื่อผู้ใช้ (สิทธิ์ budget)
function handleGetApConfig(data, ss, session) {
  const year = parseInt(data.year);
  const prevYears = apRows_(ss, 'AP_Years').map(r => Number(r[0])).filter(y => y < year).sort((a, b) => b - a);
  let copyFrom = null;
  for (let i = 0; i < prevYears.length && !copyFrom; i++) {
    const c = apReadConfig_(ss, prevYears[i]) || apDeriveConfig_(ss, prevYears[i]);
    if (c && c.strategies.length) copyFrom = { year: prevYears[i], config: c };
  }
  return { status: 'success', config: apReadConfig_(ss, year), copyFrom: copyFrom, users: apUsers_(ss),
    groups: AP_GROUPS, canEdit: apCanEditProjects_(ss, session, year), yearStatus: apYearStatus_(ss, year) };
}

function handleSaveApConfig(data, ss, session) {
  const year = parseInt(data.year);
  if (!apCanEditProjects_(ss, session, year)) return { status: 'error', message: apEditDenied_(ss, year) };
  const input = data.config || {};
  const seen = {}, strategies = [];
  for (const s of (input.strategies || [])) {
    const no = apClean_(s.no), name = apClean_(s.name);
    if (!no && !name) continue;
    if (!/^\d+$/.test(no)) return { status: 'error', message: `เลขยุทธศาสตร์ "${no || name}" ต้องเป็นตัวเลข เช่น 1` };
    if (!name) return { status: 'error', message: `กรุณาใส่ชื่อยุทธศาสตร์ที่ ${no}` };
    if (seen[no]) return { status: 'error', message: `เลขยุทธศาสตร์ ${no} ซ้ำ` };
    seen[no] = true;
    const tactics = [];
    for (const t of (s.tactics || [])) {
      const tno = apClean_(t.no), tname = apClean_(t.name);
      if (!tno && !tname) continue;
      if (!new RegExp('^' + no + '\\.\\d+$').test(tno)) return { status: 'error', message: `เลขกลยุทธ์ "${tno || tname}" ต้องขึ้นต้นด้วย ${no}. เช่น ${no}.1` };
      if (!tname) return { status: 'error', message: `กรุณาใส่ชื่อกลยุทธ์ ${tno}` };
      if (tactics.some(x => x.no === tno)) return { status: 'error', message: `เลขกลยุทธ์ ${tno} ซ้ำ` };
      tactics.push({ no: tno, name: tname });
    }
    strategies.push({ no: no, name: name, tactics: tactics });
  }
  const deputies = {};
  AP_GROUPS.forEach(g => {
    const d = (input.deputies || {})[g.name] || {};
    if (apClean_(d.name)) deputies[g.name] = { name: apClean_(d.name), position: apClean_(d.position) };
  });
  const sheet = apConfigSheet_(ss);
  const found = findRow_(sheet, r => Number(r[0]) === year);
  const row = [year, JSON.stringify(strategies), JSON.stringify(deputies), session.name, new Date().toISOString()];
  if (found) sheet.getRange(found.row, 1, 1, row.length).setValues([row]);
  else sheet.appendRow(row);
  return { status: 'success', message: 'บันทึกการตั้งค่าแล้ว' };
}

// ตรวจข้อมูลโครงการ 1 รายการ → { id, values (คอลัมน์ 1–10 + งบ) } หรือ { errors: [...] }
function apCheckProject_(p, ctx) {
  const errors = [], warnings = [];
  const id = apClean_(p.id).toUpperCase();
  let groupName = apClean_(p.group).replace(/^กลุ่ม(บริหาร)?(งาน)?\s*/, '');
  // กิจกรรมย่อย: ต้องมีโครงการหลัก, ช่องที่เว้นไว้ใช้ตามโครงการหลัก
  const isSub = apIsSub_(id), base = apBaseId_(id);
  const main = isSub ? ctx.mainOf(base) : null;
  if (isSub && !main) errors.push(`ไม่พบโครงการหลัก ${base} (เพิ่มโครงการหลัก ${base} พร้อมงบรวมก่อน)`);
  if (main) {
    if (!groupName) groupName = apClean_(main[2]);
    if (!apClean_(p.strategy)) p = Object.assign({}, p, { strategy: main[6] });
    if (!apClean_(p.tactic)) p = Object.assign({}, p, { tactic: main[7] });
  }
  const m = id.match(AP_ID_RE);
  if (!id) errors.push('ไม่มีรหัสโครงการ');
  else if (!m) errors.push(`รหัส "${id}" ไม่ถูกรูปแบบ (เช่น A6901 หรือ A6901.1)`);
  const byPrefix = m ? AP_GROUPS.find(g => g.prefix === m[1]) : null;
  if (!groupName && byPrefix) groupName = byPrefix.name;
  const group = AP_GROUPS.find(g => g.name === groupName);
  if (!group) errors.push(`กลุ่มงาน "${groupName}" ไม่ถูกต้อง (วิชาการ / งบประมาณ / บริหารทั่วไป / บุคคล)`);
  if (m && group && m[1] !== group.prefix) errors.push(`รหัส ${id} ขึ้นต้นด้วย ${m[1]} แต่กลุ่มงาน${group.name}ต้องขึ้นต้นด้วย ${group.prefix}`);
  if (m && 2500 + parseInt(m[2], 10) !== ctx.year) errors.push(`รหัส ${id} เป็นของปีการศึกษา ${2500 + parseInt(m[2], 10)} ไม่ใช่ ${ctx.year}`);

  const name = apClean_(p.name).replace(/^โครงการ\s*/, '');   // ระบบเติม "โครงการ" ให้เองในเล่ม
  if (!name) errors.push('ไม่มีชื่อโครงการ');

  const owner = apClean_(p.owner);
  const user = ctx.users.find(u => u.name === owner);
  if (!owner) errors.push('ไม่มีผู้รับผิดชอบ');
  else if (!user) errors.push(`ไม่พบ "${owner}" ในรายชื่อผู้ใช้ (ต้องตรงกับชีต Users)`);

  const strategies = (ctx.config && ctx.config.strategies) || [];
  const sNo = apSplitNo_(p.strategy).no, tNo = apSplitNo_(p.tactic).no;
  const strategy = strategies.find(s => s.no === sNo);
  const tactic = strategy ? strategy.tactics.find(t => t.no === tNo) : null;
  if (!strategies.length) errors.push('ยังไม่ได้ตั้งยุทธศาสตร์ของปีนี้ (แท็บตั้งค่าปีการศึกษา)');
  else if (!strategy) errors.push(`ไม่พบยุทธศาสตร์ "${apClean_(p.strategy)}"`);
  else if (!tactic) errors.push(`ไม่พบกลยุทธ์ "${apClean_(p.tactic)}" ในยุทธศาสตร์ที่ ${strategy.no}`);

  const rawBudget = String(p.budget == null ? '' : p.budget).replace(/[,\s]|บาท/g, '');
  let budget = rawBudget === '' ? 0 : Number(rawBudget);
  if (isSub) {
    // งบอยู่ที่โครงการหลัก: ไม่ใช้ตัวเลขในแถวกิจกรรมย่อย
    if (rawBudget !== '' && Number(rawBudget) !== 0) warnings.push(`ไม่ใช้งบในแถวนี้ ใช้งบรวมของโครงการ ${base}`);
    budget = '';
  } else if (isNaN(budget) || budget < 0) errors.push(`งบประมาณ "${p.budget}" ไม่ใช่ตัวเลข`);

  if (errors.length) return { id: id, errors: errors, warnings: warnings };
  const dep = (ctx.config.deputies || {})[group.name] || {};
  return { id: id, values: [id, ctx.year, group.name, name, owner, user.position, apJoinNo_(strategy), apJoinNo_(tactic), dep.name || '', dep.position || ''], budget: budget, warnings: warnings };
}

function apProjectCtx_(ss, year) {
  const rows = {};
  apRows_(ss, 'AP_Projects').forEach(r => { if (Number(r[1]) === year) rows[String(r[0])] = r; });
  const extra = {};   // โครงการหลักที่อยู่ในตารางที่วางมาด้วยกัน
  const reported = {};
  ['AP_Reports', 'AP_Evaluations'].forEach(n => apRows_(ss, n).forEach(r => { if (Number(r[1]) === year) reported[String(r[0])] = true; }));
  return {
    year: year, config: apReadConfig_(ss, year), users: apUsers_(ss), rows: rows, reported: reported,
    // แถวโครงการหลัก (ต้องเป็นรหัสไม่มีจุด และไม่ถูกยกเลิก)
    mainOf: base => extra[base] || (rows[base] && String(rows[base][26] || '').trim() !== AP_CANCELLED ? rows[base] : null),
    addMain: (base, values, budget) => { const r = values.slice(); while (r.length < 26) r.push(''); r[22] = budget; extra[base] = r; }
  };
}

// แบ่งโครงการเป็นกิจกรรมย่อยได้ไหม: โครงการหลักต้องยังไม่มีรายงาน/ผลประเมินของตัวเอง
function apSubBlocked_(ctx, id) {
  const base = apBaseId_(id);
  if (!apIsSub_(id) || !ctx.rows[base] || ctx.reported[base] === undefined) return '';
  return `${base} มีรายงานหรือผลประเมินแล้ว แบ่งเป็นกิจกรรมย่อยไม่ได้`;
}

// เขียนโครงการลงชีต: แถวเดิม = แก้เฉพาะช่องที่อนุมัติ (ไม่แตะข้อมูลที่ครูกรอก), แถวใหม่ = ต่อท้าย
function apWriteProject_(sheet, checked, rowIndex) {
  if (rowIndex) {
    sheet.getRange(rowIndex, 1, 1, 10).setValues([checked.values]);
    // กิจกรรมย่อย (งบว่าง) ไม่เขียนทับช่องงบ → ไม่ล้างค่าที่มีอยู่เดิม
    if (checked.budget !== '') sheet.getRange(rowIndex, 23).setValue(checked.budget);
    return;
  }
  const row = checked.values.concat(['', '', '', '', '', '', '', '', '', '', '', '', checked.budget, '', '', '', '']);
  sheet.appendRow(row);
}

// แถวของโครงการในปีนั้น: { รหัส: เลขแถว }
function apProjectRowMap_(sheet, year) {
  const map = {};
  sheet.getDataRange().getValues().forEach((r, i) => { if (i > 0 && r[0] !== '' && Number(r[1]) === year) map[String(r[0])] = i + 1; });
  return map;
}

// เพิ่ม/แก้ไขโครงการทีละรายการ (data.isNew = เพิ่มใหม่)
function handleSaveApProject(data, ss, session) {
  const year = parseInt(data.year);
  if (!apCanEditProjects_(ss, session, year)) return { status: 'error', message: apEditDenied_(ss, year) };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { status: 'error', message: 'มีการบันทึกอยู่ กรุณาลองใหม่' };
  try {
    const ctx = apProjectCtx_(ss, year);
    const checked = apCheckProject_(data.project || {}, ctx);
    if (checked.errors) return { status: 'error', message: checked.errors.join('<br>') };
    const sheet = apProjectsSheet_(ss);
    const map = apProjectRowMap_(sheet, year);
    // แก้ไข: เปลี่ยนรหัสได้ ถ้ายังไม่มีรายงาน/ผลประเมินผูกกับรหัสเดิม และไม่ใช่โครงการหลักที่มีกิจกรรมย่อย
    const original = data.isNew ? '' : apClean_(data.originalId || checked.id).toUpperCase();
    if (data.isNew && map[checked.id]) return { status: 'error', message: `มีรหัส ${checked.id} แล้ว` };
    if (!data.isNew && !map[original]) return { status: 'error', message: `ไม่พบโครงการ ${original}` };
    if (!data.isNew && original !== checked.id) {
      if (map[checked.id]) return { status: 'error', message: `มีรหัส ${checked.id} แล้ว` };
      if (ctx.reported[original]) return { status: 'error', message: `${original} มีรายงานหรือผลประเมินแล้ว เปลี่ยนรหัสไม่ได้` };
      if (Object.keys(map).some(k => k.indexOf(original + '.') === 0)) return { status: 'error', message: `${original} เป็นโครงการหลักที่มีกิจกรรมย่อย เปลี่ยนรหัสไม่ได้` };
      if (apBaseId_(checked.id) === original) return { status: 'error', message: `ใช้ "จัดการ → เพิ่มกิจกรรมย่อย" แทนการเปลี่ยนรหัส ${original} เป็น ${checked.id}` };
    }
    // กิจกรรมย่อยใหม่ หรือเปลี่ยนรหัสเป็นกิจกรรมย่อย: โครงการหลักต้องยังไม่มีรายงานของตัวเอง
    if (apIsSub_(checked.id) && (data.isNew || original !== checked.id)) {
      const blocked = apSubBlocked_(ctx, checked.id);
      if (blocked) return { status: 'error', message: blocked };
    }
    apWriteProject_(sheet, checked, data.isNew ? null : map[original]);
    const note = checked.warnings.length ? ` (${checked.warnings.join(', ')})` : '';
    return { status: 'success', message: (data.isNew ? `เพิ่ม ${checked.id} แล้ว` : `บันทึก ${checked.id} แล้ว`) + note, id: checked.id };
  } finally {
    lock.releaseLock();
  }
}

// ยกเลิก / นำกลับโครงการ (ไม่ลบแถว)
function handleCancelApProject(data, ss, session) {
  const year = parseInt(data.year), id = apClean_(data.id);
  if (!apCanEditProjects_(ss, session, year)) return { status: 'error', message: apEditDenied_(ss, year) };
  const sheet = apProjectsSheet_(ss);
  const map = apProjectRowMap_(sheet, year);
  if (!map[id]) return { status: 'error', message: `ไม่พบโครงการ ${id}` };
  // โครงการหลัก → ยกเลิก/นำกลับพร้อมกิจกรรมย่อยทั้งหมด
  const ids = [id].concat(apIsSub_(id) ? [] : Object.keys(map).filter(k => k.indexOf(id + '.') === 0));
  const cancel = data.cancelled !== false;
  if (cancel) {
    const sent = apRows_(ss, 'AP_Reports').filter(r => Number(r[1]) === year && ids.indexOf(String(r[0])) !== -1 && r[5] === AP_REPORT_STATUS.SUBMITTED).map(r => String(r[0]));
    if (sent.length) return { status: 'error', message: `${sent.join(', ')} ส่งรายงานแล้ว ยกเลิกไม่ได้` };
  }
  if (!cancel && apIsSub_(id)) {
    const base = apBaseId_(id);
    if (map[base] && String(sheet.getRange(map[base], AP_PROJECT_STATUS_COL).getValues()[0][0]).trim() === AP_CANCELLED) {
      return { status: 'error', message: `โครงการหลัก ${base} ถูกยกเลิกอยู่ ให้นำ ${base} กลับก่อน` };
    }
  }
  ids.forEach(k => sheet.getRange(map[k], AP_PROJECT_STATUS_COL).setValue(cancel ? AP_CANCELLED : ''));
  const more = ids.length > 1 ? ` พร้อมกิจกรรมย่อย ${ids.length - 1} รายการ` : '';
  return { status: 'success', message: (cancel ? `ยกเลิก ${id} แล้ว` : `นำ ${id} กลับมาแล้ว`) + more };
}

// วางจากตาราง: data.rows = [[รหัส, ชื่อ, ผู้รับผิดชอบ, ยุทธศาสตร์, กลยุทธ์, งบประมาณ, กลุ่มงาน], ...]
// data.commit = false → ตรวจอย่างเดียว (แสดงตัวอย่าง), true → บันทึกเฉพาะแถวที่ถูกต้อง
function handleImportApProjects(data, ss, session) {
  const year = parseInt(data.year);
  if (!apCanEditProjects_(ss, session, year)) return { status: 'error', message: apEditDenied_(ss, year) };
  const rows = Array.isArray(data.rows) ? data.rows.slice(0, 500) : [];
  if (!rows.length) return { status: 'error', message: 'ไม่มีข้อมูล' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { status: 'error', message: 'มีการบันทึกอยู่ กรุณาลองใหม่' };
  try {
    const ctx = apProjectCtx_(ss, year);
    const sheet = data.commit ? apProjectsSheet_(ss) : null;
    const map = sheet ? apProjectRowMap_(sheet, year) : {};
    if (!sheet) apRows_(ss, 'AP_Projects').forEach((r, i) => { if (Number(r[1]) === year) map[String(r[0])] = true; });
    // ตรวจโครงการหลัก/โครงการเดี่ยวก่อน แล้วจึงตรวจกิจกรรมย่อย (กิจกรรมย่อยอ้างโครงการหลักในตารางเดียวกันได้)
    const seen = {}, result = [];
    const check = (r, i) => {
      const c = apCheckProject_({ id: r[0], name: r[1], owner: r[2], strategy: r[3], tactic: r[4], budget: r[5], group: r[6] }, ctx);
      if (!c.errors && seen[c.id]) c.errors = [`รหัส ${c.id} ซ้ำกับแถวก่อนหน้าในตาราง`];
      if (!c.errors && apIsSub_(c.id) && !map[c.id]) { const b = apSubBlocked_(ctx, c.id); if (b) c.errors = [b]; }
      if (c.id) seen[c.id] = true;
      if (!c.errors && !apIsSub_(c.id)) ctx.addMain(c.id, c.values, c.budget);
      result[i] = { line: i + 1, id: c.id, name: c.values ? c.values[3] : apClean_(r[1]), owner: apClean_(r[2]),
        action: c.errors ? 'error' : (map[c.id] ? 'update' : 'new'), errors: c.errors || [], warnings: c.warnings || [], checked: c };
    };
    rows.forEach((r, i) => { if (!apIsSub_(apClean_(r[0]))) check(r, i); });
    rows.forEach((r, i) => { if (apIsSub_(apClean_(r[0]))) check(r, i); });
    let saved = 0;
    if (data.commit) {
      result.filter(x => x.action !== 'error').forEach(x => { apWriteProject_(sheet, x.checked, x.action === 'update' ? map[x.id] : null); saved++; });
    }
    result.forEach(x => { delete x.checked; });
    return { status: 'success', data: result, saved: saved,
      message: data.commit ? `บันทึก ${saved} รายการ` : '' };
  } finally {
    lock.releaseLock();
  }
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

// ==========================================
// บันทึกผลการดำเนินงาน (ครูผู้รับผิดชอบ)
// ------------------------------------------
// - บันทึกได้เมื่อปี "เปิด" โดยผู้รับผิดชอบ (หรือ admin) โครงการหลักไม่ต้องบันทึก
// - รายละเอียดโครงการ (ระยะเวลา … Action) เก็บในคอลัมน์ 11–22 ของ AP_Projects (ที่เดียวกับปี 2568)
// - ผลการดำเนินงานเก็บเป็น JSON ใน AP_Reports (รูปแบบเดียวกับปี 2568 → เล่มรายงานอ่านได้ทันที)
// - บันทึกร่าง = "กำลังกรอก", ส่งรายงาน = "ส่งรายงานแล้ว" → ผู้รับผิดชอบแก้ไขเองได้จนกว่ากรรมการจะเริ่มประเมิน
// - ภาพ/ไฟล์แนบเก็บในโฟลเดอร์ WeM_APReports (ทุกคนที่มีลิงก์ดูได้) เล่มฉบับรวมไฟล์แนบเก็บใน WeM_APBooks
// ==========================================
const AP_REPORT_FOLDER = 'WeM_APReports';
const AP_MAX_IMAGES = 6;
const AP_DETAIL_KEYS = ['startMonth', 'startYear', 'endMonth', 'endYear', 'rationale', 'objectives',
  'goalsQuant', 'goalsQual', 'plan', 'do', 'check', 'action'];   // = คอลัมน์ 11–22

// ข้อมูลที่ต้องใช้ตรวจสิทธิ์และแสดงฟอร์มของรายการหนึ่ง
function apReportCtx_(ss, session, id) {
  id = apClean_(id);
  const all = apRows_(ss, 'AP_Projects');
  const p = all.find(r => String(r[0]) === id);
  if (!p) return { error: 'ไม่พบโครงการ' };
  const year = Number(p[1]);
  const yearRows = all.filter(r => Number(r[1]) === year);
  const mains = apMainMap_(yearRows);
  if (mains[id]) return { error: `${id} เป็นโครงการหลัก ให้บันทึกผลที่กิจกรรมย่อยแต่ละรายการ` };
  const isOwner = apClean_(p[4]) === apClean_(session.name);
  if (!isOwner && !apScopeSees_(apScope_(ss, session, year), p)) return { error: 'ไม่มีสิทธิ์ดูโครงการนี้' };
  const repSheet = apSheet_(ss, 'AP_Reports');
  const rep = findRow_(repSheet, r => String(r[0]) === id && Number(r[1]) === year);
  const status = rep ? (rep.values[5] || '') : '';
  const evaluated = apRows_(ss, 'AP_Evaluations').some(r => String(r[0]) === id && Number(r[1]) === year);
  const open = apYearStatus_(ss, year) === AP_STATUS.OPEN;
  const cancelled = String(p[26] || '').trim() === AP_CANCELLED;
  const canEdit = open && !cancelled && !evaluated && (isOwner || hasRole_(session, 'admin'));
  return { id: id, p: p, year: year, yearRows: yearRows, mains: mains, rep: rep, repSheet: repSheet, status: status,
    evaluated: evaluated, open: open, canEdit: canEdit, isOwner: isOwner };
}

const apParseReport_ = s => { try { return JSON.parse(s || '{}') || {}; } catch (e) { return {}; } };
const apNumOrBlank_ = v => { const s = String(v == null ? '' : v).replace(/[,\s]|บาท/g, ''); return s === '' || isNaN(Number(s)) ? '' : Number(s); };

// ยอดใช้จริงรวมของรายงาน
const apUsedSum_ = report => (report.budgetByYear || []).reduce((s, b) => s + (Number(apNumOrBlank_(b.used)) || 0), 0);

// เปิดฟอร์ม: ข้อมูลโครงการ + รายงาน + บริบทงบ (กิจกรรมย่อย: งบรวมของโครงการหลัก และยอดที่กิจกรรมอื่นใช้)
function handleGetApReport(data, ss, session) {
  const c = apReportCtx_(ss, session, data.id);
  if (c.error) return { status: 'error', message: c.error };
  const p = c.p, base = apBaseId_(c.id);
  const detail = {};
  AP_DETAIL_KEYS.forEach((k, i) => { detail[k] = p[10 + i] === undefined ? '' : p[10 + i]; });
  let shared = null;
  if (base !== c.id && c.mains[base]) {
    const subs = c.yearRows.filter(r => String(r[0]).indexOf(base + '.') === 0 && String(r[0]) !== c.id && String(r[26] || '').trim() !== AP_CANCELLED);
    const reps = {};
    apRows_(ss, 'AP_Reports').filter(r => Number(r[1]) === c.year).forEach(r => { reps[String(r[0])] = r; });
    shared = { mainId: base, mainName: c.mains[base].name, total: Number(apNumOrBlank_(c.mains[base].budget)) || 0,
      others: subs.map(r => ({ id: String(r[0]), owner: r[4], used: reps[String(r[0])] ? apUsedSum_(apParseReport_(reps[String(r[0])][2])) : 0 })) };
  }
  return {
    status: 'success',
    project: { id: c.id, year: c.year, group: p[2], name: p[3], owner: p[4], ownerPos: p[5], strategy: p[6], tactic: p[7], budget: p[22] },
    detail: detail, report: c.rep ? apParseReport_(c.rep.values[2]) : {}, reportStatus: c.status,
    bookUrl: c.rep ? (c.rep.values[3] || '') : '', shared: shared, fiscalYears: [c.year, c.year + 1],
    canEdit: c.canEdit, evaluated: c.evaluated,
    yearOpen: c.open, maxImages: AP_MAX_IMAGES
  };
}

// ทำความสะอาดข้อมูลรายงานจากฟอร์ม (เก็บเฉพาะช่องที่รู้จัก)
function apCleanReport_(r, fiscalYears) {
  const t = v => String(v == null ? '' : v).replace(/\r\n?/g, '\n').trim();
  const pair = o => ({ quantitative: t((o || {}).quantitative), qualitative: t((o || {}).qualitative) });
  const crit = r.criteria || {}, att = r.attachments || {};
  const budgets = fiscalYears.map(fy => {
    const b = (r.budgetByYear || []).find(x => Number(x.fiscalYear) === fy) || {};
    const planned = apNumOrBlank_(b.planned), used = apNumOrBlank_(b.used);
    return { fiscalYear: fy, planned: planned, used: used,
      remaining: planned === '' && used === '' ? '' : (Number(planned) || 0) - (Number(used) || 0) };
  });
  const url = v => /^https:\/\/(drive|docs)\.google\.com\//.test(t(v)) ? t(v) : '';
  return {
    budgetByYear: budgets, tools: pair(r.tools), analysis: pair(r.analysis),
    criteria: { quantPass: t(crit.quantPass), quantFail: t(crit.quantFail), qualPass: t(crit.qualPass), qualFail: t(crit.qualFail) },
    outputs: pair(r.outputs), problems: t(r.problems), suggestions: t(r.suggestions),
    images: (r.images || []).map(url).filter(String).slice(0, AP_MAX_IMAGES),
    attachments: { project: url(att.project), order: url(att.order), others: url(att.others) }
  };
}

// บันทึก (ใช้ทั้งบันทึกร่างและส่งรายงาน)
function apSaveReport_(ss, session, data, submit) {
  const c = apReportCtx_(ss, session, data.id);
  if (c.error) return { status: 'error', message: c.error };
  if (!c.canEdit) {
    if (!c.open) return { status: 'error', message: 'ปีการศึกษานี้ยังไม่เปิดให้บันทึกผล' };
    if (c.evaluated) return { status: 'error', message: 'กรรมการเริ่มประเมินแล้ว แก้ไขรายงานไม่ได้' };
    return { status: 'error', message: 'บันทึกได้เฉพาะผู้รับผิดชอบโครงการ' };
  }
  const detailIn = data.detail || {};
  const detail = AP_DETAIL_KEYS.map(k => String(detailIn[k] == null ? '' : detailIn[k]).replace(/\r\n?/g, '\n').trim());
  const report = apCleanReport_(data.report || {}, [c.year, c.year + 1]);

  if (submit) {
    const miss = [];
    const d = k => detail[AP_DETAIL_KEYS.indexOf(k)];
    if (!d('startMonth') || !d('endMonth')) miss.push('ระยะเวลาดำเนินงาน');
    if (!d('rationale')) miss.push('หลักการและเหตุผล');
    if (!d('objectives')) miss.push('วัตถุประสงค์');
    if (!d('goalsQuant') && !d('goalsQual')) miss.push('เป้าหมาย');
    if (!report.outputs.quantitative && !report.outputs.qualitative) miss.push('ผลการดำเนินงาน (ผลผลิต)');
    if (miss.length) return { status: 'error', message: 'กรุณากรอกให้ครบก่อนส่ง: ' + miss.join(', ') };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { status: 'error', message: 'มีการบันทึกอยู่ กรุณาลองใหม่' };
  try {
    const projSheet = apProjectsSheet_(ss);
    const row = apProjectRowMap_(projSheet, c.year)[c.id];
    projSheet.getRange(row, 11, 1, AP_DETAIL_KEYS.length).setValues([detail]);
    const now = new Date().toISOString();
    const status = submit ? AP_REPORT_STATUS.SUBMITTED : AP_REPORT_STATUS.DRAFT;
    const rep = findRow_(c.repSheet, r => String(r[0]) === c.id && Number(r[1]) === c.year);
    if (rep) {
      c.repSheet.getRange(rep.row, 3).setValue(JSON.stringify(report));
      c.repSheet.getRange(rep.row, 6, 1, 4).setValues([[status, submit ? now : (rep.values[6] || ''), session.name, now]]);
    } else {
      c.repSheet.appendRow([c.id, c.year, JSON.stringify(report), '', '', status, submit ? now : '', session.name, now]);
    }
    return { status: 'success', message: submit ? 'ส่งรายงานแล้ว' : 'บันทึกร่างแล้ว', reportStatus: status };
  } finally {
    lock.releaseLock();
  }
}

function handleSaveApReport(data, ss, session) { return apSaveReport_(ss, session, data, false); }
function handleSubmitApReport(data, ss, session) { return apSaveReport_(ss, session, data, true); }

// อัปโหลดภาพ/ไฟล์แนบทีละไฟล์ → คืนลิงก์ (หน้าเว็บนำลิงก์ไปใส่ในรายงานแล้วบันทึก)
// kind: image | project | order | others
function handleUploadApReportFile(data, ss, session) {
  const c = apReportCtx_(ss, session, data.id);
  if (c.error) return { status: 'error', message: c.error };
  if (!c.canEdit) return { status: 'error', message: 'แก้ไขรายงานนี้ไม่ได้' };
  const kinds = { image: 'ภาพ', project: 'สำเนาโครงการ', order: 'สำเนาคำสั่ง', others: 'เอกสารอื่น' };
  if (!kinds[data.kind] || !data.base64) return { status: 'error', message: 'ข้อมูลไฟล์ไม่ถูกต้อง' };
  const mime = data.kind === 'image' ? 'image/jpeg' : 'application/pdf';
  const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
  const file = saveBase64File_(getFolder_(AP_REPORT_FOLDER), data.base64, mime,
    `${c.id}_${kinds[data.kind]}_${stamp}.${data.kind === 'image' ? 'jpg' : 'pdf'}`);
  return { status: 'success', url: fileViewUrl_(file.getId()), id: file.getId() };
}

// เก็บเล่มรายงานฉบับรวมไฟล์แนบ (หน้าเว็บรวมด้วย pdf-lib แล้วส่งมา) → ลิงก์ในคอลัมน์ "ไฟล์เล่มรายงาน"
function handleSaveApReportBook(data, ss, session) {
  const c = apReportCtx_(ss, session, data.id);
  if (c.error) return { status: 'error', message: c.error };
  if (!c.open) return { status: 'error', message: 'เก็บเล่มได้เฉพาะปีการศึกษาที่เปิดอยู่' };
  if (c.status !== AP_REPORT_STATUS.SUBMITTED) return { status: 'error', message: 'ต้องส่งรายงานก่อนจึงจะเก็บเล่มได้' };
  if (!c.isOwner && !hasRole_(session, 'budget')) return { status: 'error', message: 'ไม่มีสิทธิ์' };
  if (!data.base64) return { status: 'error', message: 'ไม่มีไฟล์เล่ม' };
  const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmm');
  const file = saveBase64File_(getFolder_(AP_BOOK_FOLDER), data.base64, MimeType.PDF, `เล่มรายงาน_${c.id}_${stamp}.pdf`);
  const url = fileViewUrl_(file.getId());
  c.repSheet.getRange(c.rep.row, 4).setValue(url);
  return { status: 'success', url: url };
}
