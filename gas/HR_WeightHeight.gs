// ==========================================
// น้ำหนัก/ส่วนสูงของนักเรียน — อ่านอย่างเดียวจากไฟล์ "03 น้ำหนักส่วนสูง" ชีต Record
// (ข้อมูลบันทึกจากระบบอื่น WeM ไม่เขียนกลับ)
// คอลัมน์: Timestamp, RecordMonth, Term (1/2569), Room (ป.1/1), SID, SNO, FullName, Weight, Height, BMI, Result
// - แดชบอร์ด (getWhDashboard): ทุกคน ได้เฉพาะจำนวนรวมรายห้อง/รายเดือน ไม่มีชื่อนักเรียน
// - รายคน (getWhRoom): ครูประจำชั้น (ช่อง Room ใน Users ตรงกับห้อง) เห็นห้องตัวเอง
//   บทบาท health ("งานอนามัย") / admin / ตำแหน่ง ผอ. และรอง ผอ. เห็นทุกห้อง
// ==========================================
const WH_SHEET_ID = '1BhJ0HMf9BuCt7SAWmKna7XLC1lHj27AoCHPa4yHhjIs';
const WH_SHEET = 'Record';
const WH_RESULTS = ['ผอม', 'ค่อนข้างผอม', 'สมส่วน', 'ท้วม', 'เริ่มอ้วน', 'อ้วน'];
const WH_WAIT = 'รอข้อมูล';
// ลำดับเดือนในปีการศึกษา (พ.ค. → เม.ย.)
const WH_MONTHS = ['พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม', 'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน'];
const WH_ROOM_RE = /^(อ|ป)\.\d+\/\d+$/;

// เพศจากคำนำหน้า: M = ชาย, F = หญิง, '' = ไม่ทราบ (ผู้ดูแลระบบให้แยกสี/สถิติตามเพศ 11 ธ.ค. 2569)
function whSex_(text) {
  const s = String(text || '').trim();
  if (/^(เด็กชาย|ด\.ช\.|นาย)/.test(s)) return 'M';
  if (/^(เด็กหญิง|ด\.ญ\.|นางสาว|นาง)/.test(s)) return 'F';
  return '';
}

function whNum_(v) { const n = Number(v); return isFinite(n) && n > 0 ? Math.round(n * 100) / 100 : null; }

// อ่านทุกแถว → [{ key, label, room, sid, sno, name, weight, height, bmi, result }]
// key = ปีการศึกษา*100 + ลำดับเดือน (เรียงได้) label = "พฤศจิกายน 2569" (ม.ค.–เม.ย. เป็นปี พ.ศ. ถัดไป)
// ถ้านักเรียนคนเดียวมีหลายแถวในเดือนเดียวกัน ใช้แถวล่าสุด
function whRows_() {
  const sheet = SpreadsheetApp.openById(WH_SHEET_ID).getSheetByName(WH_SHEET);
  if (!sheet) return [];
  const values = sheet.getDataRange().getDisplayValues(); // ข้อความตามที่เห็น (กัน Term "1/2569" ถูกแปลงเป็นวันที่)
  if (values.length < 2) return [];
  const t = readByHeaders_(values, {
    month: 'RecordMonth', term: 'Term', room: 'Room', sid: 'SID', sno: 'SNO', name: 'FullName',
    weight: 'Weight', height: 'Height', bmi: 'BMI', result: 'Result'
  });
  const byKey = {};
  t.rows.forEach(r => {
    const mi = WH_MONTHS.indexOf(String(r.month).trim());
    const ym = String(r.term).match(/(\d{4})/);
    const room = String(r.room).trim();
    const sid = String(r.sid).trim();
    if (mi < 0 || !ym || !room || !sid) return;
    const year = Number(ym[1]);
    const weight = whNum_(r.weight), height = whNum_(r.height);
    let result = String(r.result || '').trim();
    if (!weight || !height || WH_RESULTS.indexOf(result) < 0) result = WH_WAIT;
    byKey[sid + '|' + (year * 100 + mi)] = {
      key: year * 100 + mi, label: WH_MONTHS[mi] + ' ' + (mi >= 8 ? year + 1 : year),
      room, sid, sno: Number(r.sno) || 0, name: String(r.name || '').trim(), sex: whSex_(r.name),
      weight, height, bmi: result === WH_WAIT ? null : whNum_(r.bmi), result
    };
  });
  const rows = Object.keys(byKey).map(k => byKey[k]);
  whFlag_(rows);
  return rows;
}

// ตรวจความผิดปกติ (ผู้ดูแลระบบกำหนด 11 ธ.ค. 2569) เทียบกับครั้งก่อนที่ชั่ง/วัดได้ของเด็กคนเดียวกัน
// r.f = [{ t, d, pk, pv }] t: typo (น้ำหนัก ≥ ส่วนสูง หรือ BMI < 10 / > 45 — น่าจะพิมพ์ผิด, แดง)
//   hdrop (ส่วนสูงลดลงทุกกรณี, แดง) — เกณฑ์เหลือง wjump / hjump ผู้ดูแลระบบให้เอาออก 11 ธ.ค. 2569
//   near (|ส่วนสูง − น้ำหนัก| < 20 — ผู้ดูแลระบบเพิ่ม 11 ธ.ค. 2569, แดง)
//   bmi (BMI < 10 หรือ > 45 — แยกออกจาก typo ตามที่ผู้ดูแลระบบขอ 11 ธ.ค. 2569, แดง) typo จึงเหลือเฉพาะน้ำหนัก ≥ ส่วนสูง
//   d = ส่วนต่าง, pk / pv = เดือนและค่าครั้งก่อน — ค่าที่น่าจะพิมพ์ผิด (typo / bmi / near) ไม่ใช้เป็นฐานเทียบครั้งถัดไป
const WH_FLAGS = ['typo', 'bmi', 'near', 'hdrop'];
const WH_NEAR = 20;
function whFlag_(rows) {
  const bySid = {};
  rows.forEach(r => { (bySid[r.sid] = bySid[r.sid] || []).push(r); });
  Object.keys(bySid).forEach(sid => {
    let prev = null;
    bySid[sid].sort((a, b) => a.key - b.key).forEach(r => {
      r.f = [];
      if (!r.weight || !r.height) return;
      const bmi = r.weight / Math.pow(r.height / 100, 2);
      if (r.weight >= r.height) r.f.push({ t: 'typo', d: Math.round(bmi * 10) / 10 });
      if (bmi < 10 || bmi > 45) r.f.push({ t: 'bmi', d: Math.round(bmi * 10) / 10 });
      const gap = Math.round(Math.abs(r.height - r.weight) * 10) / 10;
      if (gap < WH_NEAR) r.f.push({ t: 'near', d: gap });
      if (r.f.length) return;
      if (prev) {
        const dh = Math.round((r.height - prev.height) * 10) / 10;
        if (dh < 0) r.f.push({ t: 'hdrop', d: dh, pk: prev.key, pv: prev.height });
      }
      prev = r;
    });
  });
}

// รายชื่อนักเรียนจากชีต Student ของ WeM (อ่านอย่างเดียว) — ใช้เป็นจำนวนนักเรียนทั้งหมด (ผู้ดูแลระบบกำหนด 11 ธ.ค. 2569)
// แถวที่ช่อง Room ว่างไม่นับ
function whRoster_(ss) {
  const sheet = ss.getSheetByName('Student');
  if (!sheet) return [];
  const t = readByHeaders_(sheet.getDataRange().getValues(), { room: 'Room', sno: 'SNO', sid: 'SID', pre: 'Pre', name: 'Name', surname: 'Surname' });
  return t.rows.map(r => ({
    room: String(r.room || '').replace(/\s+/g, '').trim(), sid: String(r.sid || '').trim(), sno: Number(r.sno) || 0,
    name: (String(r.pre || '').trim() + String(r.name || '').trim() + ' ' + String(r.surname || '').trim()).trim(),
    sex: whSex_(r.pre)
  })).filter(r => r.room);
}

function whMonths_(rows) {
  const m = {};
  rows.forEach(r => { m[r.key] = r.label; });
  return Object.keys(m).map(Number).sort((a, b) => a - b).map(k => ({ key: k, label: m[k] }));
}

// ห้องที่ผู้ใช้ดูรายคนได้: { all: true } หรือ { all: false, rooms: ['ป.1/1'] }
// role = บทบาทที่เห็นทุกห้อง (น้ำหนัก/ส่วนสูง = health, คุณลักษณะอันพึงประสงค์ = character)
function whAccess_(ss, session, role) {
  if (hasRole_(session, role || 'health')) return { all: true, rooms: [] };
  const users = ss.getSheetByName('Users');
  if (!users) return { all: false, rooms: [] };
  const t = readByHeaders_(users.getDataRange().getValues(), { name: 'Name', position: 'Position', room: 'Room' });
  const me = t.rows.find(r => String(r.name).trim() === String(session.name).trim());
  if (!me) return { all: false, rooms: [] };
  const pos = String(me.position).trim();
  if (pos === 'ผู้อำนวยการสถานศึกษา' || pos === 'รองผู้อำนวยการสถานศึกษา') return { all: true, rooms: [] };
  const room = String(me.room || '').replace(/\s+/g, '').trim();
  return { all: false, rooms: WH_ROOM_RE.test(room) ? [room] : [] }; // "ป.4" (ระดับชั้น) / "-" = เห็นเฉพาะแดชบอร์ด
}

// รวมสถิติรายเดือน/รายห้อง — stats[key][room] = { n: จำนวนนักเรียน, c: [จำนวนแต่ละระดับตาม WH_RESULTS], w: รอข้อมูล,
//   sw / sh: ผลรวมน้ำหนัก / ส่วนสูงของผู้ที่ชั่งแล้ว (เฉลี่ย = sw / (n - w)),
//   dk / dw / dh: จำนวนนักเรียน และผลรวมน้ำหนัก / ส่วนสูงที่เพิ่มขึ้นจากเดือนแรกของปีการศึกษา (คนเดียวกัน),
//   f: จำนวนแต่ละประเภทความผิดปกติ (ตาม WH_FLAGS), fs: จำนวนนักเรียนที่มีอย่างน้อย 1 รายการ }
function whAgg_(rows, first) {
  const stats = {};
  rows.forEach(r => {
    const s = ((stats[r.key] = stats[r.key] || {})[r.room] = stats[r.key][r.room] || { n: 0, c: WH_RESULTS.map(() => 0), w: 0, sw: 0, sh: 0, dk: 0, dw: 0, dh: 0, f: WH_FLAGS.map(() => 0), fs: 0 });
    s.n++;
    (r.f || []).forEach(x => { s.f[WH_FLAGS.indexOf(x.t)]++; });
    if ((r.f || []).length) s.fs++;
    const i = WH_RESULTS.indexOf(r.result);
    if (i >= 0) { s.c[i]++; s.sw += r.weight; s.sh += r.height; } else s.w++;
    const f = first[r.sid + '|' + Math.floor(r.key / 100)];
    if (i >= 0 && f && f.key < r.key) { s.dk++; s.dw += r.weight - f.weight; s.dh += r.height - f.height; }
  });
  Object.keys(stats).forEach(k => Object.keys(stats[k]).forEach(room => {
    const s = stats[k][room]; ['sw', 'sh', 'dw', 'dh'].forEach(f => { s[f] = Math.round(s[f] * 100) / 100; });
  }));
  return stats;
}

// แดชบอร์ด: stats (ทุกคน) + statsSex (แยกเพศ) + roster / rosterSex (จำนวนนักเรียนจากชีต Student) — ไม่มีชื่อนักเรียน
function handleGetWhDashboard(data, ss, session) {
  const rows = whRows_();
  const rooms = {}, first = {};
  rows.slice().sort((a, b) => a.key - b.key).forEach(r => {
    const fk = r.sid + '|' + Math.floor(r.key / 100);
    if (r.weight && r.height && !first[fk]) first[fk] = r;
  });
  rows.forEach(r => { rooms[r.room] = true; });
  const stats = whAgg_(rows, first);
  // แยกเพศ: statsSex.M / statsSex.F รูปแบบเดียวกับ stats
  const statsSex = { M: whAgg_(rows.filter(r => r.sex === 'M'), first), F: whAgg_(rows.filter(r => r.sex === 'F'), first) };
  const access = whAccess_(ss, session);
  const roster = {}, rosterSex = { M: {}, F: {} };
  whRoster_(ss).forEach(r => {
    roster[r.room] = (roster[r.room] || 0) + 1; rooms[r.room] = true;
    if (rosterSex[r.sex]) rosterSex[r.sex][r.room] = (rosterSex[r.sex][r.room] || 0) + 1;
  });
  return {
    status: 'success', results: WH_RESULTS, flags: WH_FLAGS, months: whMonths_(rows), stats, roster, statsSex, rosterSex,
    rooms: Object.keys(rooms).sort(whRoomSort_),
    myRooms: access.all ? Object.keys(rooms).sort(whRoomSort_) : access.rooms.filter(r => rooms[r]),
    canAll: access.all
  };
}

// รายคนของห้อง: students = [{ sid, sno, name, records: [{ key, weight, height, bmi, result }] }]
function handleGetWhRoom(data, ss, session) {
  const room = String(data.room || '').trim();
  const access = whAccess_(ss, session);
  if (!access.all && access.rooms.indexOf(room) < 0) return { status: 'error', message: 'คุณดูข้อมูลรายคนได้เฉพาะห้องที่เป็นครูประจำชั้น' };
  const all = whRows_();
  const latest = all.reduce((m, r) => Math.max(m, r.key), 0); // เดือนล่าสุดของทั้งไฟล์
  const rows = all.filter(r => r.room === room);
  const bySid = {};
  rows.forEach(r => {
    const s = bySid[r.sid] = bySid[r.sid] || { sid: r.sid, sno: r.sno, name: r.name, sex: r.sex, last: 0, records: [] };
    if (r.key >= s.last) { s.last = r.key; s.sno = r.sno || s.sno; s.name = r.name || s.name; }
    s.records.push({ key: r.key, weight: r.weight, height: r.height, bmi: r.bmi, result: r.result, f: r.f || [] });
  });
  const students = Object.keys(bySid).map(k => bySid[k]);
  students.forEach(s => { s.records.sort((a, b) => a.key - b.key); delete s.last; });
  students.sort((a, b) => (a.sno - b.sno) || a.name.localeCompare(b.name, 'th'));
  // นักเรียนตามชีต Student ของห้องนี้ (ใช้แสดงผู้ที่ยังไม่ได้ชั่ง)
  const roster = whRoster_(ss).filter(r => r.room === room).map(r => ({ sid: r.sid, sno: r.sno, name: r.name, sex: r.sex }));
  return { status: 'success', room, results: WH_RESULTS, months: whMonths_(rows), latest, students, roster };
}

// รายการข้อมูลผิดปกติทุกเดือน พร้อมชื่อ สำหรับส่งออกไปแก้ไข (ผู้ดูแลระบบขอ 11 ธ.ค. 2569)
// data.rooms (ไม่ส่ง = ทุกห้องที่ดูได้), data.sex ('M' / 'F' / '') — ได้เฉพาะห้องที่ดูรายคนได้ (whAccess_)
function handleGetWhFlags(data, ss, session) {
  const access = whAccess_(ss, session);
  const want = Array.isArray(data.rooms) && data.rooms.length ? data.rooms.map(String) : null;
  const ok = room => (access.all || access.rooms.indexOf(room) >= 0) && (!want || want.indexOf(room) >= 0);
  if (!access.all && !access.rooms.length) return { status: 'error', message: 'คุณไม่มีสิทธิ์ดูข้อมูลรายคน' };
  const items = whRows_().filter(r => (r.f || []).length && ok(r.room) && (!data.sex || r.sex === data.sex))
    .map(r => ({ room: r.room, sno: r.sno, sid: r.sid, name: r.name, sex: r.sex, key: r.key, label: r.label, weight: r.weight, height: r.height, bmi: r.bmi, f: r.f }))
    .sort((a, b) => whRoomSort_(a.room, b.room) || (a.sno - b.sno) || (a.key - b.key));
  return { status: 'success', items };
}

// เรียงห้อง อ.1/1 … อ.3/4, ป.1/1 … ป.6/5
function whRoomSort_(a, b) {
  const p = s => { const m = String(s).match(/^(อ|ป)\.(\d+)\/(\d+)$/); return m ? [m[1] === 'อ' ? 0 : 1, +m[2], +m[3]] : [9, 0, 0]; };
  const x = p(a), y = p(b);
  return (x[0] - y[0]) || (x[1] - y[1]) || (x[2] - y[2]) || String(a).localeCompare(String(b), 'th');
}
