// ==========================================
// รายงานผลการประเมินคุณลักษณะอันพึงประสงค์ — อ่านอย่างเดียวจากไฟล์ "คุณลักษณะอันพึงประสงค์" ชีต Char_Assessment
// (ข้อมูลบันทึกจากระบบอื่น WeM ไม่เขียนกลับ) ผู้ดูแลระบบขอ 11 ธ.ค. 2569 — ออกแบบแบบเดียวกับหน้าน้ำหนัก/ส่วนสูง
// ไม่มีการตรวจข้อมูลผิดพลาด (ผู้ดูแลระบบกำหนด)
// คอลัมน์: timestamp, term (1/2569), month (ชื่อเดือนไทยเต็ม), room (ป.1/1), sid, sno, fullname,
//   q1_1 … q8_4 (คุณลักษณะ 8 ประการ), id1 … id3 (อัตลักษณ์), mode_part1, mode_part2, overall_result
//   ค่าในแต่ละช่อง: ดีเยี่ยม / ดี / ผ่าน / ไม่ผ่าน
// - แดชบอร์ด (getChDashboard): ทุกคน ได้เฉพาะจำนวนรวมรายห้อง/รายเดือน ไม่มีชื่อนักเรียน
// - รายคน (getChRoom): ครูประจำชั้นเห็นห้องตัวเอง / บทบาท character ("งานคุณลักษณะอันพึงประสงค์") /
//   admin / ตำแหน่ง ผอ. และรอง ผอ. เห็นทุกห้อง (ใช้ whAccess_ ใน HR_WeightHeight.gs)
// - ใช้ฟังก์ชันร่วมจาก HR_WeightHeight.gs: WH_MONTHS, whSex_, whRoster_, whMonths_, whAccess_, whRoomSort_
// ==========================================
const CH_SHEET_ID = '1HduRBai7eHAPL7IqoRB-IkZw2l4OnLqLAlZ1kZnfuok';
const CH_SHEET = 'Char_Assessment';
const CH_LEVELS = ['ดีเยี่ยม', 'ดี', 'ผ่าน', 'ไม่ผ่าน'];
const CH_ROOM_RE = /^ป\.\d+\/\d+$/;   // ประเมินเฉพาะชั้นประถม
// คุณลักษณะ 8 ประการ + อัตลักษณ์ — label ของข้อย่อยใช้เลขข้อไปก่อน (ผู้ดูแลระบบยังไม่ได้ส่งชื่อข้อย่อย)
// ถ้าได้ชื่อข้อย่อยแล้ว แก้เฉพาะ CH_ITEM_LABELS ด้านล่าง
const CH_GROUPS = [
  { name: 'รักชาติ ศาสน์ กษัตริย์', cols: ['q1_1', 'q1_2', 'q1_3', 'q1_4', 'q1_5'] },
  { name: 'ซื่อสัตย์สุจริต', cols: ['q2_1', 'q2_2', 'q2_3'] },
  { name: 'มีวินัย', cols: ['q3_1'] },
  { name: 'ใฝ่เรียนรู้', cols: ['q4_1', 'q4_2', 'q4_3', 'q4_4', 'q4_5'] },
  { name: 'อยู่อย่างพอเพียง', cols: ['q5_1', 'q5_2', 'q5_3'] },
  { name: 'มุ่งมั่นในการทำงาน', cols: ['q6_1', 'q6_2'] },
  { name: 'รักความเป็นไทย', cols: ['q7_1', 'q7_2'] },
  { name: 'มีจิตสาธารณะ', cols: ['q8_1', 'q8_2', 'q8_3', 'q8_4'] },
  { name: 'อัตลักษณ์ของโรงเรียน', cols: ['id1', 'id2', 'id3'] }
];
// อัตลักษณ์ 3 ด้าน (ผู้ดูแลระบบกำหนด 12 ธ.ค. 2569) — คุณลักษณะ 8 ประการไม่แสดงข้อย่อยที่หน้าเว็บ
const CH_ITEM_LABELS = { id1: 'การไหว้', id2: 'การแต่งกาย', id3: 'ระเบียบแถว' };
const CH_COLS = CH_GROUPS.reduce((a, g) => a.concat(g.cols), []);

function chLevel_(v) { return CH_LEVELS.indexOf(String(v == null ? '' : v).trim()); }

// ผลของแต่ละคุณลักษณะ = ระดับที่ได้มากที่สุดในข้อย่อยของคุณลักษณะนั้น ถ้าเสมอกันใช้ระดับที่ต่ำกว่า (-1 = ไม่มีข้อมูล)
function chMode_(arr) {
  const c = CH_LEVELS.map(() => 0);
  arr.forEach(i => { if (i >= 0) c[i]++; });
  let best = -1;
  c.forEach((n, i) => { if (n && (best < 0 || n >= c[best])) best = i; });
  return best;
}

// อ่านทุกแถว → [{ key, label, room, sid, sno, name, sex, q: [ระดับ 28 ข้อ], g: [ระดับ 9 กลุ่ม], p1, p2, o }]
// ระดับเป็นเลขลำดับใน CH_LEVELS (-1 = ว่าง/ไม่รู้จัก) — นักเรียนคนเดียวมีหลายแถวในเดือนเดียวกัน ใช้แถวล่าสุด
function chRows_() {
  const sheet = SpreadsheetApp.openById(CH_SHEET_ID).getSheetByName(CH_SHEET);
  if (!sheet) return [];
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) return [];
  const map = { month: 'month', term: 'term', room: 'room', sid: 'sid', sno: 'sno', name: 'fullname', p1: 'mode_part1', p2: 'mode_part2', o: 'overall_result' };
  CH_COLS.forEach(c => { map[c] = c; });
  const t = readByHeaders_(values, map);
  const byKey = {};
  t.rows.forEach(r => {
    const mi = WH_MONTHS.indexOf(String(r.month).trim());
    const ym = String(r.term).match(/(\d{4})/);
    const room = String(r.room).replace(/\s+/g, '').trim();
    const sid = String(r.sid).trim();
    if (mi < 0 || !ym || !CH_ROOM_RE.test(room) || !sid) return;
    const year = Number(ym[1]);
    const q = CH_COLS.map(c => chLevel_(r[c]));
    const g = CH_GROUPS.map(gr => chMode_(gr.cols.map(c => q[CH_COLS.indexOf(c)])));
    let o = chLevel_(r.o), p1 = chLevel_(r.p1), p2 = chLevel_(r.p2);
    if (p1 < 0) p1 = chMode_(q.slice(0, CH_COLS.length - 3));
    if (p2 < 0) p2 = g[g.length - 1];
    if (o < 0) o = chMode_(q);
    byKey[sid + '|' + (year * 100 + mi)] = {
      key: year * 100 + mi, label: WH_MONTHS[mi] + ' ' + (mi >= 8 ? year + 1 : year),
      room, sid, sno: Number(r.sno) || 0, name: String(r.name || '').trim(), sex: whSex_(r.name), q, g, p1, p2, o
    };
  });
  return Object.keys(byKey).map(k => byKey[k]);
}

// stats[key][room] = { n, o: [4], p1: [4], p2: [4], g: [9 × [4]], q: [28 × [4]] } (จำนวนนักเรียนในแต่ละระดับ)
function chAgg_(rows) {
  const stats = {};
  const z = () => CH_LEVELS.map(() => 0);
  rows.forEach(r => {
    const s = ((stats[r.key] = stats[r.key] || {})[r.room] = stats[r.key][r.room] ||
      { n: 0, o: z(), p1: z(), p2: z(), g: CH_GROUPS.map(z), q: CH_COLS.map(z) });
    s.n++;
    if (r.o >= 0) s.o[r.o]++;
    if (r.p1 >= 0) s.p1[r.p1]++;
    if (r.p2 >= 0) s.p2[r.p2]++;
    r.g.forEach((v, i) => { if (v >= 0) s.g[i][v]++; });
    r.q.forEach((v, i) => { if (v >= 0) s.q[i][v]++; });
  });
  return stats;
}

function chGroupsOut_() {
  return CH_GROUPS.map((g, gi) => ({
    name: g.name,
    items: g.cols.map((c, i) => ({ col: c, label: CH_ITEM_LABELS[c] || (gi < 8 ? (gi + 1) + '.' + (i + 1) : 'อัตลักษณ์ ' + (i + 1)) }))
  }));
}

// แดชบอร์ด: ทุกคน ไม่มีชื่อนักเรียน — จำนวนนักเรียนทั้งหมดจากชีต Student ของ WeM เฉพาะชั้นประถม
function handleGetChDashboard(data, ss, session) {
  const rows = chRows_();
  const rooms = {};
  rows.forEach(r => { rooms[r.room] = true; });
  const roster = {}, rosterSex = { M: {}, F: {} };
  whRoster_(ss).filter(r => CH_ROOM_RE.test(r.room)).forEach(r => {
    roster[r.room] = (roster[r.room] || 0) + 1; rooms[r.room] = true;
    if (rosterSex[r.sex]) rosterSex[r.sex][r.room] = (rosterSex[r.sex][r.room] || 0) + 1;
  });
  const list = Object.keys(rooms).sort(whRoomSort_);
  const access = whAccess_(ss, session, 'character');
  return {
    status: 'success', levels: CH_LEVELS, groups: chGroupsOut_(), months: whMonths_(rows),
    stats: chAgg_(rows), statsSex: { M: chAgg_(rows.filter(r => r.sex === 'M')), F: chAgg_(rows.filter(r => r.sex === 'F')) },
    roster, rosterSex, rooms: list,
    myRooms: access.all ? list : access.rooms.filter(r => rooms[r]),
    canAll: access.all
  };
}

// รายคนของห้อง: students = [{ sid, sno, name, sex, records: [{ key, o, p1, p2, g, q }] }] + roster จากชีต Student
function handleGetChRoom(data, ss, session) {
  const room = String(data.room || '').trim();
  const access = whAccess_(ss, session, 'character');
  if (!access.all && access.rooms.indexOf(room) < 0) return { status: 'error', message: 'คุณดูข้อมูลรายคนได้เฉพาะห้องที่เป็นครูประจำชั้น' };
  const all = chRows_();
  const latest = all.reduce((m, r) => Math.max(m, r.key), 0);
  const rows = all.filter(r => r.room === room);
  const bySid = {};
  rows.forEach(r => {
    const s = bySid[r.sid] = bySid[r.sid] || { sid: r.sid, sno: r.sno, name: r.name, sex: r.sex, last: 0, records: [] };
    if (r.key >= s.last) { s.last = r.key; s.sno = r.sno || s.sno; s.name = r.name || s.name; }
    s.records.push({ key: r.key, o: r.o, p1: r.p1, p2: r.p2, g: r.g, q: r.q });
  });
  const students = Object.keys(bySid).map(k => bySid[k]);
  students.forEach(s => { s.records.sort((a, b) => a.key - b.key); delete s.last; });
  students.sort((a, b) => (a.sno - b.sno) || a.name.localeCompare(b.name, 'th'));
  const roster = whRoster_(ss).filter(r => r.room === room).map(r => ({ sid: r.sid, sno: r.sno, name: r.name, sex: r.sex }));
  return { status: 'success', room, levels: CH_LEVELS, groups: chGroupsOut_(), months: whMonths_(rows), latest, students, roster };
}
