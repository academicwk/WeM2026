// ทดสอบน้ำหนัก/ส่วนสูง (gas/HR_WeightHeight.gs) — node tests/test_wh.js
const assert = require('assert');
const { load, makeSheet } = require('./gas_harness');
let passed = 0; const t = (name, fn) => { fn(); passed++; console.log('✓ ' + name); };

function fresh() {
  const users = makeSheet('Users', [
    ['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image'],
    [1, 'นายพีระศิน ไชยศร', 'peerasin', 1234, 'ครู', '', '-', ''],
    [2, 'ครูประจำชั้น หนึ่ง', 'home', 'pass', 'ครู', '', 'ป.1/1', ''],
    [3, 'ครูระดับชั้น', 'grade', 'pass', 'ครู', '', 'ป.1', ''],
    [4, 'รอง ทดสอบ', 'vice', 'pass', 'รองผู้อำนวยการสถานศึกษา', '', '-', ''],
    [5, 'อนามัย ทดสอบ', 'nurse', 'pass', 'ครู', '', '-', '']
  ]);
  // ไฟล์ภายนอก (ตัวจำลองเปิดทุก id เป็นชุดชีตเดียวกัน จึงใส่ชีต Record ไว้ด้วย)
  const record = makeSheet('Record', [
    ['Timestamp', 'RecordMonth', 'Term', 'Room', 'SID', 'SNO', 'FullName', 'Weight', 'Height', 'BMI', 'Result'],
    ['16/06/2026', 'มิถุนายน', '1/2569', 'ป.1/1', '17930', '1', 'เด็กหญิงสุวิมล เนินแสง', '26.1', '118', '18.74', 'ท้วม'],
    ['16/06/2026', 'มิถุนายน', '1/2569', 'ป.1/1', '17945', '2', 'เด็กชายธีราธร นาคประสิทธิ์', '17.1', '115', '12.93', 'ค่อนข้างผอม'],
    ['16/06/2026', 'มิถุนายน', '1/2569', 'ป.1/2', '18001', '1', 'เด็กชายห้องสอง ทดสอบ', '20', '115', '15.1', 'สมส่วน'],
    ['17/06/2026', 'มิถุนายน', '1/2569', 'อ.2/1', '18489', '22', 'เด็กหญิงกชพร สุวรรณนาคี', '0', '0', '-', 'รอข้อมูล'],
    ['02/12/2026', 'พฤศจิกายน', '2/2569', 'ป.1/1', '17930', '1', 'เด็กหญิงสุวิมล เนินแสง', '27', '120', '18.75', 'ท้วม'],
    ['02/12/2026', 'พฤศจิกายน', '2/2569', 'ป.1/1', '17945', '2', 'เด็กชายธีราธร นาคประสิทธิ์', '17.6', '117', '12.86', 'สมส่วน'],
    ['03/12/2026', 'พฤศจิกายน', '2/2569', 'ป.1/1', '17945', '2', 'เด็กชายธีราธร นาคประสิทธิ์', '17.8', '117', '13', 'สมส่วน'], // แถวซ้ำ ใช้แถวล่าสุด
    ['05/01/2027', 'มกราคม', '2/2569', 'ป.1/2', '18001', '1', 'เด็กชายห้องสอง ทดสอบ', '21', '116', '15.6', 'สมส่วน']
  ]);
  const dr = record.getDataRange.bind(record);
  record.getDataRange = () => Object.assign(dr(), { getDisplayValues: () => dr().getValues().map(r => r.map(String)) });
  const student = makeSheet('Student', [
    ['', 'Room', 'SNO', 'SID', 'Pre', 'Name', 'Surname'],
    ['', 'ป.1/1', '1', '17930', 'เด็กหญิง', 'สุวิมล', 'เนินแสง'],
    ['', 'ป.1/1', '2', '17945', 'เด็กชาย', 'ธีราธร', 'นาคประสิทธิ์'],
    ['', 'ป.1/1', '3', '17999', 'เด็กหญิง', 'ยังไม่ชั่ง', 'ทดสอบ'],
    ['', 'ป.1/2', '1', '18001', 'เด็กชาย', 'ห้องสอง', 'ทดสอบ'],
    ['', 'ป.6/3', '1', '19001', 'เด็กชาย', 'ห้องใหม่', 'ทดสอบ'],
    ['', '', '', '', '', '', '']
  ]);
  const env = load({ Users: users, Record: record, Student: student });
  env.call = (action, data = {}) => JSON.parse(JSON.stringify(env.api.processAction(action, Object.assign({}, data))));
  env.sheets = { Users: users, Record: record };
  env.api.setupSecurity();
  // ให้บทบาท health กับ "อนามัย ทดสอบ" (คอลัมน์ Role ถูกเพิ่มเป็นคอลัมน์ที่ 9 โดย setupSecurity)
  users.rows[5][8] = 'health';
  env.tok = u => env.call('login', { username: u, password: u === 'peerasin' ? 1234 : 'pass' }).userData.token;
  return env;
}

t('แดชบอร์ด: ทุกคนเห็นจำนวนรวมรายห้อง/รายเดือน ไม่มีชื่อนักเรียน', () => {
  const e = fresh();
  const r = e.call('getWhDashboard', { token: e.tok('grade') });
  assert.strictEqual(r.status, 'success');
  assert.deepStrictEqual(r.months.map(m => m.label), ['มิถุนายน 2569', 'พฤศจิกายน 2569', 'มกราคม 2570']);
  assert.deepStrictEqual(r.rooms, ['อ.2/1', 'ป.1/1', 'ป.1/2', 'ป.6/3']);
  const jun = r.stats[256901];
  assert.deepStrictEqual(jun['ป.1/1'], { n: 2, c: [0, 1, 0, 1, 0, 0], w: 0, sw: 43.2, sh: 233, dk: 0, dw: 0, dh: 0, f: [0, 0, 0, 0], fs: 0 });
  assert.deepStrictEqual(jun['อ.2/1'], { n: 1, c: [0, 0, 0, 0, 0, 0], w: 1, sw: 0, sh: 0, dk: 0, dw: 0, dh: 0, f: [0, 0, 0, 0], fs: 0 });
  assert.deepStrictEqual(r.stats[256906]['ป.1/1'], { n: 2, c: [0, 0, 1, 1, 0, 0], w: 0, sw: 44.8, sh: 237, dk: 2, dw: 1.6, dh: 4, f: [0, 0, 0, 0], fs: 0 }); // แถวซ้ำนับครั้งเดียว, เพิ่มขึ้นจาก มิ.ย. (0.9+0.7 กก., 2+2 ซม.)
  assert.ok(!JSON.stringify(r).includes('สุวิมล'));
  assert.deepStrictEqual(r.myRooms, []); assert.strictEqual(r.canAll, false); // Room "ป.1" = เห็นเฉพาะแดชบอร์ด
});

t('ครูประจำชั้นเห็นรายคนเฉพาะห้องตัวเอง', () => {
  const e = fresh(); const tk = e.tok('home');
  const d = e.call('getWhDashboard', { token: tk });
  assert.deepStrictEqual(d.myRooms, ['ป.1/1']); assert.strictEqual(d.canAll, false);
  const r = e.call('getWhRoom', { token: tk, room: 'ป.1/1' });
  assert.strictEqual(r.status, 'success');
  assert.deepStrictEqual(r.students.map(s => s.name), ['เด็กหญิงสุวิมล เนินแสง', 'เด็กชายธีราธร นาคประสิทธิ์']);
  const b = r.students[1];
  assert.deepStrictEqual(b.records.map(x => [x.key, x.weight, x.result]), [[256901, 17.1, 'ค่อนข้างผอม'], [256906, 17.8, 'สมส่วน']]);
  assert.strictEqual(e.call('getWhRoom', { token: tk, room: 'ป.1/2' }).status, 'error');
});

t('งานอนามัย / รอง ผอ. / admin เห็นทุกห้อง, ครูระดับชั้นดูรายคนไม่ได้', () => {
  const e = fresh();
  ['nurse', 'vice', 'peerasin'].forEach(u => {
    const tk = e.tok(u);
    const d = e.call('getWhDashboard', { token: tk });
    assert.strictEqual(d.canAll, true, u); assert.deepStrictEqual(d.myRooms, ['อ.2/1', 'ป.1/1', 'ป.1/2', 'ป.6/3'], u);
    assert.strictEqual(e.call('getWhRoom', { token: tk, room: 'ป.1/2' }).students.length, 1, u);
  });
  assert.strictEqual(e.call('getWhRoom', { token: e.tok('grade'), room: 'ป.1/1' }).status, 'error');
});

t('รอข้อมูล: น้ำหนัก 0 ไม่มี BMI', () => {
  const e = fresh();
  const r = e.call('getWhRoom', { token: e.tok('nurse'), room: 'อ.2/1' });
  assert.deepStrictEqual(r.students[0].records[0], { key: 256901, weight: null, height: null, bmi: null, result: 'รอข้อมูล', f: [] });
});

t('บทบาท health อยู่ใน ROLE_LIST และไม่มีการเขียนลงชีต Record', () => {
  const e = fresh();
  assert.ok(e.call('login', { username: 'nurse', password: 'pass' }).userData.roles.includes('health'));
  assert.ok(!/setValue|appendRow|deleteRow|insertSheet|clear/.test(require('fs').readFileSync(require('path').join(__dirname, '../gas/HR_WeightHeight.gs'), 'utf8')));
});

t('แจ้งเตือนความผิดปกติ: พิมพ์ผิด / ใกล้เคียง / ส่วนสูงลด และค่าพิมพ์ผิดไม่ใช้เป็นฐานเทียบ', () => {
  const e = fresh();
  const R = e.sheets.Record.rows;
  const row = (m, term, sid, w, h) => R.push(['', m, term, 'ป.2/1', sid, '1', 'นักเรียน ' + sid, String(w), String(h), '', 'สมส่วน']);
  row('มิถุนายน', '1/2569', 'A', 20, 120); row('กรกฎาคม', '1/2569', 'A', 344, 121); row('สิงหาคม', '1/2569', 'A', 20.5, 119.5); // typo แล้วเทียบกับ มิ.ย.
  row('มิถุนายน', '1/2569', 'B', 25, 125); row('กรกฎาคม', '1/2569', 'B', 30, 132);                                          // น้ำหนัก +5 / สูง +7 ไม่เตือนแล้ว
  row('มิถุนายน', '1/2569', 'C', 25, 24); row('กรกฎาคม', '1/2569', 'C', 29.3, 35); row('สิงหาคม', '1/2569', 'C', 30, 134); // near (+typo) แล้วเทียบไม่ได้
  row('มิถุนายน', '1/2569', 'D', 20, 39.9);                                                                                  // ต่างกัน 19.9 = near / 20 พอดีไม่นับ
  row('กรกฎาคม', '1/2569', 'D', 20, 40);
  const r = e.call('getWhRoom', { token: e.tok('nurse'), room: 'ป.2/1' });
  const a = r.students.find(s => s.sid === 'A').records.map(x => x.f.map(f => f.t));
  assert.deepStrictEqual(a, [[], ['typo', 'bmi'], ['hdrop']]);
  const hd = r.students.find(s => s.sid === 'A').records[2].f[0];
  assert.deepStrictEqual([hd.d, hd.pk, hd.pv], [-0.5, 256901, 120]);
  assert.deepStrictEqual(r.students.find(s => s.sid === 'B').records[1].f.map(f => f.t), []); // เอาเกณฑ์น้ำหนักเปลี่ยน/สูงเพิ่มออกแล้ว
  assert.deepStrictEqual(r.students.find(s => s.sid === 'C').records.map(x => x.f.map(f => f.t)), [['typo', 'bmi', 'near'], ['bmi', 'near'], []]);
  assert.deepStrictEqual(r.students.find(s => s.sid === 'D').records.map(x => x.f.map(f => f.t)), [['bmi', 'near'], ['bmi']]); // ต่างกัน 20 พอดีไม่ใช่ near (แต่ BMI ยังผิดปกติ)
  const d = e.call('getWhDashboard', { token: e.tok('grade') });
  assert.deepStrictEqual(d.flags, ['typo', 'bmi', 'near', 'hdrop']);
  assert.deepStrictEqual([d.stats[256902]['ป.2/1'].f, d.stats[256902]['ป.2/1'].fs], [[1, 3, 1, 0], 3]);
  assert.strictEqual(d.stats[256902]['ป.2/1'].c[2], 4); // ค่าพิมพ์ผิดยังนับตามผลเดิม (ผู้ดูแลระบบเลือก)
});

t('จำนวนนักเรียนทั้งหมดจากชีต Student ของ WeM + รายชื่อห้องสำหรับการ์ดยังไม่ได้ชั่ง', () => {
  const e = fresh();
  const d = e.call('getWhDashboard', { token: e.tok('grade') });
  assert.deepStrictEqual(d.roster, { 'ป.1/1': 3, 'ป.1/2': 1, 'ป.6/3': 1 });
  assert.ok(d.rooms.includes('ป.6/3')); // ห้องที่ยังไม่มีข้อมูลน้ำหนักเลยก็อยู่ในรายการ
  const r = e.call('getWhRoom', { token: e.tok('home'), room: 'ป.1/1' });
  assert.strictEqual(r.latest, 256908); // มกราคม ปีการศึกษา 2569
  assert.deepStrictEqual(r.roster.map(x => [x.sno, x.name]), [[1, 'เด็กหญิงสุวิมล เนินแสง'], [2, 'เด็กชายธีราธร นาคประสิทธิ์'], [3, 'เด็กหญิงยังไม่ชั่ง ทดสอบ']]);
});

t('แยกเพศจากคำนำหน้า: statsSex / rosterSex / sex ในรายคน', () => {
  const e = fresh();
  const d = e.call('getWhDashboard', { token: e.tok('grade') });
  assert.deepStrictEqual(d.statsSex.F[256901]['ป.1/1'].c, [0, 0, 0, 1, 0, 0]);   // สุวิมล ท้วม
  assert.deepStrictEqual(d.statsSex.M[256901]['ป.1/1'].c, [0, 1, 0, 0, 0, 0]);   // ธีราธร ค่อนข้างผอม
  assert.deepStrictEqual(d.rosterSex, { M: { 'ป.1/1': 1, 'ป.1/2': 1, 'ป.6/3': 1 }, F: { 'ป.1/1': 2 } });
  const r = e.call('getWhRoom', { token: e.tok('home'), room: 'ป.1/1' });
  assert.deepStrictEqual(r.students.map(s => s.sex), ['F', 'M']);
  assert.deepStrictEqual(r.roster.map(s => s.sex), ['F', 'M', 'F']);
});

t('รายการข้อมูลผิดปกติทุกเดือนพร้อมชื่อ: ตามสิทธิ์ห้อง / กรองห้องและเพศ', () => {
  const e = fresh();
  const R = e.sheets.Record.rows;
  R.push(['', 'มิถุนายน', '1/2569', 'ป.1/1', '17930', '1', 'เด็กหญิงสุวิมล เนินแสง', '26.1', '118', '', 'ท้วม']);
  R.push(['', 'กรกฎาคม', '1/2569', 'ป.1/1', '17930', '1', 'เด็กหญิงสุวิมล เนินแสง', '26.3', '117', '', 'ท้วม']);  // ส่วนสูงลด
  R.push(['', 'กรกฎาคม', '1/2569', 'ป.1/2', '18001', '1', 'เด็กชายห้องสอง ทดสอบ', '25', '24', '', 'อ้วน']);       // พิมพ์ผิด
  const nurse = e.call('getWhFlags', { token: e.tok('nurse') });
  assert.deepStrictEqual(nurse.items.map(x => [x.room, x.label, x.f.map(f => f.t).join('+')]), [['ป.1/1', 'กรกฎาคม 2569', 'hdrop'], ['ป.1/2', 'กรกฎาคม 2569', 'typo+bmi+near']]);
  assert.strictEqual(e.call('getWhFlags', { token: e.tok('nurse'), rooms: ['ป.1/2'] }).items.length, 1);
  assert.strictEqual(e.call('getWhFlags', { token: e.tok('nurse'), sex: 'F' }).items.length, 1);
  assert.deepStrictEqual(e.call('getWhFlags', { token: e.tok('home') }).items.map(x => x.room), ['ป.1/1']); // ครูประจำชั้นได้เฉพาะห้องตัวเอง
  assert.strictEqual(e.call('getWhFlags', { token: e.tok('grade') }).status, 'error');
});

console.log(`\ntest_wh: ผ่านทั้งหมด ${passed} ข้อ`);
