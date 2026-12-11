// ทดสอบรายงานผลการประเมินคุณลักษณะอันพึงประสงค์ (gas/HR_Character.gs) — node tests/test_ch.js
const assert = require('assert');
const { load, makeSheet } = require('./gas_harness');
let passed = 0; const t = (name, fn) => { fn(); passed++; console.log('✓ ' + name); };

const COLS = ['q1_1', 'q1_2', 'q1_3', 'q1_4', 'q1_5', 'q2_1', 'q2_2', 'q2_3', 'q3_1', 'q4_1', 'q4_2', 'q4_3', 'q4_4', 'q4_5',
  'q5_1', 'q5_2', 'q5_3', 'q6_1', 'q6_2', 'q7_1', 'q7_2', 'q8_1', 'q8_2', 'q8_3', 'q8_4', 'id1', 'id2', 'id3'];
// แถวตัวอย่าง: ทุกข้อ = v ยกเว้นข้อที่ระบุใน over
const row = (ts, month, term, room, sid, sno, name, v, over = {}, sum = [v, v, v]) =>
  [ts, term, month, room, sid, sno, name].concat(COLS.map(c => over[c] || v), sum);

function fresh() {
  const users = makeSheet('Users', [
    ['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image'],
    [1, 'นายพีระศิน ไชยศร', 'peerasin', 1234, 'ครู', '', '-', ''],
    [2, 'ครูประจำชั้น หนึ่ง', 'home', 'pass', 'ครู', '', 'ป.1/1', ''],
    [3, 'ครูระดับชั้น', 'grade', 'pass', 'ครู', '', 'ป.1', ''],
    [4, 'รอง ทดสอบ', 'vice', 'pass', 'รองผู้อำนวยการสถานศึกษา', '', '-', ''],
    [5, 'คุณลักษณะ ทดสอบ', 'char', 'pass', 'ครู', '', '-', ''],
    [6, 'อนามัย ทดสอบ', 'nurse', 'pass', 'ครู', '', '-', '']
  ]);
  const ch = makeSheet('Char_Assessment', [
    ['timestamp', 'term', 'month', 'room', 'sid', 'sno', 'fullname'].concat(COLS, ['mode_part1', 'mode_part2', 'overall_result']),
    row('9/7/2026', 'มิถุนายน', '1/2569', 'ป.1/1', '17930', '1', 'เด็กหญิงสุวิมล เนินแสง', 'ดี', { q1_1: 'ดีเยี่ยม', q1_2: 'ดีเยี่ยม', q2_1: 'ดีเยี่ยม' }),
    row('9/7/2026', 'มิถุนายน', '1/2569', 'ป.1/1', '17945', '2', 'เด็กชายธีราธร นาคประสิทธิ์', 'ผ่าน'),
    row('9/7/2026', 'มิถุนายน', '1/2569', 'ป.1/2', '18001', '1', 'เด็กชายห้องสอง ทดสอบ', 'ดีเยี่ยม'),
    row('16/6/2026', 'มิถุนายน', '1/2569', 'อ.2/4', '18383', '1', 'เด็กชายอนุบาล ทดสอบ', 'ดี'),             // อนุบาล ไม่นับ
    row('1/12/2026', 'พฤศจิกายน', '2/2569', 'ป.1/1', '17930', '1', 'เด็กหญิงสุวิมล เนินแสง', 'ดี'),
    row('2/12/2026', 'พฤศจิกายน', '2/2569', 'ป.1/1', '17930', '1', 'เด็กหญิงสุวิมล เนินแสง', 'ดีเยี่ยม'),    // แถวซ้ำ ใช้แถวล่าสุด
    row('2/12/2026', 'พฤศจิกายน', '2/2569', 'ป.1/1', '17945', '2', 'เด็กชายธีราธร นาคประสิทธิ์', 'ดี', {}, ['', '', ''])  // ช่องสรุปว่าง → คำนวณเอง
  ]);
  const dr = ch.getDataRange.bind(ch);
  ch.getDataRange = () => Object.assign(dr(), { getDisplayValues: () => dr().getValues().map(r => r.map(String)) });
  const student = makeSheet('Student', [
    ['', 'Room', 'SNO', 'SID', 'Pre', 'Name', 'Surname'],
    ['', 'ป.1/1', '1', '17930', 'เด็กหญิง', 'สุวิมล', 'เนินแสง'],
    ['', 'ป.1/1', '2', '17945', 'เด็กชาย', 'ธีราธร', 'นาคประสิทธิ์'],
    ['', 'ป.1/1', '3', '17999', 'เด็กหญิง', 'ยังไม่ประเมิน', 'ทดสอบ'],
    ['', 'ป.1/2', '1', '18001', 'เด็กชาย', 'ห้องสอง', 'ทดสอบ'],
    ['', 'อ.2/4', '1', '18383', 'เด็กชาย', 'อนุบาล', 'ทดสอบ'],
    ['', '', '', '', '', '', '']
  ]);
  const env = load({ Users: users, Char_Assessment: ch, Student: student });
  env.call = (action, data = {}) => JSON.parse(JSON.stringify(env.api.processAction(action, Object.assign({}, data))));
  env.sheets = { Users: users, Char_Assessment: ch };
  env.api.setupSecurity();
  users.rows[5][8] = 'character';
  users.rows[6][8] = 'health';
  env.tok = u => env.call('login', { username: u, password: u === 'peerasin' ? 1234 : 'pass' }).userData.token;
  return env;
}

t('บทบาท character อยู่ใน ROLE_LIST และไม่มีการเขียนลงชีต Char_Assessment', () => {
  const e = fresh();
  assert.ok(e.call('login', { username: 'char', password: 'pass' }).userData.roles.includes('character'));
  const before = JSON.stringify(e.sheets.Char_Assessment.rows);
  e.call('getChDashboard', { token: e.tok('char') }); e.call('getChRoom', { token: e.tok('char'), room: 'ป.1/1' });
  assert.strictEqual(JSON.stringify(e.sheets.Char_Assessment.rows), before);
});

t('แดชบอร์ด: เฉพาะชั้นประถม จำนวนรวมรายห้อง/รายเดือน ไม่มีชื่อนักเรียน', () => {
  const e = fresh();
  const r = e.call('getChDashboard', { token: e.tok('grade') });
  assert.strictEqual(r.status, 'success');
  assert.deepStrictEqual(r.levels, ['ดีเยี่ยม', 'ดี', 'ผ่าน', 'ไม่ผ่าน']);
  assert.strictEqual(r.groups.length, 9);
  assert.deepStrictEqual(r.groups[0].items.map(i => i.label), ['1.1', '1.2', '1.3', '1.4', '1.5']);
  assert.deepStrictEqual(r.groups[8].items.map(i => i.label), ['อัตลักษณ์ 1', 'อัตลักษณ์ 2', 'อัตลักษณ์ 3']);
  assert.deepStrictEqual(r.months.map(m => m.label), ['มิถุนายน 2569', 'พฤศจิกายน 2569']);
  assert.deepStrictEqual(r.rooms, ['ป.1/1', 'ป.1/2']);                  // อ.2/4 ไม่อยู่
  assert.deepStrictEqual(r.roster, { 'ป.1/1': 3, 'ป.1/2': 1 });
  const jun = r.stats[256901]['ป.1/1'];
  assert.strictEqual(jun.n, 2);
  assert.deepStrictEqual(jun.o, [0, 1, 1, 0]);
  assert.deepStrictEqual(jun.g[0], [0, 1, 1, 0]);   // สุวิมล ข้อ 1: ดีเยี่ยม 2 ดี 3 → ดี
  assert.deepStrictEqual(jun.q[0], [1, 0, 1, 0]);   // ข้อ 1.1: ดีเยี่ยม 1 ผ่าน 1
  const nov = r.stats[256906]['ป.1/1'];
  assert.strictEqual(nov.n, 2);                     // แถวซ้ำนับครั้งเดียว
  assert.deepStrictEqual(nov.o, [1, 1, 0, 0]);      // ช่องสรุปว่างคำนวณจากข้อย่อย
  assert.deepStrictEqual(r.statsSex.F[256906]['ป.1/1'].o, [1, 0, 0, 0]);
  assert.deepStrictEqual(r.rosterSex.F, { 'ป.1/1': 2 });
  assert.ok(!JSON.stringify(r).includes('สุวิมล'));
  assert.deepStrictEqual(r.myRooms, []); assert.strictEqual(r.canAll, false);
});

t('ผลรายคุณลักษณะ: ระดับที่ได้มากที่สุด เสมอกันใช้ระดับที่ต่ำกว่า', () => {
  const e = fresh();
  // ข้อ 2 ของสุวิมล มิ.ย.: ดีเยี่ยม 1 ดี 2 → ดี; ข้อ 7 (2 ข้อ) ปรับเป็นเสมอ
  e.sheets.Char_Assessment.rows[1][7 + COLS.indexOf('q7_1')] = 'ดีเยี่ยม';
  const r = e.call('getChRoom', { token: e.tok('char'), room: 'ป.1/1' });
  const s = r.students.find(x => x.sid === '17930');
  const jun = s.records[0];
  assert.strictEqual(jun.g[1], 1);    // ดี
  assert.strictEqual(jun.g[6], 1);    // ดีเยี่ยม 1 : ดี 1 → ดี
});

t('รายคน: ครูประจำชั้นเห็นห้องตัวเอง / ห้องอื่นและครูระดับชั้นถูกปฏิเสธ', () => {
  const e = fresh();
  const d = e.call('getChDashboard', { token: e.tok('home') });
  assert.deepStrictEqual(d.myRooms, ['ป.1/1']); assert.strictEqual(d.canAll, false);
  const r = e.call('getChRoom', { token: e.tok('home'), room: 'ป.1/1' });
  assert.strictEqual(r.status, 'success');
  assert.deepStrictEqual(r.students.map(s => s.name), ['เด็กหญิงสุวิมล เนินแสง', 'เด็กชายธีราธร นาคประสิทธิ์']);
  assert.deepStrictEqual(r.students[0].records.map(x => x.o), [1, 0]);
  assert.strictEqual(r.students[0].sex, 'F');
  assert.strictEqual(r.latest, 256906);
  assert.deepStrictEqual(r.roster.map(x => x.sid), ['17930', '17945', '17999']);
  assert.strictEqual(e.call('getChRoom', { token: e.tok('home'), room: 'ป.1/2' }).status, 'error');
  assert.strictEqual(e.call('getChRoom', { token: e.tok('grade'), room: 'ป.1/1' }).status, 'error');
});

t('รายคนทุกห้อง: character / รอง ผอ. / admin — งานอนามัยไม่ได้ทุกห้องในหน้านี้', () => {
  const e = fresh();
  ['char', 'vice', 'peerasin'].forEach(u => {
    const d = e.call('getChDashboard', { token: e.tok(u) });
    assert.strictEqual(d.canAll, true, u); assert.deepStrictEqual(d.myRooms, ['ป.1/1', 'ป.1/2']);
    assert.strictEqual(e.call('getChRoom', { token: e.tok(u), room: 'ป.1/2' }).status, 'success');
  });
  assert.strictEqual(e.call('getChDashboard', { token: e.tok('nurse') }).canAll, false);
  assert.strictEqual(e.call('getWhDashboard', { token: e.tok('nurse') }).canAll, true);   // น้ำหนัก/ส่วนสูงยังเหมือนเดิม
  assert.strictEqual(e.call('getWhDashboard', { token: e.tok('char') }).canAll, false);
});

t('ไม่ล็อกอินเรียกไม่ได้', () => {
  const e = fresh();
  assert.notStrictEqual(e.call('getChDashboard', {}).status, 'success');
  assert.notStrictEqual(e.call('getChRoom', { room: 'ป.1/1' }).status, 'success');
});

console.log(`\ntest_ch: ผ่านทั้งหมด ${passed} ข้อ`);
