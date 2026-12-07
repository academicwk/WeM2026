// ทดสอบระบบ iQA1 (ปีการศึกษา ตัวชี้วัด แบบออกแบบการเก็บข้อมูล)
const assert = require('assert');
const { load, makeSheet } = require('./gas_harness');

const users = makeSheet('Users', [
  ['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image', 'Role'],
  [1, 'นายพีระศิน ไชยศร', 'admin1', 'a', 'ครู', '', '', '', 'admin'],
  [2, 'หัวหน้า ประกัน', 'qa1', 'q', 'ครู', '', '', '', 'qa'],
  [3, 'นางสาวศศิธร พรหมประเสริฐ', 'sasi', 's', 'ครู', '', '', '', ''],
  [4, 'นางสาวพัชริยา แย้มวัฒนะ', 'pat', 'p', 'ครู', '', '', '', '']
]);
const env = load({ Users: users });
env.ctx.Utilities.formatDate = (d) => d.toISOString().slice(0, 16).replace('T', ' '); // ระบบจำลองไม่มี formatDate
const call = (a, d = {}) => JSON.parse(JSON.stringify(env.api.processAction(a, Object.assign({}, d))));
const tok = u => call('login', { username: u, password: { admin1: 'a', qa1: 'q', sasi: 's', pat: 'p' }[u] }).userData.token;
const A = tok('admin1'), Q = tok('qa1'), S = tok('sasi'), P = tok('pat');

// บทบาท qa อ่านได้จาก token
assert.deepStrictEqual(call('login', { username: 'qa1', password: 'q' }).userData.roles, ['qa']);

// ครูสร้างปีไม่ได้ / qa สร้างได้
assert.strictEqual(call('saveQaYear', { token: S, year: 2569 }).code, 'FORBIDDEN');
assert.strictEqual(call('saveQaIndicators', { token: Q, year: 2569, rows: [{ level: 'ขั้นพื้นฐาน', code: '1.1.1' }] }).status, 'error');
assert.strictEqual(call('saveQaYear', { token: Q, year: 2569 }).status, 'success');
let y = call('getQaYears', { token: S });
assert.strictEqual(y.data[0].status, 'เตรียมการ'); assert.strictEqual(y.canManage, false);
assert.strictEqual(call('getQaYears', { token: Q }).canManage, true);

// นำเข้าตัวชี้วัด
const rows = [
  { level: 'ขั้นพื้นฐาน', code: '1.1.1', text: '1.1.1 ผู้เรียนร้อยละ 82 อ่านภาษาไทย', owner: 'นางสาวศศิธร พรหมประเสริฐ' },
  { level: 'ขั้นพื้นฐาน', code: '1.1.10', text: 'ทดสอบเรียงลำดับ', owner: 'นางสาวศศิธร พรหมประเสริฐ' },
  { level: 'ขั้นพื้นฐาน', code: '1.1.2', text: '1.1.2 อ่านภาษาอังกฤษ', owner: 'นางสาวพัชริยา แย้มวัฒนะ' },
  { level: 'ปฐมวัย', code: '1.1.1', text: '1.1.1 เด็กร้อยละ 80', owner: 'นางสาวพัชริยา แย้มวัฒนะ' }
];
assert.strictEqual(call('saveQaIndicators', { token: S, year: 2569, rows }).code, 'FORBIDDEN');
assert.strictEqual(call('saveQaIndicators', { token: Q, year: 2569, rows: [{ level: 'มัธยม', code: '1.1' }] }).status, 'error');
let r = call('saveQaIndicators', { token: Q, year: 2569, rows });
assert.strictEqual(r.added, 4);
r = call('saveQaIndicators', { token: Q, year: 2569, rows: [{ level: 'ขั้นพื้นฐาน', code: '1.1.10', hidden: true }] });
assert.strictEqual(r.updated, 1);
let qi = call('getQaIndicators', { token: Q, year: 2569 });
assert.deepStrictEqual(qi.data.map(x => x.level + x.code), ['ขั้นพื้นฐาน1.1.1', 'ขั้นพื้นฐาน1.1.2', 'ขั้นพื้นฐาน1.1.10', 'ปฐมวัย1.1.1']);
assert.strictEqual(qi.data[2].hidden, true); assert.strictEqual(qi.data[2].text, 'ทดสอบเรียงลำดับ'); // แก้แค่ hidden ข้อความคงเดิม
// ครูเห็นเฉพาะของตน ไม่เห็นที่ซ่อน
let si = call('getQaIndicators', { token: S, year: 2569 });
assert.deepStrictEqual(si.data.map(x => x.code), ['1.1.1']);

// ปีเตรียมการ กรอกไม่ได้
const key = { year: 2569, level: 'ขั้นพื้นฐาน', code: '1.1.1' };
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, design: {} }, key)).status, 'error');
call('saveQaYear', { token: Q, year: 2569, status: 'เปิด' });
// คนอื่นดู/แก้ไม่ได้
assert.strictEqual(call('getQaDesign', Object.assign({ token: P }, key)).status, 'error');
assert.strictEqual(call('saveQaDesign', Object.assign({ token: P, design: { target: 'x' } }, key)).status, 'error');
// บันทึกร่าง → ส่งไม่ครบ → ส่งครบ
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, design: { target: 'ป.1-6' } }, key)).designStatus, 'ร่าง');
let bad = call('saveQaDesign', Object.assign({ token: S, submit: true, design: { target: 'ป.1-6' } }, key));
assert.ok(/เครื่องมือ/.test(bad.message));
const full = { target: 'ป.1-6 จำนวน 300 คน', methods: ['ทดสอบ'], tools: [{ name: 'แบบทดสอบการอ่าน', url: 'https://x' }],
  criteria: 'ดีขึ้นไป = 70%', period: 'ภาคเรียนที่ 2', formula: 'ผ่าน ÷ ทั้งหมด × 100', evidence: 'ผลสอบ' };
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, submit: true, design: full }, key)).designStatus, 'ส่งแล้ว');
// qa ดูได้ แต่แก้ไม่ได้ (ไม่ใช่ผู้รับผิดชอบ)
let g = call('getQaDesign', Object.assign({ token: Q }, key));
assert.strictEqual(g.data.design.tools[0].name, 'แบบทดสอบการอ่าน'); assert.strictEqual(g.data.canEdit, false);
assert.strictEqual(call('getQaIndicators', { token: Q, year: 2569 }).data[0].design, 'ส่งแล้ว');
// แก้หลังส่ง → กลับเป็นร่าง วันที่ส่งเดิมยังอยู่
call('saveQaDesign', Object.assign({ token: S, design: full }, key));
g = call('getQaDesign', Object.assign({ token: S }, key));
assert.strictEqual(g.data.designStatus, 'ร่าง'); assert.ok(g.data.submittedAt);
// ปิดปี → แก้ไม่ได้ทุกอย่าง, qa เปิดคืนไม่ได้ admin ได้
call('saveQaYear', { token: Q, year: 2569, status: 'ปิด' });
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, design: full }, key)).status, 'error');
assert.strictEqual(call('saveQaIndicators', { token: Q, year: 2569, rows }).status, 'error');
assert.strictEqual(call('saveQaYear', { token: Q, year: 2569, status: 'เปิด' }).status, 'error');
assert.strictEqual(call('saveQaYear', { token: A, year: 2569, status: 'เปิด' }).status, 'success');
console.log('test_qa: ผ่านทั้งหมด');

// ---------- ประเภทมาตรฐานฯ (ร้อยละ / T-Score / เชิงคุณภาพ) ----------
call('saveQaYear', { token: A, year: 2570, status: 'เปิด' });
call('saveQaIndicators', { token: Q, year: 2570, rows: [
  { level: 'ขั้นพื้นฐาน', code: '1.1.1', text: '1.1.1 ผู้เรียนร้อยละ 82 อ่านภาษาไทยระดับดีขึ้นไป', owner: 'นางสาวศศิธร พรหมประเสริฐ' },
  { level: 'ขั้นพื้นฐาน', code: '1.5.12', text: '1.5.12 สถานศึกษามีผลคะแนนมาตรฐาน (T-Score) ของ NT ตั้งแต่ 50 คะแนนขึ้นไป', owner: 'นางสาวศศิธร พรหมประเสริฐ' },
  { level: 'ขั้นพื้นฐาน', code: '2.3.1', text: '2.3.1 สถานศึกษามีการประเมินหลักสูตรอยู่ในระดับยอดเยี่ยม', owner: 'นางสาวศศิธร พรหมประเสริฐ' },
  { level: 'ปฐมวัย', code: '2.1.1', text: '2.1.1 สถานศึกษามีการบริหารจัดการหลักสูตรอยู่ในระดับดีมาก', owner: 'นางสาวศศิธร พรหมประเสริฐ' }] });
let t = call('getQaIndicators', { token: S, year: 2570 }).data;
assert.deepStrictEqual(t.map(x => x.type + ':' + x.target), ['percent:ร้อยละ 82', 'score:T-Score ตั้งแต่ 50 คะแนนขึ้นไป', 'quality:ระดับยอดเยี่ยม', 'quality:ระดับดีมาก']);
const k2 = c => ({ year: 2570, level: 'ขั้นพื้นฐาน', code: c });
// T-Score: ไม่ต้องมีเครื่องมือ/เกณฑ์/วิธีคำนวณ แต่ต้องมีแหล่งข้อมูล
const base = { target: 'ป.3', methods: ['ข้อมูลจากระบบ/สถิติ'], period: 'ภาคเรียนที่ 2' };
assert.ok(/แหล่งข้อมูล/.test(call('saveQaDesign', Object.assign({ token: S, submit: true, design: base }, k2('1.5.12'))).message));
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, submit: true, design: Object.assign({ source: 'รายงาน NT สพฐ.' }, base) }, k2('1.5.12'))).designStatus, 'ส่งแล้ว');
// เชิงคุณภาพ: ต้องครบ 5 ข้อ
const q = Object.assign({ tools: [{ name: 'checklist' }], items: [1, 2, 3, 4].map(n => ({ action: 'ข้อ ' + n, evidence: '' })) }, base);
assert.ok(/4\/5/.test(call('saveQaDesign', Object.assign({ token: S, submit: true, design: q }, k2('2.3.1'))).message));
q.items.push({ action: 'ข้อ 5', evidence: 'เว็บไซต์' });
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, submit: true, design: q }, k2('2.3.1'))).designStatus, 'ส่งแล้ว');
assert.strictEqual(call('getQaDesign', Object.assign({ token: S }, k2('2.3.1'))).data.design.items.length, 5);
// qa กำหนดประเภทเองได้ และล้างกลับเป็นอัตโนมัติได้
call('saveQaIndicators', { token: Q, year: 2570, rows: [{ level: 'ขั้นพื้นฐาน', code: '1.1.1', type: 'quality' }] });
t = call('getQaIndicators', { token: Q, year: 2570 }).data;
assert.strictEqual(t[0].type, 'quality'); assert.strictEqual(t[0].typeSet, 'quality'); assert.ok(t[0].text.indexOf('ร้อยละ 82') !== -1);
call('saveQaIndicators', { token: Q, year: 2570, rows: [{ level: 'ขั้นพื้นฐาน', code: '1.1.1', owner: 'นางสาวศศิธร พรหมประเสริฐ' }] });
assert.strictEqual(call('getQaIndicators', { token: Q, year: 2570 }).data[0].type, 'quality'); // ไม่ส่ง type = คงเดิม
call('saveQaIndicators', { token: Q, year: 2570, rows: [{ level: 'ขั้นพื้นฐาน', code: '1.1.1', type: '' }] });
assert.strictEqual(call('getQaIndicators', { token: Q, year: 2570 }).data[0].type, 'percent');
assert.strictEqual(call('saveQaIndicators', { token: Q, year: 2570, rows: [{ level: 'ขั้นพื้นฐาน', code: '1.1.1', type: 'x' }] }).status, 'error');
console.log('test_qa (ประเภท): ผ่านทั้งหมด');
