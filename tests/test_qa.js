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
assert.ok(/หัวข้อการประเมิน/.test(bad.message) && /เกณฑ์รายบุคคล/.test(bad.message) && !/เครื่องมือ/.test(bad.message));
const full = { target: 'ป.1-6 จำนวน 300 คน', methods: ['ทดสอบ'], tools: [{ name: 'แบบทดสอบการอ่าน', url: 'https://x' }],
  period: 'ภาคเรียนที่ 2', evidence: 'ผลสอบ', subject: 'student', grades: [], mode: 'score', cols: [{ name: 'อ่านออกเสียง', max: 10 }], pass: 70 };
assert.ok(/ชั้นเป้าหมาย/.test(call('saveQaDesign', Object.assign({ token: S, submit: true, design: full }, key)).message));
full.grades = ['ป.1', 'ป.2', 'x'];
full.cols.push({ name: 'อ่านจับใจความ', max: 0 });
assert.ok(/คะแนนเต็ม/.test(call('saveQaDesign', Object.assign({ token: S, submit: true, design: full }, key)).message));
full.cols[1].max = 10;
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, submit: true, design: full }, key)).designStatus, 'ส่งแล้ว');
// qa ดูได้ แต่แก้ไม่ได้ (ไม่ใช่ผู้รับผิดชอบ)
let g = call('getQaDesign', Object.assign({ token: Q }, key));
assert.strictEqual(g.data.design.tools[0].name, 'แบบทดสอบการอ่าน'); assert.strictEqual(g.data.canEdit, false);
assert.deepStrictEqual(g.data.design.grades, ['ป.1', 'ป.2']); assert.strictEqual(g.data.design.cols.length, 2); assert.strictEqual(g.data.design.pass, 70);
assert.strictEqual(call('getQaIndicators', { token: Q, year: 2569 }).data[0].design, 'ส่งแล้ว');
// แก้หลังส่ง → กลับเป็นร่าง วันที่ส่งเดิมยังอยู่
call('saveQaDesign', Object.assign({ token: S, design: full }, key));
g = call('getQaDesign', Object.assign({ token: S }, key));
assert.strictEqual(g.data.designStatus, 'ร่าง'); assert.ok(g.data.submittedAt);
// ระดับคุณภาพ / ผ่านรายข้อ ไม่ต้องมีคะแนนเต็ม
// ครู ไม่ต้องเลือกชั้น
assert.ok(!/เกณฑ์|หัวข้อ|ชั้น/.test(call('saveQaDesign', Object.assign({ token: S, submit: false, design: Object.assign({}, full, { subject: 'teacher', grades: [], mode: 'rating', scale: 4, cols: [{ name: 'ข้อ 1' }], pass: 3 }) }, key)).message || ''));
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
const q = Object.assign({ tools: [], items: [1, 2, 3, 4].map(n => ({ action: 'ข้อ ' + n, evidence: '' })) }, base);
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

// ---------- ผลสัมฤทธิ์รายวิชา + โครงสร้างรายวิชา (QA_Subjects) ----------
call('saveQaIndicators', { token: Q, year: 2570, rows: [
  { level: 'ขั้นพื้นฐาน', code: '1.5.5', text: '1.5.5 ผู้เรียนร้อยละ 68 มีผลสัมฤทธิ์ทางการเรียนตามหลักสูตรสถานศึกษา กลุ่มสาระการเรียนรู้สังคมศึกษา ศาสนาและวัฒนธรรม อยู่ในระดับดีขึ้นไป', owner: 'นางสาวศศิธร พรหมประเสริฐ' }] });
let ach = call('getQaIndicators', { token: S, year: 2570 }).data.find(x => x.code === '1.5.5');
assert.strictEqual(ach.type, 'achievement'); assert.strictEqual(ach.target, 'ร้อยละ 68');
const abase = { methods: ['ข้อมูลจากระบบ/สถิติ'], period: 'ปลายปีการศึกษา', grades: ['ป.6'] };
// ยังไม่มีโครงสร้างรายวิชา → ส่งไม่ได้ / บันทึกร่างได้
assert.ok(/โครงสร้างรายวิชา/.test(call('saveQaDesign', Object.assign({ token: S, submit: true, design: abase }, k2('1.5.5'))).message));
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, design: abase }, k2('1.5.5'))).status, 'success');
// ครูบันทึกโครงสร้างไม่ได้ / ตรวจข้อมูล
const subj = [
  { grade: 'ป.4', code: 'ส14101', name: 'สังคมศึกษา 4', std: '1.5.5' },
  { grade: 'ป.4', code: 'ส14102', name: 'ประวัติศาสตร์ 4', std: '1.5.5' },
  { grade: 'ป.1', code: 'ส 11101', name: 'สังคมศึกษา 1', std: '1.5.5' },
  { grade: 'ป.1', code: 'ท11101', name: 'ภาษาไทย 1', std: '1.5.1' }];
assert.strictEqual(call('saveQaSubjects', { token: S, year: 2570, rows: subj }).code, 'FORBIDDEN');
assert.ok(/ชั้น/.test(call('saveQaSubjects', { token: Q, year: 2570, rows: [{ grade: 'ม.1', code: 'x', std: '1.5.5' }] }).message));
assert.ok(/มาตรฐาน/.test(call('saveQaSubjects', { token: Q, year: 2570, rows: [{ grade: 'ป.1', code: 'x', std: '' }] }).message));
assert.ok(/ซ้ำ/.test(call('saveQaSubjects', { token: Q, year: 2570, rows: [subj[0], subj[0]] }).message));
r = call('saveQaSubjects', { token: Q, year: 2570, rows: subj });
assert.strictEqual(r.added, 4);
let gs = call('getQaSubjects', { token: S, year: 2570, std: '1.5.5' });
assert.deepStrictEqual(gs.data.map(x => x.grade + ' ' + x.code), ['ป.1 ส11101', 'ป.4 ส14101', 'ป.4 ส14102']);
assert.strictEqual(gs.canEdit, false); assert.strictEqual(call('getQaSubjects', { token: Q, year: 2570 }).canEdit, true);
// ส่งได้ ชั้นเป้าหมายมาจากโครงสร้าง (ไม่ใช่ค่าที่ส่งมา)
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, submit: true, design: abase }, k2('1.5.5'))).designStatus, 'ส่งแล้ว');
let ad = call('getQaDesign', Object.assign({ token: S }, k2('1.5.5'))).data;
assert.deepStrictEqual(ad.design.grades, ['ป.1', 'ป.4']); assert.strictEqual(ad.design.target, 'ผู้เรียน ชั้น ป.1, ป.4');
assert.strictEqual(ad.subjects.length, 3); assert.strictEqual(ad.type, 'achievement');
// เอาวิชาออก = สถานะ "ยกเลิก" ไม่ลบแถว / ใส่กลับ = "ใช้"
const subjSheet = () => env.ctx.SpreadsheetApp.openById().getSheetByName('QA_Subjects').getDataRange().getValues();
r = call('saveQaSubjects', { token: Q, year: 2570, rows: [subj[0], subj[2], subj[3]] });
assert.strictEqual(r.cancelled, 1); assert.strictEqual(r.updated, 0);
assert.strictEqual(subjSheet().length, 5);
assert.strictEqual(subjSheet().find(x => x[2] === 'ส14102')[5], 'ยกเลิก');
assert.strictEqual(call('getQaSubjects', { token: S, year: 2570, std: '1.5.5' }).data.length, 2);
r = call('saveQaSubjects', { token: Q, year: 2570, rows: subj });
assert.strictEqual(r.updated, 1); assert.strictEqual(r.added, 0); assert.strictEqual(subjSheet().length, 5);
// ปีที่ปิดแล้วแก้โครงสร้างไม่ได้ / ปีที่ไม่มี
call('saveQaYear', { token: Q, year: 2569, status: 'ปิด' });
assert.strictEqual(call('saveQaSubjects', { token: Q, year: 2569, rows: subj }).status, 'error');
call('saveQaYear', { token: A, year: 2569, status: 'เปิด' });
assert.strictEqual(call('saveQaSubjects', { token: Q, year: 2580, rows: subj }).status, 'error');
// ห้องที่เรียน (คอลัมน์ 9): ชีตเดิม 8 คอลัมน์ → เติมหัว / ว่าง = ทุกห้อง / ห้องต้องอยู่ในชั้น
const sh = env.ctx.SpreadsheetApp.openById().getSheetByName('QA_Subjects');
sh.rows.forEach(r => { r.length = 8; });
assert.ok(/ห้อง/.test(call('saveQaSubjects', { token: Q, year: 2570, rows: [Object.assign({}, subj[0], { rooms: ['ป.5/1'] })] }).message));
const subjR = subj.map(x => Object.assign({}, x)); subjR[1].rooms = ['ป.4/2', 'ป.4/1'];
r = call('saveQaSubjects', { token: Q, year: 2570, rows: subjR });
assert.strictEqual(r.updated, 1); assert.strictEqual(subjSheet()[0][8], 'ห้อง');
assert.strictEqual(subjSheet().find(x => x[2] === 'ส14102')[8], 'ป.4/1, ป.4/2');
gs = call('getQaSubjects', { token: Q, year: 2570, std: '1.5.5', withRooms: true });
assert.deepStrictEqual(gs.data.find(x => x.code === 'ส14102').rooms, ['ป.4/1', 'ป.4/2']);
assert.deepStrictEqual(gs.data.find(x => x.code === 'ส14101').rooms, []);
assert.ok(Array.isArray(gs.rooms['ป.1']));
assert.deepStrictEqual(call('getQaDesign', Object.assign({ token: S }, k2('1.5.5'))).data.subjects.find(x => x.code === 'ส14102').rooms, ['ป.4/1', 'ป.4/2']);
// ส่งซ้ำเหมือนเดิม = ไม่แก้แถว
assert.strictEqual(call('saveQaSubjects', { token: Q, year: 2570, rows: subjR }).updated, 0);
console.log('test_qa: ผลสัมฤทธิ์รายวิชา ผ่าน');

// ---------- รายชื่อสำหรับเครื่องมือ Excel ----------
const env2 = load({ Users: makeSheet('Users', [
  ['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image', 'Role'],
  [1, 'ครูก ไทย', 'a', 'a', 'ครู วิทยฐานะครูชำนาญการ', 'ภาษาไทย', '', '', ''],
  [2, 'ครูข อนุบาล', 'b', 'b', 'ครู', 'ปฐมวัย', '', '', ''],
  [3, 'ผอ. ใหญ่', 'c', 'c', 'ผู้อำนวยการสถานศึกษา', 'บริหารสถานศึกษา', '', '', ''],
  [4, 'ธุรการ', 'd', 'd', 'ผู้ช่วยเจ้าพนักงานธุรการ', 'บุคลากรทางการศึกษา', '', '', '']]),
  Student: makeSheet('Student', [['', 'Room', 'SNO', 'SID', 'Pre', 'Name', 'Surname'],
    ['', 'ป.1/2', 2, 'x', 'ด.ญ.', 'บี', 'สอง'], ['', 'ป.1/10', 1, 'x', 'ด.ช.', 'ซี', 'สาม'], ['', 'ป.1/2', 1, 'x', 'ด.ช.', 'เอ', 'หนึ่ง'],
    ['', 'ป.2/1', 1, 'x', 'ด.ช.', 'ดี', 'สี่'], ['', '', '', '', '', '', ''], ['', 'อ.1/1', 1, 'x', 'ด.ช.', 'อี', 'ห้า']]) });
const c2 = (a, d) => JSON.parse(JSON.stringify(env2.api.processAction(a, d)));
const T2 = c2('login', { username: 'a', password: 'a' }).userData.token;
const st = c2('getQaRoster', { token: T2, kind: 'student', grades: ['ป.1'] }).data;
assert.deepStrictEqual(st.map(x => x.room + ':' + x.no + ':' + x.name), ['ป.1/2:1:ด.ช.เอ หนึ่ง', 'ป.1/2:2:ด.ญ.บี สอง', 'ป.1/10:1:ด.ช.ซี สาม']);
assert.deepStrictEqual(c2('getQaRoster', { token: T2, kind: 'teacher', level: 'ขั้นพื้นฐาน' }).data.map(x => x.name), ['ครูก ไทย']);
assert.deepStrictEqual(c2('getQaRoster', { token: T2, kind: 'teacher', level: 'ปฐมวัย' }).data.map(x => x.name), ['ครูข อนุบาล']);
assert.strictEqual(c2('getQaRoster', { kind: 'student', grades: ['ป.1'] }).code, 'AUTH');

// ---------- กลุ่มเป้าหมายตามมาตรฐาน + ตราโรงเรียน (PR #51) ----------
call('saveQaIndicators', { token: Q, year: 2570, rows: [{ level: 'ปฐมวัย', code: '3.1.1', text: '3.1.1 ครูร้อยละ 90 มีแผน', owner: 'นางสาวศศิธร พรหมประเสริฐ' },
  { level: 'ปฐมวัย', code: '1.1.1', text: '1.1.1 เด็กร้อยละ 80 น้ำหนัก', owner: 'นางสาวศศิธร พรหมประเสริฐ' }] });
const kk = (lv, c) => ({ year: 2570, level: lv, code: c });
call('saveQaDesign', Object.assign({ token: S, design: { target: 'พิมพ์เอง', subject: 'student', grades: ['ป.1'] } }, kk('ปฐมวัย', '3.1.1')));
let dd = call('getQaDesign', Object.assign({ token: S }, kk('ปฐมวัย', '3.1.1'))).data.design;
assert.strictEqual(dd.target, 'ครู'); assert.strictEqual(dd.subject, 'teacher'); assert.deepStrictEqual(dd.grades, []);
call('saveQaDesign', Object.assign({ token: S, design: { target: 'x', subject: 'teacher', grades: ['อ.2', 'อ.3'] } }, kk('ปฐมวัย', '1.1.1')));
dd = call('getQaDesign', Object.assign({ token: S }, kk('ปฐมวัย', '1.1.1'))).data.design;
assert.strictEqual(dd.target, 'เด็ก ชั้น อ.2, อ.3'); assert.strictEqual(dd.subject, 'student');
call('saveQaDesign', Object.assign({ token: S, design: { target: 'สถานศึกษา' } }, kk('ขั้นพื้นฐาน', '2.3.1')));
assert.strictEqual(call('getQaDesign', Object.assign({ token: S }, kk('ขั้นพื้นฐาน', '2.3.1'))).data.design.target, 'สถานศึกษา');
assert.strictEqual(call('getQaDesign', Object.assign({ token: S }, kk('ขั้นพื้นฐาน', '1.5.12'))).data.design.target, 'ผู้เรียน');
const lg = call('getQaDesign', Object.assign({ token: S, withLogo: true }, kk('ขั้นพื้นฐาน', '2.3.1'))).data;
assert.strictEqual(lg.logo, '');   // ระบบจำลองไม่มี DriveApp → ได้ค่าว่าง ไม่ error
assert.strictEqual(call('getQaDesign', Object.assign({ token: S }, kk('ขั้นพื้นฐาน', '2.3.1'))).data.logo, undefined);

// ---------- สวิตช์เปิด-ปิดส่วน + SAR (PR #52) ----------
let sec = call('getQaSections', { token: S });
assert.deepStrictEqual(sec.data, { preiqa: false, iqa1: true, iqa2: false, iqa3: false }); assert.strictEqual(sec.canManage, false);
assert.strictEqual(call('saveQaSection', { token: S, key: 'iqa1', on: false }).code, 'FORBIDDEN');
call('saveQaYear', { token: A, year: 2571, status: 'เปิด' });
call('saveQaIndicators', { token: Q, year: 2571, rows: [{ level: 'ขั้นพื้นฐาน', code: '2.1.1', text: '2.1.1 ระดับยอดเยี่ยม', owner: 'นางสาวศศิธร พรหมประเสริฐ' }] });
const k71 = { year: 2571, level: 'ขั้นพื้นฐาน', code: '2.1.1' };
assert.strictEqual(call('saveQaDesign', Object.assign({ token: S, design: { target: 'x' } }, k71)).status, 'success');
assert.strictEqual(call('saveQaSection', { token: Q, key: 'iqa1', on: false }).data.iqa1, false);
assert.ok(/ยังไม่เปิด/.test(call('saveQaDesign', Object.assign({ token: S, design: { target: 'x' } }, k71)).message));
assert.ok(/ยังไม่เปิด/.test(call('savePreQA', { token: S, level: 'ขั้นพื้นฐาน', selections: [] }).message));
call('saveQaSection', { token: Q, key: 'iqa1', on: true });
assert.strictEqual(call('getQaSections', { token: S }).data.iqa1, true);
assert.strictEqual(call('saveQaSection', { token: Q, key: 'x', on: true }).status, 'error');
// SAR (PR #54: อัปโหลดตรงเข้า Drive ถึง 1 GB แล้วส่ง fileId)
assert.deepStrictEqual(call('getQaSars', { token: S }).data, []);
const SAR_FOLDER = 'folderSAR';
const files = {};
const mkFile = (id, folder, mime) => { files[id] = { id, name: 'x', mime, folder, sharing: null,
  getId: () => id, getMimeType: () => mime, setName(n) { this.name = n; }, setSharing(a) { this.sharing = a; },
  getParents: () => { let done = false; return { hasNext: () => !done, next: () => { done = true; return { getId: () => folder }; } }; } }; };
mkFile('f1', SAR_FOLDER, 'application/pdf'); mkFile('f2', SAR_FOLDER, 'application/pdf'); mkFile('f3', SAR_FOLDER, 'application/pdf');
mkFile('other', 'elsewhere', 'application/pdf'); mkFile('img', SAR_FOLDER, 'image/png');
env.ctx.DriveApp = { getFoldersByName: () => ({ hasNext: () => true, next: () => ({ setSharing() {}, getId: () => SAR_FOLDER }) }),
  getFileById: id => { if (!files[id]) throw new Error('not found'); return files[id]; }, Access: { ANYONE_WITH_LINK: 'link' }, Permission: { VIEW: 'view' } };
env.ctx.MimeType = { PDF: 'application/pdf' };
let fetched = null;
env.ctx.ScriptApp = { getOAuthToken: () => 'tok' };
env.ctx.UrlFetchApp = { fetch: (url, o) => { fetched = { url, o }; return { getResponseCode: () => 200, getAllHeaders: () => ({ Location: 'https://upload.example/session1' }) }; } };
// เปิดช่องอัปโหลด
assert.strictEqual(call('startQaSarUpload', { token: S, filename: 'a.pdf', size: 10, origin: 'https://wem.example' }).code, 'FORBIDDEN');
assert.ok(/1 GB/.test(call('startQaSarUpload', { token: Q, filename: 'a.pdf', size: 1024 * 1024 * 1024 + 1, origin: 'https://wem.example' }).message));
assert.ok(/PDF/.test(call('startQaSarUpload', { token: Q, filename: 'a.docx', size: 10, origin: 'https://wem.example' }).message));
assert.ok(/ที่อยู่/.test(call('startQaSarUpload', { token: Q, filename: 'a.pdf', size: 10, origin: 'javascript:x' }).message));
const up = call('startQaSarUpload', { token: Q, filename: 'SAR.pdf', size: 900 * 1024 * 1024, origin: 'https://wem.example' });
assert.strictEqual(up.uploadUrl, 'https://upload.example/session1');
assert.strictEqual(fetched.o.headers.Origin, 'https://wem.example'); assert.strictEqual(fetched.o.headers['X-Upload-Content-Length'], String(900 * 1024 * 1024));
assert.deepStrictEqual(JSON.parse(fetched.o.payload).parents, [SAR_FOLDER]);
env.ctx.UrlFetchApp = { fetch: () => { throw new Error('You do not have permission to call UrlFetchApp.fetch'); } };
assert.ok(/setupPermissions/.test(call('startQaSarUpload', { token: Q, filename: 'SAR.pdf', size: 10, origin: 'https://wem.example' }).message));
// บันทึก
assert.ok(/แนบไฟล์/.test(call('saveQaSar', { token: Q, year: 2568, level: 'ปฐมวัย', title: 'SAR ปฐมวัย' }).message));
assert.ok(/ไม่พบไฟล์/.test(call('saveQaSar', { token: Q, year: 2568, level: 'ปฐมวัย', title: 'SAR', fileId: 'nope' }).message));
assert.ok(/โฟลเดอร์/.test(call('saveQaSar', { token: Q, year: 2568, level: 'ปฐมวัย', title: 'SAR', fileId: 'other' }).message));
assert.ok(/PDF/.test(call('saveQaSar', { token: Q, year: 2568, level: 'ปฐมวัย', title: 'SAR', fileId: 'img' }).message));
assert.strictEqual(call('saveQaSar', { token: Q, year: 2568, level: 'ปฐมวัย', title: 'SAR ปฐมวัย', fileId: 'f1' }).status, 'success');
assert.ok(/^SAR_2568_ปฐมวัย_/.test(files.f1.name)); assert.strictEqual(files.f1.sharing, 'link');
assert.strictEqual(call('saveQaSar', { token: Q, year: 2569, level: 'ขั้นพื้นฐาน', title: 'SAR พื้นฐาน', fileId: 'f2' }).status, 'success');
let sars = call('getQaSars', { token: S }).data;
assert.deepStrictEqual(sars.map(x => x.year + x.level), ['2569ขั้นพื้นฐาน', '2568ปฐมวัย']);
call('saveQaSar', { token: Q, id: sars[1].id, year: 2568, level: 'ปฐมวัย', title: 'แก้ชื่อ' });
assert.strictEqual(call('getQaSars', { token: S }).data[1].url, 'https://drive.google.com/file/d/f1/view');   // ไม่แนบไฟล์ใหม่ = ไฟล์เดิม
call('toggleQaSar', { token: Q, id: sars[0].id, hidden: true });
assert.strictEqual(call('getQaSars', { token: S }).data.length, 1);
assert.strictEqual(call('getQaSars', { token: Q }).data.length, 2);
assert.strictEqual(call('saveQaSar', { token: Q, year: 2569, level: 'รวม', title: 'SAR รวม', fileId: 'f3' }).status, 'success');
assert.deepStrictEqual(call('getQaSars', { token: Q }).data.map(x => x.level), ['รวม', 'ขั้นพื้นฐาน', 'ปฐมวัย']);
assert.strictEqual(call('saveQaSar', { token: Q, year: 2569, level: 'มัธยม', title: 'x', fileId: 'f3' }).status, 'error');
console.log('test_qa (ประเภท + รายชื่อ): ผ่านทั้งหมด');
