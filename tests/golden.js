// ==========================================
// ทดสอบเทียบผล "ก่อน" และ "หลัง" แก้โค้ด GAS (golden master)
// วิธีใช้: node tests/golden.js [โค้ดเก่า = main] [โฟลเดอร์โค้ดใหม่ = gas/]
//   โค้ดเก่าระบุเป็นโฟลเดอร์ หรือชื่อ branch/commit ใน git ก็ได้ เช่น main
// รันชุดคำสั่งเดียวกันกับโค้ดทั้งสองชุด แล้วเทียบ: ผลที่ส่งกลับหน้าเว็บ, ข้อมูลทุกชีต, ไฟล์ใน Drive
// ==========================================
const path = require('path'), assert = require('assert'), fs = require('fs'), os = require('os'), { execSync } = require('child_process');
const { createSim } = require('./gas_sim');

// ถ้าไม่ใช่โฟลเดอร์ ให้ดึงโค้ด gas/ จาก git ref นั้นมาไว้ในโฟลเดอร์ชั่วคราว
function resolveOld(arg) {
  if (fs.existsSync(arg) && fs.statSync(arg).isDirectory()) return path.resolve(arg);
  const repo = path.join(__dirname, '..');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'wem-gas-'));
  execSync(`git ls-tree --name-only ${arg} gas/`, { cwd: repo }).toString().trim().split('\n')
    .filter(f => f.endsWith('.gs'))
    .forEach(f => fs.writeFileSync(path.join(dir, path.basename(f)), execSync(`git show ${arg}:${f}`, { cwd: repo })));
  return dir;
}
const OLD = resolveOld(process.argv[2] || 'main');
const NEW = path.resolve(process.argv[3] || path.join(__dirname, '..', 'gas'));

const PDF = 'JVBERi0xLjQKJcfsj6IK';                 // ไฟล์ PDF ตัวอย่าง (base64 ล้วน)
const PDF_URL = 'data:application/pdf;base64,' + PDF;
const JPG_URL = 'data:image/jpeg;base64,/9j/4AAQSkZJRgABAQ==';
const PNG_RAW = 'iVBORw0KGgoAAAANSUhEUg==';

const ME = 'ครูทดสอบ ใจดี', ADMIN = 'นายพีระศิน ไชยศร';
const initialSheets = () => ({
  Users: [
    ['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image'],
    [1, ADMIN, 'peerasin', 1234, 'ครูชำนาญการพิเศษ', 'วิทยาศาสตร์', 'ป.1/1', ''],
    [2, ME, 'teacher', 'pass', 'ครู', 'ภาษาไทย', 'ป.3/1', 'data:image/png;base64,xx'],
    [3, 'บุคลากร ทดสอบ', 'staff', 'pass2', 'บุคลากรทางการศึกษา', '-', '-', '']
  ],
  Settings: [['menuId', 'isEnabled/Value'], ['menu-acad-1', true], ['sys_version', '2.0.1'], ['sys_testbank_status', 'FALSE']],
  Curriculum: [['ชื่อหลักสูตร', 'ระดับการศึกษา', 'พุทธศักราช', 'ไฟล์หลักสูตร'], ['หลักสูตรสถานศึกษา', 'ประถม', 2569, 'https://c/1'], ['', '', '', '']],
  SiteVisit: [['รหัสนักเรียน', 'เลขที่', 'คำนำหน้า', 'ชื่อ', 'นามสกุล', 'รูปแบบการเยี่ยมบ้าน', 'ลิงก์ไฟล์ PDF', 'ชื่อ-สกุล ครูผู้เยี่ยม'],
    ['12345', 1, 'ด.ช.', 'สมชาย', 'ใจดี', 'ออนไลน์', 'https://s/1', ME], ['12346', 2, 'ด.ญ.', 'สมหญิง', 'รักเรียน', 'ลงพื้นที่', 'https://s/2', ADMIN]],
  Project: [['กลุ่มบริหารงาน ', 'โครงการ/กิจกรรม', 'ไฟล์รายงาน', 'ผลการประเมิน', 'ผู้รับผิดชอบโครงการ'],
    ['วิชาการ', 'โครงการ A', 'https://p/1', 'https://e/1', ME + ' '], ['งบประมาณ', 'โครงการ B', '', '', ADMIN]],
  TestBank: [['รหัสอ้างอิง', 'ครูประจำวิชา', 'รหัสวิชา', 'รายวิชา', 'ชั้น', 'ประเภทการจัดสอบ', 'รูปแบบข้อสอบ', 'จำนวนข้อ', 'ไฟล์ข้อสอบ', 'จำนวนหน้า', 'สถานะการกลั่นกรอง', 'ความคิดเห็นกรรมการ', 'อัพเดตล่าสุด'],
    ['TB001', ME, 'ท13101', 'ภาษาไทย', 'ป.3', 'กลางภาค', 'ปรนัย', 20, '', '', '', '', ''],
    [' TB002 ', ADMIN, 'ว13101', 'วิทยาศาสตร์', 'ป.3', 'ปลายภาค', 'อัตนัย', 10, '', '', 'ผ่าน', 'ดี', '']]
});
const templates = [
  { id: '1UzNu4lWdUw4r7-pZQp81FXmMMbhMDmCqdhMY2di9KCk', text: 'IDPLAN {{name}} {{year}} {{position}} {{group}} {{expLevel}} {{c1_1}}{{c1_8}} {{c2_4}} {{c3_3}} {{p1Topic}} {{p1Start}} {{p1End}} {{p2Source}} {{p3Agency}} {{p3End}}' },
  { id: '1V5z1TS5XfvfFDhkV539KZTmatLywRxakw5K3HNUSg4E', text: 'MEDIA {{name}} {{semester}}/{{year}} {{subject}} {{grade}} {{mediaName}} {{mediaType}} {{unit}} {{lesson}} {{obj1}} {{obj2}} {{obj3}} {{plcCycle}} {{problem}} {{budget}} {{materials}} {{benefits}} {{development}} [{{mediaImg}}] [{{usageImg}}]' },
  { id: '1XIEy8rJIlDO0HOof9NS8Dhc8V2DMeagUVwurFiT85ro', text: 'LUNCH <<DATE>> <<PROPOSER>> <<GRADE>> <<MEMBERS>> <<D1>> <<M1>> <<D2>> <<M2>> <<D10>> <<M10>> <<D15>> <<M15>> ปี 2569' },
  { id: '1Cd6wt9LGqIRgEDD48ATKeC-FaY-ZrEGAZbiggs0fZWA', text: 'OC <<DATE>> <<PROPOSER>> <<DEPT>> <<MEMBERS>> <<C1_P_D>> <<C1_P_ADMIN>> <<C1_D_D>> <<C1_D_PERIOD>> <<C1_D_R>> <<C1_D_S>> <<C1_D_ADMIN>> <<C1_S_D>> <<C1_S_ADMIN>> <<C3_S_ADMIN>>' }
];

const idplan = (extra) => Object.assign({ action: 'saveIDPlan', name: ME, year: 2569, position: 'ครู', group: 'ภาษาไทย', expLevel: 'ระดับ 1',
  c1_1: 'ตามที่คาดหวัง', c1_8: 'สูงกว่าที่คาดหวัง', c2_4: '', c3_3: 'ต่ำกว่าที่คาดหวัง', p1Topic: 'อบรม', p1Method: 'ออนไลน์', p1Source: 'สพฐ',
  p1Start: '2026-05-01', p1StartThai: '1 พ.ค. 2569', p1End: '2026-05-02', p2Topic: 'PLC', p2Source: 'โรงเรียน', p3Agency: 'มหาวิทยาลัย', p3End: '' }, extra);
const media = (extra) => Object.assign({ action: 'saveMedia', name: ME, semester: 1, year: 2569, subject: 'ภาษาไทย', grade: 'ป.3', mediaName: 'บัตรคำ',
  mediaType: 'สื่อสิ่งพิมพ์', unit: 1, lesson: 'สระ', obj1: 'อ่านได้', obj2: '', obj3: 'เขียนได้', plcCycle: 1, problem: 'อ่านไม่คล่อง', budget: 0,
  materials: 'กระดาษ', benefits: 'อ่านคล่อง', development: 'ทำเพิ่ม' }, extra);

// ลำดับคำสั่ง (as: ผู้เรียก)
const steps = [
  ['admin', { action: 'getSettings' }],
  ['admin', { action: 'saveSetting', menuId: 'menu-acad-1', isEnabled: false }],
  ['admin', { action: 'saveSetting', menuId: 'menu-new', isEnabled: true }],
  ['me', { action: 'getSettings' }],
  ['me', { action: 'getAllUsers' }],
  ['admin', { action: 'getAllUsers' }],
  ['admin', { action: 'uploadImage', id: 2, base64: 'data:image/jpeg;base64,abc' }],
  ['admin', { action: 'uploadImage', id: 99, base64: 'x' }],
  ['admin', { action: 'uploadBackground', base64: JPG_URL, filename: 'bg.jpg' }],
  // แผนการสอน
  ['me', { action: 'getSubjectHeader', name: ME }],
  ['me', { action: 'saveSubjectHeader', name: ME, subject: 'ภาษาไทย', grade: 'ป.3' }],
  ['me', { action: 'saveSubjectHeader', name: ME, subject: 'ภาษาไทย 2', grade: 'ป.4' }],
  ['me', { action: 'getSubjectHeader', name: ME }],
  ['me', { action: 'getLessonPlans', name: ME }],
  ['me', { action: 'uploadLessonPlan', name: ME, subject: 'ภาษาไทย', grade: 'ป.3', unit: 1, week: 2, fileType: 'plan', base64: PDF_URL, unitName: 'หน่วย 1', lessonTitle: 'สระ' }],
  ['me', { action: 'uploadLessonPlan', name: ME, subject: 'ภาษาไทย', grade: 'ป.3', unit: 1, week: 2, fileType: 'log', base64: PDF, unitName: 'x', lessonTitle: 'y' }],
  ['me', { action: 'uploadLessonPlan', name: ME, subject: 'ภาษาไทย', grade: 'ป.3', unit: 2, week: 1, fileType: 'log', base64: PDF_URL }],
  ['me', { action: 'uploadLessonPlan', name: ME, subject: 'ภาษาไทย', grade: 'ป.3', unit: 1, week: 2, fileType: 'plan', base64: PDF_URL, unitName: 'หน่วย 1 ใหม่', lessonTitle: 'สระ ใหม่' }],
  ['me', { action: 'getLessonPlans', name: ME }],
  // วิจัย
  ['me', { action: 'getResearch', name: ME }],
  ['me', { action: 'saveResearch', name: ME, semester: 1, year: 2569, title: 'วิจัย 1', base64: PDF_URL, filename: 'r.pdf' }],
  ['me', { action: 'saveResearch', name: ME, semester: 2, year: 2569, title: 'วิจัย 2', base64: '', existingPdfUrl: '' }],
  ['me', { action: 'getResearch', name: ME }],
  ['me', { action: 'saveResearch', name: ME, id: 'uuid-0006', semester: 1, year: 2570, title: 'วิจัย 1 แก้', base64: '', existingPdfUrl: 'https://old' }],
  ['me', { action: 'saveResearch', name: ME, id: 'uuid-0007', semester: 2, year: 2569, title: 'วิจัย 2 แก้', base64: PDF_URL, filename: 'r2.pdf' }],
  ['me', { action: 'getResearch', name: ME }],
  ['me', { action: 'deleteResearch', id: 'uuid-0007' }],
  ['me', { action: 'deleteResearch', id: 'nope' }],
  // ID Plan
  ['me', { action: 'getIDPlan', name: ME }],
  ['me', idplan({})],
  ['me', { action: 'getIDPlan', name: ME }],
  ['me', idplan({ id: 'uuid-0008', year: 2570, existingPdfUrl: 'https://old' })],
  ['me', { action: 'getIDPlan', name: ME }],
  ['me', { action: 'deleteIDPlan', id: 'nope' }],
  // สื่อ
  ['me', { action: 'getMedia', name: ME }],
  ['me', media({ mediaImgBase64: JPG_URL, usageImgBase64: JPG_URL })],
  ['me', { action: 'getMedia', name: ME }],
  ['me', media({ id: 'uuid-0009', mediaName: 'บัตรคำ 2', budget: 150, existingMediaImg: 'https://drive.google.com/uc?export=view&id=id0001', existingUsageImg: '', usageImgBase64: JPG_URL, existingPdfUrl: 'x' })],
  ['me', media({ mediaName: 'ไม่มีรูป' })],
  ['me', { action: 'getMedia', name: ME }],
  ['me', { action: 'deleteMedia', id: 'uuid-0010' }],
  // PLC
  ['me', { action: 'getPLCPlanLunch', grade: 'ป.3' }],
  ['me', { action: 'savePLCPlanLunch', proposer: ME, grade: 'ป.3', members: [ME, '', 'ครูบี'], plans: [{ week: '1', dateThai: '5 มิ.ย. 2569', modelTeacher: ME }, { week: 10, dateThai: '', modelTeacher: 'ครูบี' }] }],
  ['me', { action: 'savePLCPlanLunch', proposer: 'ครูบี', grade: 'ป.3', members: [], plans: [] }],
  ['me', { action: 'getPLCPlanLunch', grade: 'ป.3' }],
  ['me', { action: 'getPLCPlanOpenClass', proposer: ME }],
  ['me', { action: 'savePLCPlanOpenClass', proposer: ME, department: 'ภาษาไทย', members: ['ครูเอ'], cycles: [{ cycle: 1, plan: { dateThai: '1 ก.ค.', admin: 'ผอ.' }, do: { dateThai: '2 ก.ค.', period: 3, room: 'ป.3/1', subject: 'ไทย', admin: 'รอง' }, see: { dateThai: '3 ก.ค.', admin: '' } }] }],
  ['me', { action: 'savePLCPlanOpenClass', proposer: ME, department: 'ภาษาไทย', members: ['ครูเอ', 'ครูซี'], cycles: [] }],
  ['me', { action: 'getPLCPlanOpenClass', proposer: ME }],
  ['me', { action: 'saveLunchLogbook', grade: 'ป.3', week: 1, modelTeacher: ME, pdfBase64: PDF, imgBase64: PNG_RAW, imgMime: 'image/png' }],
  ['me', { action: 'saveLunchLogbook', grade: 'ป.3', week: 1, modelTeacher: ME, pdfBase64: PDF }],
  ['me', { action: 'saveLunchLogbook', grade: 'ป.3', week: '2', modelTeacher: 'ครูบี' }],
  ['me', { action: 'saveOpenClassLogbook', department: 'ภาษาไทย', proposer: ME, cycle: 1, step: 'plan', pdfBase64: PDF }],
  ['me', { action: 'saveOpenClassLogbook', department: 'ภาษาไทย', proposer: ME, cycle: 1, step: 'do', ytUrl: 'https://youtu.be/x' }],
  ['me', { action: 'saveOpenClassLogbook', department: 'ภาษาไทย', proposer: ME, cycle: '1', step: 'plan', imgBase64: PNG_RAW, imgMime: 'image/png' }],
  ['me', { action: 'getPLCLogbookData', grade: 'ป.3', department: 'ภาษาไทย' }],
  ['admin', { action: 'getAllPLCTrackingData' }],
  // เงินเดือน
  ['admin', { action: 'getSalaryReview' }],
  ['admin', { action: 'saveSalaryReview', name: ME, term: 'ครึ่งปีแรก', year: 2569, fileBase64: PDF, fileMimeType: 'application/pdf' }],
  ['admin', { action: 'saveSalaryReview', name: ADMIN, term: 'ครึ่งปีแรก', year: 2569, existingPdfUrl: 'https://x' }],
  ['admin', { action: 'saveSalaryReview', id: 'uuid-0015', name: ME, term: 'ครึ่งปีหลัง', year: 2569, existingPdfUrl: 'https://keep' }],
  ['me', { action: 'getSalaryReview' }],
  ['admin', { action: 'getSalaryReview' }],
  ['admin', { action: 'toggleSalaryReview', id: 'uuid-0010', hidden: true }],
  ['me', { action: 'getSalaryReview' }],
  ['admin', { action: 'toggleSalaryReview', id: 'nope', hidden: true }],
  // QA
  ['me', { action: 'getPreQAData', username: 'teacher' }],
  ['me', { action: 'savePreQA', username: 'teacher', name: ME, level: 'ประถม', selections: [{ id: '1.1', text: 'ข้อ ก' }, { id: '2.3', text: 'ข้อ ข' }] }],
  ['me', { action: 'savePreQA', username: 'teacher', name: ME, level: 'ประถม', selections: [{ id: '3.1', text: 'ข้อ ค' }, { id: '1.2', text: 'ข้อ ง' }, { id: '2.1', text: 'ข้อ จ' }] }],
  ['me', { action: 'getPreQAData', username: 'teacher' }],
  // คลังข้อสอบ
  ['me', { action: 'getTestBank' }],
  ['me', { action: 'uploadTestBankFile', id: 'TB001', teacherName: ME, base64: PDF_URL, filename: 'e.pdf', pageCount: 3 }],
  ['me', { action: 'uploadTestBankFile', id: 'TB999', teacherName: ME, base64: PDF, filename: 'e.pdf', pageCount: 3 }],
  ['admin', { action: 'reviewTestBank', id: 'TB001', reviewStatus: 'ผ่าน', reviewComment: 'ดีมาก' }],
  ['admin', { action: 'reviewTestBank', id: 'X', reviewStatus: 'ผ่าน', reviewComment: '' }],
  ['me', { action: 'saveAnswerKey', id: 'TB002', answerKeyJson: '{"1":"ก"}' }],
  ['me', { action: 'saveAnswerKey', id: 'TB001', answerKeyJson: '{"1":"ข"}' }],
  ['me', { action: 'saveAnswerKey', id: 'nope', answerKeyJson: '{}' }],
  ['me', { action: 'getTestBank' }],
  // หลักสูตร / เยี่ยมบ้าน / โครงการ / Dashboard
  ['me', { action: 'getCurriculumData' }],
  ['me', { action: 'getSiteVisitData', teacherName: ME }],
  ['me', { action: 'getProjectData', teacherName: ME }],
  ['admin', { action: 'getTeacherDashboard', year: 2569 }],
  ['admin', { action: 'getTeacherDashboard' }],
  // ผู้ใช้
  ['admin', { action: 'addUser', name: 'ครูใหม่', username: 'newbie', password: 'pw', roles: ['plc'] }],
  ['admin', { action: 'updateUser', id: 2, name: ME, username: 'teacher', password: '', position: 'ครูชำนาญการ', group: 'ภาษาไทย', room: 'ป.3/2', roles: [] }],
  ['admin', { action: 'deleteUser', id: 4 }],
  ['admin', { action: 'getAllUsers' }],
  // คำสั่งผิด
  ['me', { action: 'notExist' }],
  ['me', { action: 'saveSetting', menuId: 'x', isEnabled: true }],
  ['anon', { action: 'getResearch', name: ME }]
];

// ชุดที่ 2: ยังไม่มีชีตใดเลยนอกจาก Users (ทดสอบกรณีชีตยังไม่ถูกสร้าง)
const steps2 = [
  ['me', { action: 'getCurriculumData' }], ['me', { action: 'getSiteVisitData', teacherName: ME }], ['me', { action: 'getProjectData', teacherName: ME }],
  ['me', { action: 'getTestBank' }], ['me', { action: 'saveAnswerKey', id: 'x', answerKeyJson: '{}' }], ['me', { action: 'getSalaryReview' }],
  ['me', { action: 'deleteResearch', id: 'x' }], ['me', { action: 'deleteMedia', id: 'x' }], ['me', { action: 'deleteIDPlan', id: 'x' }],
  ['admin', { action: 'toggleSalaryReview', id: 'x', hidden: true }], ['me', { action: 'getPreQAData', username: 'teacher' }],
  ['me', { action: 'getPLCPlanLunch', grade: 'ป.1' }], ['me', { action: 'getPLCPlanOpenClass', proposer: ME }],
  ['me', { action: 'getPLCLogbookData', grade: 'ป.1', department: 'x' }], ['admin', { action: 'getAllPLCTrackingData' }],
  ['me', { action: 'getSettings' }], ['admin', { action: 'getTeacherDashboard', year: 2569 }],
  ['me', { action: 'getResearch', name: ME }], ['me', { action: 'getMedia', name: ME }], ['me', { action: 'getIDPlan', name: ME }],
  ['me', { action: 'getSubjectHeader', name: ME }], ['me', { action: 'getLessonPlans', name: ME }],
  ['admin', { action: 'reviewTestBank', id: 'x', reviewStatus: 'ผ่าน', reviewComment: '' }],
  ['me', { action: 'uploadTestBankFile', id: 'x', teacherName: ME, base64: PDF, pageCount: 1 }],
  ['me', { action: 'saveSubjectHeader', name: ME, subject: 'ไทย', grade: 'ป.1' }],
  ['me', { action: 'getSubjectHeader', name: ME }],
  ['admin', { action: 'saveSetting', menuId: 'a', isEnabled: true }],
  ['me', { action: 'savePreQA', username: 'teacher', name: ME, level: 'x', selections: [] }]
];

function run(dir, sheetsFn = initialSheets, stepList = steps) {
  const sim = createSim(dir, sheetsFn(), { templates, concat: dir === OLD });
  sim.api.setupSecurity();
  const tokens = {
    admin: sim.post({ action: 'login', username: 'peerasin', password: '1234' }).userData.token,
    me: sim.post({ action: 'login', username: 'teacher', password: 'pass' }).userData.token,
    anon: undefined
  };
  const results = stepList.map(([as, payload]) => sim.post(Object.assign({}, JSON.parse(JSON.stringify(payload)), tokens[as] ? { token: tokens[as] } : {})));
  const sheets = {}; Object.entries(sim.sheets).forEach(([n, s]) => { sheets[n] = s._rows; });
  return { results, sheets, files: sim.drive.files, folders: sim.drive.folders };
}

const a = run(OLD), b = run(NEW);
const onlyUsers = () => ({ Users: initialSheets().Users });
const a2 = run(OLD, onlyUsers, steps2), b2 = run(NEW, onlyUsers, steps2);
let diffs = 0;
steps.forEach(([as, p], i) => {
  try { assert.deepStrictEqual(b.results[i], a.results[i]); }
  catch (e) { diffs++; console.log(`✗ ขั้นที่ ${i + 1} ${p.action} (${as})\n   เดิม: ${JSON.stringify(a.results[i]).slice(0, 400)}\n   ใหม่: ${JSON.stringify(b.results[i]).slice(0, 400)}`); }
});
const norm = v => JSON.parse(JSON.stringify(v));
const cmp = (label, x, y) => { x = norm(x); y = norm(y); try { assert.deepStrictEqual(y, x); console.log('✓ ' + label + ' ตรงกัน'); } catch (e) { diffs++; console.log('✗ ' + label + ' ต่างกัน\n' + e.message.slice(0, 1500)); } };
steps2.forEach(([as, p], i) => {
  try { assert.deepStrictEqual(b2.results[i], a2.results[i]); }
  catch (e) { diffs++; console.log(`✗ ชุดที่ 2 ขั้นที่ ${i + 1} ${p.action}\n   เดิม: ${JSON.stringify(a2.results[i]).slice(0, 300)}\n   ใหม่: ${JSON.stringify(b2.results[i]).slice(0, 300)}`); }
});
console.log(`ผลที่ส่งกลับหน้าเว็บ: ตรงกัน ${steps.length + steps2.length - diffs} จาก ${steps.length + steps2.length} คำสั่ง`);
cmp('ข้อมูลทุกชีต', a.sheets, b.sheets);
cmp('ข้อมูลทุกชีต (ชุดที่ 2)', a2.sheets, b2.sheets);
cmp('ไฟล์ใน Drive', a.files, b.files);
cmp('โฟลเดอร์ใน Drive', a.folders, b.folders);
if (process.env.SHOW) a.results.forEach((r, i) => console.log(`#${i + 1} ${steps[i][1].action}: ${JSON.stringify(r).slice(0, 220)}`));
process.exitCode = diffs ? 1 : 0;
console.log(diffs ? `\nพบความต่าง ${diffs} จุด` : '\nเหมือนเดิมทุกตัวอักษร');
