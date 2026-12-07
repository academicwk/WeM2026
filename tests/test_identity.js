// ทดสอบว่าครูเข้าถึง/แก้ไขข้อมูลของครูคนอื่นไม่ได้ แม้จะแก้ค่าที่หน้าเว็บส่งไป
const assert = require('assert'), path = require('path');
const { createSim } = require('./gas_sim');
let passed = 0; const t = (name, fn) => { fn(); passed++; console.log('✓ ' + name); };

const A = 'ครูเอ ทดสอบ', B = 'ครูบี ทดสอบ';
const sim = createSim(path.join(__dirname, '..', 'gas'), {
  Users: [['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image'],
    [1, 'นายพีระศิน ไชยศร', 'admin', 'x', 'ครู', '', '', ''], [2, A, 'a', 'pa', 'ครู', '', '', ''], [3, B, 'b', 'pb', 'ครู', '', '', '']],
  SiteVisit: [['รหัสนักเรียน', 'ชื่อ', 'ชื่อ-สกุล ครูผู้เยี่ยม'], ['1', 'นักเรียนของเอ', A], ['2', 'นักเรียนของบี', B]],
  Project: [['โครงการ/กิจกรรม', 'ผู้รับผิดชอบโครงการ'], ['โครงการของเอ', A], ['โครงการของบี', B]]
});
sim.api.setupSecurity();
const tok = {}; [['admin', 'x'], ['a', 'pa'], ['b', 'pb']].forEach(([u, p]) => { tok[u] = sim.post({ action: 'login', username: u, password: p }).userData.token; });
const as = (u, payload) => sim.post(Object.assign({ token: tok[u] }, payload));

as('a', { action: 'saveResearch', name: A, semester: 1, year: 2569, title: 'งานของเอ', base64: '' });
as('a', { action: 'saveMedia', name: A, semester: 1, year: 2569, mediaName: 'สื่อของเอ' }); // ไม่มีเทมเพลตในระบบจำลอง → error แต่ไม่ใช่ประเด็น
const researchId = sim.sheets.Research._rows[1][0];

t('ขอดูงานวิจัยโดยใส่ชื่อคนอื่น → ได้เฉพาะของตัวเอง', () => {
  assert.strictEqual(as('b', { action: 'getResearch', name: A }).data.length, 0);
  assert.strictEqual(as('a', { action: 'getResearch', name: B }).data.length, 1);
});

t('บันทึกงานใหม่โดยใส่ชื่อคนอื่น → ถูกบันทึกเป็นชื่อตัวเอง', () => {
  as('b', { action: 'saveResearch', name: A, semester: 2, year: 2569, title: 'บีปลอมเป็นเอ', base64: '' });
  const row = sim.sheets.Research._rows.find(r => r[4] === 'บีปลอมเป็นเอ');
  assert.strictEqual(row[1], B);
});

t('แก้ไขงานของคนอื่นด้วย id → ถูกปฏิเสธ และข้อมูลไม่เปลี่ยน', () => {
  const r = as('b', { action: 'saveResearch', id: researchId, semester: 9, year: 9, title: 'แก้ของเอ', base64: '' });
  assert.strictEqual(r.code, 'FORBIDDEN');
  assert.strictEqual(sim.sheets.Research._rows[1][4], 'งานของเอ');
});

t('ลบงานของคนอื่น → ถูกปฏิเสธ', () => {
  assert.strictEqual(as('b', { action: 'deleteResearch', id: researchId }).code, 'FORBIDDEN');
  assert.ok(sim.sheets.Research._rows.find(r => r[0] === researchId));
});

t('เจ้าของแก้และลบงานตัวเองได้', () => {
  assert.strictEqual(as('a', { action: 'saveResearch', id: researchId, semester: 1, year: 2570, title: 'เอแก้เอง', base64: '' }).status, 'success');
  assert.strictEqual(sim.sheets.Research._rows[1][4], 'เอแก้เอง');
});

t('ผู้ดูแลระบบลบงานของครูได้', () => {
  assert.strictEqual(as('admin', { action: 'deleteResearch', id: researchId }).status, 'success');
});

t('ลบด้วย id ที่ไม่มีอยู่ → แจ้งไม่พบข้อมูล (ไม่ใช่ไม่มีสิทธิ์)', () => {
  assert.strictEqual(as('b', { action: 'deleteResearch', id: 'nope' }).message, 'ไม่พบข้อมูลที่ต้องการลบ');
});

t('รายงานเยี่ยมบ้าน/โครงการ: ใส่ชื่อครูคนอื่น → ได้เฉพาะของตัวเอง', () => {
  const sv = as('b', { action: 'getSiteVisitData', teacherName: A }).data;
  assert.deepStrictEqual(sv.map(x => x.studentId), ['2']);
  const pj = as('b', { action: 'getProjectData', teacherName: A }).data;
  assert.deepStrictEqual(pj.map(x => x.projectName), ['โครงการของบี']);
});

t('แผนการสอน: อัปโหลดโดยใส่ชื่อคนอื่น → บันทึกเป็นชื่อตัวเอง', () => {
  as('b', { action: 'uploadLessonPlan', name: A, subject: 'x', grade: 'x', unit: 1, week: 1, fileType: 'plan', base64: 'JVBERi0=' });
  assert.strictEqual(sim.sheets.LessonPlans._rows[1][1], B);
  assert.deepStrictEqual(as('a', { action: 'getLessonPlans', name: B }).data, {});
});

t('QA: ส่งแบบประเมินโดยใส่ Username คนอื่น → บันทึกเป็นของตัวเอง', () => {
  // Pre-iQA ปิดเป็นค่าเริ่มต้น (PR #52) → ผู้ดูแลระบบเปิดก่อน
  assert.strictEqual(as('admin', { action: 'saveQaSection', key: 'preiqa', on: true }).status, 'success');
  as('b', { action: 'savePreQA', username: 'a', name: A, level: 'x', selections: [{ id: '1', text: 'ก' }] });
  const row = sim.sheets['Pre-QA']._rows[1];
  assert.strictEqual(row[1], 'b'); assert.strictEqual(row[2], B);
  assert.strictEqual(as('a', { action: 'getPreQAData', username: 'b' }).data.length, 0);
});

console.log(`\nผ่านทั้งหมด ${passed} ข้อ`);
