const assert = require('assert');
const { load, makeSheet } = require('./gas_harness');
let passed = 0; const t = (name, fn) => { fn(); passed++; console.log('✓ ' + name); };

function fresh() {
  const users = makeSheet('Users', [
    ['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image'],
    [1, 'นายพีระศิน ไชยศร', 'peerasin', 1234, 'ครู', 'วิทย์', 'ป.1/1', ''],
    [2, 'นางสันทนี บุญจิ่ม', 'santanee', 'abcd', 'ครู', 'ไทย', 'ป.2/1', ''],
    [3, 'ครูทั่วไป ทดสอบ', 'teacher', 'pass', 'ครู', 'ไทย', 'ป.3/1', '']
  ]);
  const salary = makeSheet('SalaryReview', [
    ['id','name','term','year','pdfUrl','timestamp'],
    ['s1','ครูทั่วไป ทดสอบ','ครึ่งปีแรก',2569,'u1',''],
    ['s2','นางสันทนี บุญจิ่ม','ครึ่งปีแรก',2569,'u2','']
  ]);
  const env = load({ Users: users, SalaryReview: salary });
  env.users = users; env.salary = salary;
  env.call = (action, data = {}) => JSON.parse(JSON.stringify(env.api.processAction(action, Object.assign({}, data))));
  env.login = (u, p) => env.call('login', { username: u, password: p });
  return env;
}

t('ไม่มี token เรียกคำสั่งที่ต้องเข้าสู่ระบบไม่ได้', () => {
  const e = fresh();
  const r = e.call('getAllUsers');
  assert.strictEqual(r.code, 'AUTH');
  assert.strictEqual(e.call('updateUser', { id: 1, password: 'x' }).code, 'AUTH');
});

t('token ปลอม/ถูกแก้ไข ใช้ไม่ได้', () => {
  const e = fresh(); e.api.setupSecurity();
  const tok = e.login('teacher', 'pass').userData.token;
  const [body, sig] = tok.split('.');
  const fake = Buffer.from(JSON.stringify({ u: 'teacher', n: 'x', r: ['admin'], iat: Date.now(), exp: Date.now() + 1e9 })).toString('base64').replace(/\+/g,'-').replace(/\//g,'_');
  assert.strictEqual(e.call('getAllUsers', { token: fake + '.' + sig }).code, 'AUTH');
  assert.strictEqual(e.call('getAllUsers', { token: 'abc' }).code, 'AUTH');
});

t('setupSecurity: ไม่แตะรหัสผ่าน (ระบบอื่นใช้ร่วม) + ใส่ Role ตามรายชื่อ', () => {
  const e = fresh(); const passBefore = e.users.rows.map(r => r[3]); e.api.setupSecurity();
  const rows = e.users.rows;
  assert.strictEqual(rows[0][8], 'Role');
  assert.deepStrictEqual(rows.map(r => r[3]), passBefore, 'รหัสผ่านต้องคงเดิม');
  assert.strictEqual(rows[1][8], 'admin'); assert.strictEqual(rows[2][8], 'salary'); assert.ok(!rows[3][8]);
  const before = rows.map(r => r.slice()); e.api.setupSecurity();
  assert.deepStrictEqual(e.users.rows, before, 'รันซ้ำต้องไม่เปลี่ยนอะไร');
});

t('login ด้วยรหัสปกติได้ และไม่แปลงรหัสในชีต; รหัสแบบเข้ารหัสที่หลงเหลือยังใช้ได้; รหัสผิดเข้าไม่ได้', () => {
  const e = fresh();
  const r = e.login('peerasin', '1234');       // ยังไม่รัน setup: รหัสเดิมเป็นตัวเลข 1234
  assert.strictEqual(r.status, 'success');
  assert.strictEqual(String(e.users.rows[1][3]), '1234', 'ต้องไม่แปลงรหัสผ่านในชีต');
  e.users.rows[2][3] = e.api.hashPassword_('5678');
  assert.strictEqual(e.login(String(e.users.rows[2][2]), '5678').status, 'success', 'รหัสแบบเข้ารหัสเดิมยังเข้าได้');
  assert.strictEqual(e.login('peerasin', '1234').status, 'success');
  assert.strictEqual(e.login('peerasin', 'wrong').status, 'error');
  assert.strictEqual(e.login('nobody', '1234').status, 'error');
  assert.ok(!('Password' in r.userData));
});

t('ล็อกชั่วคราวเมื่อใส่รหัสผิด 10 ครั้ง', () => {
  const e = fresh();
  for (let i = 0; i < 10; i++) e.login('teacher', 'bad');
  const r = e.login('teacher', 'pass');
  assert.strictEqual(r.status, 'error'); assert.ok(r.message.includes('10 นาที'));
});

t('getAllUsers: ครูทั่วไปไม่เห็นรหัสผ่าน/Username, แอดมินไม่เห็นรหัสผ่าน', () => {
  const e = fresh(); e.api.setupSecurity();
  const tTok = e.login('teacher', 'pass').userData.token;
  const aTok = e.login('peerasin', '1234').userData.token;
  const tu = e.call('getAllUsers', { token: tTok }).users;
  assert.strictEqual(tu.length, 3);
  tu.forEach(u => { assert.ok(!('Password' in u)); assert.ok(!('Username' in u)); assert.ok(!('Role' in u)); assert.ok(u.Name); assert.ok('Group' in u); });
  const au = e.call('getAllUsers', { token: aTok }).users;
  au.forEach(u => { assert.ok(!('Password' in u)); assert.ok('Username' in u); assert.ok('Role' in u); });
});

t('ครูทั่วไปแก้/เพิ่ม/ลบผู้ใช้ไม่ได้', () => {
  const e = fresh(); e.api.setupSecurity();
  const tok = e.login('teacher', 'pass').userData.token;
  ['updateUser', 'addUser', 'deleteUser', 'uploadImage', 'saveSetting', 'getTeacherDashboard', 'saveSalaryReview', 'toggleSalaryReview', 'getAllPLCTrackingData', 'reviewTestBank']
    .forEach(a => assert.strictEqual(e.call(a, { token: tok, id: 1 }).code, 'FORBIDDEN', a));
});

t('แอดมินตั้งรหัสผ่านใหม่: เว้นว่าง=ไม่เปลี่ยน, ใส่ใหม่=เปลี่ยน และ token เก่าของคนนั้นใช้ไม่ได้', () => {
  const e = fresh(); e.api.setupSecurity();
  const aTok = e.login('peerasin', '1234').userData.token;
  const tTok = e.login('teacher', 'pass').userData.token;
  const base = { token: aTok, id: 3, name: 'ครูทั่วไป ทดสอบ', username: 'teacher', position: 'ครู', group: 'ไทย', room: 'ป.3/1' };
  const before = e.users.rows[3][3];
  assert.strictEqual(e.call('updateUser', Object.assign({ password: '' }, base)).status, 'success');
  assert.strictEqual(e.users.rows[3][3], before);
  assert.strictEqual(e.call('getAllUsers', { token: tTok }).status, 'success', 'ไม่เปลี่ยนรหัส token ยังใช้ได้');
  // ให้เวลาผ่านไป 1 ms เพื่อให้ iat < เวลาที่เพิกถอน
  const t0 = Date.now(); while (Date.now() === t0) {}
  assert.strictEqual(e.call('updateUser', Object.assign({ password: 'newpass' }, base)).status, 'success');
  assert.strictEqual(e.login('teacher', 'pass').status, 'error');
  assert.strictEqual(e.call('getAllUsers', { token: tTok }).code, 'AUTH');
  assert.strictEqual(e.login('teacher', 'newpass').status, 'success');
});

t('แอดมินกำหนดสิทธิ์ได้ แต่ถอด admin ของตัวเองไม่ได้', () => {
  const e = fresh(); e.api.setupSecurity();
  const aTok = e.login('peerasin', '1234').userData.token;
  const r1 = e.call('updateUser', { token: aTok, id: 3, name: 'ครูทั่วไป ทดสอบ', username: 'teacher', roles: ['plc', 'bogus'] });
  assert.strictEqual(r1.status, 'success'); assert.strictEqual(e.users.rows[3][8], 'plc');
  const r2 = e.call('updateUser', { token: aTok, id: 1, name: 'นายพีระศิน ไชยศร', username: 'peerasin', roles: [] });
  assert.strictEqual(r2.status, 'error');
  assert.deepStrictEqual(e.login('teacher', 'pass').userData.roles, ['plc']);
});

t('เพิ่มผู้ใช้ใหม่ (รหัสเป็นข้อความปกติ, id ต่อเลข) และกัน Username ซ้ำ', () => {
  const e = fresh(); e.api.setupSecurity();
  const aTok = e.login('peerasin', '1234').userData.token;
  const r = e.call('addUser', { token: aTok, name: 'ครูใหม่', username: 'newbie', password: 'hello', roles: ['salary'] });
  assert.strictEqual(r.status, 'success'); assert.strictEqual(r.id, 4);
  const row = e.users.rows[4];
  assert.strictEqual(row[2], 'newbie'); assert.strictEqual(String(row[3]), 'hello'); assert.strictEqual(row[8], 'salary');
  assert.strictEqual(e.call('addUser', { token: aTok, name: 'x', username: 'NEWBIE', password: 'y' }).status, 'error');
  assert.strictEqual(e.call('addUser', { token: aTok, name: 'x', username: 'z' }).status, 'error', 'ต้องมีรหัสผ่าน');
  assert.strictEqual(e.login('newbie', 'hello').status, 'success');
});

t('ลบผู้ใช้ได้ แต่ลบตัวเองไม่ได้; token ของผู้ถูกลบใช้ไม่ได้', () => {
  const e = fresh(); e.api.setupSecurity();
  const aTok = e.login('peerasin', '1234').userData.token;
  const tTok = e.login('teacher', 'pass').userData.token;
  const t0 = Date.now(); while (Date.now() === t0) {}
  assert.strictEqual(e.call('deleteUser', { token: aTok, id: 1 }).status, 'error');
  assert.strictEqual(e.call('deleteUser', { token: aTok, id: 3 }).status, 'success');
  assert.strictEqual(e.users.rows.length, 3);
  assert.strictEqual(e.call('getAllUsers', { token: tTok }).code, 'AUTH');
});

t('เงินเดือน: ครูเห็นเฉพาะของตัวเอง ผู้มีสิทธิ์ salary เห็นทั้งหมด', () => {
  const e = fresh(); e.api.setupSecurity();
  const tTok = e.login('teacher', 'pass').userData.token;
  const sTok = e.login('santanee', 'abcd').userData.token;
  const mine = e.call('getSalaryReview', { token: tTok }).data;
  assert.deepStrictEqual(mine.map(x => x.id), ['s1']);
  assert.strictEqual(e.call('getSalaryReview', { token: sTok }).data.length, 2);
  // ซ่อนแทนการลบ: แถวยังอยู่ ครูไม่เห็น ผู้มีบทบาทยังเห็น และแสดงกลับได้
  const before = e.salary.rows.length;
  assert.strictEqual(e.call('toggleSalaryReview', { token: tTok, id: 's1', hidden: true }).code, 'FORBIDDEN');
  assert.strictEqual(e.call('toggleSalaryReview', { token: sTok, id: 's1', hidden: true }).status, 'success');
  assert.strictEqual(e.salary.rows.length, before);
  assert.deepStrictEqual(e.call('getSalaryReview', { token: tTok }).data, []);
  assert.strictEqual(e.call('getSalaryReview', { token: sTok }).data.find(x => x.id === 's1').status, 'ซ่อน');
  assert.strictEqual(e.call('toggleSalaryReview', { token: sTok, id: 's1', hidden: false }).status, 'success');
  assert.deepStrictEqual(e.call('getSalaryReview', { token: tTok }).data.map(x => x.id), ['s1']);
  assert.strictEqual(e.call('deleteSalaryReview', { token: sTok, id: 's1' }).status, 'error');
});

t('ชื่อภาษาไทยใน token ถอดกลับได้ถูกต้อง', () => {
  const e = fresh(); e.api.setupSecurity();
  const s = e.api.verifyToken_(e.login('peerasin', '1234').userData.token);
  assert.strictEqual(s.name, 'นายพีระศิน ไชยศร'); assert.deepStrictEqual(Array.from(s.roles), ['admin']);
});

t('logoutEveryone ทำให้ token ทุกใบใช้ไม่ได้', () => {
  const e = fresh(); e.api.setupSecurity();
  const tok = e.login('teacher', 'pass').userData.token;
  e.api.logoutEveryone();
  assert.strictEqual(e.call('getAllUsers', { token: tok }).code, 'AUTH');
});

t('คำสั่งเดิมทั้ง 39 คำสั่งยังอยู่ในตาราง + คำสั่งใหม่', () => {
  const e = fresh();
  const old = ['login','getAllUsers','updateUser','uploadImage','uploadBackground','getSettings','saveSetting','saveSubjectHeader','getSubjectHeader','getLessonPlans','uploadLessonPlan','getPLCPlanLunch','savePLCPlanLunch','getPLCPlanOpenClass','savePLCPlanOpenClass','getPLCLogbookData','saveLunchLogbook','saveOpenClassLogbook','getResearch','saveResearch','deleteResearch','getMedia','saveMedia','deleteMedia','getIDPlan','saveIDPlan','deleteIDPlan','getTeacherDashboard','getSalaryReview','saveSalaryReview','savePreQA','getPreQAData','getAllPLCTrackingData','getTestBank','uploadTestBankFile','reviewTestBank','saveAnswerKey','getCurriculumData','getSiteVisitData','getProjectData'];
  // deleteSalaryReview ถูกเอาออกโดยตั้งใจ (ห้ามลบข้อมูล ใช้ toggleSalaryReview ซ่อนแทน)
  assert.ok(!e.api.ROUTES.deleteSalaryReview);
  old.concat(['addUser','deleteUser','toggleSalaryReview']).forEach(a => { assert.ok(e.api.ROUTES[a], a); assert.strictEqual(typeof e.api.ROUTES[a].fn, 'function', a); });
  assert.strictEqual(e.call('nope').status, 'error');
});

console.log(`\nผ่านทั้งหมด ${passed} ข้อ`);
