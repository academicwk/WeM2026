// ทดสอบการมองเห็นโครงการแผนปฏิบัติการ (apScope_, saveApVisibility) — node tests/test_ap_visibility.js
const assert = require('assert');
const { load, makeSheet } = require('./gas_harness');
let passed = 0; const t = (name, fn) => { fn(); passed++; console.log('✓ ' + name); };

const proj = (id, group, name, owner, budget) => { const r = new Array(27).fill(''); Object.assign(r, { 0: id, 1: 2569, 2: group, 3: name, 4: owner, 22: budget }); return r; };
function fresh() {
  const H = new Array(27).fill('h');
  const sheets = {
    Users: makeSheet('Users', [
      ['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image', 'Role'],
      [1, 'ครูเอ ทดสอบ', 'ta', 'pass', 'ครู', '', '', '', ''],
      [2, 'ครูบี ทดสอบ', 'tb', 'pass', 'ครู', '', '', '', ''],
      [3, 'รองวิชาการ ทดสอบ', 'va', 'pass', 'รองผู้อำนวยการสถานศึกษา', '', '', '', ''],
      [4, 'รองบุคคล ทดสอบ', 'vp', 'pass', 'รองผู้อำนวยการสถานศึกษา', '', '', '', ''],
      [5, 'ผอ. ทดสอบ', 'boss', 'pass', 'ผู้อำนวยการสถานศึกษา', '', '', '', ''],
      [6, 'งบ ทดสอบ', 'bud', 'pass', 'ครู', '', '', '', 'budget'],
      [7, 'รองใหม่ ทดสอบ', 'vn', 'pass', 'รองผู้อำนวยการสถานศึกษา', '', '', '', '']
    ]),
    Settings: makeSheet('Settings', [['menuId', 'isEnabled/Value']]),
    AP_Years: makeSheet('AP_Years', [['y'], [2569, 'เปิด', '', '', '', '', '', '']]),
    AP_Config: makeSheet('AP_Config', [['y'], [2569, '[]', JSON.stringify({ 'วิชาการ': { name: 'รองวิชาการ ทดสอบ' }, 'บุคคล': { name: 'รองบุคคล ทดสอบ' } }), '', '']]),
    AP_Projects: makeSheet('AP_Projects', [H,
      proj('A6901', 'วิชาการ', 'หลักสูตร', 'ครูเอ ทดสอบ', 1000),
      proj('A6911', 'กลุ่มบริหารงานวิชาการ', 'หลัก', 'ครูบี ทดสอบ', 5000),
      proj('A6911.1', '', 'ย่อย 1', 'ครูเอ ทดสอบ', ''),
      proj('P6901', 'บุคคล', 'พัฒนาครู', 'ครูบี ทดสอบ', 2000),
      proj('G6901', 'บริหารทั่วไป', 'อาคาร', 'รองวิชาการ ทดสอบ', 3000)
    ]),
    AP_Reports: makeSheet('AP_Reports', [['h']]), AP_Evaluations: makeSheet('AP_Evaluations', [['h']])
  };
  const env = load(sheets);
  env.call = (action, data = {}) => JSON.parse(JSON.stringify(env.api.processAction(action, Object.assign({}, data))));
  env.api.setupSecurity();
  env.tok = u => env.call('login', { username: u, password: 'pass' }).userData.token;
  env.ids = u => env.call('getApProjects', { token: env.tok(u), year: 2569 }).data.map(p => p.id).join(',');
  env.sheets = sheets;
  return env;
}

t('ค่าเริ่มต้น: ครูเห็นเฉพาะของตน / รอง ผอ. และ ผอ. เห็นทั้งหมด', () => {
  const e = fresh();
  assert.strictEqual(e.ids('ta'), 'A6901,A6911.1');
  assert.strictEqual(e.ids('va'), 'A6901,A6911,A6911.1,G6901,P6901');
  assert.strictEqual(e.ids('boss'), 'A6901,A6911,A6911.1,G6901,P6901');
  assert.strictEqual(e.call('getApReport', { token: e.tok('ta'), id: 'P6901' }).status, 'error');
});

t('ตั้งค่าได้เฉพาะงานงบประมาณ/admin และเก็บในชีต Settings', () => {
  const e = fresh();
  assert.strictEqual(e.call('saveApVisibility', { token: e.tok('ta'), teacherSeeAll: true }).status, 'error');
  const r = e.call('saveApVisibility', { token: e.tok('bud'), deputyOwnGroup: true });
  assert.strictEqual(r.status, 'success'); assert.deepStrictEqual(r.data, { teacherSeeAll: false, deputyOwnGroup: true });
  assert.ok(e.sheets.Settings.rows.some(x => x[0] === 'ap_deputy_own_group' && x[1] === true));
  e.call('saveApVisibility', { token: e.tok('bud'), deputyOwnGroup: false });
  assert.strictEqual(e.sheets.Settings.rows.filter(x => x[0] === 'ap_deputy_own_group').length, 1);
  assert.strictEqual(e.call('getApYears', { token: e.tok('ta') }).visibility.deputyOwnGroup, false);
});

t('รอง ผอ. เฉพาะกลุ่ม: เห็นกลุ่มตน (รวมกิจกรรมย่อยที่ช่องกลุ่มว่าง) + ของตนเอง', () => {
  const e = fresh();
  e.call('saveApVisibility', { token: e.tok('bud'), deputyOwnGroup: true });
  assert.strictEqual(e.ids('va'), 'A6901,A6911,A6911.1,G6901');
  assert.strictEqual(e.ids('vp'), 'P6901');
  assert.strictEqual(e.ids('vn'), '');                     // ไม่มีชื่อใน AP_Config
  assert.strictEqual(e.ids('boss'), 'A6901,A6911,A6911.1,G6901,P6901');
  assert.strictEqual(e.ids('bud'), 'A6901,A6911,A6911.1,G6901,P6901');
  assert.strictEqual(e.call('getApReport', { token: e.tok('vp'), id: 'A6901' }).status, 'error');
  assert.notStrictEqual(e.call('getApReport', { token: e.tok('va'), id: 'A6901' }).message, 'ไม่มีสิทธิ์ดูโครงการนี้');
  assert.strictEqual(e.call('getApProjects', { token: e.tok('vp'), year: 2569 }).canSeeAll, true);
});

t('ครูเห็นทั้งหมด: ครูและรอง ผอ. เห็นทุกโครงการ แม้ตั้งรอง ผอ. เฉพาะกลุ่ม', () => {
  const e = fresh();
  e.call('saveApVisibility', { token: e.tok('bud'), teacherSeeAll: true, deputyOwnGroup: true });
  assert.strictEqual(e.ids('ta'), 'A6901,A6911,A6911.1,G6901,P6901');
  assert.strictEqual(e.ids('vp'), 'A6901,A6911,A6911.1,G6901,P6901');
  const r = e.call('getApReport', { token: e.tok('ta'), id: 'P6901' });
  assert.notStrictEqual(r.message, 'ไม่มีสิทธิ์ดูโครงการนี้');
});

console.log(`\nผ่านทั้งหมด ${passed} ข้อ`);
