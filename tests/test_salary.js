// ทดสอบผลการพิจารณาเลื่อนเงินเดือน (gas/HR_SalaryReview.gs) — node tests/test_salary.js
const assert = require('assert');
const { load, makeSheet } = require('./gas_harness');
let passed = 0; const t = (name, fn) => { fn(); passed++; console.log('✓ ' + name); };

function fresh(withSheet = true) {
  const users = makeSheet('Users', [
    ['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image'],
    [1, 'นายพีระศิน ไชยศร', 'peerasin', 1234, 'ครู วิทยฐานะครูชำนาญการพิเศษ', 'วิทย์', 'ป.1/1', ''],
    [2, 'นางสันทนี บุญจิ่ม', 'santanee', 'abcd', 'ครู วิทยฐานะครูชำนาญการ', 'ไทย', 'ป.2/1', ''],
    [3, 'ครูทั่วไป ทดสอบ', 'teacher', 'pass', 'ครูผู้ช่วย', 'ไทย', 'ป.3/1', ''],
    [4, 'ผู้ช่วย ทดสอบ', 'assist', 'pass', 'ผู้ช่วยครูผู้ช่วย', '-', '-', ''],
    [5, 'ธุรการ ทดสอบ', 'staff', 'pass', 'ผู้ช่วยเจ้าพนักงานธุรการ', '-', '-', ''],
    [6, 'ผอ. ทดสอบ', 'boss', 'pass', 'ผู้อำนวยการสถานศึกษา', '-', '-', ''],
    [7, 'รอง ทดสอบ', 'vice', 'pass', 'รองผู้อำนวยการสถานศึกษา', '-', '-', '']
  ]);
  const sheets = { Users: users };
  if (withSheet) sheets.SalaryReview = makeSheet('SalaryReview', [
    ['id', 'name', 'term', 'year', 'pdfUrl', 'timestamp'],
    ['s1', 'นายพีระศิน ไชยศร', 'ครึ่งปีแรก', '2569', 'https://x/s1', '2026-06-16T03:05:17.065Z'],
    ['', 'นางสันทนี บุญจิ่ม', 'ครึ่งปีหลัง', '2568', 'https://x/old1', ''],          // แถวเก่าไม่มี id
    ['', 'ครูทั่วไป ทดสอบ', 'ครึ่งปีหลัง', '2568', 'https://x/old2', ''],
    ['s9', 'นางไพทิพย์ หิรัญอร', 'ครึ่งปีหลัง', '2568', 'https://x/s9', '']          // ไม่อยู่ใน Users แล้ว
  ]);
  const env = load(sheets);
  const files = [];
  env.ctx.Utilities.base64Decode = s => Array.from(Buffer.from(s, 'base64'));
  const blob = env.ctx.Utilities.newBlob;
  env.ctx.Utilities.newBlob = (bytes, mime, name) => Object.assign(blob(bytes), { mime, name });
  env.ctx.DriveApp = {
    Access: { ANYONE_WITH_LINK: 'ANYONE' }, Permission: { VIEW: 'VIEW' },
    getFoldersByName: name => ({ hasNext: () => false }),
    createFolder: name => ({ name, setSharing: () => {}, createFile: b => { files.push(b); return { getId: () => 'f' + files.length }; } })
  };
  env.sheets = sheets; env.files = files;
  env.call = (action, data = {}) => JSON.parse(JSON.stringify(env.api.processAction(action, Object.assign({}, data))));
  env.api.setupSecurity();
  env.tok = u => env.call('login', { username: u, password: { peerasin: 1234, santanee: 'abcd' }[u] || 'pass' }).userData.token;
  return env;
}
const PDF = Buffer.from('%PDF-1.4 test').toString('base64');
const rowsOf = e => e.sheets.SalaryReview.rows;

t('ผู้จัดการได้ทุกรายการ + รายชื่อผู้ต้องมี (เกณฑ์เดียวกับ PA3) ไม่มีรหัสผ่าน', () => {
  const e = fresh();
  const r = e.call('getSalaryReview', { token: e.tok('santanee') });
  assert.strictEqual(r.manager, true);
  assert.strictEqual(r.data.length, 4);
  assert.deepStrictEqual(r.staff.map(s => s.name).sort(),
    ['ครูทั่วไป ทดสอบ', 'นางสันทนี บุญจิ่ม', 'นายพีระศิน ไชยศร', 'ผอ. ทดสอบ', 'รอง ทดสอบ'].sort());
  assert.ok(!JSON.stringify(r).includes('abcd'));
});

t('ครูเห็นเฉพาะของตัวเองที่ไม่ซ่อน และเพิ่ม/ซ่อนไม่ได้', () => {
  const e = fresh(); const tt = e.tok('teacher');
  const r = e.call('getSalaryReview', { token: tt });
  assert.strictEqual(r.manager, false); assert.strictEqual(r.staff, undefined);
  assert.deepStrictEqual(r.data.map(x => x.pdfUrl), ['https://x/old2']);
  assert.strictEqual(e.call('saveSalaryReview', { token: tt, name: 'ครูทั่วไป ทดสอบ', term: 'ครึ่งปีแรก', year: '2569', fileBase64: PDF }).code, 'FORBIDDEN');
  assert.strictEqual(e.call('toggleSalaryReview', { token: tt, id: 's1', hidden: true }).code, 'FORBIDDEN');
});

t('ซ่อน/แก้ไขด้วย id ว่างถูกปฏิเสธ — ไม่ไปซ่อนแถวแรกที่ id ว่าง', () => {
  const e = fresh(); const st = e.tok('santanee');
  const before = JSON.stringify(rowsOf(e));
  assert.strictEqual(e.call('toggleSalaryReview', { token: st, id: '', hidden: true }).status, 'error');
  assert.strictEqual(e.call('toggleSalaryReview', { token: st, id: 'nope', hidden: true }).status, 'error');
  assert.strictEqual(JSON.stringify(rowsOf(e)), before);
  // ไม่ส่ง id = เพิ่มใหม่ แต่ซ้ำกับแถวเดิม (ครูทั่วไป ครึ่งปีหลัง 2568) จึงถูกปฏิเสธ
  const dup = e.call('saveSalaryReview', { token: st, name: 'ครูทั่วไป ทดสอบ', term: 'ครึ่งปีหลัง', year: '2568', fileBase64: PDF });
  assert.strictEqual(dup.status, 'error'); assert.ok(dup.message.includes('แล้ว'));
});

t('ซ่อน → ครูไม่เห็น / แสดงกลับได้ / เติมหัวคอลัมน์ status ให้ชีตเดิม', () => {
  const e = fresh(); const st = e.tok('santanee');
  assert.strictEqual(e.call('toggleSalaryReview', { token: st, id: 's1', hidden: true }).status, 'success');
  assert.strictEqual(rowsOf(e)[0][6], 'status'); assert.strictEqual(rowsOf(e)[1][6], 'ซ่อน');
  const mine = e.call('getSalaryReview', { token: e.tok('peerasin') });
  if (!mine.manager) assert.strictEqual(mine.data.length, 0);   // เจ้าของรายการไม่เห็นรายการที่ซ่อน
  e.call('toggleSalaryReview', { token: st, id: 's1', hidden: false });
  assert.strictEqual(rowsOf(e)[1][6], '');
  assert.strictEqual(rowsOf(e).length, 5);   // หัวตาราง + 4 แถวเดิม ไม่ลบแถว
});

t('เพิ่มใหม่: ตรวจครั้งที่/ปี/ชื่อ/ไฟล์ และกันซ้ำ (แม้ซ่อนอยู่)', () => {
  const e = fresh(); const st = e.tok('santanee');
  const base = { token: st, name: 'ผอ. ทดสอบ', term: 'ครึ่งปีแรก', year: '2569', fileBase64: PDF, fileMimeType: 'application/pdf' };
  assert.strictEqual(e.call('saveSalaryReview', Object.assign({}, base, { term: 'ครั้งที่ 1' })).status, 'error');
  assert.strictEqual(e.call('saveSalaryReview', Object.assign({}, base, { year: '69' })).status, 'error');
  assert.strictEqual(e.call('saveSalaryReview', Object.assign({}, base, { name: 'ผู้ช่วย ทดสอบ' })).status, 'error');   // ผู้ช่วยครูผู้ช่วยไม่อยู่ในรายชื่อ
  assert.strictEqual(e.call('saveSalaryReview', Object.assign({}, base, { fileBase64: '' })).status, 'error');      // ต้องมีไฟล์
  assert.strictEqual(e.call('saveSalaryReview', base).status, 'success');
  const row = rowsOf(e)[rowsOf(e).length - 1];
  assert.ok(row[0]); assert.strictEqual(JSON.stringify(row.slice(1, 4)), JSON.stringify(['ผอ. ทดสอบ', 'ครึ่งปีแรก', '2569']));
  assert.strictEqual(e.files[0].name, 'Salary_2569_ครึ่งปีแรก_ผอ. ทดสอบ.pdf');
  e.call('toggleSalaryReview', { token: st, id: row[0], hidden: true });
  assert.strictEqual(e.call('saveSalaryReview', base).status, 'error');   // ซ้ำกับรายการที่ซ่อนอยู่
});

t('แก้ไข: คงไฟล์เดิมถ้าไม่ส่งไฟล์ / ไม่แตะสถานะ / แก้รายการของผู้ที่ไม่อยู่ใน Users ได้ถ้าไม่เปลี่ยนชื่อ', () => {
  const e = fresh(); const st = e.tok('santanee');
  e.call('toggleSalaryReview', { token: st, id: 's1', hidden: true });
  assert.strictEqual(e.call('saveSalaryReview', { token: st, id: 's1', name: 'นายพีระศิน ไชยศร', term: 'ครึ่งปีหลัง', year: '2569' }).status, 'success');
  const r = rowsOf(e)[1];
  assert.strictEqual(JSON.stringify([r[2], r[3], r[4], r[6]]), JSON.stringify(['ครึ่งปีหลัง', '2569', 'https://x/s1', 'ซ่อน']));
  assert.strictEqual(e.call('saveSalaryReview', { token: st, id: 's9', name: 'นางไพทิพย์ หิรัญอร', term: 'ครึ่งปีหลัง', year: '2568' }).status, 'success');
  assert.strictEqual(e.call('saveSalaryReview', { token: st, id: 's9', name: 'คนอื่น', term: 'ครึ่งปีหลัง', year: '2568' }).status, 'error');
  // แก้แล้วชนกับรายการอื่น
  assert.strictEqual(e.call('saveSalaryReview', { token: st, id: 's9', name: 'นางไพทิพย์ หิรัญอร', term: 'ครึ่งปีหลัง', year: '2568' }).status, 'success');
});

t('id ซ้ำหลายแถว → ไม่แก้/ไม่ซ่อน', () => {
  const e = fresh(); const st = e.tok('santanee');
  rowsOf(e)[2][0] = 's1';
  assert.strictEqual(e.call('toggleSalaryReview', { token: st, id: 's1', hidden: true }).status, 'error');
  assert.strictEqual(e.call('saveSalaryReview', { token: st, id: 's1', name: 'นายพีระศิน ไชยศร', term: 'ครึ่งปีแรก', year: '2569' }).status, 'error');
});

console.log(`\ntest_salary: ผ่านทั้งหมด ${passed} ข้อ`);
