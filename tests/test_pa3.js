// ทดสอบระบบ PA3 (gas/HR_PA3.gs) — node tests/test_pa3.js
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
  if (withSheet) sheets.PA3 = makeSheet('PA3', [['ID', 'ชื่อ-สกุล', 'ตำแหน่ง', 'ปีงบประมาณ', 'ไฟล์ PDF', 'สถานะ', 'ผู้บันทึก', 'วันที่บันทึก']]);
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

t('รายชื่อผู้ต้องมี PA3: ครูทุกตำแหน่ง + ผอ. + รอง ผอ. ไม่รวมผู้ช่วยครูผู้ช่วยและธุรการ', () => {
  const e = fresh();
  const r = e.call('getPA3', { token: e.tok('santanee') });
  assert.strictEqual(r.manager, true);
  assert.deepStrictEqual(r.staff.map(s => s.name).sort(),
    ['ครูทั่วไป ทดสอบ', 'นางสันทนี บุญจิ่ม', 'นายพีระศิน ไชยศร', 'ผอ. ทดสอบ', 'รอง ทดสอบ'].sort());
  assert.ok(!JSON.stringify(r).includes('abcd'), 'ห้ามส่งรหัสผ่านออกไป');
});

t('ครูทั่วไปเพิ่ม/ซ่อนไม่ได้ และไม่ได้รายชื่อทั้งหมด', () => {
  const e = fresh(); const tt = e.tok('teacher');
  assert.strictEqual(e.call('savePA3', { token: tt, name: 'ครูทั่วไป ทดสอบ', year: '2569', fileBase64: PDF }).code, 'FORBIDDEN');
  assert.strictEqual(e.call('togglePA3', { token: tt, id: 'x', hidden: true }).code, 'FORBIDDEN');
  const r = e.call('getPA3', { token: tt });
  assert.strictEqual(r.manager, false); assert.strictEqual(r.staff, undefined);
});

t('ผู้จัดการเพิ่ม PA3 → ครูเห็นเฉพาะของตัวเอง', () => {
  const e = fresh(); const st = e.tok('santanee');
  assert.strictEqual(e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '2569', fileBase64: PDF, fileMimeType: 'application/pdf' }).status, 'success');
  assert.strictEqual(e.call('savePA3', { token: st, name: 'นายพีระศิน ไชยศร', year: '2569', fileBase64: PDF, fileMimeType: 'application/pdf' }).status, 'success');
  assert.strictEqual(e.files[0].name, 'PA3_2569_ครูทั่วไป ทดสอบ.pdf');
  const row = e.sheets.PA3.rows[1];
  assert.strictEqual(row[2], 'ครูผู้ช่วย'); assert.strictEqual(row[3], '2569'); assert.strictEqual(row[6], 'นางสันทนี บุญจิ่ม');
  const mine = e.call('getPA3', { token: e.tok('teacher') }).data;
  assert.deepStrictEqual(mine.map(x => x.name), ['ครูทั่วไป ทดสอบ']);
  assert.strictEqual(mine[0].pdfUrl.includes('f1'), true);
});

t('ตรวจข้อมูล: ปีผิด, ชื่อไม่อยู่ในรายชื่อ (ผู้ช่วยครูผู้ช่วย), ไม่มีไฟล์, ไม่ใช่ PDF, ซ้ำปีเดียวกัน', () => {
  const e = fresh(); const st = e.tok('santanee');
  assert.strictEqual(e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '69', fileBase64: PDF }).status, 'error');
  assert.strictEqual(e.call('savePA3', { token: st, name: 'ผู้ช่วย ทดสอบ', year: '2569', fileBase64: PDF }).status, 'error');
  assert.strictEqual(e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '2569' }).status, 'error');
  assert.strictEqual(e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '2569', fileBase64: PDF, fileMimeType: 'image/png' }).status, 'error');
  assert.strictEqual(e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '2569', fileBase64: PDF }).status, 'success');
  const dup = e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '2569', fileBase64: PDF });
  assert.strictEqual(dup.status, 'error'); assert.ok(dup.message.includes('แล้ว'));
  assert.strictEqual(e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '2570', fileBase64: PDF }).status, 'success');
  assert.strictEqual(e.sheets.PA3.rows.length, 3);
});

t('แก้ไข: ไม่ส่งไฟล์ = คงไฟล์เดิม, ไม่แตะสถานะซ่อน, ย้ายปีไปชนรายการอื่นไม่ได้', () => {
  const e = fresh(); const st = e.tok('santanee');
  e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '2569', fileBase64: PDF });
  e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '2568', fileBase64: PDF });
  const id = e.sheets.PA3.rows[1][0], url = e.sheets.PA3.rows[1][4];
  e.call('togglePA3', { token: st, id, hidden: true });
  assert.strictEqual(e.call('savePA3', { token: st, id, name: 'ครูทั่วไป ทดสอบ', year: '2568' }).status, 'error');
  assert.strictEqual(e.call('savePA3', { token: e.tok('peerasin'), id, name: 'นายพีระศิน ไชยศร', year: '2569' }).status, 'success');
  const row = e.sheets.PA3.rows[1];
  assert.strictEqual(row[1], 'นายพีระศิน ไชยศร'); assert.strictEqual(row[4], url); assert.strictEqual(row[5], 'ซ่อน');
  assert.strictEqual(row[6], 'นายพีระศิน ไชยศร');
});

t('ซ่อนแทนลบ: แถวยังอยู่ ครูไม่เห็น ผู้จัดการยังเห็น และแสดงกลับได้ / ไม่มีคำสั่งลบ', () => {
  const e = fresh(); const st = e.tok('santanee'); const tt = e.tok('teacher');
  e.call('savePA3', { token: st, name: 'ครูทั่วไป ทดสอบ', year: '2569', fileBase64: PDF });
  const id = e.sheets.PA3.rows[1][0];
  assert.strictEqual(e.call('togglePA3', { token: st, id, hidden: true }).status, 'success');
  assert.strictEqual(e.sheets.PA3.rows.length, 2);
  assert.deepStrictEqual(e.call('getPA3', { token: tt }).data, []);
  assert.strictEqual(e.call('getPA3', { token: st }).data[0].status, 'ซ่อน');
  assert.strictEqual(e.call('togglePA3', { token: st, id, hidden: false }).status, 'success');
  assert.strictEqual(e.call('getPA3', { token: tt }).data.length, 1);
  assert.ok(!e.api.ROUTES.deletePA3);
});

t('ยังไม่มีชีต PA3: อ่านได้ (ว่าง), ซ่อนแจ้งไม่พบ', () => {
  const e = fresh(false); const st = e.tok('santanee');
  assert.deepStrictEqual(e.call('getPA3', { token: st }).data, []);
  assert.strictEqual(e.call('togglePA3', { token: st, id: 'x', hidden: true }).status, 'error');
});

t('ID ซ้ำในชีต: แก้ไข/ซ่อน ถูกปฏิเสธ ไม่เขียนทับแถวใด', () => {
  const e = fresh(); const st = e.tok('santanee');
  e.sheets.PA3.rows.push(['1', 'ครูทั่วไป ทดสอบ', '', '2566', '', '', 'x', ''], ['1', 'นายพีระศิน ไชยศร', '', '2566', 'u', '', 'x', '']);
  const before = JSON.stringify(e.sheets.PA3.rows);
  const r1 = e.call('togglePA3', { token: st, id: '1', hidden: true });
  const r2 = e.call('savePA3', { token: st, id: '1', name: 'ครูทั่วไป ทดสอบ', year: '2566', fileBase64: PDF });
  assert.strictEqual(r1.status, 'error'); assert.ok(r1.message.includes('ซ้ำ'));
  assert.strictEqual(r2.status, 'error'); assert.ok(r2.message.includes('ซ้ำ'));
  assert.strictEqual(JSON.stringify(e.sheets.PA3.rows), before);
});

t('รายการเดิมของผู้ที่ไม่อยู่ใน Users แล้ว: แนบไฟล์/แก้ได้ถ้าไม่เปลี่ยนชื่อ, รายการใหม่ยังเพิ่มไม่ได้', () => {
  const e = fresh(); const st = e.tok('santanee');
  e.sheets.PA3.rows.push(['old1', 'นายย้าย ไปแล้ว', '', '2566', '', '', 'x', '']);
  assert.strictEqual(e.call('savePA3', { token: st, id: 'old1', name: 'นายย้าย ไปแล้ว', year: '2566' }).status, 'error'); // ยังไม่มีไฟล์
  assert.strictEqual(e.call('savePA3', { token: st, id: 'old1', name: 'นายย้าย ไปแล้ว', year: '2566', fileBase64: PDF }).status, 'success');
  assert.ok(String(e.sheets.PA3.rows[1][4]).includes('f1'));
  assert.strictEqual(e.call('savePA3', { token: st, name: 'นายย้าย ไปแล้ว', year: '2567', fileBase64: PDF }).status, 'error');
});

console.log(`\ntest_pa3: ผ่านทั้งหมด ${passed} ข้อ`);
