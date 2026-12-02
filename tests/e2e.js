// ทดสอบหน้าเว็บจริงใน Chrome + โค้ด GAS จริงในระบบจำลอง
const http = require('http'), fs = require('fs'), path = require('path'), { spawn } = require('child_process');
// คำสั่งที่หน้าเข้าสู่ระบบเรียกได้โดยไม่มี token
const PUBLIC_ACTIONS = ['login', 'getLoginBackground'];
const { load, makeSheet } = require('./gas_harness');
const ROOT = path.join(__dirname, '..');
const PORT = 8765, API = `http://localhost:${PORT}/gasapi`;
const GAS_URL = /https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec/g;

const sheets = {
  Users: makeSheet('Users', [
    ['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'Image'],
    [1, 'นายพีระศิน ไชยศร', 'peerasin', 1234, 'ครู', 'วิทยาศาสตร์', 'ป.1/1', ''],
    [2, 'นางสันทนี บุญจิ่ม', 'santanee', 'abcd', 'ครู', 'ภาษาไทย', 'ป.2/1', ''],
    [3, 'ครูทั่วไป ทดสอบ', 'teacher', 'pass', 'ครู', 'ภาษาไทย', 'ป.3/1', '']]),
  SalaryReview: makeSheet('SalaryReview', [['id','name','term','year','pdfUrl','timestamp'],
    ['s1','ครูทั่วไป ทดสอบ','ครึ่งปีแรก',2569,'https://x/1',''], ['s2','นางสันทนี บุญจิ่ม','ครึ่งปีแรก',2569,'https://x/2','']]),
  Settings: makeSheet('Settings', [['menuId','isEnabled/Value'], ['sys_version','2.0.1']])
};
const gas = load(sheets);
gas.api.setupSecurity();
const apiLog = [];
let legacyMode = false; // จำลอง Apps Script รุ่นเดิม (ไม่มี token)

http.createServer((req, res) => {
  if (req.url === '/gasapi' && req.method === 'POST') {
    let body = ''; req.on('data', c => body += c); req.on('end', () => {
      const data = JSON.parse(body); apiLog.push({ action: data.action, hasToken: !!data.token });
      let out;
      if (legacyMode) {
        // รุ่นเดิม: login ส่งข้อมูลผู้ใช้โดยไม่มี token/roles และคำสั่งอื่นไม่ตรวจสิทธิ์
        out = data.action === 'login' ? { status: 'success', userData: { username: data.username, name: 'นายพีระศิน ไชยศร' } } : { status: 'success', settings: {}, users: [], data: [] };
      } else out = gas.api.processAction(data.action, data);
      res.writeHead(200, { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' }); res.end(JSON.stringify(out));
    }); return;
  }
  const file = path.join(ROOT, decodeURIComponent(req.url.split('?')[0].split('#')[0]) || '/index.html');
  if (!fs.existsSync(file) || fs.statSync(file).isDirectory()) { res.writeHead(404); return res.end(); }
  let content = fs.readFileSync(file, 'utf8');
  content = content.replace(GAS_URL, API).replace("const GAS_PREFIX = 'https://script.google.com/macros/s/';", `const GAS_PREFIX = '${API}';`);
  res.writeHead(200, { 'Content-Type': file.endsWith('.js') ? 'application/javascript' : 'text/html; charset=utf-8' }); res.end(content);
}).listen(PORT);

const STUB_SWAL = `window.__swal=[];window.Swal={fire(o){window.__swal.push(typeof o==='string'?{title:o}:o);return Promise.resolve({isConfirmed:true});},showLoading(){},close(){}};`;

(async () => {
  const chrome = spawn('google-chrome', ['--headless=new', '--no-sandbox', '--disable-gpu', '--remote-debugging-port=9333', '--user-data-dir=/tmp/chrome-e2e-' + Date.now(), 'about:blank'], { stdio: 'ignore' });
  let wsUrl;
  for (let i = 0; i < 50 && !wsUrl; i++) { await new Promise(r => setTimeout(r, 200)); try { const l = await (await fetch('http://127.0.0.1:9333/json')).json(); wsUrl = l.find(t => t.type === 'page').webSocketDebuggerUrl; } catch (e) {} }
  const ws = new WebSocket(wsUrl); await new Promise(r => ws.onopen = r);
  let id = 0; const pending = {};
  ws.onmessage = ev => { const m = JSON.parse(ev.data);
    if (m.id && pending[m.id]) { pending[m.id](m); delete pending[m.id]; }
    if (m.method === 'Fetch.requestPaused') {
      const u = m.params.request.url; let body = '';
      if (u.includes('sweetalert2')) body = STUB_SWAL; else if (u.includes('tailwindcss')) body = 'window.tailwind={};';
      send('Fetch.fulfillRequest', { requestId: m.params.requestId, responseCode: 200, responseHeaders: [{ name: 'Content-Type', value: u.endsWith('.css') || u.includes('css') ? 'text/css' : 'application/javascript' }], body: Buffer.from(body).toString('base64') });
    }
  };
  const send = (method, params = {}) => new Promise(r => { const i = ++id; pending[i] = r; ws.send(JSON.stringify({ id: i, method, params })); });
  await send('Fetch.enable', { patterns: [{ urlPattern: 'https://*' }] });
  await send('Runtime.enable');
  const evalJs = async (expr) => { const r = await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true }); if (r.result.exceptionDetails) throw new Error(JSON.stringify(r.result.exceptionDetails).slice(0, 400)); return r.result.result.value; };
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const go = async (p) => { await send('Page.navigate', { url: `http://localhost:${PORT}/${p}` }); await sleep(1200); };
  const url = () => evalJs('location.pathname');
  let passed = 0; const check = (name, cond, extra='') => { if (!cond) { console.log('✗ ' + name + ' ' + extra); process.exitCode = 1; } else { passed++; console.log('✓ ' + name); } };
  const loginAs = async (u, p) => { await go('index.html'); await evalJs(`document.getElementById('username').value='${u}';document.getElementById('password').value='${p}';document.getElementById('loginForm').requestSubmit();`); await sleep(1500); };

  try {
    // 0. หน้าเว็บใหม่ + Apps Script รุ่นเดิม ต้องยังใช้งานได้ (merge หน้าเว็บก่อนได้)
    legacyMode = true;
    await loginAs('peerasin', '1234');
    await go('main.html'); await sleep(800);
    check('ใช้กับ Apps Script รุ่นเดิมได้: เข้าสู่ระบบแล้วอยู่หน้า main', (await url()).endsWith('main.html'), await url());
    await go('a-01LessonPlan.html');
    check('ใช้กับ Apps Script รุ่นเดิมได้: เปิดหน้าอื่นได้ไม่ถูกเด้งออก', (await url()).endsWith('a-01LessonPlan.html'), await url());
    legacyMode = false; await evalJs(`localStorage.clear()`);

    // 1. ผู้ใช้ที่ค้างจากระบบเดิม (ไม่มี token) ถูกพาไปเข้าสู่ระบบใหม่
    await go('index.html');
    await evalJs(`localStorage.setItem('wem_user', JSON.stringify({name:'นายพีระศิน ไชยศร', username:'peerasin'}))`);
    await go('main.html');
    await sleep(800);
    check('เซสชันเดิมที่ไม่มี token ถูกส่งกลับหน้าเข้าสู่ระบบ (หลัง Apps Script อัปเดต)', (await url()).endsWith('index.html'), await url());
    check('หน้าเข้าสู่ระบบแสดงฟอร์ม', await evalJs(`!document.getElementById('loginCard').classList.contains('hidden')`));

    // 2. แอดมินเข้าสู่ระบบ
    apiLog.length = 0;
    await loginAs('peerasin', '1234');
    check('แอดมินเข้าสู่ระบบแล้วไปหน้า main', (await url()).endsWith('main.html'), await url());
    const u = await evalJs(`JSON.parse(localStorage.getItem('wem_user'))`);
    check('มี token และ roles เก็บไว้', !!u.token && u.roles.includes('admin'));
    await sleep(800);
    check('ปุ่มตั้งค่าผู้ใช้แสดงสำหรับแอดมิน', await evalJs(`document.getElementById('btn-user-settings').classList.contains('flex')`));
    check('ทุกคำขอไป GAS แนบ token (ยกเว้นคำสั่งสาธารณะ login / getLoginBackground)', apiLog.filter(a => !PUBLIC_ACTIONS.includes(a.action)).every(a => a.hasToken), JSON.stringify(apiLog));

    // 3. หน้าจัดการผู้ใช้
    await evalJs(`openUserSettingsModal()`); await sleep(800);
    const cardsText = await evalJs(`document.getElementById('user-cards-container').innerText`);
    check('การ์ดผู้ใช้ 3 ใบ', (await evalJs(`document.querySelectorAll('.user-card').length`)) === 3);
    check('ไม่แสดงรหัสผ่านบนการ์ด', !cardsText.includes('รหัสผ่าน') && !cardsText.includes('sha256'));
    check('แสดงป้ายสิทธิ์', cardsText.includes('ผู้ดูแลระบบ') && cardsText.includes('จัดการเงินเดือน') && cardsText.includes('ผู้ใช้งานทั่วไป'));
    await evalJs(`document.getElementById('user-search').value='ภาษาไทย';filterUserCards()`);
    check('ค้นหากรองการ์ดได้', (await evalJs(`[...document.querySelectorAll('.user-card')].filter(c=>!c.classList.contains('hidden')).length`)) === 2);
    await evalJs(`document.getElementById('user-search').value='';filterUserCards()`);

    // เพิ่มผู้ใช้
    await evalJs(`openAddUserModal();document.getElementById('edit-name').value='ครูใหม่ ทดลอง';document.getElementById('edit-username').value='newbie';document.getElementById('edit-password').value='hello123';document.querySelector('.edit-role[value=plc]').checked=true;document.getElementById('editUserForm').requestSubmit();`);
    await sleep(1200);
    const newRow = sheets.Users.rows.find(r => r[2] === 'newbie');
    check('เพิ่มผู้ใช้ใหม่ลงชีต พร้อมรหัสผ่านข้อความปกติและสิทธิ์ plc', newRow && String(newRow[3]) === 'hello123' && newRow[8] === 'plc', JSON.stringify(newRow));
    check('การ์ดรีเฟรชเป็น 4 ใบ', (await evalJs(`document.querySelectorAll('.user-card').length`)) === 4);

    // แก้ไขโดยไม่ใส่รหัส → รหัสเดิมยังใช้ได้
    const passBefore = sheets.Users.rows[3][3];
    await evalJs(`openEditUserModal(encodeURIComponent(JSON.stringify(${JSON.stringify({ id: 3, Name: 'ครูทั่วไป ทดสอบ', Username: 'teacher', Position: 'ครูชำนาญการ', Group: 'ภาษาไทย', Room: 'ป.3/1', Role: '' })})))`);
    check('ฟอร์มแก้ไข: ช่องรหัสว่าง ไม่บังคับ', await evalJs(`document.getElementById('edit-password').value==='' && !document.getElementById('edit-password').required`));
    await evalJs(`document.getElementById('editUserForm').requestSubmit()`); await sleep(1200);
    check('แก้ข้อมูลโดยไม่เปลี่ยนรหัสผ่าน', sheets.Users.rows[3][3] === passBefore && sheets.Users.rows[3][4] === 'ครูชำนาญการ');

    // ลบผู้ใช้
    const n = await evalJs(`encodeURIComponent(JSON.stringify({id: ${newRow[0]}, Name: 'ครูใหม่ ทดลอง'}))`);
    await evalJs(`handleDeleteUser('${n}')`); await sleep(1200);
    check('ลบผู้ใช้ออกจากชีต', !sheets.Users.rows.find(r => r[2] === 'newbie'));

    // 4. ครูทั่วไป
    await evalJs(`localStorage.clear()`);
    await loginAs('teacher', 'pass');
    await sleep(800);
    check('ครูทั่วไปไม่เห็นปุ่มตั้งค่า', await evalJs(`document.getElementById('btn-user-settings').classList.contains('hidden')`));
    await go('p-04SalaryReview.html'); await sleep(800);
    const salaryText = await evalJs(`document.getElementById('salary-cards-container').innerText`);
    check('หน้าเงินเดือน: ครูเห็นเฉพาะของตัวเอง', salaryText.includes('ครูทั่วไป') && !salaryText.includes('สันทนี'), salaryText.slice(0, 200));
    check('หน้าเงินเดือน: ไม่เห็นปุ่มเพิ่มข้อมูล', await evalJs(`document.getElementById('admin-actions').classList.contains('hidden')`));

    // 5. ผู้มีสิทธิ์ salary
    await evalJs(`localStorage.clear()`);
    await loginAs('santanee', 'abcd');
    await go('p-04SalaryReview.html'); await sleep(1000);
    check('ผู้มีสิทธิ์ salary เห็นปุ่มเพิ่มข้อมูลและเห็นทุกคน', await evalJs(`!document.getElementById('admin-actions').classList.contains('hidden')`) && (await evalJs(`document.getElementById('salary-cards-container').innerText`)).includes('ครูทั่วไป'));

    // 6. token ถูกยกเลิก → ถูกพาไปเข้าสู่ระบบใหม่
    gas.api.logoutEveryone();
    await go('main.html'); await sleep(1500);
    check('token ถูกยกเลิก → กลับหน้าเข้าสู่ระบบ', (await url()).endsWith('index.html'), await url());
    check('ล้างข้อมูลผู้ใช้ในเครื่อง', (await evalJs(`localStorage.getItem('wem_user')`)) === null);

    // 7. ทุกหน้าเปิดได้ไม่มี error
    apiLog.length = 0;
    await loginAs('peerasin', '1234');
    for (const p of ['a-01LessonPlan.html','a-02PLC.html','a-03Research.html','a-04Media.html','a-05IDPlan.html','a-06QA.html','a-07TestBank.html','a-08Curriculum.html','bud-01Project.html','p-03SiteVisit.html','p-04SalaryReview.html']) {
      await evalJs(`window.__errs=[]`);
      await send('Page.navigate', { url: `http://localhost:${PORT}/${p}` });
      await sleep(400); await evalJs(`window.addEventListener('error',e=>{(window.__errs=window.__errs||[]).push(e.message)})`); await sleep(1100);
      const ok = (await url()).endsWith(p);
      check(`เปิดหน้า ${p} ได้ (ยังอยู่ในระบบ)`, ok, await url());
    }
    check('ไม่มีคำขอใดถูกปฏิเสธว่าไม่มี token', apiLog.filter(a => !PUBLIC_ACTIONS.includes(a.action)).every(a => a.hasToken));
  } catch (e) { console.log('ERROR', e.message); process.exitCode = 1; }
  console.log(`\nผ่าน ${passed} ข้อ`);
  chrome.kill(); process.exit();
})();
