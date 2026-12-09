// ==========================================
// ทดสอบเทียบหน้าเว็บ "ก่อน" และ "หลัง" แก้โค้ด (golden master ฝั่งหน้าเว็บ)
// วิธีใช้: node tests/frontend_golden.js [git ref ของโค้ดเดิม = main]
//   SKIP_BODY=1 = ไม่เทียบหน้าตา (ใช้ตอนตั้งใจเปลี่ยนหน้าตา) แต่ยังเทียบปุ่ม/ลิงก์, API และการแจ้งเตือน
// เปิดทุกหน้าใน Chrome ทั้งโค้ดเดิมและโค้ดใหม่ กับ Apps Script จำลองชุดเดียวกัน แล้วเทียบ:
//   - หน้าตา (DOM ทั้งหมดใน <body> หลังโหลดเสร็จ)
//   - ปุ่มและลิงก์ทั้งหมดในหน้า (คำสั่ง onclick และลิงก์เปิดไฟล์)
//   - การตั้งค่าธีม Tailwind และชื่อหน้า
//   - คำขอที่ส่งไป Apps Script (ลำดับ + ข้อมูล)
//   - ข้อความแจ้งเตือน (SweetAlert) ที่แสดง
//   (ตัวแสดงกำลังโหลดทุกแบบนับเป็นแบบเดียวกัน เทียบเฉพาะข้อความ เพื่อให้เปลี่ยนรูปแบบกำลังโหลดได้)
//   - การทำงานที่กดได้ (scenarios) เช่น บันทึก ลบ เปิด/ปิด sidebar
// ต้องมี Google Chrome และ Node 22 ขึ้นไป
// ==========================================
const http = require('http'), fs = require('fs'), path = require('path'), os = require('os');
const { spawn, execSync } = require('child_process');
const { createSim } = require('./gas_sim');

const REPO = path.join(__dirname, '..');
const OLD_REF = process.argv[2] || 'main';
const GAS_URL = /https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec/g;

// ---------- โค้ดเดิมจาก git ----------
const oldRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'wem-old-'));
execSync(`git archive ${OLD_REF} | tar -x -C ${oldRoot}`, { cwd: REPO });

// ---------- ข้อมูลจำลอง ----------
const ADMIN = 'นายพีระศิน ไชยศร', ME = 'ครูทดสอบ ใจดี';
const PDF = 'JVBERi0xLjQK';
const sheets = () => ({
  Users: [['id', 'Name', 'Username', 'Password', 'Position', 'Group', 'Room', 'LINE_UID', 'Image', 'Role'],
    [1, ADMIN, 'peerasin', 'x', 'ครูชำนาญการพิเศษ', 'วิทยาศาสตร์', 'ป.6/1', '', '', 'admin'],
    [2, ME, 'teacher', 'y', 'ครู', 'ภาษาไทย', 'ป.3/1', '', '', ''],
    [3, 'ครูอนุบาล ทดสอบ', 'kinder', 'z', 'ครู', 'ปฐมวัย', 'อ.2/1', '', '', '']],
  Settings: [['MenuID', 'Status'], ['menu-acad-1', 'TRUE'], ['menu-hr-2', false], ['sys_version', '4.0.2'], ['sys_testbank_status', 'TRUE'], ['sys_answerkey_status', 'TRUE'], ['head_grade_ป.3', ME], ['head_dept_ภาษาไทย', ME]],
  Research: [['id', 'name', 'semester', 'year', 'title', 'pdfUrl', 'timestamp'], ['r1', ME, 1, 2569, 'วิจัยการอ่าน', 'https://x/r1', '2026-06-01T00:00:00Z'], ['r2', ADMIN, 2, 2569, 'วิจัยวิทย์', 'https://x/r2', '2026-07-01T00:00:00Z']],
  Media: [['id', 'name', 'semester', 'year', 'subject', 'grade', 'mediaName', 'mediaType', 'unit', 'lesson', 'obj1', 'obj2', 'obj3', 'plcCycle', 'problem', 'budget', 'materials', 'benefits', 'development', 'mediaImgUrl', 'usageImgUrl', 'pdfUrl', 'timestamp'],
    ['m1', ME, 1, 2569, 'ภาษาไทย', 'ป.3', 'บัตรคำ', 'สื่อสิ่งพิมพ์', 1, 'สระ', 'ก', 'ข', 'ค', 1, 'ปัญหา', 100, 'กระดาษ', 'ดี', 'ต่อยอด', '', '', 'https://x/m1', '2026-06-01T00:00:00Z']],
  IDPlan: [['id', 'name', 'year', 'position', 'group', 'expLevel'], ['i1', ME, 2569, 'ครู', 'ภาษาไทย', 'ระดับ 1']],
  SalaryReview: [['id', 'name', 'term', 'year', 'pdfUrl', 'timestamp'], ['s1', ME, 'ครึ่งปีแรก', 2569, 'https://x/s1', ''], ['s2', ADMIN, 'ครึ่งปีหลัง', 2568, 'https://x/s2', '']],
  SubjectData: [['ชื่อ-สกุล', 'รายวิชา', 'ระดับชั้น'], [ME, 'ภาษาไทย', 'ป.3']],
  LessonPlans: [['รหัสอ้างอิง', 'ชื่อ-สกุล', 'รายวิชา', 'ระดับชั้น', 'หน่วยที่', 'สัปดาห์ที่', 'ลิงก์แผนการสอน', 'ลิงก์บันทึกหลังสอน', 'ชื่อหน่วยการเรียนรู้', 'ชื่อเรื่อง', 'วันเวลาที่บันทึก'],
    [`${ME}_1_1`, ME, 'ภาษาไทย', 'ป.3', 1, 1, 'https://x/p', 'https://x/l', 'หน่วยแรก', 'เรื่องแรก', '']],
  TestBank: [['รหัสอ้างอิง', 'ครูประจำวิชา', 'รหัสวิชา', 'รายวิชา', 'ชั้น', 'ประเภทการจัดสอบ', 'รูปแบบข้อสอบ', 'จำนวนข้อ', 'ไฟล์ข้อสอบ', 'จำนวนหน้า', 'สถานะการกลั่นกรอง', 'ความคิดเห็นกรรมการ', 'อัพเดตล่าสุด', 'เฉลยคำตอบ'],
    ['TB1', ME, 'ท13101', 'ภาษาไทย', 'ป.3', 'กลางภาค', 'ปรนัย', 10, 'https://x/t', 2, 'ผ่าน', 'ดี', '2026-08-01', '{"1":"ก"}'],
    ['TB2', ADMIN, 'ว16101', 'วิทยาศาสตร์', 'ป.6', 'ปลายภาค', 'ปรนัย', 20, '', '', '', '', '', '']],
  Curriculum: [['ที่', 'พุทธศักราช', 'ชื่อหลักสูตร', 'ระดับการศึกษา', 'ไฟล์หลักสูตร'], [1, 2569, 'หลักสูตรสถานศึกษา', 'ประถมศึกษา', 'https://x/c']],
  SiteVisit: [['ห้อง', 'เลขที่', 'รหัสนักเรียน', 'คำนำหน้า', 'ชื่อ', 'นามสกุล', 'รูปแบบการเยี่ยมบ้าน', 'ชื่อ-สกุล ครูผู้เยี่ยม', 'ลิงก์ไฟล์ PDF'],
    ['ป.3/1', 1, '1001', 'ด.ช.', 'สมชาย', 'ดีใจ', 'ลงพื้นที่', ME, 'https://x/v'], ['ป.3/1', 2, '1002', 'ด.ญ.', 'สมหญิง', 'รักเรียน', '', ME, '']],
  Project: [['id', 'กลุ่มบริหารงาน', 'โครงการ/กิจกรรม', 'ผู้รับผิดชอบโครงการ', 'ไฟล์รายงาน', 'ผลการประเมิน'], [1, 'วิชาการ', 'โครงการรักการอ่าน', ME, 'https://x/pr', '']],
  'Pre-QA': [['Timestamp', 'Username', 'Name', 'Level', 'Standard_1', 'Standard_2', 'Standard_3'], ['x', 'teacher', ME, 'ประถม', '1.1 ก', '', '']]
});
const templates = ['1UzNu4lWdUw4r7-pZQp81FXmMMbhMDmCqdhMY2di9KCk', '1V5z1TS5XfvfFDhkV539KZTmatLywRxakw5K3HNUSg4E', '1XIEy8rJIlDO0HOof9NS8Dhc8V2DMeagUVwurFiT85ro', '1Cd6wt9LGqIRgEDD48ATKeC-FaY-ZrEGAZbiggs0fZWA'].map(id => ({ id, text: 'T {{name}} <<DATE>>' }));

// ---------- เซิร์ฟเวอร์: ส่งไฟล์หน้าเว็บ + Apps Script จำลอง ----------
function startServer(root, port) {
  const state = { sim: null, log: [] };
  state.reset = () => { state.sim = createSim(path.join(REPO, 'gas'), sheets(), { templates }); state.sim.api.setupSecurity(); state.log = []; };
  state.reset();
  const api = `http://localhost:${port}/gasapi`;
  const server = http.createServer((req, res) => {
    if (req.url === '/gasapi' && req.method === 'POST') {
      let body = ''; req.on('data', c => body += c); req.on('end', () => {
        const data = JSON.parse(body);
        const logged = Object.assign({}, data); delete logged.token;
        state.log.push(logged);
        const out = state.sim.post(data);
        res.writeHead(200, { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' }); res.end(JSON.stringify(out));
      }); return;
    }
    const file = path.join(root, decodeURIComponent(req.url.split('?')[0]));
    if (!fs.existsSync(file) || fs.statSync(file).isDirectory()) { res.writeHead(404); return res.end(); }
    let content = fs.readFileSync(file, 'utf8').replace(GAS_URL, api).replace("const GAS_PREFIX = 'https://script.google.com/macros/s/';", `const GAS_PREFIX = '${api}';`);
    res.writeHead(200, { 'Content-Type': file.endsWith('.js') ? 'application/javascript' : 'text/html; charset=utf-8' }); res.end(content);
  }).listen(port);
  return { state, server, port };
}

// ไลบรารีจาก CDN (เครื่องทดสอบไม่มีอินเทอร์เน็ต) แทนด้วยตัวจำลองที่บันทึกการเรียกใช้
const STUBS = {
  sweetalert2: `window.__swal=[];window.Swal={fire(a,b,c){let o=typeof a==='object'?a:{title:a,text:b,icon:c};const dm=typeof o.html==='string'&&o.html.match(/wem-dots[\\s\\S]*?<\\/span><\\/span><\\/div>(?:<div[^>]*>([\\s\\S]*)<\\/div>)?$/);if(dm||(o.didOpen&&String(o.didOpen).includes('showLoading'))){o={loading:o.title,detail:dm?(dm[1]||''):(o.html||o.text||'')};}const s=JSON.parse(JSON.stringify(o,(k,v)=>typeof v==="function"?"[fn]":v));window.__swal.push(Object.keys(s).sort().reduce((a,k)=>(a[k]=s[k],a),{}));if(o.didOpen)try{o.didOpen()}catch(e){};return Promise.resolve({isConfirmed:true,value:true});},showLoading(){},close(){window.__swal.push('close')},isVisible(){return false},getPopup(){return document.body}};`,
  tailwindcss: 'window.tailwind={};',
  'chart.js': 'window.Chart=function(){this.destroy=function(){}};Chart.register=function(){};',
  'chartjs-plugin-datalabels': 'window.ChartDataLabels={};',
  'pdf-lib': 'window.PDFLib={PDFDocument:{load:async()=>({getPageCount:()=>3})}};'
};

// ---------- การทำงานที่ทดสอบในแต่ละหน้า (เรียกฟังก์ชันของหน้าโดยตรง) ----------
const call = (fn, args = '') => `typeof ${fn}==='function' && ${fn}(${args})`;
const SCENARIOS = {
  'main.html': [
    `toggleSidebar()`, `toggleSidebar()`, call('closeSidebarMobile'),
    call('openUserSettingsModal'), call('openSettingsModal'), call('openTeacherDashboardModal'),
    call('saveSystemVersion'), call('saveRoleSetting', "'head_grade_ป.1','ครูทดสอบ ใจดี'"), call('toggleMenuState', "'menu-hr-3', false"),
    call('openAddUserModal'), `document.getElementById('edit-name') && (document.getElementById('edit-name').value='ครูใหม่', document.getElementById('edit-username').value='nn', document.getElementById('edit-password').value='pw')`,
    call('handleSaveUserEdit', '{preventDefault(){}}'),
    call('handleDeleteUser', "encodeURIComponent(JSON.stringify({id:3,Name:'ครูอนุบาล ทดสอบ'}))"),
    call('uploadImageToGas', "2,'data:image/jpeg;base64,abc','a.jpg'"),
    call('handleLogout')
  ],
  'a-01LessonPlan.html': [call('saveHeaderData'), call('submitPlanData'), call('fetchLessonPlans'), call('toggleSidebar'), call('handleLogout')],
  'a-02PLC.html': [call('submitLunchPLC'), call('submitOpenClassPLC'), call('submitLunchLogbook'), call('submitOpenClassLogbook'), call('fetchTrackingData'), call('handleLogout')],
  'a-03Research.html': [call('openModal'), call('submitResearchData'), call('deleteResearchData', "'r1'"), call('deleteResearchData', "'nope'"), call('handleLogout')],
  'a-04Media.html': [call('submitMediaData'), call('deleteMediaData', "'m1'"), call('handleLogout')],
  'a-05IDPlan.html': [call('submitIDPlanData'), call('deleteIDPlanData', "'i1'"), call('handleLogout')],
  'a-06QA.html': [call('submitPreQA'), call('handleLogout')],
  'a-07TestBank.html': [call('fetchTestBankData'), call('toggleTestBankSystem', "'sys_testbank_status', false"), call('submitReview', "'TB2','ผ่าน'"), call('submitAnswerKey'), call('handleLogout')],
  'a-08Curriculum.html': [call('toggleSidebar'), call('handleLogout')],
  'bud-01Project.html': [call('toggleSidebar'), call('handleLogout')],
  'p-03SiteVisit.html': [call('toggleSidebar'), call('handleLogout')],
  'p-04SalaryReview.html': [call('renderCards'), call('submitSalaryData'), call('toggleSalaryData', "'s2', true"), call('handleLogout')],
  'index.html': [
    `localStorage.clear(); document.getElementById('username').value='teacher'; document.getElementById('password').value='wrong'; handleLogin({preventDefault(){}})`,
    `document.getElementById('password').value='y'; handleLogin({preventDefault(){}})`
  ]
};

async function main() {
  const oldS = startServer(oldRoot, 8811), newS = startServer(REPO, 8812);
  const chrome = spawn('google-chrome', ['--headless=new', '--no-sandbox', '--disable-gpu', '--remote-debugging-port=9444', '--user-data-dir=' + fs.mkdtempSync(path.join(os.tmpdir(), 'chr-')), 'about:blank'], { stdio: 'ignore' });
  let wsUrl;
  for (let i = 0; i < 50 && !wsUrl; i++) { await new Promise(r => setTimeout(r, 200)); try { wsUrl = (await (await fetch('http://127.0.0.1:9444/json')).json()).find(t => t.type === 'page').webSocketDebuggerUrl; } catch (e) {} }
  const ws = new WebSocket(wsUrl); await new Promise(r => ws.onopen = r);
  let id = 0; const pending = {};
  const send = (method, params = {}) => new Promise(r => { const i = ++id; pending[i] = r; ws.send(JSON.stringify({ id: i, method, params })); });
  const pageErrors = [];
  ws.onmessage = ev => {
    const m = JSON.parse(ev.data);
    if (m.id && pending[m.id]) { pending[m.id](m); delete pending[m.id]; }
    if (m.method === 'Runtime.exceptionThrown') pageErrors.push(m.params.exceptionDetails.exception ? m.params.exceptionDetails.exception.description.split('\n')[0] : m.params.exceptionDetails.text);
    if (m.method === 'Fetch.requestPaused') {
      const u = m.params.request.url;
      const key = Object.keys(STUBS).find(k => u.includes(k));
      send('Fetch.fulfillRequest', { requestId: m.params.requestId, responseCode: 200, responseHeaders: [{ name: 'Content-Type', value: key ? 'application/javascript' : 'text/css' }], body: Buffer.from(key ? STUBS[key] : '').toString('base64') });
    }
  };
  await send('Fetch.enable', { patterns: [{ urlPattern: 'https://*' }] });
  await send('Runtime.enable');
  const evalJs = async (expr) => { const r = await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true }); return r.result.exceptionDetails ? { __error: String((r.result.exceptionDetails.exception || {}).description || r.result.exceptionDetails.text).split('\n')[0] } : r.result.result.value; };
  const sleep = ms => new Promise(r => setTimeout(r, ms));

  // บันทึกสถานะหน้า: DOM (ตัดนาฬิกาออก), ธีม, ชื่อหน้า, การแจ้งเตือน
  const SNAP = `(() => { const c = document.body.cloneNode(true); c.querySelectorAll('script').forEach(s => s.remove()); c.querySelectorAll('i.fa-spinner, span.wem-dots').forEach(e => e.replaceWith('[loading]')); const clk = c.querySelector('#current-date'); if (clk) clk.textContent = '[clock]';
    return { title: document.title, url: location.pathname.split('/').pop(), theme: JSON.stringify((window.tailwind||{}).config||null), body: c.innerHTML.replace(/<i class="fa-solid fa-spinner[^>]*><\\/i>|<span class="wem-dots[^"]*"[^>]*><span><\\/span><span><\\/span><span><\\/span><\\/span>/g,'[loading]').replace(/\\s+/g,' '), swal: window.__swal || [], actions: [...document.querySelectorAll('[onclick], a[target=_blank]')].map(e => e.getAttribute('onclick') || e.getAttribute('href')).filter(v => v && v !== '#').sort() }; })()`;

  async function capture(srv, page, user) {
    srv.state.reset();
    pageErrors.length = 0;
    const base = `http://localhost:${srv.port}/`;
    await send('Page.navigate', { url: base + 'index.html' }); await sleep(300);
    if (user) {
      const login = srv.state.sim.post({ action: 'login', username: user.u, password: user.p });
      await evalJs(`localStorage.setItem('wem_user', ${JSON.stringify(JSON.stringify(login.userData))}); localStorage.setItem('wem_sys_settings', JSON.stringify({sys_version:'4.0.2','menu-hr-2':false}))`);
    } else await evalJs(`localStorage.clear()`);
    srv.state.log = [];
    await send('Page.navigate', { url: base + page }); await sleep(1800);
    const steps = [{ step: 'load', snap: await evalJs(SNAP), api: srv.state.log.splice(0) }];
    for (const sc of (SCENARIOS[page] || [])) {
      await evalJs(`window.__swal=[]`);
      const ret = await evalJs(`(async()=>{ const r = ${sc}; return r instanceof Promise ? await r : (typeof r==='object'?null:r); })()`);
      await sleep(900);
      steps.push({ step: sc.slice(0, 60), ret, snap: await evalJs(SNAP), api: srv.state.log.splice(0) });
    }
    return { steps, errors: pageErrors.slice() };
  }

  const pages = fs.readdirSync(REPO).filter(f => f.endsWith('.html') && f !== 'sidebar.html').sort();
  const users = [{ label: 'แอดมิน', u: 'peerasin', p: 'x' }, { label: 'ครู', u: 'teacher', p: 'y' }];
  let diffs = 0, checks = 0;
  for (const page of pages) {
    for (const user of (page === 'index.html' ? [null] : users)) {
      const a = await capture(oldS, page, user), b = await capture(newS, page, user);
      const who = user ? user.label : 'ไม่ได้เข้าสู่ระบบ';
      const problems = [];
      if (b.errors.length > a.errors.length) problems.push('JS error ใหม่: ' + b.errors.filter(e => !a.errors.includes(e)).join(' | '));
      a.steps.forEach((sa, i) => {
        const sb = b.steps[i] || {};
        ['title', 'url', 'theme', 'body', 'actions'].filter(k => !(process.env.SKIP_BODY && k === 'body')).forEach(k => { if (JSON.stringify(sa.snap[k]) !== JSON.stringify((sb.snap || {})[k])) problems.push(`${sa.step}: ${k} ต่างกัน` + (k === 'body' ? firstDiff(sa.snap.body, (sb.snap || {}).body) : k === 'actions' ? ` ขาด: ${JSON.stringify(sa.snap.actions.filter(x => !(sb.snap || {}).actions.includes(x)))} เพิ่ม: ${JSON.stringify(((sb.snap || {}).actions || []).filter(x => !sa.snap.actions.includes(x)))}` : ` (${sa.snap[k]} → ${(sb.snap || {})[k]})`)); });
        if (JSON.stringify(sa.snap.swal) !== JSON.stringify((sb.snap || {}).swal)) problems.push(`${sa.step}: การแจ้งเตือนต่างกัน ${JSON.stringify(sa.snap.swal).slice(0, 200)} → ${JSON.stringify((sb.snap || {}).swal).slice(0, 200)}`);
        if (JSON.stringify(sa.api) !== JSON.stringify(sb.api)) problems.push(`${sa.step}: คำขอ API ต่างกัน ${JSON.stringify(sa.api).slice(0, 200)} → ${JSON.stringify(sb.api).slice(0, 200)}`);
        if (JSON.stringify(sa.ret) !== JSON.stringify(sb.ret)) problems.push(`${sa.step}: ผลลัพธ์ต่างกัน ${JSON.stringify(sa.ret)} → ${JSON.stringify(sb.ret)}`);
        checks++;
      });
      if (problems.length) { diffs += problems.length; console.log(`✗ ${page} (${who})\n   - ` + problems.join('\n   - ')); }
      else console.log(`✓ ${page} (${who}) เหมือนเดิม ${a.steps.length} ขั้น, API ${a.steps.reduce((n, s) => n + s.api.length, 0)} คำขอ`);
    }
  }
  console.log(diffs ? `\nพบความต่าง ${diffs} จุด` : `\nเหมือนเดิมทุกหน้า (${checks} จุดตรวจ)`);
  chrome.kill(); oldS.server.close(); newS.server.close();
  process.exit(diffs ? 1 : 0);
}

function firstDiff(a = '', b = '') {
  let i = 0; while (i < a.length && a[i] === b[i]) i++;
  return `\n       เดิม: …${a.slice(Math.max(0, i - 80), i + 120)}…\n       ใหม่: …${b.slice(Math.max(0, i - 80), i + 120)}…`;
}

main().catch(e => { console.error(e); process.exit(1); });
