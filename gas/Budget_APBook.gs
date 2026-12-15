// ==========================================
// เล่มรายงานผลการดำเนินงานโครงการ และแบบประเมินโครงการ (สร้างด้วยโค้ด ไม่ใช้แม่แบบ)
// ------------------------------------------
// ขั้นตอน: รวบรวมข้อมูล (apBookData_) → แปลงเป็นรายการบล็อก (apReportBlocks_ / apEvalBlocks_)
//        → เขียนลง Google Docs (apRenderDoc_) → แปลงเป็น PDF
// ไฟล์ Docs ทำงาน 1 ไฟล์ต่อโครงการต่อชนิดเล่ม ใช้ซ้ำทุกครั้ง (ไม่ลบ) อยู่ในโฟลเดอร์ WeM_APBooks
// ไฟล์แนบ (สำเนาโครงการ คำสั่ง ฯลฯ) ส่งกลับให้หน้าเว็บรวมต่อท้ายเล่มด้วย pdf-lib
// ภาพกิจกรรมสูงสุด 6 ภาพ (AP_MAX_IMAGES) วางหน้าละ 2 ภาพ ไม่มีคำบรรยายใต้ภาพ
// ==========================================

const AP_BOOK_FOLDER = 'WeM_APBooks';
const AP_SCHOOL = 'โรงเรียนเทศบาลวัดโขดทิมทาราม';
const AP_AFFILIATION = 'สังกัดกองการศึกษา เทศบาลนครระยอง';
const AP_FONT = 'Sarabun';
const AP_BODY_SIZE = 15;   // ขนาดเนื้อความในเล่ม (Sarabun 13 ≈ TH SarabunPSK 16, ผู้ดูแลระบบเลือก 15)
const AP_ATTACH_MAX_BYTES = 20 * 1024 * 1024;
// สีของกลุ่มบริหารงาน [สีหลัก, สีอ่อน] ใช้กับหน้าปก (วาดที่หน้าเว็บ) และแถบหัวข้อส่วน
const AP_GROUP_COLORS = {
  'วิชาการ': ['#1e3a8a', '#dbeafe'],        // น้ำเงินเข้ม
  'งบประมาณ': ['#0284c7', '#e0f2fe'],       // ฟ้า
  'บริหารทั่วไป': ['#b91c1c', '#fee2e2'],    // แดง
  'บุคคล': ['#15803d', '#dcfce7']           // เขียว
};
const apGroupColors_ = g => AP_GROUP_COLORS[apText_(g).replace(/^กลุ่มบริหารงาน/, '')] || ['#0f2a4a', '#e8eef6'];

// ---------- ข้อความช่วย ----------
const apText_ = v => (v === null || v === undefined) ? '' : String(v).replace(/\r\n?/g, '\n').trim();
const apLines_ = v => apText_(v).split('\n').map(s => s.trim()).filter(String);
const apThaiNum_ = s => String(s).replace(/[0-9]/g, d => '๐๑๒๓๔๕๖๗๘๙'.charAt(Number(d)));

// 20000 → "20,000.00"
function apMoney_(v) {
  const n = Number(String(v === undefined ? '' : v).replace(/,/g, ''));
  if (String(v).trim() === '' || isNaN(n)) return '-';
  const [i, d] = n.toFixed(2).split('.');
  return i.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '.' + d;
}

// ทศนิยมไม่เกิน 2 ตำแหน่ง ตัดศูนย์ท้าย: 4.6 / 99.67 / 100
const apNum2_ = n => String(Math.round(n * 100) / 100);

function apGroupName_(g) {
  const s = apText_(g);
  return !s || s.indexOf('กลุ่มบริหารงาน') === 0 ? s : 'กลุ่มบริหารงาน' + s;
}
function apPrefixed_(prefix, v) {
  const s = apText_(v);
  return !s || s.indexOf(prefix) === 0 ? s : `${prefix}ที่ ${s}`;
}

// ดึงรหัสไฟล์ Drive จากลิงก์
function apDriveId_(url) {
  const s = String(url || '');
  const m = s.match(/\/d\/([\w-]{20,})/) || s.match(/[?&]id=([\w-]{20,})/);
  return m ? m[1] : '';
}

// ---------- รวบรวมข้อมูลของโครงการ ----------
function apBookData_(ss, id) {
  const p = apRows_(ss, 'AP_Projects').find(r => sameId_(r[0], id));
  if (!p) return null;
  const year = Number(p[1]);
  const rep = apRows_(ss, 'AP_Reports').find(r => sameId_(r[0], id));
  let report = {};
  try { report = rep && rep[2] ? JSON.parse(rep[2]) : {}; } catch (e) { report = {}; }

  const critRow = apRows_(ss, 'AP_Criteria').find(r => Number(r[0]) === year);
  let criteria = null;
  try { criteria = critRow ? JSON.parse(critRow[1]) : null; } catch (e) { criteria = null; }

  const evals = apRows_(ss, 'AP_Evaluations').filter(r => sameId_(r[0], id)).map(r => {
    let scores = {};
    try { scores = JSON.parse(r[4] || '{}'); } catch (e) { scores = {}; }
    return { name: apText_(r[2]), order: Number(r[3]) || 0, scores: scores, comment: apText_(r[5]) };
  });

  // ผู้อำนวยการ (ลงนามความเห็นในบันทึกข้อความ)
  let director = '';
  const users = ss.getSheetByName('Users');
  if (users) {
    const t = readByHeaders_(users.getDataRange().getValues(), { name: 'Name', position: 'Position' });
    const d = t.rows.find(r => apText_(r.position) === 'ผู้อำนวยการสถานศึกษา');
    director = d ? apText_(d.name) : '';
  }

  // แผนพัฒนาการศึกษาที่ครอบคลุมปีงบประมาณของโครงการ (ถ้ามีบันทึกไว้ในเมนูแผนพัฒนาการศึกษา)
  let devPlan = '';
  const dp = ss.getSheetByName('DevPlan');
  if (dp) {
    const fy = year + 1;
    const row = dp.getDataRange().getValues().slice(1).find(r => Number(r[2]) <= fy && fy <= Number(r[3]));
    if (row) devPlan = `แผนพัฒนาการศึกษา${AP_SCHOOL} พ.ศ. ${row[2]} - ${row[3]}`;
  }

  // กิจกรรมย่อย (A6911.1) ที่มีโครงการหลัก (A6911) → ใช้งบรวมของโครงการหลัก
  // (ปี 2568 ไม่มีแถวโครงการหลัก จึงใช้งบของกิจกรรมเองตามเดิม)
  let budget = p[22], budgetNote = '';
  const base = String(p[0]).split('.')[0];
  if (base !== String(p[0])) {
    const main = apRows_(ss, 'AP_Projects').find(r => String(r[0]) === base && Number(r[1]) === year);
    if (main) { budget = main[22]; budgetNote = ` (งบรวมของโครงการ ${base})`; }
  }

  return {
    id: String(p[0]), year: year, group: apGroupName_(p[2]), name: apText_(p[3]),
    owner: apText_(p[4]), ownerPos: apText_(p[5]),
    strategy: apPrefixed_('ยุทธศาสตร์', p[6]), tactic: apPrefixed_('กลยุทธ์', p[7]),
    deputy: apText_(p[8]), deputyPos: apText_(p[9]),
    period: [[p[10], p[11]].map(apText_).join(' '), [p[12], p[13]].map(apText_).join(' ')].map(s => s.trim()).filter(String).join(' - '),
    rationale: apText_(p[14]), objectives: apLines_(p[15]), goalsQuant: apLines_(p[16]), goalsQual: apLines_(p[17]),
    pdca: { Plan: apLines_(p[18]), Do: apLines_(p[19]), Check: apLines_(p[20]), Action: apLines_(p[21]) },
    budget: budget, budgetNote: budgetNote, committees: [p[23], p[24], p[25]].map(apText_),
    report: report, submittedAt: rep ? rep[6] : '', criteria: criteria, evals: evals,
    director: director, devPlan: devPlan || `แผนพัฒนาการศึกษา${AP_SCHOOL}`,
    color: apGroupColors_(p[2])[0], light: apGroupColors_(p[2])[1]
  };
}

// ---------- บล็อกเนื้อหา ----------
// { t: 'title' | 'p' | 'list' | 'kv' | 'table' | 'sign' | 'signs' | 'hr' | 'break' | 'space' | 'images', ... }
const apH_ = (text, size, extra) => Object.assign({ t: 'title', text: text, size: size || 16, bold: true }, extra || {});
const apP_ = (text, extra) => Object.assign({ t: 'p', text: text }, extra || {});
const apHead_ = text => apP_(text, { bold: true, before: 10, after: 2 });
const apSub_ = text => apP_(text, { bold: true, left: 22, before: 4 });
const apList_ = (lines, left) => ({ t: 'list', lines: lines.length ? lines : ['-'], left: left === undefined ? 36 : left });
// ตำแหน่งยาว → ขึ้นบรรทัดใหม่หน้าคำว่า "รักษาการในตำแหน่ง" / "ปฏิบัติหน้าที่" แทนการตกบรรทัดกลางคำ
const apPosLines_ = pos => apText_(pos).replace(/\s+(รักษาการในตำแหน่ง|ปฏิบัติหน้าที่)/, '\n$1').split('\n').map(s => s.trim()).filter(String);
// ลายเซ็น: signLine = มีบรรทัด "ลงชื่อ......" ให้เซ็น (คำนำไม่ต้องมี)
const apSign_ = (name, lines, extra) => Object.assign({ t: 'sign', name: name, signLine: true,
  lines: [].concat(...lines.map(apPosLines_)) }, extra || {});

// ตารางแยกแถวละ 1 ข้อ: groups = [[ป้ายกลุ่ม, ข้อซ้าย[], ข้อขวา[]], ...]
// แถวในกลุ่มเดียวกันจะซ่อนเส้นคั่น (ผ่าน Google Docs API) → ดูเหมือนช่องเดียว แต่ตัดหน้าได้ระหว่างข้อ ไม่ตัดกลางข้อ
function apGroupTable_(head, groups) {
  const rows = [head], spans = [];
  groups.forEach(([label, L, R]) => {
    const n = Math.max(L.length, R.length, 1), start = rows.length;
    for (let i = 0; i < n; i++) rows.push([i ? '' : label, L[i] || (i ? '' : '-'), R[i] || (i ? '' : '-')]);
    if (n > 1) spans.push([start, rows.length - 1]);
  });
  return { t: 'table', header: true, widths: [80, 187, 188], rows: rows, groups: spans, boldFirstCol: true };
}

// splitRows: แยกตารางผลการดำเนินงานเป็นแถวละข้อ (ใช้เมื่อเปิด Google Docs API ไว้ จึงซ่อนเส้นคั่นได้)
function apReportBlocks_(d, splitRows) {
  const r = d.report || {};
  const B = [];
  const yearTh = apThaiNum_(d.year);
  const nameTh = apThaiNum_(d.name);   // บันทึกข้อความใช้เลขไทยทั้งหมด ส่วนอื่นของเล่มใช้เลขอารบิก

  // ปกเต็มหน้าวาดที่หน้าเว็บ (Prompt + Sarabun) แล้วใส่เป็นหน้าแรกตอนรวมเล่ม → เล่มจาก Docs เริ่มที่คำนำ
  const band = (text, extra) => apH_(text, 17, Object.assign({ band: true, bg: d.light, fg: d.color }, extra || {}));

  // คำนำ
  const align = [d.devPlan, d.strategy, d.tactic].filter(String).join(' ');
  B.push(apH_('คำนำ', 18, { after: 12 }),
    apP_(`รายงานผลการดำเนินงานโครงการ${d.name} ฉบับนี้ จัดทำขึ้นเพื่อรายงานผลการดำเนินงานตามแผนปฏิบัติการประจำปีการศึกษา ${d.year} ของ${AP_SCHOOL} ซึ่งสอดคล้องกับ${align} เนื้อหาประกอบด้วย ข้อมูลเบื้องต้นเกี่ยวกับโครงการ ข้อมูลทั่วไป ผลการดำเนินงาน และภาคผนวก`, { indent: true }),
    apP_('การดำเนินงานโครงการสำเร็จลุล่วงไปได้ด้วยความร่วมมือจากบุคลากรทุกฝ่าย ทั้งผู้บริหารสถานศึกษา คณะครู และบุคลากรฝ่ายสนับสนุนการสอน ขอขอบคุณผู้มีส่วนเกี่ยวข้องทุกฝ่ายมา ณ โอกาสนี้ และหวังเป็นอย่างยิ่งว่ารายงานฉบับนี้จะเป็นประโยชน์ต่อการพัฒนาการดำเนินงานในปีการศึกษาต่อไป', { indent: true, before: 6 }),
    apSign_(d.owner, [d.ownerPos, 'ผู้รับผิดชอบโครงการ'], { before: 30, signLine: false }),
    { t: 'break' });

  // บันทึกข้อความ (เลขที่เว้นไว้ให้เขียน)
  const dateTh = d.submittedAt ? apThaiNum_(thaiDate_(new Date(d.submittedAt))) : '..............................................';
  B.push(apH_('บันทึกข้อความ', 26, { after: 8 }),
    // หัวบันทึก: ข้อความต่อท้ายป้ายทันที (ผู้ดูแลระบบเลือกแบบ A 15 ธ.ค. 2569) แทนตาราง 2 ช่อง
    { t: 'runs', parts: [['ส่วนราชการ', true], [`  ${d.group} ${AP_SCHOOL}`]] },
    { t: 'runs', parts: [['ที่', true], ['  รย ๕๒๐๐๘.๐๓/                                        '], ['วันที่', true], [`  ${dateTh}`]] },
    { t: 'runs', parts: [['เรื่อง', true], [`  รายงานผลการดำเนินงานโครงการตามแผนปฏิบัติการประจำปีการศึกษา ${yearTh}`]], after: 4 },
    { t: 'hr' },
    apP_('เรียน ผู้อำนวยการสถานศึกษา', { before: 4, after: 6 }),
    apP_(`ตามที่ข้าพเจ้าได้รับมอบหมายให้รับผิดชอบและดำเนินงานโครงการ${nameTh} ตามแผนปฏิบัติการประจำปีการศึกษา ${yearTh} บัดนี้ การดำเนินงานตามโครงการดังกล่าวได้เสร็จสิ้นเรียบร้อยแล้ว จึงขอรายงานผลการดำเนินงานตามรายละเอียดที่แนบมาพร้อมบันทึกนี้`, { indent: true }),
    apP_('จึงเรียนมาเพื่อโปรดทราบ', { indent: true, before: 6 }),
    apSign_(d.owner, [d.ownerPos, 'ผู้รับผิดชอบโครงการ'], { before: 24 }),
    apSign_(d.deputy, [d.deputyPos], { before: 24 }),
    apP_('ความเห็นของผู้อำนวยการสถานศึกษา', { bold: true, before: 14 }),
    apP_('..........................................................................................................................................................'),
    apP_('..........................................................................................................................................................'),
    apP_('..........................................................................................................................................................'),
    apSign_(d.director, ['ผู้อำนวยการสถานศึกษา' + AP_SCHOOL], { before: 24 }),
    { t: 'break' });

  // ส่วนที่ 1
  B.push(apH_('รายงานผลการดำเนินงาน', 18), apH_(`โครงการ${d.name}`, 18), apH_(`ประจำปีการศึกษา ${d.year}`, 16, { bold: false, after: 14 }),
    band('ส่วนที่ 1 ข้อมูลเบื้องต้นเกี่ยวกับโครงการ', { after: 8 }),
    { t: 'kv', rows: [
      ['ชื่อโครงการ', `โครงการ${d.name}`],
      ['หน่วยงาน', `${d.group}\n${AP_SCHOOL}`],
      ['ผู้รับผิดชอบโครงการ', d.owner],
      ['ระยะเวลาดำเนินงาน', d.period || '-'],
      ['สอดคล้องกับ', d.devPlan],
      ['ยุทธศาสตร์', d.strategy || '-'],
      ['กลยุทธ์', d.tactic || '-'],
      ['งบประมาณ', `${apMoney_(d.budget)} บาท${d.budgetNote || ''}`]
    ], widths: [130, 325], boldLabel: true });

  // ส่วนที่ 2
  B.push(band('ส่วนที่ 2 ข้อมูลทั่วไป', { before: 18, after: 4 }),
    apHead_('1. หลักการและเหตุผล'));
  apLines_(d.rationale).forEach(s => B.push(apP_(s, { indent: true })));
  B.push(apHead_('2. วัตถุประสงค์'), apList_(d.objectives),
    apHead_('3. เป้าหมาย'), apSub_('3.1 เชิงปริมาณ'), apList_(d.goalsQuant, 44), apSub_('3.2 เชิงคุณภาพ'), apList_(d.goalsQual, 44),
    apHead_('4. ขั้นตอนการดำเนินงาน'));
  [['Plan', 'ขั้นวางแผน (Plan)'], ['Do', 'ขั้นดำเนินการ (Do)'], ['Check', 'ขั้นตรวจสอบ (Check)'], ['Action', 'ขั้นปรับปรุงพัฒนา (Action)']]
    .forEach(([k, label], i) => B.push(apSub_(`4.${i + 1} ${label}`), apList_(d.pdca[k], 44)));

  B.push(apHead_('5. การใช้จ่ายงบประมาณ'));
  const budgets = (r.budgetByYear || []).filter(b => String(b.planned === undefined ? '' : b.planned).trim() !== '');
  if (budgets.length) {
    // ไม่มีแถวรวมสองปีงบ (ผู้ดูแลระบบสั่ง 14 ธ.ค. 2569)
    B.push({ t: 'table', header: true, align: ['left', 'right', 'right', 'right'], widths: [155, 100, 100, 100],
      rows: [['ปีงบประมาณ', 'ตั้งไว้ (บาท)', 'ใช้ไป (บาท)', 'คงเหลือ (บาท)']]
        .concat(budgets.map(b => [`พ.ศ. ${b.fiscalYear}`, apMoney_(b.planned), apMoney_(b.used), apMoney_(b.remaining)])) });
  } else {
    B.push(apP_(`งบประมาณที่ตั้งไว้ ${apMoney_(d.budget)} บาท${d.budgetNote || ''}`, { indent: true }));
  }

  // ส่วนที่ 3
  const tools = r.tools || {}, analysis = r.analysis || {}, crit = r.criteria || {}, out = r.outputs || {};
  // ส่วนที่ 3 ขึ้นหน้าใหม่
  const critTable = splitRows
    ? apGroupTable_(['', 'บรรลุเป้าหมายเมื่อ', 'ไม่บรรลุเป้าหมายเมื่อ'], [
        ['เชิงปริมาณ', apLines_(crit.quantPass), apLines_(crit.quantFail)],
        ['เชิงคุณภาพ', apLines_(crit.qualPass), apLines_(crit.qualFail)]])
    : { t: 'table', header: true, widths: [80, 187, 188],
        rows: [['', 'บรรลุเป้าหมายเมื่อ', 'ไม่บรรลุเป้าหมายเมื่อ'],
          ['เชิงปริมาณ', apText_(crit.quantPass) || '-', apText_(crit.quantFail) || '-'],
          ['เชิงคุณภาพ', apText_(crit.qualPass) || '-', apText_(crit.qualFail) || '-']], boldFirstCol: true };
  const outTable = splitRows
    ? apGroupTable_(['', 'เป้าหมาย', 'ผลการดำเนินงาน (ผลผลิต)'], [
        ['เชิงปริมาณ', d.goalsQuant, apLines_(out.quantitative)],
        ['เชิงคุณภาพ', d.goalsQual, apLines_(out.qualitative)]])
    : { t: 'table', header: true, widths: [80, 187, 188],
        rows: [['', 'เป้าหมาย', 'ผลการดำเนินงาน (ผลผลิต)'],
          ['เชิงปริมาณ', d.goalsQuant.join('\n') || '-', apText_(out.quantitative) || '-'],
          ['เชิงคุณภาพ', d.goalsQual.join('\n') || '-', apText_(out.qualitative) || '-']], boldFirstCol: true };
  B.push({ t: 'break' }, band('ส่วนที่ 3 ผลการดำเนินงาน', { after: 4 }),
    apHead_('1. เครื่องมือที่ใช้ในการเก็บรวบรวมข้อมูล'),
    apSub_('1.1 เครื่องมือเชิงปริมาณ'), apList_(apLines_(tools.quantitative), 44),
    apSub_('1.2 เครื่องมือเชิงคุณภาพ'), apList_(apLines_(tools.qualitative), 44),
    apHead_('2. การวิเคราะห์ข้อมูล'),
    apSub_('2.1 การวิเคราะห์ข้อมูลเชิงปริมาณ'), apList_(apLines_(analysis.quantitative), 44),
    apSub_('2.2 การวิเคราะห์ข้อมูลเชิงคุณภาพ'), apList_(apLines_(analysis.qualitative), 44),
    apHead_('3. เกณฑ์การแปลผลข้อมูล'), critTable,
    apHead_('4. ผลการดำเนินงาน'), outTable,
    apHead_('5. ปัญหาและอุปสรรค'));
  apLines_(r.problems).forEach(s => B.push(apP_(s, { indent: true })));
  if (!apText_(r.problems)) B.push(apP_('-', { indent: true }));
  B.push(apHead_('6. ข้อเสนอแนะ'));
  apLines_(r.suggestions).forEach(s => B.push(apP_(s, { indent: true })));
  if (!apText_(r.suggestions)) B.push(apP_('-', { indent: true }));
  B.push(apSign_(d.owner, [d.ownerPos, 'ผู้รับผิดชอบโครงการ'], { before: 30 }));

  // ภาคผนวก
  const att = r.attachments || {};
  const images = (r.images || []).concat(att.appendixImage ? [att.appendixImage] : []).map(apDriveId_).filter(String);
  const extras = [['สำเนาโครงการ', att.project], ['สำเนาคำสั่ง', att.order], ['เอกสารอื่น ๆ', att.others]].filter(x => apDriveId_(x[1]));
  if (images.length || extras.length) {
    const letters = 'กขคงจฉ';
    const toc = [];
    if (images.length) toc.push('ภาพกิจกรรม');
    extras.forEach(x => toc.push(x[0]));
    B.push({ t: 'break' }, { t: 'space', n: 10 }, apH_('ภาคผนวก', 30, { color: '#0f2a4a' }), { t: 'hr' });
    toc.forEach((s, i) => B.push(apH_(`ภาคผนวก ${letters.charAt(i)}  ${s}`, 16, { bold: false })));
    if (images.length) B.push({ t: 'break' }, apH_('ภาพกิจกรรม', 18, { after: 10 }), { t: 'images', ids: images });
  }
  return B;
}

// ---------- คะแนนประเมิน ----------
// คืนข้อมูลคะแนนตามเกณฑ์: แต่ละตอน → แต่ละด้าน → คะแนนรายกรรมการ
function apEvalSummary_(d) {
  const crit = d.criteria || apCriteria2568_();
  const scale = crit.scale || 5;
  const slots = [1, 2, 3].map(n => d.evals.find(e => e.order === n) || null);
  const score = (e, itemId) => (e && e.scores[itemId] !== undefined && e.scores[itemId] !== '') ? Number(e.scores[itemId]) : null;
  const levelOf = (levels, v) => { const l = (levels || []).find(x => v >= x.min); return l ? l.label : ''; };

  const parts = crit.parts.map(part => {
    const items = [];
    part.sections.forEach(s => s.items.forEach(it => items.push(it)));
    const per = slots.map(e => {
      const vals = items.map(it => score(e, it.id)).filter(v => v !== null);
      if (!e || !vals.length) return null;
      const sum = vals.reduce((a, b) => a + b, 0);
      return part.summary === 'mean' ? sum / vals.length : sum;
    });
    const done = per.filter(v => v !== null);
    const overall = done.length ? done.reduce((a, b) => a + b, 0) / done.length : null;
    const itemMean = overall === null ? null : (part.summary === 'mean' ? overall : overall / items.length);
    return {
      part: part, items: items, max: part.summary === 'mean' ? scale : items.length * scale,
      per: per, overall: overall,
      level: itemMean === null ? '' : levelOf(part.levels || crit.levels, itemMean)
    };
  });
  return { crit: crit, scale: scale, slots: slots, parts: parts, score: score };
}

function apEvalBlocks_(d) {
  const S = apEvalSummary_(d);
  const names = [0, 1, 2].map(i => (S.slots[i] && S.slots[i].name) || d.committees[i] || '');
  const fmt = v => v === null || v === undefined ? '-' : apNum2_(v);
  const B = [];
  const header = (title) => [
    apH_(title, 16), apH_(`${AP_SCHOOL} ${AP_AFFILIATION}`, 14, { bold: false }),
    apH_(`โครงการ${d.name}`, 15),
    apH_(`ผู้รับผิดชอบโครงการ : ${d.owner} ${d.group}`, 14, { bold: false, after: 10 })
  ];

  B.push(...header(`แบบประเมินโครงการ/กิจกรรมตามแผนปฏิบัติการประจำปีการศึกษา ${d.year}`),
    apP_(`คำชี้แจง แบบประเมินแบ่งออกเป็น ${S.parts.length} ตอน ให้ผู้ประเมินพิจารณารายการประเมินเป็นรายข้อ ระดับคะแนน 5 = ดีมาก / 4 = ดี / 3 = ปานกลาง / 2 = ควรปรับปรุง / 1 = ต้องปรับปรุง โดยประเมินผ่านระบบบริหารจัดการทางการศึกษา (Watkhod e-Management : WeM)`, { size: 11, after: 6 }));

  S.parts.forEach(P => {
    const rows = [['รายการ', 'กรรมการ\nคนที่ 1', 'กรรมการ\nคนที่ 2', 'กรรมการ\nคนที่ 3']];
    const bold = [0];
    P.part.sections.forEach(sec => {
      if (P.part.sections.length > 1) {
        const secMax = sec.items.length * S.scale;
        const sub = S.slots.map(e => {
          const vals = sec.items.map(it => S.score(e, it.id)).filter(v => v !== null);
          return vals.length ? vals.reduce((a, b) => a + b, 0) : null;
        });
        bold.push(rows.length);
        rows.push([`${sec.title} (${secMax} คะแนน)`].concat(sub.map(fmt)));
      }
      sec.items.forEach(it => rows.push([`${it.id.indexOf('R.') === 0 ? it.id.slice(2) : it.id} ${it.text}`].concat(S.slots.map(e => fmt(S.score(e, it.id))))));
    });
    bold.push(rows.length);
    rows.push([P.part.summary === 'mean' ? `คะแนนเฉลี่ย (เต็ม ${P.max})` : `คะแนนรวม (เต็ม ${P.max})`].concat(P.per.map(fmt)));
    B.push(apP_(P.part.title, { bold: true, before: 8, after: 4 }),
      { t: 'table', header: true, widths: [300, 52, 52, 52], align: ['left', 'center', 'center', 'center'], rows: rows, boldRows: bold, size: 11 });
  });
  B.push({ t: 'signs', people: names.map(n => ({ name: n, role: 'กรรมการ' })), before: 30 });

  // สรุปผล
  B.push({ t: 'break' }, ...header(`แบบสรุปผลการประเมินโครงการ/กิจกรรมตามแผนปฏิบัติการประจำปีการศึกษา ${d.year}`),
    { t: 'table', header: true, widths: [175, 50, 50, 50, 60, 70], align: ['left', 'center', 'center', 'center', 'center', 'center'], size: 11,
      rows: [['การประเมิน', 'คนที่ 1', 'คนที่ 2', 'คนที่ 3', 'ภาพรวม', 'ระดับคุณภาพ']]
        .concat(S.parts.map(P => [`${P.part.title} (${P.max} คะแนน)`].concat(P.per.map(fmt), [fmt(P.overall), P.level || '-']))) },
    apP_('ข้อเสนอแนะของคณะกรรมการประเมินโครงการ', { bold: true, before: 14, after: 4 }));
  [0, 1, 2].forEach(i => {
    const e = S.slots[i];
    B.push(apP_(e && e.comment ? e.comment : '-', { indent: true, before: 6 }), apSign_(names[i], ['กรรมการ'], { before: 18 }));
  });
  return B;
}

// ---------- เขียนบล็อกลง Google Docs ----------
function apRenderDoc_(doc, blocks) {
  const body = doc.getBody();
  body.clear();
  body.setPageWidth(595.3).setPageHeight(841.9).setMarginTop(64).setMarginBottom(56).setMarginLeft(78).setMarginRight(62);
  const A = DocumentApp.Attribute, H = DocumentApp.HorizontalAlignment;
  const ALIGN = { left: H.LEFT, center: H.CENTER, right: H.RIGHT, justify: H.JUSTIFY };
  let first = body.getNumChildren() ? body.getChild(0).asParagraph() : null;   // ย่อหน้าว่างที่ clear() เหลือไว้

  const style = (el, o) => {
    const a = {};
    a[A.FONT_FAMILY] = AP_FONT; a[A.FONT_SIZE] = o.size || AP_BODY_SIZE; a[A.BOLD] = !!o.bold;
    a[A.FOREGROUND_COLOR] = o.color || '#111827';
    el.setAttributes(a);
    return el;
  };
  // Google Docs ไม่รับข้อความว่าง → ใช้ช่องว่าง 1 ตัวแทน, และ setText() ไม่คืนค่า จึงห้ามต่อคำสั่ง
  const nz = t => (t === undefined || t === null || String(t) === '') ? ' ' : String(t);
  const para = (text, o) => {
    o = o || {};
    let p;
    if (first) { p = first; p.setText(nz(text)); first = null; } else p = body.appendParagraph(nz(text));
    style(p, o);
    p.setAlignment(ALIGN[o.align] || H.LEFT).setLineSpacing(1.15).setSpacingBefore(o.before || 0).setSpacingAfter(o.after === undefined ? 2 : o.after)
      .setIndentStart(o.left || 0).setIndentFirstLine((o.left || 0) + (o.indent ? 36 : 0));
    return p;
  };
  const cellText = (cell, text, o) => {
    const lines = String(text).split('\n');
    const p0 = cell.getChild(0).asParagraph();
    p0.setText(nz(lines[0]));
    for (let i = 1; i < lines.length; i++) cell.appendParagraph(nz(lines[i]));
    for (let i = 0; i < cell.getNumChildren(); i++) {
      const p = cell.getChild(i).asParagraph();
      style(p, o);
      p.setAlignment(ALIGN[o.align] || H.LEFT).setLineSpacing(1.1).setSpacingBefore(0).setSpacingAfter(0).setIndentStart(0).setIndentFirstLine(0);
    }
    cell.setPaddingTop(3).setPaddingBottom(3).setPaddingLeft(5).setPaddingRight(5);
  };
  // specs: ข้อมูลตารางทุกตารางตามลำดับ (null = ตารางจัดหน้า เช่น kv/แถบหัวข้อ) ใช้ต่อใน apTableLayout_
  const specs = [];
  const table = (rows, widths, borders, spec) => {
    first = null;   // ย่อหน้าว่างแรกเก็บไว้ตามเดิม
    const t = body.appendTable(rows.map(r => r.map(() => ' ')));
    if (!borders) t.setBorderWidth(0); else t.setBorderWidth(0.75).setBorderColor('#94a3b8');
    (widths || []).forEach((w, i) => t.setColumnWidth(i, w));
    specs.push(spec || null);
    // Docs เติมย่อหน้าว่างต่อท้ายตารางเสมอ → ใช้ย่อหน้านั้นเป็นย่อหน้าถัดไป แทนการเพิ่มบรรทัดว่างอีกบรรทัด
    const next = typeof t.getNextSibling === 'function' ? t.getNextSibling() : null;
    if (next && next.getType() === DocumentApp.ElementType.PARAGRAPH && next.asParagraph().getText() === '') first = next.asParagraph();
    return t;
  };

  blocks.forEach(b => {
    switch (b.t) {
      case 'title':
        if (b.band) {   // หัวข้อส่วน: แถบสีพื้นอ่อนเต็มความกว้าง
          if (b.before) para('', { after: 0, size: Math.round(b.before / 1.5) });
          const t = table([['']], [455], false);
          const cell = t.getCell(0, 0);
          cellText(cell, b.text, { size: b.size, bold: true, align: 'center', color: b.fg || '#0f2a4a' });
          cell.setBackgroundColor(b.bg || '#e8eef6').setPaddingTop(5).setPaddingBottom(5);
          if (b.after) para('', { after: 0, size: Math.round(b.after / 1.5) });
        } else {
          para(b.text, { size: b.size, bold: b.bold, color: b.color, align: 'center', before: b.before, after: b.after === undefined ? 2 : b.after });
        }
        break;
      // ชิดซ้าย: จัดเต็มบรรทัดทำให้ตัวอักษรไทยกระจายห่าง (ผู้ดูแลระบบสั่ง 15 ธ.ค. 2569)
      case 'p': para(b.text, { size: b.size, bold: b.bold, indent: b.indent, left: b.left, before: b.before, after: b.after, align: b.align || 'left' }); break;
      case 'list': b.lines.forEach(s => para(s, { left: b.left, align: 'left' })); break;
      case 'space': for (let i = 0; i < b.n; i++) para('', {}); break;
      case 'hr': para('', { size: 6, after: 4 }).appendHorizontalRule(); break;   // เส้นคั่นในย่อหน้าเล็ก ไม่เกิดช่องว่างใหญ่
      case 'break': first = null; body.appendPageBreak(); break;
      // ย่อหน้าเดียวที่มีบางช่วงตัวหนา: parts = [[ข้อความ, ตัวหนา?], ...]
      case 'runs': {
        const p = para(b.parts.map(x => x[0]).join(''), { after: b.after === undefined ? 2 : b.after });
        const txt = p.editAsText();
        let pos = 0;
        b.parts.forEach(x => { const n = String(x[0]).length; if (x[1] && n) txt.setBold(pos, pos + n - 1, true); pos += n; });
        break;
      }
      case 'kv': {
        const t = table(b.rows, b.widths, false);
        b.rows.forEach((r, i) => { cellText(t.getCell(i, 0), r[0], { bold: b.boldLabel }); cellText(t.getCell(i, 1), r[1], {}); });
        break;
      }
      case 'table': {
        const t = table(b.rows, b.widths, true, { header: !!b.header, groups: b.groups || [], cols: b.rows[0].length });
        const boldRows = b.boldRows || [];
        b.rows.forEach((r, i) => r.forEach((v, j) => {
          const isHead = b.header && i === 0;
          const bold = isHead || boldRows.indexOf(i) !== -1 || (b.boldLast && i === b.rows.length - 1) || (b.boldFirstCol && j === 0 && i > 0);
          const cell = t.getCell(i, j);
          cellText(cell, v, { bold: bold, size: b.size, align: isHead ? 'center' : (b.align ? b.align[j] : 'left') });
          if (isHead) cell.setBackgroundColor('#e8eef6');
          else if (boldRows.indexOf(i) !== -1) cell.setBackgroundColor('#f8fafc');
        }));
        break;
      }
      case 'sign': {
        const lines = (b.signLine ? ['ลงชื่อ ..............................................'] : [])
          .concat([`(${b.name || '..............................................'})`], b.lines);
        lines.forEach((s, i) => para(s, { align: 'center', left: 170, before: i === 0 ? (b.before || 0) : 0, after: 0 }));
        break;
      }
      case 'signs': {
        para('', { before: b.before || 0 });
        const t = table([b.people.map(() => '')], b.people.map(() => 455 / b.people.length), false);
        b.people.forEach((pp, j) => cellText(t.getCell(0, j), `(${pp.name || '.................................'})\n${pp.role}`, { align: 'center' }));
        break;
      }
      case 'images': {
        b.ids.forEach((id, i) => {
          try {
            first = null;
            const img = body.appendImage(DriveApp.getFileById(id).getBlob());
            const maxW = 420, maxH = 300;
            const k = Math.min(maxW / img.getWidth(), maxH / img.getHeight(), 1);
            img.setWidth(Math.round(img.getWidth() * k)).setHeight(Math.round(img.getHeight() * k));
            img.getParent().asParagraph().setAlignment(H.CENTER).setSpacingBefore(0).setSpacingAfter(16);
          } catch (e) {
            para('(ไม่สามารถแสดงภาพนี้ได้)', { align: 'center', color: '#94a3b8' });
          }
        });
        break;
      }
    }
  });
  return specs;
}

// ตั้งค่าตารางที่ DocumentApp ทำไม่ได้ ผ่าน Google Docs API (บริการขั้นสูง "Docs" ต้องเปิดที่ Apps Script → Services)
// - ไม่ให้แถวถูกตัดข้ามหน้า, หัวตารางขึ้นซ้ำทุกหน้า
// - ซ่อนเส้นคั่นระหว่างแถวในกลุ่มเดียวกัน (ตารางจาก apGroupTable_)
// ถ้ายังไม่เปิดบริการหรือเกิดข้อผิดพลาด → ข้ามไป เล่มยังสร้างได้ตามปกติ
const apDocsApiOn_ = () => typeof Docs !== 'undefined' && !!(Docs.Documents && Docs.Documents.batchUpdate);
function apTableLayout_(docId, specs) {
  if (!apDocsApiOn_() || !specs.some(Boolean)) return false;
  try {
    const tables = (Docs.Documents.get(docId).body.content || []).filter(e => e.table);
    if (tables.length !== specs.length) { console.warn('apTableLayout_: จำนวนตารางไม่ตรง'); return false; }
    const main = [], borders = [];
    const none = { width: { magnitude: 0, unit: 'PT' }, dashStyle: 'SOLID', color: { color: { rgbColor: { red: 1, green: 1, blue: 1 } } } };
    tables.forEach((el, i) => {
      const s = specs[i];
      if (!s) return;
      const loc = { index: el.startIndex };
      main.push({ updateTableRowStyle: { tableStartLocation: loc, tableRowStyle: { preventOverflow: true }, fields: 'preventOverflow' } });
      if (s.header) main.push({ pinTableHeaderRows: { tableStartLocation: loc, pinnedHeaderRowsCount: 1 } });
      s.groups.forEach(([a, b]) => {
        for (let r = a + 1; r <= b; r++) {
          const range = row => ({ tableCellLocation: { tableStartLocation: loc, rowIndex: row, columnIndex: 0 }, rowSpan: 1, columnSpan: s.cols });
          borders.push({ updateTableCellStyle: { tableRange: range(r), tableCellStyle: { borderTop: none }, fields: 'borderTop' } });
          borders.push({ updateTableCellStyle: { tableRange: range(r - 1), tableCellStyle: { borderBottom: none }, fields: 'borderBottom' } });
        }
      });
    });
    if (main.length) Docs.Documents.batchUpdate({ requests: main }, docId);
    // ส่งแยกคำขอ: ถ้าซ่อนเส้นไม่สำเร็จ การตั้งค่าตัดหน้าข้างบนยังใช้ได้
    if (borders.length) {
      try { Docs.Documents.batchUpdate({ requests: borders }, docId); } catch (e) { console.warn('apTableLayout_ เส้นคั่น: ' + e); }
    }
    return true;
  } catch (e) {
    console.warn('apTableLayout_: ' + e);
    return false;
  }
}

// ไฟล์ Docs ทำงานของโครงการ (สร้างครั้งแรก แล้วใช้ซ้ำ)
function apWorkDoc_(folder, name) {
  const it = folder.getFilesByName(name);
  if (it.hasNext()) return DocumentApp.openById(it.next().getId());
  const doc = DocumentApp.create(name);
  DriveApp.getFileById(doc.getId()).moveTo(folder);
  return doc;
}

// ไฟล์แนบที่ต้องรวมต่อท้ายเล่ม (PDF หรือภาพ) → base64 ให้หน้าเว็บรวมด้วย pdf-lib
function apAttachments_(d) {
  const att = (d.report || {}).attachments || {};
  const out = [], skipped = [];
  [['สำเนาโครงการ', att.project], ['สำเนาคำสั่ง', att.order], ['เอกสารอื่น ๆ', att.others]].forEach(([label, url]) => {
    const id = apDriveId_(url);
    if (!id) return;
    try {
      const f = DriveApp.getFileById(id);
      const mime = f.getMimeType();
      if (mime !== MimeType.PDF && mime.indexOf('image/') !== 0) { skipped.push(label); return; }
      if (f.getSize() > AP_ATTACH_MAX_BYTES) { skipped.push(label + ' (ไฟล์ใหญ่เกิน 20 MB)'); return; }
      out.push({ label: label, mime: mime, base64: Utilities.base64Encode(f.getBlob().getBytes()) });
    } catch (e) { skipped.push(label); }
  });
  return { files: out, skipped: skipped };
}

// ---------- สร้างเล่ม ----------
// data: { id, kind: 'report' | 'eval' }
// สิทธิ์: งานงบประมาณ ผู้บริหาร (เห็นทุกโครงการ) หรือผู้รับผิดชอบโครงการ
function handleBuildApBook(data, ss, session) {
  const kind = data.kind === 'eval' ? 'eval' : 'report';
  const d = apBookData_(ss, data.id);
  if (!d) return { status: 'error', message: 'ไม่พบโครงการ' };
  const pRow = apRows_(ss, 'AP_Projects').find(r => String(r[0]) === apClean_(data.id));
  if (d.owner !== String(session.name).trim() && !(pRow && apScopeSees_(apScope_(ss, session, Number(pRow[1])), pRow))) {
    return { status: 'error', message: 'ไม่มีสิทธิ์ดูเล่มของโครงการนี้' };
  }
  if (kind === 'eval' && !d.evals.length) return { status: 'error', message: 'โครงการนี้ยังไม่มีผลการประเมิน' };

  const folder = getFolder_(AP_BOOK_FOLDER);
  const label = kind === 'eval' ? 'แบบประเมิน' : 'เล่มรายงาน';
  const doc = apWorkDoc_(folder, `${label}_${d.id}`);
  const docsApi = apDocsApiOn_();
  const specs = apRenderDoc_(doc, kind === 'eval' ? apEvalBlocks_(d) : apReportBlocks_(d, docsApi));
  doc.saveAndClose();
  const tableLayout = apTableLayout_(doc.getId(), specs);

  // ส่ง PDF กลับให้หน้าเว็บรวมไฟล์แนบ แล้วหน้าเว็บส่งฉบับรวมมาเก็บผ่าน saveApReportBook (ไม่เก็บฉบับก่อนรวมแล้ว)
  const pdf = DriveApp.getFileById(doc.getId()).getAs(MimeType.PDF).setName(`${label}_${d.id}.pdf`);
  const att = kind === 'report' ? apAttachments_(d) : { files: [], skipped: [] };
  return {
    status: 'success', kind: kind, id: d.id, name: d.name,
    docUrl: 'https://docs.google.com/document/d/' + doc.getId() + '/edit',
    base64: Utilities.base64Encode(pdf.getBytes()), attachments: att.files, skipped: att.skipped,
    // ข้อมูลหน้าปก (หน้าเว็บวาดเต็มหน้าแล้วใส่เป็นหน้าแรก)
    cover: kind === 'report' ? { year: d.year, id: d.id, name: `โครงการ${d.name}`, owner: d.owner, group: d.group,
      color: d.color, light: d.light, school: AP_SCHOOL, affiliation: AP_AFFILIATION, logo: apSchoolLogo_(ss) } : null,
    tableLayout: tableLayout   // true = จัดตารางข้ามหน้าด้วย Google Docs API สำเร็จ
  };
}
