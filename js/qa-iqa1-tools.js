// ==========================================
// iQA-1: สร้างเครื่องมือเก็บข้อมูล (Excel) จากรายงานการออกแบบเครื่องมือ
// ------------------------------------------
// qa1ToolSheets({ ind, design, roster, year }) → แผ่นงานสำหรับ wemXlsx (js/wem-xlsx.js)
//   ind    : { level, code, text, owner, type (percent/score/quality), target }
//   design : ข้อมูลในฟอร์ม (subject, grades, mode, scale, cols, pass, items, source, ...)
//   roster : นักเรียน [{ room, no, name }] หรือครู [{ name, group }] จาก route getQaRoster
// ร้อยละ + นักเรียน : คำชี้แจง / สรุประดับสถานศึกษา / สรุปรายชั้น / แผ่นรายห้อง (ห้องละแผ่น)
// ร้อยละ + ครู      : คำชี้แจง / สรุประดับสถานศึกษา (ตามกลุ่มสาระ) / แบบประเมินครู
// T-Score          : คำชี้แจง / แบบรวบรวมคะแนน
// เชิงคุณภาพ        : แบบตรวจสอบรายการ 5 ขั้นตอน
// ผลสัมฤทธิ์รายวิชา  : คำชี้แจง / สรุประดับสถานศึกษา / แผ่นรายชั้น (ห้อง × รายวิชา กรอกจำนวนนักเรียนตามระดับผลการเรียน)
//   design.subjects = [{ grade, code, name, rooms }] จากโครงสร้างรายวิชา (route getQaDesign / getQaSubjects)
//   rooms ว่าง = ทุกห้องของชั้น / ระบุ = แถวเฉพาะห้องที่เรียน
// ==========================================
(function (root) {
  const SCHOOL = 'โรงเรียนเทศบาลวัดโขดทิมทาราม';
  const EXTRA_ROWS = 5;                       // แถวว่างเผื่อรายชื่อเพิ่ม
  const RATING_LABELS = { 3: ['ปรับปรุง', 'พอใช้', 'ดี'], 4: ['ปรับปรุง', 'พอใช้', 'ดี', 'ดีมาก'], 5: ['ปรับปรุง', 'พอใช้', 'ดี', 'ดีมาก', 'ดีเยี่ยม'] };
  const QUALITY_SCALES = {
    'ขั้นพื้นฐาน': ['กำลังพัฒนา', 'กำลังพัฒนา', 'ปานกลาง', 'ดี', 'ดีเลิศ', 'ยอดเยี่ยม'],
    'ปฐมวัย': ['กำลังพัฒนา', 'กำลังพัฒนา', 'พอใช้', 'ปานกลาง', 'ดี', 'ดีมาก']
  };
  const R = (r, c) => root.wemXlsxRef(r, c);
  const C = c => root.wemXlsxCol(c);
  const sref = (sheet, r, c) => `'${String(sheet).replace(/'/g, "''")}'!${R(r, c)}`;
  const num = s => { const m = String(s || '').match(/(\d+(?:\.\d+)?)/); return m ? Number(m[1]) : ''; };
  const roomSheetName = room => String(room).replace(/\//g, '-');
  const textOf = ind => String(ind.text || '').replace(new RegExp('^' + String(ind.code).replace(/\./g, '\\.') + '\\s*'), '');

  // คำอธิบายเกณฑ์ผ่านรายบุคคล
  function passText(d) {
    const cols = d.cols || [];
    if (d.mode === 'rating') return `ค่าเฉลี่ยระดับคุณภาพ (1–${d.scale}) ตั้งแต่ ${d.pass} ขึ้นไป`;
    if (d.mode === 'check') return `ผ่านอย่างน้อย ${d.pass} จาก ${cols.length} ข้อ`;
    const max = cols.reduce((a, c) => a + (Number(c.max) || 0), 0);
    return `คะแนนรวมตั้งแต่ร้อยละ ${d.pass} ของคะแนนเต็ม (${max} คะแนน) ขึ้นไป`;
  }
  function howToFill(d) {
    if (d.mode === 'rating') return `กรอกระดับคุณภาพ 1–${d.scale} ในแต่ละหัวข้อ (${(RATING_LABELS[d.scale] || []).map((l, i) => (i + 1) + ' = ' + l).join(', ')})`;
    if (d.mode === 'check') return 'กรอก 1 (หรือ / หรือ ✓) ในหัวข้อที่ผ่าน เว้นว่างหรือกรอก 0 ในหัวข้อที่ไม่ผ่าน';
    return 'กรอกคะแนนที่ได้ในแต่ละหัวข้อ (ไม่เกินคะแนนเต็ม)';
  }

  // ---------- คำชี้แจง ----------
  function infoSheet(ind, d, year, extra) {
    const rows = [[{ v: 'เครื่องมือเก็บรวบรวมข้อมูล (iQA-1)', s: 'title' }], []];
    const add = (k, v) => rows.push([{ v: k, s: 'bold' }, { v: v === undefined || v === '' ? '-' : v, s: 'note' }]);
    add('สถานศึกษา', SCHOOL);
    add('ปีการศึกษา', String(year));   // ข้อความ ชิดซ้าย
    add('ระดับ', ind.level);
    add('มาตรฐานการศึกษาของสถานศึกษา', `${ind.code} ${textOf(ind)}`);
    add('ค่าเป้าหมาย', ind.target || '-');
    add('ผู้รับผิดชอบ', ind.owner);
    add('กลุ่มเป้าหมาย', d.target);
    add('วิธีเก็บข้อมูล', (d.methods || []).concat(d.methodOther ? [d.methodOther] : []).join(', '));
    add('ช่วงเวลาเก็บข้อมูล', d.period);
    (extra || []).forEach(([k, v]) => add(k, v));
    add('หลักฐานร่องรอย', d.evidence);
    return { name: 'คำชี้แจง', widths: [30, 90], rows, merges: ['A1:B1'] };
  }

  // ---------- ร้อยละ: ตารางประเมินรายบุคคล (ใช้ทั้งรายห้องและรายชื่อครู) ----------
  // คืน { rows, merges, widths, foot: { total, done, pass, pct } (ตำแหน่งเซลล์), resRange, firstRow, lastRow }
  function personTable(title, sub, people, d, opts) {
    const cols = d.cols || [];
    const lead = opts.lead;            // หัวคอลัมน์ด้านหน้า เช่น ['เลขที่', 'ชื่อ - สกุล'] หรือ ['ที่', 'ชื่อ - สกุล', 'กลุ่มสาระ']
    const calcHeads = d.mode === 'score' ? ['รวม', 'ร้อยละ', 'ผล'] : d.mode === 'rating' ? ['ค่าเฉลี่ย', 'ผล'] : ['จำนวนข้อที่ผ่าน', 'ผล'];
    const c0 = lead.length, cN = c0 + cols.length - 1, width = lead.length + cols.length + calcHeads.length;
    const maxSum = cols.reduce((a, c) => a + (Number(c.max) || 0), 0);
    const rows = [
      [{ v: title, s: 'title' }],
      [{ v: sub, s: 'note' }],
      [{ v: `เกณฑ์ผ่านรายบุคคล: ${passText(d)} · ${howToFill(d)}`, s: 'note' }],
      lead.map(h => ({ v: h, s: 'head' }))
        .concat(cols.map(c => ({ v: d.mode === 'score' && c.max ? `${c.name}\n(${c.max})` : c.name, s: 'head' })))
        .concat(calcHeads.map(h => ({ v: d.mode === 'score' && h === 'รวม' ? `รวม\n(${maxSum})` : h, s: 'head' })))
    ];
    const first = rows.length;
    const list = people.concat(Array.from({ length: opts.extra }, () => null));
    list.forEach((p, i) => {
      const r = first + i;
      const rng = `${R(r, c0)}:${R(r, cN)}`;
      const row = opts.leadCells(p, i).concat(cols.map(() => ({ v: '', s: 'input' })));
      if (d.mode === 'score') {
        const tot = R(r, cN + 1), pct = R(r, cN + 2);
        row.push({ f: `IF(COUNT(${rng})=0,"",SUM(${rng}))`, s: 'calc' },
          { f: `IF(${tot}="","",${tot}/${maxSum || 1}*100)`, s: 'calc2' },
          { f: `IF(${pct}="","",IF(${pct}>=${Number(d.pass) || 0},"ผ่าน","ไม่ผ่าน"))`, s: 'calc', str: true });
      } else if (d.mode === 'rating') {
        const avg = R(r, cN + 1);
        row.push({ f: `IF(COUNT(${rng})=0,"",AVERAGE(${rng}))`, s: 'calc2' },
          { f: `IF(${avg}="","",IF(${avg}>=${Number(d.pass) || 0},"ผ่าน","ไม่ผ่าน"))`, s: 'calc', str: true });
      } else {
        const cnt = R(r, cN + 1);
        row.push({ f: `IF(COUNTA(${rng})=0,"",COUNTIF(${rng},1)+COUNTIF(${rng},"/")+COUNTIF(${rng},"✓"))`, s: 'calc' },
          { f: `IF(${cnt}="","",IF(${cnt}>=${Number(d.pass) || 0},"ผ่าน","ไม่ผ่าน"))`, s: 'calc', str: true });
      }
      rows.push(row);
    });
    const last = first + list.length - 1, resC = width - 1;
    const res = `${R(first, resC)}:${R(last, resC)}`, names = `${R(first, 1)}:${R(last, 1)}`;
    rows.push([]);
    const f = rows.length, lab = 1, val = 2;
    const footRow = (label, cell) => { const row = []; row[lab] = { v: label, s: 'total' }; row[val] = cell; rows.push(row); };
    footRow(opts.totalLabel, { f: `COUNTA(${names})`, s: 'total' });
    footRow('ได้รับการประเมิน', { f: `COUNTIF(${res},"ผ่าน")+COUNTIF(${res},"ไม่ผ่าน")`, s: 'total' });
    footRow('ผ่านเกณฑ์', { f: `COUNTIF(${res},"ผ่าน")`, s: 'total' });
    footRow('ร้อยละที่ผ่านเกณฑ์', { f: `IF(${R(f + 1, val)}=0,"",${R(f + 2, val)}/${R(f + 1, val)}*100)`, s: 'total2' });
    rows.push([]);
    const sig = []; sig[1] = { v: `ลงชื่อ ......................................................... ${opts.signer}`, s: 'normal' }; rows.push(sig);
    const merges = [0, 1, 2].map(r => `A${r + 1}:${C(width - 1)}${r + 1}`);
    const widths = opts.widths.concat(cols.map(() => d.mode === 'score' ? 12 : 10)).concat(calcHeads.map((h, i) => i === calcHeads.length - 1 ? 10 : 11));
    return { rows, merges, widths, heights: { 1: 42, 2: 42, 3: 48 }, foot: { total: [f, val], done: [f + 1, val], pass: [f + 2, val], pct: [f + 3, val] }, resRange: res, first, last };
  }

  function summaryTail(rows, pctCell, target, width) {
    rows.push([]);
    const r1 = rows.length;
    rows.push([{ v: 'ค่าเป้าหมาย (ร้อยละ)', s: 'total' }, { v: target === '' ? '-' : target, s: 'total' }]);
    rows.push([{ v: 'ผลการประเมิน', s: 'total' },
      { f: target === '' ? '""' : `IF(${pctCell}="","",IF(${pctCell}>=${target},"บรรลุค่าเป้าหมาย","ไม่บรรลุค่าเป้าหมาย"))`, s: 'result', str: true }]);
    return r1;
  }

  // ---------- ร้อยละ + นักเรียน ----------
  function studentSheets(ind, d, roster, year) {
    const target = num(ind.target);
    const rooms = [];
    roster.forEach(s => { let r = rooms.find(x => x.room === s.room); if (!r) rooms.push(r = { room: s.room, list: [] }); r.list.push(s); });
    (d.grades || []).forEach(g => { if (!rooms.some(r => r.room.split('/')[0] === g)) rooms.push({ room: g + '/1', list: [], empty: true }); });
    rooms.sort((a, b) => a.room.replace(/\d+/g, n => ('00' + n).slice(-3)) < b.room.replace(/\d+/g, n => ('00' + n).slice(-3)) ? -1 : 1);
    const roomSheets = rooms.map(r => {
      const t = personTable(`แบบเก็บรวบรวมข้อมูล รายห้องเรียน ห้อง ${r.room}`,
        `${ind.code} ${textOf(ind)} · ปีการศึกษา ${year} · ${SCHOOL}`, r.list, d, {
          lead: ['เลขที่', 'ชื่อ - สกุล'], widths: [7, 32], extra: EXTRA_ROWS + (r.empty ? 25 : 0), totalLabel: 'นักเรียนทั้งหมด', signer: 'ครูประจำชั้น / ผู้ประเมิน',
          leadCells: (p, i) => p ? [{ v: p.no || i + 1, s: 'center' }, { v: p.name, s: 'text' }] : [{ v: '', s: 'input' }, { v: '', s: 'inputText' }]
        });
      return Object.assign({ name: roomSheetName(r.room), room: r.room, freeze: 4, landscape: (d.cols || []).length > 5 }, t);
    });
    // สรุปรายชั้น
    const g = [[{ v: 'สรุปผลรายชั้น', s: 'title' }], [{ v: `${ind.code} ${textOf(ind)} · ปีการศึกษา ${year}`, s: 'note' }], [],
      ['ชั้น', 'ห้อง', 'นักเรียนทั้งหมด', 'ได้รับการประเมิน', 'ผ่านเกณฑ์', 'ร้อยละที่ผ่านเกณฑ์'].map(v => ({ v, s: 'head' }))];
    const gradeTotals = [];
    const grades = [...new Set(roomSheets.map(s => s.room.split('/')[0]))];
    grades.forEach(gr => {
      const start = g.length;
      roomSheets.filter(s => s.room.split('/')[0] === gr).forEach(s => {
        const r = g.length;
        g.push([{ v: gr, s: 'center' }, { v: s.room, s: 'center' },
          { f: sref(s.name, ...s.foot.total), s: 'calc' }, { f: sref(s.name, ...s.foot.done), s: 'calc' }, { f: sref(s.name, ...s.foot.pass), s: 'calc' },
          { f: `IF(${R(r, 3)}=0,"",${R(r, 4)}/${R(r, 3)}*100)`, s: 'calc2' }]);
      });
      const end = g.length - 1, r = g.length;
      g.push([{ v: `รวม ${gr}`, s: 'total' }, { v: '', s: 'total' },
        { f: `SUM(${R(start, 2)}:${R(end, 2)})`, s: 'total' }, { f: `SUM(${R(start, 3)}:${R(end, 3)})`, s: 'total' }, { f: `SUM(${R(start, 4)}:${R(end, 4)})`, s: 'total' },
        { f: `IF(${R(r, 3)}=0,"",${R(r, 4)}/${R(r, 3)}*100)`, s: 'total2' }]);
      gradeTotals.push({ grade: gr, row: r });
    });
    const gradeSheet = { name: 'สรุปรายชั้น', widths: [10, 10, 16, 18, 14, 18], rows: g, merges: ['A1:F1', 'A2:F2'], freeze: 4, heights: { 1: 42 } };
    // สรุประดับสถานศึกษา
    const s = [[{ v: 'สรุปผลระดับสถานศึกษา', s: 'title' }], [{ v: `${ind.code} ${textOf(ind)}`, s: 'note' }],
      [{ v: `ปีการศึกษา ${year} · ${SCHOOL} · ผู้รับผิดชอบ ${ind.owner}`, s: 'note' }],
      ['ชั้น', 'นักเรียนทั้งหมด', 'ได้รับการประเมิน', 'ผ่านเกณฑ์', 'ร้อยละที่ผ่านเกณฑ์'].map(v => ({ v, s: 'head' }))];
    const sStart = s.length;
    gradeTotals.forEach(t => {
      const r = s.length;
      s.push([{ v: t.grade, s: 'center' }, { f: sref('สรุปรายชั้น', t.row, 2), s: 'calc' }, { f: sref('สรุปรายชั้น', t.row, 3), s: 'calc' },
        { f: sref('สรุปรายชั้น', t.row, 4), s: 'calc' }, { f: `IF(${R(r, 2)}=0,"",${R(r, 3)}/${R(r, 2)}*100)`, s: 'calc2' }]);
    });
    const sEnd = s.length - 1, tr = s.length;
    s.push([{ v: 'รวมทั้งสถานศึกษา', s: 'total' }, { f: `SUM(${R(sStart, 1)}:${R(sEnd, 1)})`, s: 'total' }, { f: `SUM(${R(sStart, 2)}:${R(sEnd, 2)})`, s: 'total' },
      { f: `SUM(${R(sStart, 3)}:${R(sEnd, 3)})`, s: 'total' }, { f: `IF(${R(tr, 2)}=0,"",${R(tr, 3)}/${R(tr, 2)}*100)`, s: 'total2' }]);
    summaryTail(s, R(tr, 4), target, 5);
    const schoolSheet = { name: 'สรุประดับสถานศึกษา', widths: [24, 18, 18, 14, 18], rows: s, merges: ['A1:E1', 'A2:E2', 'A3:E3'], heights: { 1: 42 } };
    const info = infoSheet(ind, d, year, [
      ['ผู้ถูกประเมิน', 'นักเรียน ชั้น ' + (d.grades || []).join(', ')],
      ['หัวข้อการประเมิน', (d.cols || []).map((c, i) => `${i + 1}) ${c.name}${d.mode === 'score' && c.max ? ` (${c.max} คะแนน)` : ''}`).join('\n')],
      ['เกณฑ์ผ่านรายบุคคล', passText(d)],
      ['วิธีกรอก', howToFill(d) + ' ช่องสีเหลืองอ่อนคือช่องกรอก ช่องสีเขียวระบบคำนวณให้ (ห้ามแก้)'],
      ['วิธีคำนวณ', 'จำนวนผู้ผ่านเกณฑ์ ÷ จำนวนผู้ได้รับการประเมิน × 100 (นับเฉพาะคนที่กรอกผลแล้ว) รวมจากรายห้อง → รายชั้น → ระดับสถานศึกษาโดยอัตโนมัติ']
    ]);
    return [info, schoolSheet, gradeSheet].concat(roomSheets.map(x => ({ name: x.name, widths: x.widths, rows: x.rows, merges: x.merges, freeze: x.freeze, heights: x.heights, landscape: x.landscape })));
  }

  // ---------- ร้อยละ + ครู ----------
  function teacherSheets(ind, d, roster, year) {
    const target = num(ind.target);
    const t = personTable('แบบเก็บรวบรวมข้อมูล รายบุคคล (ครู)', `${ind.code} ${textOf(ind)} · ปีการศึกษา ${year} · ${SCHOOL}`, roster, d, {
      lead: ['ที่', 'ชื่อ - สกุล', 'กลุ่มสาระ / สายชั้น'], widths: [6, 30, 24], extra: 3, totalLabel: 'ครูทั้งหมด', signer: 'ผู้ประเมิน',
      leadCells: (p, i) => p ? [{ v: i + 1, s: 'center' }, { v: p.name, s: 'text' }, { v: p.group, s: 'text' }]
        : [{ v: '', s: 'input' }, { v: '', s: 'inputText' }, { v: '', s: 'inputText' }]
    });
    const sheetName = 'แบบประเมินครู';
    const grpRange = `'${sheetName}'!${R(t.first, 2)}:${R(t.last, 2)}`, res = `'${sheetName}'!${t.resRange}`;
    const groups = [...new Set(roster.map(p => p.group))];
    const s = [[{ v: 'สรุปผลระดับสถานศึกษา', s: 'title' }], [{ v: `${ind.code} ${textOf(ind)}`, s: 'note' }],
      [{ v: `ปีการศึกษา ${year} · ${SCHOOL} · ผู้รับผิดชอบ ${ind.owner}`, s: 'note' }],
      ['กลุ่มสาระ / สายชั้น', 'ครูทั้งหมด', 'ได้รับการประเมิน', 'ผ่านเกณฑ์', 'ร้อยละที่ผ่านเกณฑ์'].map(v => ({ v, s: 'head' }))];
    groups.forEach(gname => {
      const r = s.length, q = `"${String(gname).replace(/"/g, '""')}"`;
      s.push([{ v: gname, s: 'text' }, { f: `COUNTIF(${grpRange},${q})`, s: 'calc' },
        { f: `COUNTIFS(${grpRange},${q},${res},"ผ่าน")+COUNTIFS(${grpRange},${q},${res},"ไม่ผ่าน")`, s: 'calc' },
        { f: `COUNTIFS(${grpRange},${q},${res},"ผ่าน")`, s: 'calc' }, { f: `IF(${R(r, 2)}=0,"",${R(r, 3)}/${R(r, 2)}*100)`, s: 'calc2' }]);
    });
    const tr = s.length;
    s.push([{ v: 'รวมทั้งสถานศึกษา', s: 'total' }, { f: sref(sheetName, ...t.foot.total), s: 'total' }, { f: sref(sheetName, ...t.foot.done), s: 'total' },
      { f: sref(sheetName, ...t.foot.pass), s: 'total' }, { f: `IF(${R(tr, 2)}=0,"",${R(tr, 3)}/${R(tr, 2)}*100)`, s: 'total2' }]);
    summaryTail(s, R(tr, 4), target, 5);
    const info = infoSheet(ind, d, year, [
      ['ผู้ถูกประเมิน', 'ครู (' + roster.length + ' คน)'],
      ['หัวข้อการประเมิน', (d.cols || []).map((c, i) => `${i + 1}) ${c.name}${d.mode === 'score' && c.max ? ` (${c.max} คะแนน)` : ''}`).join('\n')],
      ['เกณฑ์ผ่านรายบุคคล', passText(d)],
      ['วิธีกรอก', howToFill(d) + ' ช่องสีเหลืองอ่อนคือช่องกรอก ช่องสีเขียวระบบคำนวณให้ (ห้ามแก้)'],
      ['วิธีคำนวณ', 'จำนวนครูที่ผ่านเกณฑ์ ÷ จำนวนครูที่ได้รับการประเมิน × 100']
    ]);
    return [info, { name: 'สรุประดับสถานศึกษา', widths: [30, 14, 18, 14, 18], rows: s, merges: ['A1:E1', 'A2:E2', 'A3:E3'], heights: { 1: 42 } },
      { name: sheetName, widths: t.widths, rows: t.rows, merges: t.merges, freeze: 4, heights: t.heights, landscape: (d.cols || []).length > 4 }];
  }

  // ---------- T-Score ----------
  function scoreSheets(ind, d, year) {
    const target = num(ind.target);
    const rows = [[{ v: 'แบบรวบรวมคะแนน (T-Score)', s: 'title' }], [{ v: `${ind.code} ${textOf(ind)}`, s: 'note' }],
      [{ v: `ปีการศึกษา ${year} · ${SCHOOL} · แหล่งข้อมูล: ${d.source || '-'}`, s: 'note' }],
      ['ที่', 'รายการสอบ / ด้าน / วิชา', 'คะแนนเฉลี่ยร้อยละของสถานศึกษา', 'คะแนนมาตรฐาน (T-Score)', 'ค่าเป้าหมาย (T-Score)', 'ผล'].map(v => ({ v, s: 'head' }))];
    for (let i = 0; i < 4; i++) {
      const r = rows.length;
      rows.push([{ v: i + 1, s: 'center' }, { v: i === 0 ? textOf(ind).replace(/^สถานศึกษามีผลคะแนนมาตรฐาน\s*\(T-?Score\)\s*ของ/i, '').replace(/\s*ตั้งแต่.*$/, '') : '', s: i === 0 ? 'wrap' : 'inputText' },
        { v: '', s: 'input' }, { v: '', s: 'input' }, { v: i === 0 ? target : '', s: i === 0 ? 'center' : 'input' },
        { f: `IF(OR(${R(r, 3)}="",${R(r, 4)}=""),"",IF(${R(r, 3)}>=${R(r, 4)},"บรรลุ","ไม่บรรลุ"))`, s: 'calc', str: true }]);
    }
    rows.push([]);
    const sig = []; sig[1] = { v: 'ลงชื่อ ......................................................... ผู้รวบรวมข้อมูล' }; rows.push(sig);
    return [infoSheet(ind, d, year, [['แหล่งข้อมูลผลคะแนน', d.source], ['วิธีกรอก', 'กรอกคะแนนจากรายงานผลการทดสอบในช่องสีเหลืองอ่อน ถ้ามีหลายด้าน/วิชาให้กรอกแถวละรายการ']]),
      { name: 'แบบรวบรวมคะแนน', widths: [6, 46, 18, 18, 16, 12], rows, merges: ['A1:F1', 'A2:F2', 'A3:F3'], heights: { 1: 42, 3: 42 }, landscape: true }];
  }

  // ---------- เชิงคุณภาพ: แบบตรวจสอบรายการ 5 ขั้นตอน ----------
  function qualitySheets(ind, d, year) {
    const scale = QUALITY_SCALES[ind.level] || QUALITY_SCALES['ขั้นพื้นฐาน'];
    const rows = [[{ v: 'แบบตรวจสอบรายการ (Checklist) การดำเนินงาน 5 ขั้นตอน', s: 'title' }],
      [{ v: `${ind.code} ${textOf(ind)}`, s: 'note' }],
      [{ v: `ปีการศึกษา ${year} · ${ind.level} · ${SCHOOL} · ค่าเป้าหมาย ${ind.target || 'ระดับ' + scale[5]} · ผู้รับผิดชอบ ${ind.owner}`, s: 'note' }],
      ['ข้อ', 'การดำเนินการ', 'ดำเนินการแล้ว (✓)', 'ยังไม่ดำเนินการ (✓)', 'หลักฐานยืนยัน', 'หมายเหตุ'].map(v => ({ v, s: 'head' }))];
    const first = rows.length;
    for (let i = 0; i < 5; i++) {
      const it = (d.items || [])[i] || {};
      rows.push([{ v: i + 1, s: 'center' }, { v: it.action || '', s: 'wrap' }, { v: '', s: 'input' }, { v: '', s: 'input' }, { v: it.evidence || '', s: 'inputText' }, { v: '', s: 'inputText' }]);
    }
    const last = rows.length - 1;
    rows.push([]);
    const n = rows.length;
    const lvl = `IF(${R(n, 2)}>=5,"${scale[5]}",IF(${R(n, 2)}=4,"${scale[4]}",IF(${R(n, 2)}=3,"${scale[3]}",IF(${R(n, 2)}=2,"${scale[2]}","${scale[0]}"))))`;
    rows.push([null, { v: 'จำนวนข้อที่ดำเนินการแล้ว', s: 'total' }, { f: `COUNTA(${R(first, 2)}:${R(last, 2)})`, s: 'total' }]);
    rows.push([null, { v: 'ระดับคุณภาพ', s: 'total' }, { f: lvl, s: 'result', str: true }]);
    rows.push([null, { v: 'ผลเทียบค่าเป้าหมาย', s: 'total' }, { f: `IF(${R(n, 2)}>=5,"บรรลุค่าเป้าหมาย","ไม่บรรลุค่าเป้าหมาย")`, s: 'result', str: true }]);
    rows.push([]);
    const noteRow = rows.length;
    rows.push([null, { v: `เกณฑ์: ${[5, 4, 3, 2].map(k => k + ' ข้อ = ' + scale[k]).join(', ')}, 0–1 ข้อ = ${scale[0]}`, s: 'note' }]);
    rows.push([]);
    const s1 = []; s1[1] = { v: 'ลงชื่อ ......................................................... ผู้รับผิดชอบ' }; rows.push(s1);
    const s2 = []; s2[1] = { v: 'ลงชื่อ ......................................................... ผู้ตรวจสอบ' }; rows.push(s2);
    const heights = { 1: 42, 2: 42 };
    for (let r = first; r <= last; r++) heights[r] = 48;   // แถวสูงพอเขียนด้วยมือ
    return [{ name: 'แบบตรวจสอบรายการ', widths: [6, 50, 16, 16, 34, 18], rows, merges: ['A1:F1', 'A2:F2', 'A3:F3', `B${noteRow + 1}:F${noteRow + 1}`], heights, landscape: true }];
  }

  // ---------- ผลสัมฤทธิ์รายวิชา ----------
  // ระดับดีขึ้นไป = ผลการเรียน 3 ขึ้นไป (3, 3.5, 4) ร้อยละ = จำนวนผลการเรียน 3 ขึ้นไปทุกรายวิชา ÷ จำนวนผลการเรียนทั้งหมด × 100
  const ACH_GRADES = ['4', '3.5', '3', '2.5', '2', '1.5', '1', '0'];
  const ACH_GOOD = 3;                                   // 3 คอลัมน์แรก (4, 3.5, 3) = ระดับดีขึ้นไป
  const subjLabel = x => x.code + ' ' + x.name + ((x.rooms || []).length ? ` (${x.rooms.join(', ')})` : '');
  const subjectsByGrade = subjects => {
    const out = [];
    (subjects || []).forEach(x => { let g = out.find(o => o.grade === x.grade); if (!g) out.push(g = { grade: x.grade, list: [] }); g.list.push(x); });
    return out;
  };
  function achievementSheets(ind, d, roster, year) {
    const target = num(ind.target);
    const byGrade = subjectsByGrade(d.subjects);
    // ห้องและจำนวนนักเรียนจากรายชื่อ (ชั้นที่ไม่มีรายชื่อ → ห้อง /1 ว่าง)
    const roomKey = r => r.replace(/\d+/g, n => ('00' + n).slice(-3));
    const rooms = {};
    (roster || []).forEach(p => { rooms[p.room] = (rooms[p.room] || 0) + 1; });
    const roomsOf = g => {
      const list = Object.keys(rooms).filter(r => r.split('/')[0] === g).sort((a, b) => roomKey(a) < roomKey(b) ? -1 : 1);
      return list.length ? list.map(r => ({ room: r, n: rooms[r] })) : [{ room: g + '/1', n: '' }];
    };
    // คอลัมน์แผ่นรายชั้น: 0 ห้อง, 1 รหัสวิชา, 2 ชื่อวิชา, 3 นักเรียน, 4–11 ระดับผลการเรียน, 12 รวม, 13 3 ขึ้นไป, 14 ร้อยละ, 15 ตรวจ
    const G0 = 4, G1 = G0 + ACH_GRADES.length - 1, TOT = G1 + 1, GOOD = TOT + 1, PCT = GOOD + 1, CHK = PCT + 1;
    const gradeSheets = byGrade.map(({ grade, list }) => {
      const rows = [
        [{ v: `แบบรวบรวมผลสัมฤทธิ์ทางการเรียน ชั้น ${grade}`, s: 'title' }],
        [{ v: `${ind.code} ${textOf(ind)} · ปีการศึกษา ${year} · ${SCHOOL}`, s: 'note' }],
        [{ v: 'กรอกจำนวนนักเรียนตามระดับผลการเรียนรายวิชา (ผลการเรียนรายปี) ในช่องสีเหลืองอ่อน · ระดับดีขึ้นไป = ผลการเรียน 3 ขึ้นไป · ช่อง "ตรวจ" เทียบยอดรวมกับจำนวนนักเรียน', s: 'note' }],
        ['ห้อง', 'รหัสวิชา', 'ชื่อวิชา', 'นักเรียน (คน)'].map(v => ({ v, s: 'head' }))
          .concat([{ v: 'จำนวนนักเรียนตามระดับผลการเรียน', s: 'head' }], ACH_GRADES.slice(1).map(() => ({ v: '', s: 'head' })))
          .concat(['รวม', 'ระดับ 3 ขึ้นไป', 'ร้อยละ 3 ขึ้นไป', 'ตรวจ'].map(v => ({ v, s: 'head' }))),
        [0, 1, 2, 3].map(() => ({ v: '', s: 'head' })).concat(ACH_GRADES.map(v => ({ v, s: 'head' }))).concat([0, 1, 2, 3].map(() => ({ v: '', s: 'head' })))
      ];
      const merges = [0, 1, 2].map(r => `A${r + 1}:${C(CHK)}${r + 1}`)
        .concat([0, 1, 2, 3, TOT, GOOD, PCT, CHK].map(c => `${C(c)}4:${C(c)}5`), [`${C(G0)}4:${C(G1)}4`]);
      const subRows = [];
      list.forEach(sub => {
        const start = rows.length;
        // วิชาที่เรียนบางห้อง: เฉพาะห้องที่ระบุ (ห้องที่ไม่มีในรายชื่อได้แถวว่าง)
        const sel = sub.rooms || [];
        const subRooms = sel.length ? sel.map(r => roomsOf(grade).find(x => x.room === r) || { room: r, n: rooms[r] || '' }) : roomsOf(grade);
        subRooms.forEach(rm => {
          const r = rows.length, rng = `${R(r, G0)}:${R(r, G1)}`, tot = R(r, TOT);
          rows.push([{ v: rm.room, s: 'center' }, { v: sub.code, s: 'center' }, { v: sub.name, s: 'text' }, { v: rm.n, s: 'input' }]
            .concat(ACH_GRADES.map(() => ({ v: '', s: 'input' })))
            .concat([{ f: `IF(COUNT(${rng})=0,"",SUM(${rng}))`, s: 'calc' },
              { f: `IF(${tot}="","",SUM(${R(r, G0)}:${R(r, G0 + ACH_GOOD - 1)}))`, s: 'calc' },
              { f: `IF(OR(${tot}="",${tot}=0),"",${R(r, GOOD)}/${tot}*100)`, s: 'calc2' },
              { f: `IF(OR(${tot}="",${R(r, 3)}=""),"",IF(${tot}=${R(r, 3)},"ครบ","ไม่ตรง"))`, s: 'calc', str: true }]));
        });
        const end = rows.length - 1, r = rows.length;
        const sum = c => ({ f: `SUM(${R(start, c)}:${R(end, c)})`, s: 'total' });
        rows.push([{ v: 'รวม', s: 'total' }, { v: sub.code, s: 'total' }, { v: sub.name, s: 'total' }, sum(3)]
          .concat(ACH_GRADES.map((x, k) => sum(G0 + k)))
          .concat([sum(TOT), sum(GOOD), { f: `IF(${R(r, TOT)}=0,"",${R(r, GOOD)}/${R(r, TOT)}*100)`, s: 'total2' }, { v: '', s: 'total' }]));
        subRows.push({ sub, row: r });
      });
      rows.push([]);
      const gr = rows.length;
      const sumSubs = c => ({ f: subRows.map(x => R(x.row, c)).join('+'), s: 'total' });
      rows.push([{ v: `รวมชั้น ${grade}`, s: 'total' }, { v: `${list.length} รายวิชา`, s: 'total' }, { v: '', s: 'total' }, { v: '', s: 'total' }]
        .concat(ACH_GRADES.map((x, k) => sumSubs(G0 + k)))
        .concat([sumSubs(TOT), sumSubs(GOOD), { f: `IF(${R(gr, TOT)}=0,"",${R(gr, GOOD)}/${R(gr, TOT)}*100)`, s: 'total2' }, { v: '', s: 'total' }]));
      merges.push(`${C(1)}${gr + 1}:${C(3)}${gr + 1}`);
      rows.push([]);
      const sig = []; sig[2] = { v: 'ลงชื่อ ......................................................... ผู้รวบรวมข้อมูล', s: 'normal' }; rows.push(sig);
      return { name: grade, grade, totalRow: gr, subRows, rows, merges, freeze: 5, landscape: true, heights: { 1: 42, 2: 42 },
        widths: [9, 10, 24, 9].concat(ACH_GRADES.map(() => 6.5)).concat([8, 9, 10, 8]) };
    });
    // สรุประดับสถานศึกษา: รายชั้น + รายละเอียดรายวิชา
    const s = [[{ v: 'สรุปผลระดับสถานศึกษา', s: 'title' }], [{ v: `${ind.code} ${textOf(ind)}`, s: 'note' }],
      [{ v: `ปีการศึกษา ${year} · ${SCHOOL} · ผู้รับผิดชอบ ${ind.owner}`, s: 'note' }],
      ['ชั้น', 'จำนวนรายวิชา', 'ผลการเรียนทั้งหมด', 'ระดับ 3 ขึ้นไป', 'ร้อยละ 3 ขึ้นไป'].map(v => ({ v, s: 'head' }))];
    const sStart = s.length;
    gradeSheets.forEach(g => {
      const r = s.length;
      s.push([{ v: g.grade, s: 'center' }, { v: g.subRows.length, s: 'center' }, { f: sref(g.name, g.totalRow, TOT), s: 'calc' },
        { f: sref(g.name, g.totalRow, GOOD), s: 'calc' }, { f: `IF(${R(r, 2)}=0,"",${R(r, 3)}/${R(r, 2)}*100)`, s: 'calc2' }]);
    });
    const sEnd = s.length - 1, tr = s.length;
    s.push([{ v: 'รวมทั้งสถานศึกษา', s: 'total' }, { f: `SUM(${R(sStart, 1)}:${R(sEnd, 1)})`, s: 'total' }, { f: `SUM(${R(sStart, 2)}:${R(sEnd, 2)})`, s: 'total' },
      { f: `SUM(${R(sStart, 3)}:${R(sEnd, 3)})`, s: 'total' }, { f: `IF(${R(tr, 2)}=0,"",${R(tr, 3)}/${R(tr, 2)}*100)`, s: 'total2' }]);
    summaryTail(s, R(tr, 4), target, 5);
    s.push([]);
    s.push([{ v: 'รายละเอียดรายวิชา', s: 'bold' }]);
    s.push(['ชั้น', 'รายวิชา', 'ผลการเรียนทั้งหมด', 'ระดับ 3 ขึ้นไป', 'ร้อยละ 3 ขึ้นไป'].map(v => ({ v, s: 'head' })));
    gradeSheets.forEach(g => g.subRows.forEach(x => {
      const r = s.length;
      s.push([{ v: g.grade, s: 'center' }, { v: subjLabel(x.sub), s: 'text' }, { f: sref(g.name, x.row, TOT), s: 'calc' },
        { f: sref(g.name, x.row, GOOD), s: 'calc' }, { f: `IF(${R(r, 2)}=0,"",${R(r, 3)}/${R(r, 2)}*100)`, s: 'calc2' }]);
    }));
    const schoolSheet = { name: 'สรุประดับสถานศึกษา', widths: [24, 30, 18, 16, 16], rows: s, merges: ['A1:E1', 'A2:E2', 'A3:E3'], heights: { 1: 42 } };
    const info = infoSheet(ind, d, year, [
      ['รายวิชาที่ใช้คำนวณ', byGrade.map(g => `${g.grade}: ${g.list.map(subjLabel).join(', ')}`).join('\n') + (byGrade.some(g => g.list.some(x => (x.rooms || []).length)) ? '\n(วงเล็บ = เรียนเฉพาะห้องที่ระบุ ไม่มีวงเล็บ = ทุกห้อง)' : '')],
      ['ระดับดีขึ้นไป', 'ผลการเรียน 3 ขึ้นไป (3, 3.5, 4) ใช้ผลการเรียนรายปี'],
      ['วิธีกรอก', 'แต่ละแผ่นรายชั้น กรอกจำนวนนักเรียนที่ได้ผลการเรียนแต่ละระดับ (4 ถึง 0) ของแต่ละห้องและรายวิชา ในช่องสีเหลืองอ่อน ช่องสีเขียวระบบคำนวณให้ (ห้ามแก้) ช่อง "ตรวจ" ขึ้น "ไม่ตรง" เมื่อยอดรวมไม่เท่าจำนวนนักเรียน'],
      ['วิธีคำนวณ', 'ร้อยละ = จำนวนผลการเรียนระดับ 3 ขึ้นไปของทุกรายวิชาในกลุ่มสาระ ÷ จำนวนผลการเรียนทั้งหมด × 100 รวมจากรายห้อง → รายวิชา → รายชั้น → ระดับสถานศึกษาโดยอัตโนมัติ']
    ]);
    return [info, schoolSheet].concat(gradeSheets.map(g => ({ name: g.name, widths: g.widths, rows: g.rows, merges: g.merges, freeze: g.freeze, heights: g.heights, landscape: true })));
  }

  // ทุกแผ่นล็อกไว้ (ไม่มีรหัสผ่าน) แก้ได้เฉพาะช่องสีเหลืองอ่อน — กันสูตรและหัวตารางถูกแก้โดยไม่ตั้งใจ
  function qa1ToolSheets(o) {
    const { ind, design, roster, year } = o;
    const sheets = ind.type === 'achievement' ? achievementSheets(ind, design, roster || [], year)
      : ind.type === 'quality' ? qualitySheets(ind, design, year)
      : ind.type === 'score' ? scoreSheets(ind, design, year)
      : design.subject === 'teacher' ? teacherSheets(ind, design, roster || [], year) : studentSheets(ind, design, roster || [], year);
    return sheets.map(sh => Object.assign(sh, { protect: true }));
  }

  // ---------- รายงานการออกแบบเครื่องมือ (HTML ขนาด A4 กว้าง 794px) สำหรับแปลงเป็น PDF 1 หน้า ----------
  // o: { ind, design, year, logo (data URL), standardName, status, savedAt, submittedAt }
  const TYPE_LABEL = { percent: 'ร้อยละ', score: 'T-Score', quality: 'เชิงคุณภาพ', achievement: 'ผลสัมฤทธิ์รายวิชา' };
  const MODE_LABEL = { score: 'คะแนน', rating: 'ระดับคุณภาพ', check: 'ผ่าน/ไม่ผ่าน รายข้อ' };
  function qa1ReportHtml(o) {
    const { ind, year } = o, d = o.design || {};
    const e = v => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const std = String(ind.code).split('.')[0];
    const scale = QUALITY_SCALES[ind.level] || QUALITY_SCALES['ขั้นพื้นฐาน'];
    const th = 'border:1px solid #94a3b8;padding:4px 8px;background:#e2e8f0;font-weight:700;text-align:center';
    const td = 'border:1px solid #94a3b8;padding:4px 8px;vertical-align:top';
    const row = (k, v) => `<tr><td style="${td};width:168px;font-weight:700;background:#f8fafc;white-space:nowrap">${k}</td><td style="${td}">${v || '-'}</td></tr>`;
    const methods = (d.methods || []).filter(m => m !== 'อื่น ๆ').concat(d.methodOther ? [d.methodOther] : []).join(', ');
    let detail = '';
    if (ind.type === 'percent') {
      const cols = d.cols || [];
      const sub = `<table style="border-collapse:collapse;width:100%;margin-top:4px"><tr><th style="${th};width:40px">ที่</th><th style="${th}">หัวข้อการประเมิน</th>${d.mode === 'score' ? `<th style="${th};width:90px">คะแนนเต็ม</th>` : ''}</tr>` +
        cols.map((c, i) => `<tr><td style="${td};text-align:center">${i + 1}</td><td style="${td}">${e(c.name)}</td>${d.mode === 'score' ? `<td style="${td};text-align:center">${e(c.max)}</td>` : ''}</tr>`).join('') + '</table>';
      detail = row('รูปแบบการให้คะแนน', e(MODE_LABEL[d.mode] || '-') + (d.mode === 'rating' ? ` ${e(d.scale)} ระดับ (${(RATING_LABELS[d.scale] || []).map((l, i) => (i + 1) + ' = ' + l).join(', ')})` : '')) +
        row('หัวข้อการประเมิน', sub) +
        row('เกณฑ์รายบุคคล', e(d.pass ? passText(d) : '-')) +
        row('วิธีคำนวณ', `จำนวน${d.subject === 'teacher' ? 'ครู' : (ind.level === 'ปฐมวัย' ? 'เด็ก' : 'ผู้เรียน')}ที่ผ่านเกณฑ์ ÷ จำนวนที่ได้รับการประเมิน × 100`);
    } else if (ind.type === 'achievement') {
      const byGrade = subjectsByGrade(o.subjects || d.subjects);
      detail = row('รายวิชาที่ใช้คำนวณ', byGrade.length ? `<table style="border-collapse:collapse;width:100%;margin-top:4px"><tr><th style="${th};width:56px">ชั้น</th><th style="${th}">รายวิชา</th></tr>` +
          byGrade.map(g => `<tr><td style="${td};text-align:center">${e(g.grade)}</td><td style="${td}">${g.list.map(x => e(subjLabel(x))).join(', ')}</td></tr>`).join('') + '</table>' : '-') +
        row('ระดับดีขึ้นไป', 'ผลการเรียน 3 ขึ้นไป (3, 3.5, 4) ผลการเรียนรายปี') +
        row('วิธีคำนวณ', 'จำนวนผลการเรียนระดับ 3 ขึ้นไปของทุกรายวิชาในกลุ่มสาระ ÷ จำนวนผลการเรียนทั้งหมด × 100');
    } else if (ind.type === 'score') {
      detail = row('แหล่งข้อมูลผลคะแนน', e(d.source));
    } else {
      const items = d.items || [];
      detail = row('เกณฑ์การดำเนินงาน', `<table style="border-collapse:collapse;width:100%;margin-top:4px"><tr><th style="${th};width:40px">ข้อ</th><th style="${th}">การดำเนินการ</th><th style="${th};width:36%">หลักฐานยืนยัน</th></tr>` +
        [0, 1, 2, 3, 4].map(i => `<tr><td style="${td};text-align:center">${i + 1}</td><td style="${td}">${e((items[i] || {}).action)}</td><td style="${td}">${e((items[i] || {}).evidence)}</td></tr>`).join('') +
        `</table><div style="margin-top:4px;font-size:13px">เกณฑ์: ${[5, 4, 3, 2].map(k => k + ' ข้อ = ' + scale[k]).join(', ')}, 0–1 ข้อ = ${scale[0]}</div>`);
    }
    const toolName = ind.type === 'achievement' ? 'แบบรวบรวมผลสัมฤทธิ์ทางการเรียนรายวิชา (รายห้อง / รายชั้น / ระดับสถานศึกษา)'
      : ind.type === 'quality' ? 'แบบตรวจสอบรายการ (Checklist) การดำเนินงาน 5 ขั้นตอน'
      : ind.type === 'score' ? 'แบบรวบรวมคะแนน (T-Score)'
      : d.subject === 'teacher' ? 'แบบเก็บรวบรวมข้อมูลรายบุคคล (ครู) และสรุประดับสถานศึกษา'
      : 'แบบเก็บรวบรวมข้อมูล 3 ระดับ (รายห้องเรียน / รายชั้น / ระดับสถานศึกษา)';
    const files = (d.tools || []).filter(t => t.name || t.url).map(t => e(t.name || 'ไฟล์แนบ'));
    const chip = (t, bg, fg) => `<span style="display:inline-block;padding:1px 10px;border-radius:999px;background:${bg};color:${fg};font-size:13px;font-weight:700;margin-right:6px">${t}</span>`;
    const now = new Date();
    return `<div style="width:794px;min-height:1123px;box-sizing:border-box;padding:44px 56px 36px;background:#fff;color:#0f172a;font-family:Sarabun,'TH Sarabun New',Tahoma,sans-serif;font-size:15px;line-height:1.5">
      <div style="display:flex;align-items:center;gap:18px;border-bottom:3px solid #f59e0b;padding-bottom:12px">
        ${o.logo ? `<img src="${o.logo}" style="width:78px;height:78px;object-fit:contain">` : ''}
        <div><div style="font-size:24px;font-weight:700;line-height:1.3">รายงานการออกแบบเครื่องมือ (iQA-1)</div>
          <div style="font-size:16px">การประกันคุณภาพภายในสถานศึกษา ปีการศึกษา ${e(year)}</div>
          <div style="font-size:15px;color:#475569">${SCHOOL}</div></div>
      </div>
      <div style="margin:14px 0 10px;padding:10px 14px;border-radius:10px;background:#f1f5f9">
        <div style="font-size:14px;color:#475569">${e(ind.level)} · มาตรฐานที่ ${e(std)} ${e(o.standardName || '')}</div>
        <div style="font-size:17px;font-weight:700;margin:2px 0 6px">${e(ind.code)} ${e(textOf(ind))}</div>
        ${chip(e(TYPE_LABEL[ind.type] || ''), '#e0e7ff', '#3730a3')}${ind.target ? chip('ค่าเป้าหมาย ' + e(ind.target), '#dcfce7', '#166534') : ''}${chip('ผู้รับผิดชอบ ' + e(ind.owner), '#fef3c7', '#92400e')}
      </div>
      <table style="border-collapse:collapse;width:100%">
        ${row('กลุ่มเป้าหมาย', e(d.target))}
        ${row('วิธีเก็บข้อมูล', e(methods))}
        ${detail}
        ${row('เครื่องมือ', toolName + (files.length ? `<div style="font-size:13px;color:#475569">ไฟล์แนบเพิ่มเติม: ${files.join(', ')}</div>` : ''))}
        ${row('ช่วงเวลาเก็บข้อมูล', e(d.period))}
        ${row('หลักฐานร่องรอย', e(d.evidence))}
      </table>
      <div style="display:flex;justify-content:flex-end;margin-top:34px">
        <div style="text-align:center;min-width:300px;line-height:1.8">
          <div>ลงชื่อ ...............................................................</div>
          <div>(${e(ind.owner)})</div>
          <div>คณะทำงานมาตรฐาน ${e(ind.code)}</div>
        </div>
      </div>
      <div style="margin-top:22px;border-top:1px solid #e2e8f0;padding-top:6px;font-size:12px;color:#64748b;display:flex;justify-content:space-between">
        <span>สถานะ: ${e(o.status || '-')}${o.submittedAt ? ' · ส่งเมื่อ ' + e(o.submittedAt) : ''}${o.savedAt ? ' · บันทึกล่าสุด ' + e(o.savedAt) : ''}</span>
        <span>พิมพ์จากระบบ WeM ${now.toLocaleDateString('th-TH', { year: 'numeric', month: 'short', day: 'numeric' })}</span>
      </div>
    </div>`;
  }

  root.qa1ReportHtml = qa1ReportHtml;
  root.qa1ToolSheets = qa1ToolSheets;
  root.qa1SubjectsByGrade = subjectsByGrade;
  root.QA1_RATING_LABELS = RATING_LABELS;
})(typeof window !== 'undefined' ? window : globalThis);
