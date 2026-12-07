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
    add('ปีการศึกษา', year);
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
          leadCells: (p, i) => [{ v: p ? (p.no || i + 1) : '', s: 'center' }, { v: p ? p.name : '', s: 'text' }]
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
      leadCells: (p, i) => [{ v: p ? i + 1 : '', s: 'center' }, { v: p ? p.name : '', s: 'text' }, { v: p ? p.group : '', s: 'text' }]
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
      rows.push([{ v: i + 1, s: 'center' }, { v: i === 0 ? textOf(ind).replace(/^สถานศึกษามีผลคะแนนมาตรฐาน\s*\(T-?Score\)\s*ของ/i, '').replace(/\s*ตั้งแต่.*$/, '') : '', s: 'text' },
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
      rows.push([{ v: i + 1, s: 'center' }, { v: it.action || '', s: 'text' }, { v: '', s: 'input' }, { v: '', s: 'input' }, { v: it.evidence || '', s: 'text' }, { v: '', s: 'text' }]);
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

  function qa1ToolSheets(o) {
    const { ind, design, roster, year } = o;
    if (ind.type === 'quality') return qualitySheets(ind, design, year);
    if (ind.type === 'score') return scoreSheets(ind, design, year);
    return design.subject === 'teacher' ? teacherSheets(ind, design, roster || [], year) : studentSheets(ind, design, roster || [], year);
  }

  root.qa1ToolSheets = qa1ToolSheets;
  root.QA1_RATING_LABELS = RATING_LABELS;
})(typeof window !== 'undefined' ? window : globalThis);
