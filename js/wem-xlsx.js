// ==========================================
// WeM: สร้างไฟล์ Excel (.xlsx) ที่หน้าเว็บ มีสูตร เส้นตาราง สีพื้น และฟอนต์ TH SarabunPSK
// ------------------------------------------
// ต้องมี JSZip ก่อน (หน้าเว็บโหลดจาก cdnjs เมื่อกดดาวน์โหลดครั้งแรก — ดู wemXlsxDownload)
//   const blob = await wemXlsx([{ name: 'แผ่น1', widths: [8, 30], rows: [['หัว', { v: 1 }], [null, { f: 'SUM(B1:B1)', s: 'calc' }]] }]);
// แผ่นงาน: { name, widths: [ความกว้างคอลัมน์], rows: [[เซลล์]], merges: ['A1:F1'], freeze: แถวที่ตรึง (เช่น 4), landscape }
// เซลล์: null | ข้อความ | ตัวเลข | { v: ค่า, f: 'สูตรไม่มีเครื่องหมาย =', s: ชื่อรูปแบบ }
// รูปแบบ (s): title, note, head, text, wrap, center, num, calc, calc2 (ทศนิยม 2), total, total2, result,
//   input (ช่องกรอกกึ่งกลาง), inputText (ช่องกรอกชิดซ้าย)
// สูตรจะถูกคำนวณเมื่อเปิดไฟล์ (fullCalcOnLoad)
// protect: true = ล็อกแผ่นงาน (ไม่มีรหัสผ่าน) แก้ได้เฉพาะช่อง input / inputText ยังปรับความกว้างคอลัมน์/ความสูงแถวได้
// ข้อความยาวเกินช่องในเซลล์บรรทัดเดียวจะย่อให้พอดี (shrinkToFit) ส่วน head / note / wrap ตัดขึ้นบรรทัดใหม่
// ==========================================
(function (root) {
  const STYLES = ['normal', 'title', 'note', 'head', 'text', 'center', 'num', 'calc', 'calc2', 'total', 'total2', 'result', 'input', 'bold', 'wrap', 'inputText'];
  const UNLOCKED = ['input', 'inputText'];
  // fontId, fillId, borderId, numFmtId, align
  const XF = {
    normal: [0, 0, 0, 0, ''], title: [2, 0, 0, 0, '<alignment vertical="center"/>'], note: [0, 0, 0, 0, '<alignment wrapText="1" vertical="top"/>'],
    head: [1, 2, 1, 0, '<alignment horizontal="center" vertical="center" wrapText="1"/>'],
    text: [0, 0, 1, 0, '<alignment vertical="center" shrinkToFit="1"/>'], center: [0, 0, 1, 0, '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'],
    num: [0, 0, 1, 0, '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'],
    calc: [0, 3, 1, 0, '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'], calc2: [0, 3, 1, 2, '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'],
    total: [1, 4, 1, 0, '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'], total2: [1, 5, 1, 2, '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'],
    result: [1, 5, 1, 0, '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'], input: [0, 6, 1, 0, '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'],
    bold: [1, 0, 0, 0, ''], wrap: [0, 0, 1, 0, '<alignment vertical="center" wrapText="1"/>'],
    inputText: [0, 6, 1, 0, '<alignment vertical="center" shrinkToFit="1"/>']
  };
  const FONT = 'TH SarabunPSK';
  const esc = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  const colName = n => { let s = ''; n++; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const ref = (r, c) => colName(c) + (r + 1);   // r, c เริ่มที่ 0
  const safeName = (n, used) => {
    let s = String(n || 'Sheet').replace(/[\[\]\*\?\/\\:]/g, '-').slice(0, 31) || 'Sheet';
    let k = 2, base = s;
    while (used.has(s)) s = (base.slice(0, 28) + ' (' + (k++) + ')');
    used.add(s);
    return s;
  };

  function sheetXml(sh) {
    const cols = (sh.widths || []).map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('');
    const rows = (sh.rows || []).map((row, r) => {
      if (!row) return '';
      const cells = row.map((cell, c) => {
        if (cell === null || cell === undefined || cell === '') return '';
        const o = (typeof cell === 'object') ? cell : { v: cell };
        const s = STYLES.indexOf(o.s || (typeof o.v === 'number' ? 'num' : 'normal'));
        const at = ` r="${ref(r, c)}" s="${s < 0 ? 0 : s}"`;
        if (o.f) return `<c${at}${o.str ? ' t="str"' : ''}><f>${esc(o.f)}</f></c>`;
        if (o.v === undefined || o.v === null || o.v === '') return `<c${at}/>`;
        if (typeof o.v === 'number' && isFinite(o.v)) return `<c${at}><v>${o.v}</v></c>`;
        return `<c${at} t="inlineStr"><is><t xml:space="preserve">${esc(o.v)}</t></is></c>`;
      }).join('');
      const ht = sh.heights && sh.heights[r] ? ` ht="${sh.heights[r]}" customHeight="1"` : '';
      return `<row r="${r + 1}"${ht}>${cells}</row>`;
    }).join('');
    const pane = sh.freeze ? `<sheetViews><sheetView workbookViewId="0"><pane ySplit="${sh.freeze}" topLeftCell="A${sh.freeze + 1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`
      : '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
    const merges = (sh.merges || []).length ? `<mergeCells count="${sh.merges.length}">${sh.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : '';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' + pane + '<sheetFormatPr defaultRowHeight="21"/>' + (cols ? `<cols>${cols}</cols>` : '') + `<sheetData>${rows}</sheetData>` +
      (sh.protect ? '<sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0"/>' : '') + merges +
      '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>' +
      `<pageSetup paperSize="9" orientation="${sh.landscape ? 'landscape' : 'portrait'}" fitToWidth="1" fitToHeight="0"/>` +
      '</worksheet>';
  }

  function stylesXml() {
    const fonts = [`<font><sz val="16"/><name val="${FONT}"/></font>`, `<font><b/><sz val="16"/><name val="${FONT}"/></font>`, `<font><b/><sz val="20"/><name val="${FONT}"/></font>`];
    const fill = c => `<fill><patternFill patternType="solid"><fgColor rgb="FF${c}"/><bgColor indexed="64"/></patternFill></fill>`;
    const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>',
      fill('D9E2F3'), fill('E2EFDA'), fill('F2F2F2'), fill('C6EFCE'), fill('FFF9E6')];
    const side = '<{t} style="thin"><color rgb="FF808080"/></{t}>';
    const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>',
      '<border>' + ['left', 'right', 'top', 'bottom'].map(t => side.replace(/\{t\}/g, t)).join('') + '<diagonal/></border>'];
    const xfs = STYLES.map(n => { const [f, fi, b, nf, al] = XF[n];
      const open = UNLOCKED.indexOf(n) !== -1;   // ช่องกรอก = ไม่ล็อก
      const inner = (al || '') + (open ? '<protection locked="0"/>' : '');
      return `<xf numFmtId="${nf}" fontId="${f}" fillId="${fi}" borderId="${b}" xfId="0"${f ? ' applyFont="1"' : ''}${fi ? ' applyFill="1"' : ''}${b ? ' applyBorder="1"' : ''}${nf ? ' applyNumberFormat="1"' : ''}${al ? ' applyAlignment="1"' : ''}${open ? ' applyProtection="1"' : ''}${inner ? '>' + inner + '</xf>' : '/>'}`; });
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills>` +
      `<borders count="${borders.length}">${borders.join('')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  }

  async function wemXlsx(sheets) {
    const JSZipLib = root.JSZip;
    if (!JSZipLib) throw new Error('ยังไม่ได้โหลด JSZip');
    const zip = new JSZipLib();
    const used = new Set();
    const named = sheets.map(sh => Object.assign({}, sh, { name: safeName(sh.name, used) }));
    zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      named.map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
      '</Types>');
    zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets>' + named.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') + '</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>');
    zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      named.map((s, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
      `<Relationship Id="rId${named.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
    zip.file('xl/styles.xml', stylesXml());
    named.forEach((s, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s)));
    return zip.generateAsync({ type: root.document ? 'blob' : 'nodebuffer', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  // โหลด JSZip (ครั้งแรก) → สร้างไฟล์ → ดาวน์โหลด
  async function wemXlsxDownload(sheets, filename) {
    if (!root.JSZip) {
      await new Promise((ok, fail) => {
        const sc = document.createElement('script');
        sc.src = 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js';
        sc.onload = ok; sc.onerror = () => fail(new Error('โหลดตัวสร้างไฟล์ไม่สำเร็จ ตรวจสอบอินเทอร์เน็ตแล้วลองใหม่'));
        document.head.appendChild(sc);
      });
    }
    const blob = await wemXlsx(sheets);
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = String(filename || 'WeM').replace(/[\\/:*?"<>|]/g, '-') + '.xlsx';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }

  root.wemXlsx = wemXlsx;
  root.wemXlsxDownload = wemXlsxDownload;
  root.wemXlsxRef = ref;
  root.wemXlsxCol = colName;
})(typeof window !== 'undefined' ? window : globalThis);
