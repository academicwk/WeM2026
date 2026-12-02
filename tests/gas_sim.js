// ==========================================
// ระบบจำลอง Google Apps Script แบบละเอียด (Sheet, Drive, Docs, เวลา)
// ใช้รันโค้ดใน gas/ ด้วย Node เพื่อเทียบผลลัพธ์ก่อน/หลังแก้โค้ด
// ทุกอย่างกำหนดผลได้แน่นอน (id ไฟล์, uuid, เวลา) เพื่อให้เทียบกันได้ทุกตัวอักษร
// ==========================================
const fs = require('fs'), vm = require('vm'), crypto = require('crypto'), path = require('path');

const toSigned = buf => Array.from(buf).map(b => b > 127 ? b - 256 : b);
const toBuf = v => Array.isArray(v) ? Buffer.from(v.map(b => b & 0xff)) : Buffer.from(String(v), 'utf8');
const FIXED_NOW = Date.UTC(2026, 10, 29, 3, 0, 0);

function createSim(gasDir, initialSheets, opts = {}) {
  const sheets = {};
  const drive = { folders: {}, files: {}, seq: 0, log: [] };
  const props = {}, cache = {};
  let uuidSeq = 0;

  // ---------- Sheet ----------
  const makeSheet = (name, rows) => {
    const sheet = {
      _name: name, _rows: rows.map(r => r.slice()), _frozen: 0,
      getName: () => name,
      getDataRange() {
        const w = Math.max(1, ...sheet._rows.map(r => r.length));
        return { getValues: () => sheet._rows.length ? sheet._rows.map(r => Array.from({ length: w }, (_, i) => r[i] === undefined ? '' : r[i])) : [['']] };
      },
      getRange(a, c, nr = 1, nc = 1) {
        if (typeof a === 'string') return { setBackground() { return this; }, setFontWeight() { return this; } };
        const r = a;
        return {
          setValue(v) { while (sheet._rows.length < r) sheet._rows.push([]); sheet._rows[r - 1][c - 1] = v; return this; },
          setValues(vals) { vals.forEach((row, i) => { while (sheet._rows.length < r + i) sheet._rows.push([]); row.forEach((v, j) => { sheet._rows[r - 1 + i][c - 1 + j] = v; }); }); return this; },
          getValues() { return Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => { const v = (sheet._rows[r - 1 + i] || [])[c - 1 + j]; return v === undefined ? '' : v; })); },
          setBackground() { return this; }, setFontWeight() { return this; }
        };
      },
      appendRow(row) { sheet._rows.push(row.slice()); return sheet; },
      deleteRow(r) { sheet._rows.splice(r - 1, 1); },
      getLastRow: () => sheet._rows.length,
      getLastColumn: () => Math.max(0, ...sheet._rows.map(r => r.length)),
      setFrozenRows(n) { sheet._frozen = n; }
    };
    return sheet;
  };
  Object.entries(initialSheets).forEach(([n, rows]) => { sheets[n] = makeSheet(n, rows); });
  const spreadsheet = {
    getSheetByName: n => sheets[n] || null,
    insertSheet: n => (sheets[n] = makeSheet(n, []))
  };

  // ---------- Blob ----------
  const makeBlob = (bytes, mime, name) => {
    const blob = { _bytes: bytes, _mime: mime, _name: name,
      getDataAsString: () => toBuf(bytes).toString('utf8'),
      setName(n) { blob._name = n; return blob; }, getName: () => blob._name };
    return blob;
  };

  // ---------- Drive / Docs ----------
  const newId = () => 'id' + String(++drive.seq).padStart(4, '0');
  const makeFile = (folderName, blob) => {
    const id = newId();
    const f = drive.files[id] = { id, folder: folderName, name: blob._name, mime: blob._mime, content: toBuf(blob._bytes).toString('base64'), trashed: false };
    drive.log.push(['createFile', folderName, f.name, f.mime]);
    return fileApi(id);
  };
  const fileApi = id => ({
    getId: () => id,
    getName: () => drive.files[id].name,
    setName(n) { drive.files[id].name = n; return this; },
    setTrashed(t) { drive.files[id].trashed = t; drive.log.push(['trash', drive.files[id].name]); return this; },
    getBlob: () => makeBlob(Buffer.from(drive.files[id].content, 'base64').length ? toSigned(Buffer.from(drive.files[id].content, 'base64')) : [], drive.files[id].mime, drive.files[id].name),
    getAs(mime) {
      const f = drive.files[id];
      const text = f.doc ? f.doc.text + (f.doc.images.length ? '\n[images:' + f.doc.images.join('|') + ']' : '') : '';
      return makeBlob(toSigned(Buffer.from(text, 'utf8')), mime, f.name + '.pdf');
    },
    makeCopy(name, folder) {
      const src = drive.files[id];
      if (!src) throw new Error('No item with the given ID could be found: ' + id);
      const nid = newId();
      drive.files[nid] = { id: nid, folder: folder._name, name, mime: 'doc', content: '', trashed: false, doc: { text: src.templateText, images: [] } };
      drive.log.push(['copy', id, name, folder._name]);
      return fileApi(nid);
    }
  });
  const folderApi = name => ({
    _name: name,
    setSharing() { drive.log.push(['share', name]); },
    createFile: blob => makeFile(name, blob)
  });
  // เทมเพลตเอกสาร (Google Docs) ที่โค้ดอ้างถึงด้วย ID
  (opts.templates || []).forEach(t => { drive.files[t.id] = { id: t.id, folder: '(templates)', name: t.id, mime: 'doc', content: '', trashed: false, templateText: t.text }; });

  const DriveApp = {
    Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK' }, Permission: { VIEW: 'VIEW' },
    getFoldersByName(n) { let used = false; return { hasNext: () => !used && !!drive.folders[n], next: () => { used = true; return folderApi(n); } }; },
    createFolder(n) { drive.folders[n] = true; drive.log.push(['createFolder', n]); return folderApi(n); },
    getFileById(id) { if (!drive.files[id]) throw new Error('No item with the given ID could be found: ' + id); return fileApi(id); }
  };
  const DocumentApp = {
    openById(id) {
      const d = drive.files[id].doc;
      const body = {
        replaceText(pat, val) { d.text = d.text.split(pat).join(String(val)); return body; },
        findText(tag) {
          if (d.text.indexOf(tag) === -1) return null;
          return { getElement: () => ({
            getParent: () => ({ asParagraph: () => ({ insertInlineImage: (i, blob) => { d.images.push(tag + '=' + toBuf(blob._bytes).toString('base64').slice(0, 12)); let w = 600, h = 400; return { getWidth: () => w, getHeight: () => h, setWidth(x) { w = x; d.images.push('w' + x); }, setHeight(x) { h = x; d.images.push('h' + x); } }; } }) }),
            removeFromParent: () => { d.text = d.text.replace(tag, ''); }
          }) };
        }
      };
      return { getBody: () => body, saveAndClose() { drive.log.push(['saveDoc', id]); } };
    }
  };

  // ---------- เวลา (คงที่) ----------
  class FixedDate extends Date {
    constructor(...a) { if (a.length === 0) super(FIXED_NOW); else super(...a); }
    static now() { return FIXED_NOW; }
  }

  const ctx = {
    console: { log() {}, error() {} }, Date: FixedDate, JSON, Math, String, Number, Array, Object, isNaN, parseInt, Error,
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (alg, v) => toSigned(crypto.createHash('sha256').update(toBuf(v)).digest()),
      computeHmacSha256Signature: (v, k) => toSigned(crypto.createHmac('sha256', toBuf(k)).update(toBuf(v)).digest()),
      base64EncodeWebSafe: v => toBuf(v).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      base64DecodeWebSafe: s => toSigned(Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64')),
      base64Decode: s => { if (typeof s !== 'string') throw new Error('Invalid argument: base64'); return toSigned(Buffer.from(s, 'base64')); },
      newBlob: (bytes, mime, name) => makeBlob(bytes, mime, name),
      getUuid: () => 'uuid-' + String(++uuidSeq).padStart(4, '0')
    },
    MimeType: { PDF: 'application/pdf', JPEG: 'image/jpeg' },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] ?? null, setProperty: (k, v) => { props[k] = v; } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, waitLock: () => {}, releaseLock: () => {} }) },
    CacheService: { getScriptCache: () => ({ get: k => cache[k] ?? null, put: (k, v) => { cache[k] = v; }, remove: k => { delete cache[k]; } }) },
    SpreadsheetApp: { openById: () => spreadsheet, getActiveSpreadsheet: () => spreadsheet, flush() {} },
    ContentService: { MimeType: { JSON: 'json', TEXT: 'text' }, createTextOutput: t => ({ _t: t, setMimeType() { return this; } }) },
    DriveApp, DocumentApp, Logger: { log() {} }
  };
  vm.createContext(ctx);
  // โหลดทีละไฟล์ตามลำดับตัวอักษร เหมือนที่ clasp ส่งเข้า Apps Script
  // (ถ้าโค้ดระดับบนสุดของไฟล์หนึ่งเรียกฟังก์ชันในไฟล์ที่โหลดทีหลัง จะ error เหมือนของจริง)
  const files = fs.readdirSync(gasDir).filter(f => f.endsWith('.gs')).sort();
  // opts.concat = รวมเป็นไฟล์เดียวก่อนโหลด (ใช้กับโค้ดรุ่นเก่าที่ยังพึ่งลำดับไฟล์ใน Apps Script)
  if (opts.concat) vm.runInContext(files.map(f => fs.readFileSync(path.join(gasDir, f), 'utf8')).join('\n'), ctx);
  else files.forEach(f => vm.runInContext(fs.readFileSync(path.join(gasDir, f), 'utf8'), ctx, { filename: f }));
  vm.runInContext('globalThis.__api = { processAction, setupSecurity, doPost };', ctx);

  // เรียกแบบเดียวกับหน้าเว็บ: ผ่าน doPost
  const post = (payload) => JSON.parse(ctx.__api.doPost({ postData: { contents: JSON.stringify(payload) } })._t);
  return { api: ctx.__api, post, sheets, drive, props };
}

module.exports = { createSim, FIXED_NOW };
