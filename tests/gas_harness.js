// จำลองบริการของ Google Apps Script เพื่อทดสอบโค้ดใน gas/ ด้วย Node
const fs = require('fs'), vm = require('vm'), crypto = require('crypto'), path = require('path');
const toSigned = buf => Array.from(buf).map(b => b > 127 ? b - 256 : b);
const toBuf = v => Array.isArray(v) ? Buffer.from(v.map(b => b & 0xff)) : Buffer.from(String(v), 'utf8');

function makeSheet(name, rows) {
  const sheet = { name, rows,
    getDataRange() { return { getValues: () => sheet.rows.map(r => { const w = Math.max(...sheet.rows.map(x => x.length)); return Array.from({length: w}, (_, i) => r[i] === undefined ? '' : r[i]); }) }; },
    getRange(r, c, nr = 1, nc = 1) { return {
      setValue(v) { while (sheet.rows.length < r) sheet.rows.push([]); sheet.rows[r-1][c-1] = v; return this; },
      setValues(vals) { vals.forEach((row, i) => row.forEach((v, j) => { sheet.rows[r-1+i][c-1+j] = v; })); return this; },
      getValues() { return Array.from({length: nr}, (_, i) => Array.from({length: nc}, (_, j) => (sheet.rows[r-1+i]||[])[c-1+j] ?? '')); }
    }; },
    appendRow(row) { sheet.rows.push(row.slice()); return sheet; },
    deleteRow(r) { sheet.rows.splice(r-1, 1); },
    getLastRow() { return sheet.rows.length; }, getLastColumn() { return Math.max(...sheet.rows.map(x => x.length)); }
  };
  return sheet;
}

function load(sheets) {
  const props = {}, cache = {};
  let uuid = 0;
  const ctx = {
    console, Date, JSON, Math, String, Number, Array, Object, isNaN,
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      computeDigest: (alg, v) => toSigned(crypto.createHash('sha256').update(toBuf(v)).digest()),
      computeHmacSha256Signature: (v, k) => toSigned(crypto.createHmac('sha256', toBuf(k)).update(toBuf(v)).digest()),
      base64EncodeWebSafe: v => toBuf(v).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      base64DecodeWebSafe: s => toSigned(Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64')),
      newBlob: bytes => ({ getDataAsString: () => toBuf(bytes).toString('utf8') }),
      getUuid: () => crypto.randomUUID ? crypto.randomUUID() : String(++uuid)
    },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] ?? null, setProperty: (k, v) => { props[k] = v; } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, waitLock: () => {}, releaseLock: () => {} }) },
    CacheService: { getScriptCache: () => ({ get: k => cache[k] ?? null, put: (k, v) => { cache[k] = v; }, remove: k => { delete cache[k]; } }) },
    SpreadsheetApp: { openById: () => ({ getSheetByName: n => sheets[n] || null, insertSheet: n => (sheets[n] = makeSheet(n, [])) }) },
    Logger: { log: () => {} }
  };
  vm.createContext(ctx);
  const dir = path.join(__dirname, '..', 'gas');
  const code = fs.readdirSync(dir).filter(f => f.endsWith('.gs')).map(f => fs.readFileSync(path.join(dir, f), 'utf8')).join('\n');
  // const/let ระดับบนสุดต้องเปิดให้เทสต์เห็น
  vm.runInContext(code + '\n;globalThis.__api = { processAction, setupSecurity, hashPassword_, verifyToken_, ROUTES: routes_(), logoutEveryone };', ctx);
  return { api: ctx.__api, props, cache, ctx };
}
module.exports = { load, makeSheet };
