// ==========================================
// ระบบยืนยันตัวตนและจัดการผู้ใช้งาน
// ------------------------------------------
// - รหัสผ่านเก็บเป็นข้อความปกติในชีต Users (ระบบอื่นของโรงเรียนอ่านคอลัมน์นี้ร่วมกัน ห้ามเข้ารหัส)
//   ยังตรวจรหัสแบบเข้ารหัส (sha256$salt$hash) ที่อาจหลงเหลืออยู่ได้ แต่ไม่สร้างใหม่
// - เข้าสู่ระบบสำเร็จจะได้ token ติดตัวไปกับทุกคำขอ (อายุ TOKEN_TTL_DAYS วัน)
// - สิทธิ์ผู้ใช้อยู่ในคอลัมน์ Role ของชีต Users คั่นด้วยจุลภาค เช่น "admin" หรือ "salary,plc"
//     admin   = ผู้ดูแลระบบ ทำได้ทุกอย่าง
//     salary  = จัดการผลการเลื่อนเงินเดือน
//     plc     = กำกับติดตาม PLC
//     testbank = กลั่นกรองข้อสอบ
//     budget  = จัดการแผนพัฒนาการศึกษาของสถานศึกษา (ระบบงบประมาณ)
// ==========================================

const TOKEN_TTL_DAYS = 30;
const PASSWORD_ROUNDS = 1000;
const LOGIN_MAX_FAILS = 10;      // ใส่รหัสผิดเกินจำนวนนี้ จะล็อกชั่วคราว
const LOGIN_LOCK_SECONDS = 600;  // ล็อก 10 นาที
const ROLE_LIST = ['admin', 'salary', 'plc', 'testbank', 'budget', 'qa', 'health', 'character'];

// ---------- รหัสผ่าน ----------

function bytesToHex_(bytes) {
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function hashPassword_(plain, salt) {
  salt = salt || Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  let digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + String(plain), Utilities.Charset.UTF_8);
  for (let i = 1; i < PASSWORD_ROUNDS; i++) {
    digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, digest);
  }
  return 'sha256$' + salt + '$' + bytesToHex_(digest);
}

function isHashedPassword_(stored) {
  return String(stored || '').indexOf('sha256$') === 0;
}

// รองรับทั้งรหัสที่เข้ารหัสแล้ว และรหัสแบบเดิม (ยังไม่เข้ารหัส)
function checkPassword_(plain, stored) {
  stored = String(stored === null || stored === undefined ? '' : stored);
  if (stored === '') return false;
  if (isHashedPassword_(stored)) return hashPassword_(plain, stored.split('$')[1]) === stored;
  return stored === String(plain);
}

// ---------- Token ----------

function getSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('WEM_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('WEM_SECRET', secret);
  }
  return secret;
}

function signToken_(payload) {
  const body = Utilities.base64EncodeWebSafe(JSON.stringify(payload), Utilities.Charset.UTF_8);
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, getSecret_()));
  return body + '.' + sig;
}

// คืนค่าข้อมูลผู้ใช้ใน token ถ้าถูกต้องและยังไม่หมดอายุ ไม่เช่นนั้นคืน null
function verifyToken_(token) {
  if (!token || typeof token !== 'string') return null;
  const parts = token.split('.');
  if (parts.length !== 2) return null;
  const expected = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], getSecret_()));
  if (expected !== parts[1]) return null;
  let payload;
  try {
    payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8'));
  } catch (e) { return null; }
  if (!payload || !payload.exp || Date.now() > payload.exp) return null;
  // token ที่ออกก่อนการเปลี่ยนรหัสผ่าน/สิทธิ์/ลบผู้ใช้ จะใช้ไม่ได้
  const revokedAt = Number(PropertiesService.getScriptProperties().getProperty('rev_' + payload.u) || 0);
  if (payload.iat < revokedAt) return null;
  return { username: payload.u, name: payload.n, roles: payload.r || [] };
}

function revokeTokens_(username) {
  PropertiesService.getScriptProperties().setProperty('rev_' + username, String(Date.now()));
}

function parseRoles_(value) {
  return String(value || '').split(',').map(r => r.trim().toLowerCase()).filter(r => ROLE_LIST.indexOf(r) !== -1);
}

function hasRole_(session, role) {
  if (!session) return false;
  return session.roles.indexOf('admin') !== -1 || session.roles.indexOf(role) !== -1;
}

// ---------- ชีต Users ----------

function getUserSheetInfo(ss) {
  const sheet = ss.getSheetByName(SHEET_NAME);
  const dataRange = sheet.getDataRange().getValues();
  const headers = dataRange[0];
  const rows = dataRange.slice(1);
  return {
    sheet, dataRange, headers, rows,
    colUser: headers.indexOf('Username'),
    colPass: headers.indexOf('Password'),
    colName: headers.indexOf('Name'),
    colPos: headers.indexOf('Position'),
    colGroup: headers.indexOf('Group'),
    colRoom: headers.indexOf('Room'),
    colImage: headers.indexOf('Image'),
    colRole: headers.indexOf('Role')
  };
}

// เพิ่มคอลัมน์ต่อท้ายถ้ายังไม่มี แล้วคืนตำแหน่งคอลัมน์ (เริ่มที่ 0)
function ensureUserColumn_(info, header) {
  let idx = info.headers.indexOf(header);
  if (idx === -1) {
    idx = info.headers.length;
    info.sheet.getRange(1, idx + 1).setValue(header);
    info.headers.push(header);
  }
  return idx;
}

function findUserRowById_(info, id) {
  for (let i = 1; i < info.dataRange.length; i++) {
    if (String(info.dataRange[i][0]) === String(id)) return i + 1; // เลขแถวในชีต
  }
  return -1;
}

function usernameTaken_(info, username, exceptRow) {
  for (let i = 1; i < info.dataRange.length; i++) {
    if (i + 1 !== exceptRow && String(info.dataRange[i][info.colUser]).trim().toLowerCase() === String(username).trim().toLowerCase()) return true;
  }
  return false;
}

// ---------- คำสั่งจากหน้าเว็บ ----------

function handleLogin(data, ss) {
  const username = String(data.username || '').trim();
  const cache = CacheService.getScriptCache();
  const failKey = 'loginfail_' + username.toLowerCase();
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= LOGIN_MAX_FAILS) {
    return { status: 'error', message: 'ใส่รหัสผ่านผิดหลายครั้ง กรุณารอ 10 นาทีแล้วลองใหม่' };
  }

  const info = getUserSheetInfo(ss);
  const { rows, colUser, colPass, colName, colPos, colGroup, colRoom, colImage, colRole } = info;

  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][colUser]) !== username) continue;
    if (!checkPassword_(data.password, rows[i][colPass])) break;

    cache.remove(failKey);

    const roles = colRole !== -1 ? parseRoles_(rows[i][colRole]) : [];
    const now = Date.now();
    const token = signToken_({ u: username, n: rows[i][colName], r: roles, iat: now, exp: now + TOKEN_TTL_DAYS * 86400000 });
    return {
      status: 'success', message: 'Login successful',
      userData: {
        username: rows[i][colUser],
        name: rows[i][colName],
        position: rows[i][colPos],
        group: rows[i][colGroup],
        room: rows[i][colRoom],
        image: colImage !== -1 ? rows[i][colImage] : "",
        roles: roles,
        token: token
      }
    };
  }

  cache.put(failKey, String(fails + 1), LOGIN_LOCK_SECONDS);
  return { status: 'error', message: 'ชื่อผู้ใช้งานหรือรหัสผ่านไม่ถูกต้อง' };
}

// ทุกคนได้รายชื่อ (ใช้ในหน้า PLC, ID Plan ฯลฯ) แต่จะไม่มีรหัสผ่านติดไปด้วย
// ผู้ดูแลระบบจะเห็น Username และ Role เพิ่ม เพื่อใช้จัดการผู้ใช้
function handleGetAllUsers(data, ss, session) {
  const { rows, headers } = getUserSheetInfo(ss);
  const isAdmin = hasRole_(session, 'admin');
  const hidden = isAdmin ? ['Password'] : ['Password', 'Username', 'Role'];
  const users = rows.map(row => {
    const userObj = { id: row[0] };
    headers.forEach((h, i) => { if (hidden.indexOf(h) === -1) userObj[h] = row[i]; });
    return userObj;
  });
  return { status: 'success', users: users };
}

function handleUpdateUser(data, ss, session) {
  const info = getUserSheetInfo(ss);
  const { sheet, colName, colUser, colPass, colPos, colGroup, colRoom } = info;
  const row = findUserRowById_(info, data.id);
  if (row === -1) return { status: 'error', message: 'ไม่พบผู้ใช้งาน' };

  const oldUsername = String(info.dataRange[row - 1][colUser]);
  const newUsername = String(data.username || '').trim();
  if (!newUsername) return { status: 'error', message: 'กรุณาระบุ Username' };
  if (usernameTaken_(info, newUsername, row)) return { status: 'error', message: 'Username นี้มีผู้ใช้แล้ว' };

  const oldName = colName !== -1 ? String(info.dataRange[row - 1][colName]) : '';
  // เปลี่ยน Username หรือชื่อ ต้องเข้าสู่ระบบใหม่ เพื่อให้ token มีข้อมูลล่าสุด
  let mustRevoke = newUsername !== oldUsername || (data.name !== undefined && String(data.name) !== oldName);

  if (colName !== -1) sheet.getRange(row, colName + 1).setValue(data.name);
  if (colUser !== -1) sheet.getRange(row, colUser + 1).setValue(newUsername);
  if (colPos !== -1) sheet.getRange(row, colPos + 1).setValue(data.position);
  if (colGroup !== -1) sheet.getRange(row, colGroup + 1).setValue(data.group);
  if (colRoom !== -1) sheet.getRange(row, colRoom + 1).setValue(data.room);

  // เว้นว่าง = ไม่เปลี่ยนรหัสผ่าน
  if (data.password && String(data.password).trim() !== '') {
    sheet.getRange(row, colPass + 1).setValue(String(data.password).trim()); // ข้อความปกติ (ระบบอื่นใช้ร่วม)
    mustRevoke = true;
  }

  if (data.roles !== undefined) {
    const roles = parseRoles_([].concat(data.roles).join(','));
    if (oldUsername === session.username && roles.indexOf('admin') === -1) {
      return { status: 'error', message: 'ไม่สามารถถอดสิทธิ์ผู้ดูแลระบบของตัวเองได้' };
    }
    const colRole = ensureUserColumn_(info, 'Role');
    const oldRoles = parseRoles_(info.dataRange[row - 1][colRole]).join(',');
    sheet.getRange(row, colRole + 1).setValue(roles.join(','));
    if (oldRoles !== roles.join(',')) mustRevoke = true;
  }

  if (mustRevoke) { revokeTokens_(oldUsername); revokeTokens_(newUsername); }
  return { status: 'success', message: 'อัปเดตข้อมูลสำเร็จ' };
}

function handleAddUser(data, ss) {
  const info = getUserSheetInfo(ss);
  const username = String(data.username || '').trim();
  const password = String(data.password || '').trim();
  if (!data.name || !username || !password) return { status: 'error', message: 'กรุณากรอกชื่อ, Username และรหัสผ่าน' };
  if (usernameTaken_(info, username, -1)) return { status: 'error', message: 'Username นี้มีผู้ใช้แล้ว' };

  ensureUserColumn_(info, 'Role');
  // รหัสผู้ใช้: ถ้าของเดิมเป็นตัวเลขทั้งหมด ให้ต่อเลขถัดไป ไม่เช่นนั้นใช้รหัสสุ่ม
  const ids = info.rows.map(r => r[0]).filter(v => v !== '' && v !== null);
  const allNumeric = ids.length > 0 && ids.every(v => !isNaN(Number(v)));
  const newId = allNumeric ? Math.max.apply(null, ids.map(Number)) + 1 : Utilities.getUuid();

  const values = {
    Username: username, Password: password, Name: data.name, // รหัสผ่านข้อความปกติ (ระบบอื่นใช้ร่วม)
    Position: data.position || '', Group: data.group || '', Room: data.room || '',
    Role: parseRoles_([].concat(data.roles || []).join(',')).join(',')
  };
  const newRow = info.headers.map((h, i) => i === 0 ? newId : (values[h] !== undefined ? values[h] : ''));
  info.sheet.appendRow(newRow);
  return { status: 'success', message: 'เพิ่มผู้ใช้งานสำเร็จ', id: newId };
}

function handleDeleteUser(data, ss, session) {
  const info = getUserSheetInfo(ss);
  const row = findUserRowById_(info, data.id);
  if (row === -1) return { status: 'error', message: 'ไม่พบผู้ใช้งาน' };
  const username = String(info.dataRange[row - 1][info.colUser]);
  if (username === session.username) return { status: 'error', message: 'ไม่สามารถลบบัญชีของตัวเองได้' };
  info.sheet.deleteRow(row);
  revokeTokens_(username);
  return { status: 'success', message: 'ลบผู้ใช้งานสำเร็จ' };
}

function handleUploadImage(data, ss) {
  const info = getUserSheetInfo(ss);
  const imgColIndex = ensureUserColumn_(info, 'Image');
  const row = findUserRowById_(info, data.id);
  if (row === -1) return { status: 'error', message: 'ไม่พบผู้ใช้งาน' };
  info.sheet.getRange(row, imgColIndex + 1).setValue(data.base64);
  return { status: 'success', imageUrl: data.base64 };
}
