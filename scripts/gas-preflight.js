// ==========================================
// ตรวจก่อนส่งโค้ดเข้า Apps Script (ใช้ใน GitHub Actions)
// - ถ้าใน Apps Script มีไฟล์ที่ไม่มีในโฟลเดอร์ gas/ จะหยุด ไม่ให้ไฟล์นั้นถูกลบทิ้งโดยไม่ตั้งใจ
// - คัดลอก appsscript.json (การตั้งค่าโปรเจกต์, สิทธิ์ Web App) จาก Apps Script มาใช้ตามเดิม
// ใช้: node scripts/gas-preflight.js <โฟลเดอร์ที่ clasp pull มา> <โฟลเดอร์ gas>
// ==========================================
const fs = require('fs'), path = require('path');
const [pulledDir, gasDir] = process.argv.slice(2);

const codeNames = dir => fs.readdirSync(dir)
  .filter(f => /\.(gs|js|html)$/.test(f))
  .map(f => f.replace(/\.(gs|js|html)$/, ''));

const remote = codeNames(pulledDir);
const local = new Set(codeNames(gasDir));
const missing = remote.filter(n => !local.has(n));

console.log('ไฟล์ใน Apps Script ตอนนี้: ' + remote.join(', '));
console.log('ไฟล์ที่จะส่งขึ้นไป:      ' + [...local].join(', '));

if (missing.length) {
  console.error('\n❌ หยุดการ deploy: ใน Apps Script มีไฟล์ที่ไม่มีใน gas/ → ' + missing.join(', '));
  console.error('ถ้าต้องการเก็บไฟล์นี้ ให้เพิ่มไฟล์ลงใน gas/ ก่อน ถ้าไม่ต้องการ ให้ลบออกจาก Apps Script ด้วยมือ');
  process.exit(1);
}

const manifest = path.join(pulledDir, 'appsscript.json');
if (!fs.existsSync(manifest)) { console.error('❌ ไม่พบ appsscript.json ใน Apps Script'); process.exit(1); }
fs.copyFileSync(manifest, path.join(gasDir, 'appsscript.json'));
console.log('\n✓ ใช้ appsscript.json เดิมจาก Apps Script');
