// ==========================================
// ตรวจหลังส่งโค้ด: โค้ดใน Apps Script (ที่ clasp pull กลับมา) ต้องตรงกับ gas/ ทุกไฟล์
// แสดงผลเป็น annotation ของ GitHub (::error:: / ::notice::) เพื่อให้เห็นสาเหตุได้ทันที
// ใช้: node scripts/gas-verify.js <โฟลเดอร์ที่ pull กลับมา> <โฟลเดอร์ gas> [--check]
//   --check = แค่บอกว่าต่างกันไหม (เขียน changed=true/false ลง GITHUB_OUTPUT) ไม่ถือว่า error
// ==========================================
const fs = require('fs'), path = require('path');
const [remoteDir, gasDir] = process.argv.slice(2);
const read = (dir) => {
  const out = {};
  fs.readdirSync(dir).filter(f => /\.(gs|js)$/.test(f)).forEach(f => {
    out[f.replace(/\.(gs|js)$/, '')] = fs.readFileSync(path.join(dir, f), 'utf8').replace(/\r\n/g, '\n').trim();
  });
  return out;
};
const remote = read(remoteDir), local = read(gasDir);
const problems = [];
Object.keys(local).forEach(n => {
  if (!(n in remote)) problems.push(`ไม่มีไฟล์ ${n} ใน Apps Script`);
  else if (remote[n] !== local[n]) problems.push(`ไฟล์ ${n} ใน Apps Script ไม่ตรงกับ GitHub`);
});
Object.keys(remote).forEach(n => { if (!(n in local)) problems.push(`Apps Script มีไฟล์ ${n} ที่ไม่มีใน GitHub`); });

if (process.argv.includes('--check')) {
  const changed = problems.length > 0;
  if (process.env.GITHUB_OUTPUT) fs.appendFileSync(process.env.GITHUB_OUTPUT, `changed=${changed}\n`);
  console.log(changed ? `::notice::มีโค้ดใหม่ที่ต้องส่ง: ${problems.join(' | ')}` : '::notice::โค้ดใน Apps Script ตรงกับ GitHub อยู่แล้ว ไม่ต้อง deploy');
  process.exit(0);
}

if (problems.length) {
  console.log(`::error::Apps Script ไม่ตรงกับ GitHub: ${problems.join(' | ')}`);
  process.exit(1);
}
console.log(`::notice::ตรวจแล้ว: โค้ดใน Apps Script ตรงกับ GitHub ครบ ${Object.keys(local).length} ไฟล์`);
