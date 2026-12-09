// ==========================================
// แบบสรุปผลการปฏิบัติงานตามข้อตกลงการปฏิบัติงาน (PA3) — ชีต PA3
// ผู้จัดการ = บทบาท salary ("งานบุคคล") / admin สร้างรายการของครูเป็นรายบุคคล แยกตามปีงบประมาณ
// ครูเห็นเฉพาะของตนเอง ไม่มีการลบ ใช้ "ซ่อน" แทน
// ==========================================
const PA3_SHEET = 'PA3';
const PA3_HEADERS = ['ID', 'ชื่อ-สกุล', 'ตำแหน่ง', 'ปีงบประมาณ', 'ไฟล์ PDF', 'สถานะ', 'ผู้บันทึก', 'วันที่บันทึก'];
const PA3_FOLDER = 'WeM_PA3';
const PA3_MAX_BYTES = 10 * 1024 * 1024;

// ตำแหน่งที่ต้องมี PA3: ครูทุกตำแหน่ง/วิทยฐานะ (รวมครูผู้ช่วย) + ผู้อำนวยการ + รองผู้อำนวยการ
// ไม่รวม "ผู้ช่วยครูผู้ช่วย" และบุคลากรอื่น (เช่น ธุรการ) — ผู้ดูแลระบบกำหนด 9 ธ.ค. 2569
function pa3Eligible_(position) {
  const p = String(position || '').trim();
  return /^ครู/.test(p) || /^ผู้อำนวยการ/.test(p) || /^รองผู้อำนวยการ/.test(p);
}

// รายชื่อผู้ที่ต้องมี PA3 จากชีต Users (อ่านเฉพาะคอลัมน์ Name, Position)
function pa3Staff_(ss) {
  const sheet = ss.getSheetByName('Users');
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  const head = values[0].map(h => String(h).trim());
  const iName = head.indexOf('Name'), iPos = head.indexOf('Position');
  if (iName < 0 || iPos < 0) return [];
  return values.slice(1)
    .map(r => ({ name: String(r[iName] || '').trim(), position: String(r[iPos] || '').trim() }))
    .filter(u => u.name && pa3Eligible_(u.position));
}

function pa3Rows_(ss) {
  const sheet = ss.getSheetByName(PA3_SHEET);
  if (!sheet) return [];
  return sheet.getDataRange().getValues().slice(1).filter(r => String(r[0] || '').trim()).map(r => ({
    id: String(r[0]), name: String(r[1] || ''), position: String(r[2] || ''), year: String(r[3] || ''),
    pdfUrl: String(r[4] || ''), status: String(r[5] || ''), savedBy: String(r[6] || ''),
    savedAt: r[7] instanceof Date ? r[7].toISOString() : String(r[7] || '')
  }));
}

// หาแถวจาก ID — ถ้า ID ซ้ำหลายแถว (เช่น ข้อมูลที่วางเองในชีต) หยุดเพื่อไม่ให้เขียนทับแถวผิด
function pa3FindRow_(sheet, id) {
  const rows = sheet.getDataRange().getValues();
  const hits = [];
  for (let i = 1; i < rows.length; i++) if (sameId_(rows[i][0], id)) hits.push({ row: i + 1, values: rows[i] });
  if (hits.length > 1) return { error: 'พบ ID ' + id + ' ซ้ำกัน ' + hits.length + ' แถวในชีต PA3 กรุณาแจ้งผู้ดูแลระบบให้แก้ ID ให้ไม่ซ้ำก่อน' };
  return hits[0] || null;
}

// ผู้จัดการได้ทุกรายการ + รายชื่อผู้ที่ต้องมี PA3 / ครูได้เฉพาะของตนเองที่ไม่ได้ซ่อน
function handleGetPA3(data, ss, session) {
  const rows = pa3Rows_(ss);
  if (hasRole_(session, 'salary')) return { status: 'success', manager: true, data: rows, staff: pa3Staff_(ss) };
  return { status: 'success', manager: false,
    data: rows.filter(r => r.name === String(session.name) && r.status !== 'ซ่อน').map(r => ({ id: r.id, name: r.name, position: r.position, year: r.year, pdfUrl: r.pdfUrl })) };
}

function handleSavePA3(data, ss, session) {
  const name = String(data.name || '').trim();
  const year = String(data.year || '').trim();
  if (!/^25\d\d$/.test(year)) return { status: 'error', message: 'กรุณาระบุปีงบประมาณ พ.ศ. 4 หลัก' };
  const sheet = getSheet_(ss, PA3_SHEET, PA3_HEADERS, '#fde68a');
  let found = null;
  if (data.id) {
    found = pa3FindRow_(sheet, data.id);
    if (found && found.error) return { status: 'error', message: found.error };
    if (!found) return { status: 'error', message: 'ไม่พบรายการที่ต้องการแก้ไข' };
  }

  let person = pa3Staff_(ss).filter(u => u.name === name)[0];
  // รายการเดิมของผู้ที่ไม่อยู่ในชีต Users แล้ว (ย้าย/เกษียณ) แก้ได้ถ้าไม่เปลี่ยนชื่อ
  if (!person && found && String(found.values[1]).trim() === name) person = { name, position: String(found.values[2] || '') };
  if (!person) return { status: 'error', message: 'ไม่พบชื่อนี้ในรายชื่อผู้ที่ต้องมี PA3' };

  const rows = pa3Rows_(ss);
  const dup = rows.filter(r => r.name === name && r.year === year && r.id !== String(data.id || ''))[0];
  if (dup) return { status: 'error', message: `${name} มี PA3 ปีงบประมาณ ${year} แล้ว${dup.status === 'ซ่อน' ? ' (ซ่อนอยู่)' : ''} ให้แก้ไขรายการเดิมแทน` };

  let fileUrl = found ? String(found.values[4] || '') : '';
  if (data.fileBase64) {
    if (data.fileMimeType && data.fileMimeType !== 'application/pdf') return { status: 'error', message: 'รองรับเฉพาะไฟล์ PDF' };
    if (String(data.fileBase64).length * 0.75 > PA3_MAX_BYTES) return { status: 'error', message: 'ไฟล์ใหญ่เกิน 10 MB' };
    const file = saveBase64File_(getFolder_(PA3_FOLDER), data.fileBase64, 'application/pdf', `PA3_${year}_${name}.pdf`);
    fileUrl = fileViewUrl_(file.getId()); // เปลี่ยนไฟล์แล้วไฟล์เก่ายังอยู่ใน Drive
  }
  if (!fileUrl) return { status: 'error', message: 'กรุณาแนบไฟล์ PA3 (PDF)' };

  const now = new Date();
  if (found) {
    sheet.getRange(found.row, 2, 1, 4).setValues([[name, person.position, year, fileUrl]]);
    sheet.getRange(found.row, 7, 1, 2).setValues([[session.name, now]]); // ไม่แตะคอลัมน์สถานะ
  } else {
    sheet.appendRow([Utilities.getUuid(), name, person.position, year, fileUrl, '', session.name, now]);
  }
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

// ซ่อน/แสดง (ไม่ลบแถว)
function handleTogglePA3(data, ss) {
  const sheet = ss.getSheetByName(PA3_SHEET);
  if (!sheet) return { status: 'error', message: 'ไม่พบฐานข้อมูล' };
  const found = pa3FindRow_(sheet, data.id);
  if (found && found.error) return { status: 'error', message: found.error };
  if (!found) return { status: 'error', message: 'ไม่พบข้อมูล' };
  const hide = !!data.hidden;
  sheet.getRange(found.row, 6).setValue(hide ? 'ซ่อน' : '');
  return { status: 'success', message: hide ? 'ซ่อนรายการแล้ว' : 'แสดงรายการแล้ว' };
}
