// ==========================================
// ระบบ QA - ประกันคุณภาพภายใน (ชีต Pre-QA)
// ==========================================

function handleSavePreQA(data, ss) {
  const sheet = getSheet_(ss, 'Pre-QA', ['Timestamp', 'Username', 'Name', 'Level', 'Standard_1', 'Standard_2', 'Standard_3'], '#f3e8ff');
  const pick = i => data.selections[i] ? `${data.selections[i].id} ${data.selections[i].text}` : "";
  const values = [new Date().toLocaleString('th-TH'), data.username, data.name, data.level, pick(0), pick(1), pick(2)];

  // เคยส่งแล้วให้ทับข้อมูลเดิม
  const found = findRow_(sheet, r => sameId_(r[1], data.username));
  if (found) sheet.getRange(found.row, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

function handleGetPreQAData(data, ss) {
  const sheet = ss.getSheetByName('Pre-QA');
  const found = sheet && findRow_(sheet, r => sameId_(r[1], data.username));
  return { status: 'success', data: found ? found.values.slice(4, 7).filter(v => v) : [] };
}
