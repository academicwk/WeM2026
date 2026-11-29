// ==========================================
// ระบบ QA - ประกันคุณภาพภายใน
// ==========================================
function handleSavePreQA(data, ss) {
  try {
    let sheet = ss.getSheetByName('Pre-QA');
    if (!sheet) {
      sheet = ss.insertSheet('Pre-QA');
      sheet.appendRow(['Timestamp', 'Username', 'Name', 'Level', 'Standard_1', 'Standard_2', 'Standard_3']);
      // แต่งสี Header
      sheet.getRange("A1:G1").setBackground("#f3e8ff").setFontWeight("bold");
      sheet.setFrozenRows(1);
    }
    
    const timestamp = new Date().toLocaleString('th-TH');
    let s1 = data.selections[0] ? `${data.selections[0].id} ${data.selections[0].text}` : "";
    let s2 = data.selections[1] ? `${data.selections[1].id} ${data.selections[1].text}` : "";
    let s3 = data.selections[2] ? `${data.selections[2].id} ${data.selections[2].text}` : "";

    let rows = sheet.getDataRange().getValues();
    let updated = false;

    // หาว่าเคยส่งแล้วหรือยัง ถ้าเคยให้ทับข้อมูลเดิม
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1]) === String(data.username)) {
        sheet.getRange(i + 1, 1, 1, 7).setValues([[timestamp, data.username, data.name, data.level, s1, s2, s3]]);
        updated = true;
        break;
      }
    }

    if (!updated) {
      sheet.appendRow([timestamp, data.username, data.name, data.level, s1, s2, s3]);
    }

    return { status: 'success', message: 'บันทึกสำเร็จ' };
  } catch (e) { 
    return { status: 'error', message: e.toString() }; 
  }
}

function handleGetPreQAData(data, ss) {
  try {
    let sheet = ss.getSheetByName('Pre-QA');
    if (!sheet) return { status: 'success', data: [] };
    
    let rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1]) === String(data.username)) {
        let selections = [];
        if (rows[i][4]) selections.push(rows[i][4]);
        if (rows[i][5]) selections.push(rows[i][5]);
        if (rows[i][6]) selections.push(rows[i][6]);
        return { status: 'success', data: selections };
      }
    }
    return { status: 'success', data: [] };
  } catch (e) { 
    return { status: 'error', message: e.toString() }; 
  }
}