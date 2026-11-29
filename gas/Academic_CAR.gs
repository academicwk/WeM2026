// ==========================================
// ระบบวิจัยเชิงปฏิบัติการในชั้นเรียน (ชีต Research)
// ==========================================
const RESEARCH_FIELDS = ['id', 'name', 'semester', 'year', 'title', 'pdfUrl', 'timestamp'];

function handleGetResearch(data, ss) {
  const sheet = ss.getSheetByName('Research');
  if (!sheet) return { status: 'success', data: [] };
  const rows = sheet.getDataRange().getValues().slice(1);
  return { status: 'success', data: rows.filter(r => r[1] === data.name).map(r => rowToObject_(r, RESEARCH_FIELDS)) };
}

function handleSaveResearch(data, ss) {
  const sheet = getSheet_(ss, 'Research', RESEARCH_FIELDS);

  let fileUrl = data.existingPdfUrl || "";
  if (data.base64 && data.base64.trim() !== "") {
    fileUrl = fileViewUrl_(saveBase64File_(getFolder_('WeM_Research'), data.base64, MimeType.PDF, data.filename).getId());
  }
  const timestamp = new Date().toISOString();

  if (data.id) {
    const found = findRow_(sheet, r => sameId_(r[0], data.id));
    if (found) {
      sheet.getRange(found.row, 3, 1, 3).setValues([[data.semester, data.year, data.title]]);
      if (fileUrl) sheet.getRange(found.row, 6).setValue(fileUrl);
      sheet.getRange(found.row, 7).setValue(timestamp);
    }
  } else {
    sheet.appendRow([Utilities.getUuid(), data.name, data.semester, data.year, data.title, fileUrl, timestamp]);
  }
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

function handleDeleteResearch(data, ss) {
  return deleteById_(ss, 'Research', data.id);
}
