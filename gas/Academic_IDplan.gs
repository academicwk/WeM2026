// ==========================================
// ระบบแผนพัฒนาตนเอง ID Plan (ชีต IDPlan)
// ==========================================
const IDPLAN_FIELDS = [
  'id', 'name', 'year', 'position', 'group', 'expLevel',
  'c1_1', 'c1_2', 'c1_3', 'c1_4', 'c1_5', 'c1_6', 'c1_7', 'c1_8',
  'c2_1', 'c2_2', 'c2_3', 'c2_4',
  'c3_1', 'c3_2', 'c3_3',
  'p1Topic', 'p1Method', 'p1Source', 'p1Start', 'p1End',
  'p2Topic', 'p2Method', 'p2Source', 'p2Start', 'p2End',
  'p3Topic', 'p3Method', 'p3Agency', 'p3Start', 'p3End',
  'pdfUrl', 'timestamp'
];
const IDPLAN_TEMPLATE_ID = '1UzNu4lWdUw4r7-pZQp81FXmMMbhMDmCqdhMY2di9KCk';

function handleGetIDPlan(data, ss) {
  const sheet = ss.getSheetByName('IDPlan');
  if (!sheet) return { status: 'success', data: [] };
  const rows = sheet.getDataRange().getValues().slice(1);
  return { status: 'success', data: rows.filter(r => r[1] === data.name).map(r => rowToObject_(r, IDPLAN_FIELDS)) };
}

function handleSaveIDPlan(data, ss) {
  const sheet = getSheet_(ss, 'IDPlan', IDPLAN_FIELDS);
  const folder = getFolder_('WeM_IDPlan_Files');

  // ข้อความในเอกสาร: ช่องวันที่ใช้แบบไทยถ้ามี
  const tags = {};
  IDPLAN_FIELDS.slice(1, -2).forEach(f => { tags[f] = data[f]; });
  ['p1', 'p2', 'p3'].forEach(p => {
    tags[p + 'Start'] = data[p + 'StartThai'] || data[p + 'Start'];
    tags[p + 'End'] = data[p + 'EndThai'] || data[p + 'End'];
  });

  let pdfUrl = data.existingPdfUrl || "";
  try {
    pdfUrl = templateToPdf_(IDPLAN_TEMPLATE_ID, folder, `ID_Plan_${data.year}_${data.name}`, body => fillTags_(body, tags));
  } catch (err) { console.log("Template ID Plan Error: " + err); }

  const timestamp = new Date().toISOString();
  const valueOf = f => f === 'pdfUrl' ? pdfUrl : (f === 'timestamp' ? timestamp : data[f]);

  if (data.id) {
    const found = findRow_(sheet, r => sameId_(r[0], data.id));
    if (found) sheet.getRange(found.row, 3, 1, IDPLAN_FIELDS.length - 2).setValues([IDPLAN_FIELDS.slice(2).map(valueOf)]);
  } else {
    const newId = Utilities.getUuid();
    sheet.appendRow(IDPLAN_FIELDS.map(f => f === 'id' ? newId : valueOf(f)));
  }
  return { status: 'success', message: 'บันทึกสำเร็จ' };
}

function handleDeleteIDPlan(data, ss) {
  return deleteById_(ss, 'IDPlan', data.id);
}
