// ==========================================
// ระบบสื่อการเรียนรู้ (ชีต Media)
// ==========================================
const MEDIA_FIELDS = ['id', 'name', 'semester', 'year', 'subject', 'grade', 'mediaName', 'mediaType', 'unit', 'lesson', 'obj1', 'obj2', 'obj3', 'plcCycle', 'problem', 'budget', 'materials', 'benefits', 'development', 'mediaImgUrl', 'usageImgUrl', 'pdfUrl', 'timestamp'];
const MEDIA_TEMPLATE_ID = '1V5z1TS5XfvfFDhkV539KZTmatLywRxakw5K3HNUSg4E';

function handleGetMedia(data, ss) {
  const sheet = ss.getSheetByName('Media');
  if (!sheet) return { status: 'success', data: [] };
  const rows = sheet.getDataRange().getValues().slice(1);
  return { status: 'success', data: rows.filter(r => r[1] === data.name).map(r => rowToObject_(r, MEDIA_FIELDS)) };
}

// ใส่รูปแทนที่ {{tag}} ในเอกสาร (รูปใหม่จาก base64 หรือรูปเดิมจากลิงก์ Drive) กว้างไม่เกิน 300px
function insertImageAtTag_(body, tag, base64, existingUrl) {
  let blob = null;
  if (base64) {
    blob = Utilities.newBlob(Utilities.base64Decode(base64Data_(base64)), MimeType.JPEG);
  } else if (existingUrl && existingUrl.includes('id=')) {
    try { blob = DriveApp.getFileById(existingUrl.split('id=')[1].split('&')[0]).getBlob(); } catch (e) {}
  }
  if (!blob) return;
  const found = body.findText(tag);
  if (!found) return;
  const textElement = found.getElement();
  const img = textElement.getParent().asParagraph().insertInlineImage(0, blob);
  const w = img.getWidth(), h = img.getHeight();
  if (w > 300) { img.setWidth(300); img.setHeight(h * (300 / w)); }
  textElement.removeFromParent();
}

function handleSaveMedia(data, ss) {
  const sheet = getSheet_(ss, 'Media', MEDIA_FIELDS);
  const folder = getFolder_('WeM_Media_Files');
  const imageUrl = id => "https://drive.google.com/uc?export=view&id=" + id;
  const label = `${data.semester}-${data.year}_${data.name}`;

  // 1. บันทึกรูปที่แนบมาใหม่
  let mImgUrl = data.existingMediaImg || "";
  let uImgUrl = data.existingUsageImg || "";
  if (data.mediaImgBase64) mImgUrl = imageUrl(saveBase64File_(folder, data.mediaImgBase64, MimeType.JPEG, `MediaImg_${label}.jpg`).getId());
  if (data.usageImgBase64) uImgUrl = imageUrl(saveBase64File_(folder, data.usageImgBase64, MimeType.JPEG, `UsageImg_${label}.jpg`).getId());

  // 2. สร้าง PDF จากเทมเพลต
  const tags = {};
  MEDIA_FIELDS.slice(1, 19).forEach(f => { tags[f] = data[f]; });
  tags.budget = data.budget || '0';
  const pdfUrl = templateToPdf_(MEDIA_TEMPLATE_ID, folder, `รายงานสื่อ_${data.semester}-${data.year}_${data.mediaName}_${data.name}`, body => {
    fillTags_(body, tags);
    insertImageAtTag_(body, '{{mediaImg}}', data.mediaImgBase64, mImgUrl);
    insertImageAtTag_(body, '{{usageImg}}', data.usageImgBase64, uImgUrl);
  });

  // 3. บันทึกลงชีต
  const timestamp = new Date().toISOString();
  const extra = { mediaImgUrl: mImgUrl, usageImgUrl: uImgUrl, pdfUrl: pdfUrl, timestamp: timestamp };
  const valueOf = f => f in extra ? extra[f] : data[f];
  if (data.id) {
    const found = findRow_(sheet, r => sameId_(r[0], data.id));
    if (found) sheet.getRange(found.row, 3, 1, MEDIA_FIELDS.length - 2).setValues([MEDIA_FIELDS.slice(2).map(valueOf)]);
  } else {
    const newId = Utilities.getUuid();
    sheet.appendRow(MEDIA_FIELDS.map(f => f === 'id' ? newId : valueOf(f)));
  }
  return { status: 'success', message: 'บันทึกและสร้าง PDF สำเร็จ' };
}

function handleDeleteMedia(data, ss) {
  return deleteById_(ss, 'Media', data.id);
}
