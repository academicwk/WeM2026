// ==========================================
// WeM Backend: รับคำขอจากหน้าเว็บ ตรวจสิทธิ์ แล้วส่งต่อไปยังระบบย่อย
// ==========================================
const SHEET_ID = '1CQn0PbbwGKFCPjiEaukYSaTktD7cTHyLnOoQ_PGhrmw';
const SHEET_NAME = 'Users';

function doPost(e) {
  let result;
  try {
    const payload = JSON.parse(e.postData.contents);
    result = processAction(payload.action, payload);
  } catch (error) {
    result = { status: 'error', message: error.toString() };
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  return ContentService.createTextOutput("WeM Backend API is running.").setMimeType(ContentService.MimeType.TEXT);
}

// รันครั้งเดียวจากหน้า Apps Script เพื่อขอสิทธิ์ Drive / Docs / Sheets
function setupPermissions() {
  DriveApp.getFoldersByName("WeM_Profiles");
  DriveApp.getFoldersByName("WeM_LessonPlans");
  DocumentApp.openById(PLC_LUNCH_TEMPLATE_ID);
  SpreadsheetApp.getActiveSpreadsheet();
  UrlFetchApp.getRequest('https://www.googleapis.com/');   // สิทธิ์เชื่อมต่อบริการภายนอก (อัปโหลดเล่ม SAR ถึง 1 GB)
  Logger.log("ได้รับสิทธิ์การเข้าถึงแบบเต็มรูปแบบเรียบร้อยแล้ว");
}

// ==========================================
// ตารางคำสั่ง
//   auth  : public = ไม่ต้องเข้าสู่ระบบ, user = ผู้ใช้ที่เข้าสู่ระบบแล้วทุกคน
//           admin / salary / plc / testbank / budget / qa = ต้องมีสิทธิ์นั้น (admin ทำได้ทุกอย่าง)
//   self  : ฟิลด์ที่ต้องเป็นของ "ผู้ใช้ที่เข้าสู่ระบบ" เสมอ ระบบจะใส่ค่าจาก token ทับค่าที่หน้าเว็บส่งมา
//           เช่น { name: 'name' } = data.name ← ชื่อผู้ใช้, { username: 'username' } = data.username ← Username
//   owner : แก้ไข/ลบรายการตาม id ได้เฉพาะเจ้าของ (ชื่ออยู่ในคอลัมน์ col ของชีต sheet) ยกเว้น admin
// ==========================================
const SELF_NAME = { name: 'name' };

// สร้างตารางตอนเรียกใช้ครั้งแรก (ไม่สร้างตอนโหลดไฟล์ เพราะฟังก์ชันอยู่คนละไฟล์ ลำดับโหลดไฟล์จึงไม่มีผล)
let routesCache_ = null;
function routes_() {
  if (!routesCache_) routesCache_ = buildRoutes_();
  return routesCache_;
}

function buildRoutes_() { return {
  login:                { auth: 'public',   fn: handleLogin },

  // ผู้ใช้งาน
  getAllUsers:          { auth: 'user',     fn: handleGetAllUsers },
  updateUser:           { auth: 'admin',    fn: handleUpdateUser },
  addUser:              { auth: 'admin',    fn: handleAddUser },
  deleteUser:           { auth: 'admin',    fn: handleDeleteUser },
  uploadImage:          { auth: 'admin',    fn: handleUploadImage },
  uploadBackground:     { auth: 'admin',    fn: (data) => handleUploadBackground(data) },
  uploadSchoolLogo:     { auth: 'admin',    fn: (data) => handleUploadSchoolLogo(data) },

  // ตั้งค่าระบบ
  getSettings:          { auth: 'user',     fn: (data, ss) => handleGetSettings(ss) },
  getLoginBackground:   { auth: 'public',   fn: (data, ss) => handleGetLoginBackground(ss) },
  saveSetting:          { auth: 'admin',    fn: handleSaveSetting },

  // แผนการสอน
  saveSubjectHeader:    { auth: 'user',     fn: handleSaveSubjectHeader, self: SELF_NAME },
  getSubjectHeader:     { auth: 'user',     fn: handleGetSubjectHeader,  self: SELF_NAME },
  getLessonPlans:       { auth: 'user',     fn: handleGetLessonPlans,    self: SELF_NAME },
  uploadLessonPlan:     { auth: 'user',     fn: handleUploadLessonPlan,  self: SELF_NAME },

  // PLC (ทำงานเป็นกลุ่ม ผู้เสนอแผนเลือกจากรายชื่อได้)
  getPLCPlanLunch:      { auth: 'user',     fn: handleGetPLCPlanLunch },
  savePLCPlanLunch:     { auth: 'user',     fn: handleSavePLCPlanLunch },
  getPLCPlanOpenClass:  { auth: 'user',     fn: handleGetPLCPlanOpenClass },
  savePLCPlanOpenClass: { auth: 'user',     fn: handleSavePLCPlanOpenClass },
  getPLCLogbookData:    { auth: 'user',     fn: handleGetPLCLogbookData },
  saveLunchLogbook:     { auth: 'user',     fn: handleSaveLunchLogbook },
  saveOpenClassLogbook: { auth: 'user',     fn: handleSaveOpenClassLogbook },
  getOpenClassVideos:   { auth: 'user',     fn: handleGetOpenClassVideos,    self: { reviewer: 'name' } },
  saveOpenClassFeedback:{ auth: 'user',     fn: handleSaveOpenClassFeedback, self: { reviewer: 'name' } },
  getAllPLCTrackingData:{ auth: 'plc',      fn: (data, ss) => handleGetAllPLCTrackingData(ss) },

  // วิจัย / สื่อ / ID Plan
  getResearch:          { auth: 'user',     fn: handleGetResearch,    self: SELF_NAME },
  saveResearch:         { auth: 'user',     fn: handleSaveResearch,   self: SELF_NAME, owner: { sheet: 'Research', col: 1 } },
  deleteResearch:       { auth: 'user',     fn: handleDeleteResearch,                  owner: { sheet: 'Research', col: 1 } },
  getMedia:             { auth: 'user',     fn: handleGetMedia,       self: SELF_NAME },
  saveMedia:            { auth: 'user',     fn: handleSaveMedia,      self: SELF_NAME, owner: { sheet: 'Media', col: 1 } },
  deleteMedia:          { auth: 'user',     fn: handleDeleteMedia,                     owner: { sheet: 'Media', col: 1 } },
  getIDPlan:            { auth: 'user',     fn: handleGetIDPlan,      self: SELF_NAME },
  saveIDPlan:           { auth: 'user',     fn: handleSaveIDPlan,     self: SELF_NAME, owner: { sheet: 'IDPlan', col: 1 } },
  deleteIDPlan:         { auth: 'user',     fn: handleDeleteIDPlan,                    owner: { sheet: 'IDPlan', col: 1 } },

  // Dashboard
  getTeacherDashboard:  { auth: 'admin',    fn: handleGetTeacherDashboard },

  // เลื่อนเงินเดือน (ดูของตัวเองได้ทุกคน, เพิ่ม/แก้/ซ่อน ต้องมีสิทธิ์ salary — ไม่มีลบ)
  getSalaryReview:      { auth: 'user',     fn: handleGetSalaryReview },
  saveSalaryReview:     { auth: 'salary',   fn: handleSaveSalaryReview },
  toggleSalaryReview:   { auth: 'salary',   fn: handleToggleSalaryReview },

  // PA3 (ครูเห็นเฉพาะของตัวเอง, เพิ่ม/แก้/ซ่อน ต้องมีบทบาท salary = งานบุคคล)
  getPA3:               { auth: 'user',     fn: handleGetPA3 },
  savePA3:              { auth: 'salary',   fn: handleSavePA3 },
  togglePA3:            { auth: 'salary',   fn: handleTogglePA3 },

  // น้ำหนัก/ส่วนสูงของนักเรียน (อ่านไฟล์ภายนอกอย่างเดียว ตรวจสิทธิ์ห้องใน whAccess_)
  getWhDashboard:       { auth: 'user',     fn: handleGetWhDashboard },
  getWhRoom:            { auth: 'user',     fn: handleGetWhRoom },
  getWhFlags:           { auth: 'user',     fn: handleGetWhFlags },
  getChDashboard:       { auth: 'user',     fn: handleGetChDashboard },
  getChRoom:            { auth: 'user',     fn: handleGetChRoom },

  // QA
  savePreQA:            { auth: 'user',     fn: handleSavePreQA,    self: { username: 'username', name: 'name' } },
  getPreQAData:         { auth: 'user',     fn: handleGetPreQAData, self: { username: 'username' } },
  getQaYears:           { auth: 'user',     fn: handleGetQaYears },
  saveQaYear:           { auth: 'qa',       fn: handleSaveQaYear },
  getQaIndicators:      { auth: 'user',     fn: handleGetQaIndicators },
  saveQaIndicators:     { auth: 'qa',       fn: handleSaveQaIndicators },
  getQaDesign:          { auth: 'user',     fn: handleGetQaDesign },
  saveQaDesign:         { auth: 'user',     fn: handleSaveQaDesign },
  uploadQaFile:         { auth: 'user',     fn: handleUploadQaFile },
  getQaRoster:          { auth: 'user',     fn: handleGetQaRoster },
  getQaSubjects:        { auth: 'user',     fn: handleGetQaSubjects },
  saveQaSubjects:       { auth: 'qa',       fn: handleSaveQaSubjects },
  getQaSections:        { auth: 'user',     fn: handleGetQaSections },
  saveQaSection:        { auth: 'qa',       fn: handleSaveQaSection },
  getQaSars:            { auth: 'user',     fn: handleGetQaSars },
  saveQaSar:            { auth: 'qa',       fn: handleSaveQaSar },
  startQaSarUpload:     { auth: 'qa',       fn: handleStartQaSarUpload },
  toggleQaSar:          { auth: 'qa',       fn: handleToggleQaSar },

  // คลังข้อสอบ
  getTestBank:          { auth: 'user',     fn: handleGetTestBank },
  uploadTestBankFile:   { auth: 'user',     fn: handleUploadTestBankFile, self: { teacherName: 'name' } },
  reviewTestBank:       { auth: 'testbank', fn: handleReviewTestBank },
  getDevPlans:          { auth: 'user',     fn: handleGetDevPlans },
  getApYears:           { auth: 'user',     fn: handleGetApYears },
  saveApYear:           { auth: 'budget',   fn: handleSaveApYear },
  saveApPlanBook:       { auth: 'budget',   fn: handleSaveApPlanBook },
  saveApVisibility:     { auth: 'budget',   fn: handleSaveApVisibility },
  getApProjects:        { auth: 'user',     fn: handleGetApProjects },
  importApLegacy:       { auth: 'admin',    fn: handleImportApLegacy },
  getApConfig:          { auth: 'budget',   fn: handleGetApConfig },
  saveApConfig:         { auth: 'budget',   fn: handleSaveApConfig },
  saveApProject:        { auth: 'budget',   fn: handleSaveApProject },
  cancelApProject:      { auth: 'budget',   fn: handleCancelApProject },
  importApProjects:     { auth: 'budget',   fn: handleImportApProjects },
  getApReport:          { auth: 'user',     fn: handleGetApReport },
  saveApReport:         { auth: 'user',     fn: handleSaveApReport },
  submitApReport:       { auth: 'user',     fn: handleSubmitApReport },
  uploadApReportFile:   { auth: 'user',     fn: handleUploadApReportFile },
  saveApReportBook:     { auth: 'user',     fn: handleSaveApReportBook },
  buildApBook:          { auth: 'user',     fn: handleBuildApBook },
  saveDevPlan:          { auth: 'budget',   fn: handleSaveDevPlan,    self: { editor: 'name' } },
  deleteDevPlan:        { auth: 'budget',   fn: handleDeleteDevPlan },
  saveAnswerKey:        { auth: 'user',     fn: handleSaveAnswerKey },

  // หลักสูตร / เยี่ยมบ้าน / โครงการ
  getCurriculumData:    { auth: 'user',     fn: handleGetCurriculumData },
  getSiteVisitData:     { auth: 'user',     fn: handleGetSiteVisit,   self: { teacherName: 'name' } },
  getProjectData:       { auth: 'user',     fn: handleGetProjectData, self: { teacherName: 'name' } }
}; }

// คืน true ถ้ารายการ id นี้ไม่ใช่ของผู้ใช้ (ไม่พบรายการ = ปล่อยให้ระบบย่อยแจ้งเอง)
function isNotOwner_(ss, owner, id, session) {
  if (!id || hasRole_(session, 'admin')) return false;
  const sheet = ss.getSheetByName(owner.sheet);
  const found = sheet && findRow_(sheet, r => sameId_(r[0], id));
  return !!found && String(found.values[owner.col]) !== String(session.name);
}

function processAction(action, data) {
  const route = routes_()[action];
  if (!route) return { status: 'error', message: 'Invalid action request (ไม่พบคำสั่งนี้ในระบบ)' };

  let session = null;
  if (route.auth !== 'public') {
    session = verifyToken_(data.token);
    if (!session) return { status: 'error', code: 'AUTH', message: 'กรุณาเข้าสู่ระบบใหม่อีกครั้ง' };
    if (route.auth !== 'user' && !hasRole_(session, route.auth)) {
      return { status: 'error', code: 'FORBIDDEN', message: 'คุณไม่มีสิทธิ์ใช้งานส่วนนี้' };
    }
  }
  delete data.token;

  if (route.self) Object.keys(route.self).forEach(field => { data[field] = session[route.self[field]]; });

  const ss = SpreadsheetApp.openById(SHEET_ID);
  if (route.owner && isNotOwner_(ss, route.owner, data.id, session)) {
    return { status: 'error', code: 'FORBIDDEN', message: 'แก้ไขหรือลบได้เฉพาะข้อมูลของตัวเอง' };
  }
  return route.fn(data, ss, session);
}
