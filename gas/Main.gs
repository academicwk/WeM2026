const SHEET_ID = '1CQn0PbbwGKFCPjiEaukYSaTktD7cTHyLnOoQ_PGhrmw'; 
const SHEET_NAME = 'Users';

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    const result = processAction(action, payload);
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: error.toString() })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService.createTextOutput("WeM Backend API is running.").setMimeType(ContentService.MimeType.TEXT);
}

function setupPermissions() {
  DriveApp.getFoldersByName("WeM_Profiles");
  DriveApp.getFoldersByName("WeM_LessonPlans");
  
  // บังคับขอสิทธิ์การเปิดไฟล์ Docs ด้วย ID
  DocumentApp.openById('1XIEy8rJIlDO0HOof9NS8Dhc8V2DMeagUVwurFiT85ro'); 
  
  SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("ได้รับสิทธิ์การเข้าถึงแบบเต็มรูปแบบเรียบร้อยแล้ว");
}

// ==========================================
// ตารางคำสั่ง: คำสั่ง → ฟังก์ชันที่ทำงาน และสิทธิ์ที่ต้องมี
//   public = ไม่ต้องเข้าสู่ระบบ, user = ผู้ใช้ที่เข้าสู่ระบบแล้วทุกคน
//   admin / salary / plc / testbank = ต้องมีสิทธิ์นั้น (admin ทำได้ทุกอย่าง)
// ==========================================
const ROUTES = {
  login:                { auth: 'public',   fn: handleLogin },

  // ผู้ใช้งาน
  getAllUsers:          { auth: 'user',     fn: handleGetAllUsers },
  updateUser:           { auth: 'admin',    fn: handleUpdateUser },
  addUser:              { auth: 'admin',    fn: handleAddUser },
  deleteUser:           { auth: 'admin',    fn: handleDeleteUser },
  uploadImage:          { auth: 'admin',    fn: handleUploadImage },
  uploadBackground:     { auth: 'admin',    fn: (data) => handleUploadBackground(data) },

  // ตั้งค่าระบบ
  getSettings:          { auth: 'user',     fn: (data, ss) => handleGetSettings(ss) },
  saveSetting:          { auth: 'admin',    fn: handleSaveSetting },

  // แผนการสอน
  saveSubjectHeader:    { auth: 'user',     fn: handleSaveSubjectHeader },
  getSubjectHeader:     { auth: 'user',     fn: handleGetSubjectHeader },
  getLessonPlans:       { auth: 'user',     fn: handleGetLessonPlans },
  uploadLessonPlan:     { auth: 'user',     fn: handleUploadLessonPlan },

  // PLC
  getPLCPlanLunch:      { auth: 'user',     fn: handleGetPLCPlanLunch },
  savePLCPlanLunch:     { auth: 'user',     fn: handleSavePLCPlanLunch },
  getPLCPlanOpenClass:  { auth: 'user',     fn: handleGetPLCPlanOpenClass },
  savePLCPlanOpenClass: { auth: 'user',     fn: handleSavePLCPlanOpenClass },
  getPLCLogbookData:    { auth: 'user',     fn: handleGetPLCLogbookData },
  saveLunchLogbook:     { auth: 'user',     fn: handleSaveLunchLogbook },
  saveOpenClassLogbook: { auth: 'user',     fn: handleSaveOpenClassLogbook },
  getAllPLCTrackingData:{ auth: 'plc',      fn: (data, ss) => handleGetAllPLCTrackingData(ss) },

  // วิจัย / สื่อ / ID Plan
  getResearch:          { auth: 'user',     fn: handleGetResearch },
  saveResearch:         { auth: 'user',     fn: handleSaveResearch },
  deleteResearch:       { auth: 'user',     fn: handleDeleteResearch },
  getMedia:             { auth: 'user',     fn: handleGetMedia },
  saveMedia:            { auth: 'user',     fn: handleSaveMedia },
  deleteMedia:          { auth: 'user',     fn: handleDeleteMedia },
  getIDPlan:            { auth: 'user',     fn: handleGetIDPlan },
  saveIDPlan:           { auth: 'user',     fn: handleSaveIDPlan },
  deleteIDPlan:         { auth: 'user',     fn: handleDeleteIDPlan },

  // Dashboard
  getTeacherDashboard:  { auth: 'admin',    fn: handleGetTeacherDashboard },

  // เลื่อนเงินเดือน (ดูของตัวเองได้ทุกคน, เพิ่ม/ลบ ต้องมีสิทธิ์ salary)
  getSalaryReview:      { auth: 'user',     fn: handleGetSalaryReview },
  saveSalaryReview:     { auth: 'salary',   fn: handleSaveSalaryReview },
  deleteSalaryReview:   { auth: 'salary',   fn: handleDeleteSalaryReview },

  // QA
  savePreQA:            { auth: 'user',     fn: handleSavePreQA },
  getPreQAData:         { auth: 'user',     fn: handleGetPreQAData },

  // คลังข้อสอบ
  getTestBank:          { auth: 'user',     fn: handleGetTestBank },
  uploadTestBankFile:   { auth: 'user',     fn: handleUploadTestBankFile },
  reviewTestBank:       { auth: 'testbank', fn: handleReviewTestBank },
  saveAnswerKey:        { auth: 'user',     fn: handleSaveAnswerKey },

  // หลักสูตร / เยี่ยมบ้าน / โครงการ
  getCurriculumData:    { auth: 'user',     fn: handleGetCurriculumData },
  getSiteVisitData:     { auth: 'user',     fn: handleGetSiteVisit },
  getProjectData:       { auth: 'user',     fn: handleGetProjectData }
};

function processAction(action, data) {
  const route = ROUTES[action];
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

  const ss = SpreadsheetApp.openById(SHEET_ID);
  return route.fn(data, ss, session);
}

// 🌟 เพิ่มฟังก์ชันใหม่สำหรับการเยี่ยมบ้าน 🌟
function handleGetSiteVisit(data, ss) {
  try {
    const sheet = ss.getSheetByName("SiteVisit");
    if (!sheet) return { status: 'error', message: "ไม่พบชีท SiteVisit ในฐานข้อมูล" };
    
    const sheetData = sheet.getDataRange().getValues();
    if (sheetData.length < 2) return { status: 'success', data: [] }; // ไม่มีข้อมูล
    
    const headers = sheetData[0];
    const rows = sheetData.slice(1);
    const teacherName = data.teacherName; 
    
    // หาตำแหน่งคอลัมน์จากชื่อหัวข้อ
    const idxId = headers.indexOf("รหัสนักเรียน");
    const idxNum = headers.indexOf("เลขที่"); // 🌟 เพิ่มค้นหาคอลัมน์เลขที่
    const idxPrefix = headers.indexOf("คำนำหน้า");
    const idxFName = headers.indexOf("ชื่อ");
    const idxLName = headers.indexOf("นามสกุล");
    const idxFormat = headers.indexOf("รูปแบบการเยี่ยมบ้าน");
    const idxPdf = headers.indexOf("ลิงก์ไฟล์ PDF");
    const idxTeacher = headers.indexOf("ชื่อ-สกุล ครูผู้เยี่ยม");

    let result = [];
    
    // วนลูปกรองเฉพาะข้อมูลที่ชื่อครูตรงกับผู้ใช้งานระบบ
    rows.forEach(row => {
      if (idxTeacher !== -1 && row[idxTeacher] === teacherName) {
        result.push({
          studentId: idxId !== -1 ? row[idxId] : "",
          studentNumber: idxNum !== -1 ? row[idxNum] : "", // 🌟 ดึงข้อมูลเลขที่
          prefix: idxPrefix !== -1 ? row[idxPrefix] : "",
          firstName: idxFName !== -1 ? row[idxFName] : "",
          lastName: idxLName !== -1 ? row[idxLName] : "",
          visitFormat: idxFormat !== -1 ? row[idxFormat] : "",
          pdfUrl: idxPdf !== -1 ? row[idxPdf] : ""
        });
      }
    });
    
    return { status: 'success', data: result };
  } catch (error) {
    return { status: 'error', message: error.toString() };
  }
}

// ฟังก์ชันสำหรับอัปโหลดภาพพื้นหลังหน้า Login
function handleUploadBackground(data) {
  try {
    const folderIterator = DriveApp.getFoldersByName("WeM_System_Files");
    let folder = folderIterator.hasNext() ? folderIterator.next() : DriveApp.createFolder("WeM_System_Files");
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}
    
    const blob = Utilities.newBlob(Utilities.base64Decode(data.base64.split(',')[1]), MimeType.JPEG, data.filename);
    const file = folder.createFile(blob);
    
    // 🌟 แก้ไขรูปแบบลิงก์ตรงนี้ เพื่อให้ใช้แสดงผลบนหน้าเว็บ (<img> หรือ background) ได้โดยตรง
    const fileUrl = "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1920";
    
    return { status: 'success', imageUrl: fileUrl };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

// 🌟 ฟังก์ชันดึงข้อมูลหลักสูตรสถานศึกษา
function handleGetCurriculumData(data, ss) {
  try {
    const sheet = ss.getSheetByName("Curriculum");
    if (!sheet) return { status: 'error', message: "ไม่พบชีท Curriculum ในฐานข้อมูล" };
    
    const sheetData = sheet.getDataRange().getValues();
    if (sheetData.length < 2) return { status: 'success', data: [] }; 
    
    const headers = sheetData[0];
    const rows = sheetData.slice(1);
    
    const idxName = headers.indexOf("ชื่อหลักสูตร");
    const idxLevel = headers.indexOf("ระดับการศึกษา");
    const idxYear = headers.indexOf("พุทธศักราช");
    const idxPdf = headers.indexOf("ไฟล์หลักสูตร");

    let result = [];
    
    rows.forEach(row => {
      if (idxName !== -1 && row[idxName]) { // ดึงเฉพาะบรรทัดที่มีชื่อหลักสูตร
        result.push({
          name: row[idxName],
          level: idxLevel !== -1 ? row[idxLevel] : "",
          year: idxYear !== -1 ? row[idxYear] : "",
          pdfUrl: idxPdf !== -1 ? row[idxPdf] : ""
        });
      }
    });
    
    return { status: 'success', data: result };
  } catch (error) {
    return { status: 'error', message: error.toString() };
  }
}

// 🌟 ฟังก์ชันดึงข้อมูลระบบบริหารโครงการ
function handleGetProjectData(data, ss) {
  try {
    const sheet = ss.getSheetByName("Project");
    if (!sheet) return { status: 'error', message: "ไม่พบชีท Project ในฐานข้อมูล" };
    
    const sheetData = sheet.getDataRange().getValues();
    if (sheetData.length < 2) return { status: 'success', data: [] }; 
    
    const headers = sheetData[0].map(h => String(h).trim()); 
    const rows = sheetData.slice(1);
    const teacherName = data.teacherName; // ดึงชื่อผู้ใช้งานที่ล็อกอิน
    
    const idxGroup = headers.indexOf("กลุ่มบริหารงาน");
    const idxProject = headers.indexOf("โครงการ/กิจกรรม");
    const idxReport = headers.indexOf("ไฟล์รายงาน");
    const idxEval = headers.indexOf("ผลการประเมิน");
    const idxOwner = headers.indexOf("ผู้รับผิดชอบโครงการ");

    let result = [];
    
    rows.forEach(row => {
      // กรองเฉพาะบรรทัดที่ชื่อผู้รับผิดชอบตรงกับคนที่ล็อกอิน
      if (idxOwner !== -1 && String(row[idxOwner]).trim() === String(teacherName).trim()) { 
        result.push({
          group: idxGroup !== -1 ? row[idxGroup] : "",
          projectName: idxProject !== -1 ? row[idxProject] : "",
          reportUrl: idxReport !== -1 ? row[idxReport] : "",
          evalUrl: idxEval !== -1 ? row[idxEval] : ""
        });
      }
    });
    
    return { status: 'success', data: result };
  } catch (error) {
    return { status: 'error', message: error.toString() };
  }
}