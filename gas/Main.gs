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

function processAction(action, data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  
  if (action === 'login') return handleLogin(data, ss);
  if (action === 'getAllUsers') return handleGetAllUsers(ss);
  if (action === 'updateUser') return handleUpdateUser(data, ss);
  if (action === 'uploadImage') return handleUploadImage(data, ss);
  if (action === 'uploadBackground') return handleUploadBackground(data);
  
  if (action === 'getSettings') return handleGetSettings(ss);
  if (action === 'saveSetting') return handleSaveSetting(data, ss);

  if (action === 'saveSubjectHeader') return handleSaveSubjectHeader(data, ss);
  if (action === 'getSubjectHeader') return handleGetSubjectHeader(data, ss);
  if (action === 'getLessonPlans') return handleGetLessonPlans(data, ss);
  if (action === 'uploadLessonPlan') return handleUploadLessonPlan(data, ss);

  // --- โซนระบบ PLC ---
  if (action === 'getPLCPlanLunch') return handleGetPLCPlanLunch(data, ss);
  if (action === 'savePLCPlanLunch') return handleSavePLCPlanLunch(data, ss);
  if (action === 'getPLCPlanOpenClass') return handleGetPLCPlanOpenClass(data, ss);
  if (action === 'savePLCPlanOpenClass') return handleSavePLCPlanOpenClass(data, ss);
  if (action === 'getPLCLogbookData') return handleGetPLCLogbookData(data, ss);
  if (action === 'saveLunchLogbook') return handleSaveLunchLogbook(data, ss);
  if (action === 'saveOpenClassLogbook') return handleSaveOpenClassLogbook(data, ss);
  
  if (action === 'getResearch') return handleGetResearch(data, ss);
  if (action === 'saveResearch') return handleSaveResearch(data, ss);
  if (action === 'deleteResearch') return handleDeleteResearch(data, ss);

  if (action === 'getMedia') return handleGetMedia(data, ss);
  if (action === 'saveMedia') return handleSaveMedia(data, ss);
  if (action === 'deleteMedia') return handleDeleteMedia(data, ss);

  if (action === 'getIDPlan') return handleGetIDPlan(data, ss);
  if (action === 'saveIDPlan') return handleSaveIDPlan(data, ss);
  if (action === 'deleteIDPlan') return handleDeleteIDPlan(data, ss);

  if (action === 'getTeacherDashboard') return handleGetTeacherDashboard(data, ss);

  if (action === 'getSalaryReview') return handleGetSalaryReview(data, ss);
  if (action === 'saveSalaryReview') return handleSaveSalaryReview(data, ss);
  if (action === 'deleteSalaryReview') return handleDeleteSalaryReview(data, ss);
  
  if (action === 'savePreQA') return handleSavePreQA(data, ss);
  if (action === 'getPreQAData') return handleGetPreQAData(data, ss);

  if (action === 'getAllPLCTrackingData') return handleGetAllPLCTrackingData(ss);
  
  if (action === 'getTestBank') return handleGetTestBank(data, ss);
  if (action === 'uploadTestBankFile') return handleUploadTestBankFile(data, ss);
  if (action === 'reviewTestBank') return handleReviewTestBank(data, ss);
  if (action === 'saveAnswerKey') return handleSaveAnswerKey(data, ss);
  
  // 🌟 เพิ่มเงื่อนไขสำหรับระบบหลักสูตรสถานศึกษา
  if (action === 'getCurriculumData') return handleGetCurriculumData(data, ss);
  // 🌟 เพิ่มเงื่อนไขสำหรับระบบรายงานการเยี่ยมบ้าน 🌟
  if (action === 'getSiteVisitData') return handleGetSiteVisit(data, ss);
  // 🌟 เพิ่มเงื่อนไขสำหรับระบบบริหารโครงการ
  if (action === 'getProjectData') return handleGetProjectData(data, ss);
  return { status: 'error', message: 'Invalid action request (ไม่พบคำสั่งนี้ในระบบ)' };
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