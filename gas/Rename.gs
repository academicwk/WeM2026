function renameDriveFilesFromSheet() {
  // ระบุชื่อชีตที่ต้องการดึงข้อมูล
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("TestBank");
  var data = sheet.getDataRange().getValues();
  
  // วนลูปเริ่มจากแถวที่ 2 (index 1) เพื่อข้ามหัวตาราง
  for (var i = 1; i < data.length; i++) {
    var refId = data[i][0];    // คอลัมน์ A (รหัสอ้างอิง)
    var subject = data[i][3];  // คอลัมน์ D (รายวิชา)
    var grade = data[i][4];    // คอลัมน์ E (ชั้น)
    var url = data[i][8];      // คอลัมน์ I (ไฟล์ข้อสอบ)
    
    // ตรวจสอบว่าช่องลิงก์ไม่ว่างเปล่าและเป็นลิงก์ Google Drive
    if (url && url.toString().includes("drive.google.com")) {
      try {
        // ใช้ Regular Expression ดึงเฉพาะ File ID ออกมาจากลิงก์
        var fileIdMatch = url.match(/[-\w]{25,}/);
        
        if (fileIdMatch) {
          var fileId = fileIdMatch[0];
          var file = DriveApp.getFileById(fileId);
          
          // สร้างชื่อไฟล์ใหม่ตามรูปแบบ [รหัสอ้างอิง] - [รายวิชา] - [ชั้น]
          var newName = refId + " - " + subject + " - " + grade;
          file.setName(newName);
        }
      } catch (e) {
        // บันทึกข้อผิดพลาดหากเข้าถึงไฟล์ไม่ได้ (เช่น ไม่ได้รับสิทธิ์ หรือลิงก์ผิด)
        Logger.log("ไม่สามารถเปลี่ยนชื่อไฟล์ในแถวที่ " + (i + 1) + " ได้: " + e.message);
      }
    }
  }
}