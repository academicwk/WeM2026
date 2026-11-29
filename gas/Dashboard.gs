// ==========================================
// ระบบ Dashboard ติดตามสถานะครูรวม (WeM)
// ==========================================
function handleGetTeacherDashboard(data, ss) {
  try {
    let userSheet = ss.getSheetByName('Users');
    if (!userSheet) return { status: 'error', message: 'ไม่พบฐานข้อมูล Users' };

    const targetYear = data.year || 2569;
    const rows = userSheet.getDataRange().getValues();
    let teachers = [];

    const headers = rows[0];
    const nameIdx = headers.indexOf('Name') !== -1 ? headers.indexOf('Name') : 1; 
    const posIdx = headers.indexOf('Position') !== -1 ? headers.indexOf('Position') : 4; 
    const imgIdx = headers.indexOf('Image') !== -1 ? headers.indexOf('Image') : headers.length - 1;

    // 🌟 ทะเบียนระบบย่อยและวิธีการคำนวณ (เพิ่ม Lunch และ Open Class)
    const ALL_SYSTEMS = [
      { key: 'idPlan', sheetName: 'IDPlan', type: 'single', target: 1, nameColIdx: 1, yearColIdx: 2 },
      { key: 'lessonPlan', sheetName: 'LessonPlans', type: 'multiple', target: 64, nameColIdx: 1, yearColIdx: null, colPlan: 6, colRecord: 7 },
      // 🌟 เพิ่มระบบ Lunch PLC (เป้า 30, คอลัมน์ที่ 3 คือ ModelTeacher)
      { key: 'lunchPLC', sheetName: 'Lunch PLC Logbook', type: 'single', target: 30, nameColIdx: 3, yearColIdx: null },
      // 🌟 เพิ่มระบบ Open Class PLC (เป้า 18, คอลัมน์ที่ 2 คือ Proposer)
      { key: 'openClassPLC', sheetName: 'OpenClass PLC Logbook', type: 'single', target: 18, nameColIdx: 2, yearColIdx: null },
      // ระบบอื่นๆ (ถ้ามีใช้งาน)
      // คอลัมน์ปีของ Research และ Media อยู่ลำดับที่ 3 (0=id, 1=name, 2=semester, 3=year)
      { key: 'research', sheetName: 'Research', type: 'single', target: 1, nameColIdx: 1, yearColIdx: 3 },
      { key: 'media', sheetName: 'Media', type: 'single', target: 1, nameColIdx: 1, yearColIdx: 3 },
      // ชีต TestBank ไม่มีคอลัมน์ปี จึงนับทุกรายการของครูคนนั้น
      { key: 'testBank', sheetName: 'TestBank', type: 'single', target: 1, nameColIdx: 1, yearColIdx: null }
    ];

    // ดึงรายชื่อครูทั้งหมด (ไม่เอาบุคลากรทางการศึกษา)
    for (let i = 1; i < rows.length; i++) {
      let pos = String(rows[i][posIdx] || "");
      if (pos !== "" && pos !== "-" && pos.indexOf("บุคลากรทางการศึกษา") === -1 && String(rows[i][nameIdx]) !== "Name") {
         let t = {
           name: rows[i][nameIdx],
           position: pos,
           image: rows[i][imgIdx] || "https://img2.pic.in.th/pic/default-avatar.png",
           stats: {} 
         };
         ALL_SYSTEMS.forEach(sys => t.stats[sys.key] = { count: 0, percent: 0 });
         teachers.push(t);
      }
    }

    // คำนวณร้อยละ
    ALL_SYSTEMS.forEach(sys => {
      let sheet = ss.getSheetByName(sys.sheetName);
      if (sheet) {
        let dataRows = sheet.getDataRange().getValues();
        
        teachers.forEach(t => {
          let tRows = dataRows.filter((r, i) => {
            if (i === 0) return false;
            let isNameMatch = String(r[sys.nameColIdx]) === t.name;
            let isYearMatch = (sys.yearColIdx !== null) ? String(r[sys.yearColIdx]) === String(targetYear) : true;
            return isNameMatch && isYearMatch;
          });
          
          if (sys.type === 'single') {
            let count = tRows.length;
            let pct = Math.round((count / sys.target) * 100);
            t.stats[sys.key] = { count: count, percent: pct > 100 ? 100 : pct };
            
          } else if (sys.type === 'multiple') {
            let submittedCount = 0;
            tRows.forEach(r => {
                if (sys.colPlan !== undefined && String(r[sys.colPlan] || "").trim() !== "") submittedCount++;
                if (sys.colRecord !== undefined && String(r[sys.colRecord] || "").trim() !== "") submittedCount++;
            });
            let pct = sys.target > 0 ? Math.round((submittedCount / sys.target) * 100) : 0;
            t.stats[sys.key] = { count: submittedCount, percent: pct > 100 ? 100 : pct };
          }
        });
      }
    });

    return { status: 'success', data: { teachers: teachers } };
  } catch (e) { return { status: 'error', message: e.toString() }; }
}