// ฟังก์ชันช่วยดึงข้อมูลชีท Users เพื่อไม่ให้เขียนโค้ดซ้ำ
function getUserSheetInfo(ss) {
  const sheet = ss.getSheetByName(SHEET_NAME);
  const dataRange = sheet.getDataRange().getValues();
  const headers = dataRange[0];
  const rows = dataRange.slice(1);
  return {
    sheet, dataRange, headers, rows,
    colUser: headers.indexOf('Username'),
    colPass: headers.indexOf('Password'),
    colName: headers.indexOf('Name'),
    colPos: headers.indexOf('Position'),
    colGroup: headers.indexOf('Group'),
    colRoom: headers.indexOf('Room'),
    colImage: headers.indexOf('Image')
  };
}

function handleLogin(data, ss) {
  const { rows, colUser, colPass, colName, colPos, colGroup, colRoom, colImage } = getUserSheetInfo(ss);
  const { username, password } = data;
  
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][colUser]) === String(username) && String(rows[i][colPass]) === String(password)) {
      return {
        status: 'success', message: 'Login successful',
        userData: {
          username: rows[i][colUser],
          name: rows[i][colName],
          position: rows[i][colPos],
          group: rows[i][colGroup],
          room: rows[i][colRoom],
          image: colImage !== -1 ? rows[i][colImage] : ""
        }
      };
    }
  }
  return { status: 'error', message: 'ชื่อผู้ใช้งานหรือรหัสผ่านไม่ถูกต้อง' };
}

function handleGetAllUsers(ss) {
  const { rows, headers } = getUserSheetInfo(ss);
  let users = rows.map(row => {
    let userObj = { id: row[0] };
    headers.forEach((h, i) => { userObj[h] = row[i]; });
    return userObj;
  });
  return { status: 'success', users: users };
}

function handleUpdateUser(data, ss) {
  const { sheet, dataRange, colName, colUser, colPass, colPos, colGroup, colRoom } = getUserSheetInfo(ss);
  const { id, name, username, password, position, group, room } = data;
  
  for(let i = 1; i < dataRange.length; i++) {
    if(String(dataRange[i][0]) === String(id)) {
      if(colName !== -1) sheet.getRange(i + 1, colName + 1).setValue(name);
      if(colUser !== -1) sheet.getRange(i + 1, colUser + 1).setValue(username);
      if(colPass !== -1) sheet.getRange(i + 1, colPass + 1).setValue(password);
      if(colPos !== -1) sheet.getRange(i + 1, colPos + 1).setValue(position);
      if(colGroup !== -1) sheet.getRange(i + 1, colGroup + 1).setValue(group);
      if(colRoom !== -1) sheet.getRange(i + 1, colRoom + 1).setValue(room);
      return { status: 'success', message: 'อัปเดตข้อมูลสำเร็จ' };
    }
  }
  return { status: 'error', message: 'ไม่พบผู้ใช้งาน' };
}

function handleUploadImage(data, ss) {
  const { sheet, dataRange, headers } = getUserSheetInfo(ss);
  const { id, base64 } = data;
  
  let imgColIndex = headers.indexOf('Image');
  if(imgColIndex === -1) {
    imgColIndex = headers.length;
    sheet.getRange(1, imgColIndex + 1).setValue('Image');
  }
  for(let i = 1; i < dataRange.length; i++) {
    if(String(dataRange[i][0]) === String(id)) {
      sheet.getRange(i + 1, imgColIndex + 1).setValue(base64);
      return { status: 'success', imageUrl: base64 };
    }
  }
  return { status: 'error', message: 'ไม่พบผู้ใช้งาน' };
}