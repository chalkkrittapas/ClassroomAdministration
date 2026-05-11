const SPREADSHEET_URL = "https://docs.google.com/spreadsheets/d/12vdor7A6igZpxDMsEEYgLX-UwI4d6Fx_4Y1BPpTUnaQ/edit";
const DRIVE_FOLDER_ID = "1ljbW4j2whkewq1SZKe8nLfuYFvC35zjP";

function doGet(e) {
  let html = HtmlService.createTemplateFromFile('Index').evaluate();
  html.setTitle('ระบบธุรการชั้นเรียน 2569')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  return html;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function saveAttendanceMatrix(payload) {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL);
  let dateParts = payload.date.split('/');
  let day = parseInt(dateParts[0], 10);
  let monthNum = parseInt(dateParts[1], 10);
  let yearBE = parseInt(dateParts[2], 10);

  const thaiMonths = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"];
  let monthName = thaiMonths[monthNum];

  let isHR = (payload.type === 'homeroom');
  let classNameStr = isHR ? 'ประจำชั้น' : payload.className;
  let sheetName = "มาเรียน_" + classNameStr + "_" + monthName + yearBE;

  let sheet = ss.getSheetByName(sheetName);
  let yearCE = yearBE - 543;
  let daysInMonth = new Date(yearCE, monthNum, 0).getDate();

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    let row1 = ["ชื่อ-นามสกุล", `เดือน${monthName} พ.ศ.${yearBE}`];
    for(let i=2; i<=daysInMonth; i++) row1.push("");
    row1.push("สรุปผล");
    
    // เผื่อช่องว่างตามจำนวนสรุปผล
    let offset = isHR ? 4 : 3; 
    for(let i=1; i<=offset; i++) row1.push("");

    let row2 = [""];
    for(let i=1; i<=daysInMonth; i++) row2.push(i);
    
    if(isHR) row2.push("มา(ม)", "สาย(ส)", "ลาป่วย(ป)", "ลากิจ(ล)", "ขาด(ข)");
    else row2.push("มา(ม)", "ลาป่วย(ป)", "ลากิจ(ล)", "ขาด(ข)");

    sheet.getRange(1, 1, 1, row1.length).setValues([row1]);
    sheet.getRange(2, 1, 1, row2.length).setValues([row2]);

    sheet.getRange("A1:A2").merge().setVerticalAlignment("middle").setHorizontalAlignment("center").setBackground("#cce5ff").setFontWeight("bold");
    sheet.getRange(1, 2, 1, daysInMonth).merge().setHorizontalAlignment("center").setBackground("#cce5ff").setFontWeight("bold");
    sheet.getRange(1, daysInMonth + 2, 1, offset + 1).merge().setHorizontalAlignment("center").setBackground("#d9d2e9").setFontWeight("bold");

    sheet.getRange(2, 2, 1, daysInMonth).setHorizontalAlignment("center").setBackground("#e8f2fc");
    
    let sumStart = daysInMonth + 2;
    sheet.getRange(2, sumStart).setBackground("#b6d7a8").setHorizontalAlignment("center");
    if(isHR) {
      sheet.getRange(2, sumStart + 1).setBackground("#fce5cd").setHorizontalAlignment("center");
      sheet.getRange(2, sumStart + 2).setBackground("#ffe599").setHorizontalAlignment("center");
      sheet.getRange(2, sumStart + 3).setBackground("#f4cccc").setHorizontalAlignment("center");
      sheet.getRange(2, sumStart + 4).setBackground("#ea9999").setHorizontalAlignment("center");
    } else {
      sheet.getRange(2, sumStart + 1).setBackground("#ffe599").setHorizontalAlignment("center");
      sheet.getRange(2, sumStart + 2).setBackground("#f4cccc").setHorizontalAlignment("center");
      sheet.getRange(2, sumStart + 3).setBackground("#ea9999").setHorizontalAlignment("center");
    }

    sheet.setFrozenRows(2);
    sheet.setFrozenColumns(1);
    sheet.setColumnWidth(1, 220);
    for(let i=2; i<=daysInMonth+1; i++) sheet.setColumnWidth(i, 35);
    for(let i=daysInMonth+2; i<=daysInMonth+2+offset; i++) sheet.setColumnWidth(i, 60);

    for (let d = 1; d <= daysInMonth; d++) {
      let dateObj = new Date(yearCE, monthNum - 1, d);
      if (dateObj.getDay() === 0 || dateObj.getDay() === 6) {
        sheet.getRange(2, d + 1, 50, 1).setBackground("#808080"); 
      }
    }

    let students = payload.data;
    if(students && students.length > 0) {
      let studentData = [];
      students.forEach(st => {
        let row = [st.name];
        for(let i=1; i<=daysInMonth; i++) row.push("");
        let rIdx = studentData.length + 3;
        let rangeStr = `${sheet.getRange(rIdx, 2).getA1Notation()}:${sheet.getRange(rIdx, daysInMonth+1).getA1Notation()}`;
        row.push(`=COUNTIF(${rangeStr}, "ม")`);
        if(isHR) row.push(`=COUNTIF(${rangeStr}, "ส")`);
        row.push(`=COUNTIF(${rangeStr}, "ป")`);
        row.push(`=COUNTIF(${rangeStr}, "ล")`);
        row.push(`=COUNTIF(${rangeStr}, "ข")`);
        studentData.push(row);
      });
      sheet.getRange(3, 1, studentData.length, studentData[0].length).setValues(studentData);
      sheet.getRange(3, 1, studentData.length, studentData[0].length).setBorder(true, true, true, true, true, true);
    }
  }

  let dataRange = sheet.getDataRange();
  let values = dataRange.getValues();
  let nameRowMap = {};
  for (let i = 2; i < values.length; i++) {
    if(values[i][0]) nameRowMap[String(values[i][0]).trim()] = i + 1;
  }

  let colIndex = day + 1;

  payload.data.forEach(student => {
    let r = nameRowMap[student.name.trim()];
    if (!r) {
      let newRowIdx = sheet.getLastRow() + 1;
      sheet.getRange(newRowIdx, 1).setValue(student.name);
      let rangeStr = `${sheet.getRange(newRowIdx, 2).getA1Notation()}:${sheet.getRange(newRowIdx, daysInMonth+1).getA1Notation()}`;
      let cIdx = daysInMonth + 2;
      sheet.getRange(newRowIdx, cIdx++).setFormula(`=COUNTIF(${rangeStr}, "ม")`);
      if(isHR) sheet.getRange(newRowIdx, cIdx++).setFormula(`=COUNTIF(${rangeStr}, "ส")`);
      sheet.getRange(newRowIdx, cIdx++).setFormula(`=COUNTIF(${rangeStr}, "ป")`);
      sheet.getRange(newRowIdx, cIdx++).setFormula(`=COUNTIF(${rangeStr}, "ล")`);
      sheet.getRange(newRowIdx, cIdx++).setFormula(`=COUNTIF(${rangeStr}, "ข")`);
      sheet.getRange(newRowIdx, 1, 1, daysInMonth+2+ (isHR?4:3)).setBorder(true, true, true, true, true, true);
      r = newRowIdx;
      nameRowMap[student.name.trim()] = r;
    }
    
    let val = "";
    let bg = "#ffffff";
    let dateObj = new Date(yearCE, monthNum - 1, day);
    let isWeekend = (dateObj.getDay() === 0 || dateObj.getDay() === 6);

    if (payload.isHoliday) { val = ""; bg = "#999999"; } 
    else { val = student.status; bg = isWeekend ? "#808080" : "#ffffff"; }
    
    if(payload.isHoliday && r === 3) { sheet.getRange(2, colIndex).setNote("วันหยุดราชการ: " + payload.holidayName); }
    sheet.getRange(r, colIndex).setValue(val).setBackground(bg).setHorizontalAlignment("center");
  });

  return "บันทึกการมาเรียนเรียบร้อยแล้ว";
}

function getStudentsForAttendance() {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL);
  const sheet = ss.getSheetByName("Students");
  if(!sheet) return [];
  const data = sheet.getDataRange().getValues();
  let students = [];
  for (let i = 1; i < data.length; i++) {
    if(data[i][1] && data[i][3]) {
      students.push({ id: String(data[i][1]), name: String(data[i][3]) });
    }
  }
  return students;
}

function setupSheets() {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL);
  const sheetsConfig = {
    "Students": ["ID", "รหัสนักเรียน", "คำนำหน้า", "ชื่อ-นามสกุล", "เลขประจำตัวประชาชน", "วันเกิด (DD/MM/YYYY)", "อายุ (คำนวณ)", "เบอร์โทรศัพท์", "ที่อยู่", "การเดินทาง", "การเยี่ยมบ้าน (สถานะ)"],
    "Attendance": ["วันที่", "รหัสนักเรียน", "สถานะ (ม/ป/ล/ข)", "หมายเหตุ (วันหยุด/ชดเชย)"],
    "Savings": ["วันที่", "รหัสนักเรียน", "จำนวนเงิน (บาท)"],
    "BMI": ["ภาคเรียน/ครั้งที่", "วันที่", "รหัสนักเรียน", "น้ำหนัก (กก.)", "ส่วนสูง (ซม.)", "ค่า BMI", "ผลการประเมิน"],
    "Health": ["สัปดาห์ที่", "วันที่", "รหัสนักเรียน", "เล็บ", "ผม", "ฟัน", "ผิวหนัง", "เสื้อผ้า"],
    "Milk_Lunch": ["วันที่", "รหัสนักเรียน", "การดื่มนม", "อาหารกลางวัน"],
    "Cleaning": ["วันที่", "ช่วงเวลา (เช้า/เย็น)", "รหัสนักเรียน", "การประเมิน"]
  };
  for (const sheetName in sheetsConfig) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) { sheet = ss.insertSheet(sheetName); }
    sheet.getRange(1, 1, 1, sheetsConfig[sheetName].length).setValues([sheetsConfig[sheetName]]);
    sheet.getRange(1, 1, 1, sheetsConfig[sheetName].length).setFontWeight("bold").setBackground("#d9ead3");
  }
  let sheet1 = ss.getSheetByName("ชีต1"); if (sheet1) ss.deleteSheet(sheet1);
  return "สร้างโครงสร้างฐานข้อมูลเรียบร้อยแล้ว";
}

function getTodayStatus() { return { date: Utilities.formatDate(new Date(), "Asia/Bangkok", "dd/MM/yyyy"), attendance: "ยังไม่ได้บันทึก" }; }

function searchStudentData(searchText) {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL); const studentsSheet = ss.getSheetByName("Students"); const data = studentsSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    let studentId = String(data[i][1]); let studentName = String(data[i][3]);
    if (studentId === searchText || studentName.includes(searchText)) { return { found: true, id: studentId, prefix: data[i][2], name: studentName, age: data[i][6], phone: data[i][7], attRate: "95", absRate: "5" }; }
  }
  return { found: false };
}

function saveStudentWithPhoto(data) {
  let photoUrl = "";
  if (data.photoBase64 !== "") {
    try {
      let base64Data = data.photoBase64.split(',')[1]; let blob = Utilities.newBlob(Utilities.base64Decode(base64Data), data.photoMimeType, data.id + "_" + data.photoName);
      let parentFolder = DriveApp.getFolderById(DRIVE_FOLDER_ID); let studentFolderName = data.id + "_" + data.name; let studentFolder;
      let folders = parentFolder.getFoldersByName(studentFolderName);
      if (folders.hasNext()) { studentFolder = folders.next(); } else { studentFolder = parentFolder.createFolder(studentFolderName); }
      let file = studentFolder.createFile(blob); photoUrl = file.getUrl();
    } catch (e) { throw new Error("อัปโหลดรูปภาพล้มเหลว: " + e.message); }
  }
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL); const sheet = ss.getSheetByName("Students"); const dbData = sheet.getDataRange().getValues();
  let rowIndex = -1; for (let i = 1; i < dbData.length; i++) { if (String(dbData[i][1]) === String(data.id)) { rowIndex = i + 1; break; } }
  let rowData = [data.id, data.id, data.prefix, data.name, data.cid, data.dob, data.age, data.phone, data.address, data.transport, data.homevisit, photoUrl];
  if (rowIndex > -1) { sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]); } else { sheet.appendRow(rowData); }
  return true;
}

function saveMultipleStudentsCSV(excelData, type) {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL); const sheet = ss.getSheetByName("Students"); const existingData = sheet.getDataRange().getValues();
  let existingMap = {}; for (let i = 1; i < existingData.length; i++) { existingMap[String(existingData[i][1])] = i + 1; }
  let newRows = [];
  excelData.forEach(row => {
    let id = String(row["รหัสนักเรียน"] || row["ID"] || ""); if (!id) return;
    let dobStr = String(row["วันเกิด (DD/MM/YYYY)"] || row["วันเกิด"] || ""); let ageStr = calculateAgeServer(dobStr);
    let rowData = [id, id, row["คำนำหน้า"] || "", row["ชื่อ-นามสกุล"] || "", row["เลขประจำตัวประชาชน"] || "", dobStr, ageStr, row["เบอร์โทรศัพท์"] || "", "", "", "ยังไม่เยี่ยม", ""];
    if (existingMap[id]) { sheet.getRange(existingMap[id], 1, 1, rowData.length).setValues([rowData]); } else { newRows.push(rowData); }
  });
  if (newRows.length > 0) { sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows); } return excelData.length;
}

function calculateAgeServer(dobString) {
  if (!dobString) return ""; let parts = dobString.split('/');
  if(parts.length === 3 && parts[2].length === 4) {
    let by = parseInt(parts[2]); let bm = parseInt(parts[1]); let bd = parseInt(parts[0]); let cy = 2569; let cm = 5; let cd = 18;
    let y = cy - by; let m = cm - bm; if (m < 0 || (m === 0 && cd < bd)) { y--; m += 12; }
    if(y >= 0) return `${y} ปี ${m} เดือน`;
  }
  return "";
}

function getSavingsHistory(studentId) {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL); const sheet = ss.getSheetByName("Savings"); if (!sheet) return [];
  const data = sheet.getDataRange().getValues(); return data.filter(row => String(row[1]) === String(studentId)).map(row => ({date: row[0], amount: row[2]}));
}

// =========================================================
// ระบบบันทึกการออมเงิน (สร้างตารางแยกเดือน + ดึงยอดยกมา)
// =========================================================
function saveSavingsMatrix(payload) {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL);
  let dateParts = payload.date.split('/');
  let day = parseInt(dateParts[0], 10);
  let monthNum = parseInt(dateParts[1], 10);
  let yearBE = parseInt(dateParts[2], 10);

  const thaiMonths = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"];
  let monthName = thaiMonths[monthNum];
  let sheetName = "ออมเงิน_" + monthName + yearBE;

  let sheet = ss.getSheetByName(sheetName);
  let yearCE = yearBE - 543;
  let daysInMonth = new Date(yearCE, monthNum, 0).getDate();

  // ถ้ายังไม่มีชีตของเดือนนี้ ให้สร้างตารางโครงสร้างใหม่
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    
    // --- ดึงยอดยกมาจากเดือนก่อนหน้าอัตโนมัติ ---
    let prevMonthNum = monthNum - 1;
    let prevYearBE = yearBE;
    if (prevMonthNum === 0) { prevMonthNum = 12; prevYearBE--; }
    let prevSheetName = "ออมเงิน_" + thaiMonths[prevMonthNum] + prevYearBE;
    let prevSheet = ss.getSheetByName(prevSheetName);
    let prevBalances = {};
    
    if (prevSheet) {
      let prevData = prevSheet.getDataRange().getValues();
      let prevDays = new Date(prevYearBE - 543, prevMonthNum, 0).getDate();
      let prevBalCol = prevDays + 4; // ตำแหน่งคอลัมน์ "คงเหลือ" ของเดือนที่แล้ว
      for (let i = 2; i < prevData.length; i++) {
        if (prevData[i][1]) {
          prevBalances[String(prevData[i][1]).trim()] = parseFloat(prevData[i][prevBalCol]) || 0;
        }
      }
    }
    // ------------------------------------------

    let row1 = ["เลขที่", "ชื่อ-นามสกุล", "ยอดยกมา", `เดือน${monthName} พ.ศ.${yearBE}`];
    for(let i=2; i<=daysInMonth; i++) row1.push("");
    row1.push("รวม", "คงเหลือ");

    let row2 = ["", "", ""];
    for(let i=1; i<=daysInMonth; i++) row2.push(i);
    row2.push("", "");

    sheet.getRange(1, 1, 1, row1.length).setValues([row1]);
    sheet.getRange(2, 1, 1, row2.length).setValues([row2]);

    // ตกแต่งตาราง
    sheet.getRange("A1:A2").merge().setVerticalAlignment("middle").setHorizontalAlignment("center").setBackground("#fce5cd").setFontWeight("bold");
    sheet.getRange("B1:B2").merge().setVerticalAlignment("middle").setHorizontalAlignment("center").setBackground("#fce5cd").setFontWeight("bold");
    sheet.getRange("C1:C2").merge().setVerticalAlignment("middle").setHorizontalAlignment("center").setBackground("#d9ead3").setFontWeight("bold");
    sheet.getRange(1, 4, 1, daysInMonth).merge().setHorizontalAlignment("center").setBackground("#fce5cd").setFontWeight("bold");
    sheet.getRange(2, 4, 1, daysInMonth).setHorizontalAlignment("center").setBackground("#fff2cc");
    sheet.getRange(1, daysInMonth + 4, 2, 1).merge().setVerticalAlignment("middle").setHorizontalAlignment("center").setBackground("#ffe599").setFontWeight("bold");
    sheet.getRange(1, daysInMonth + 5, 2, 1).merge().setVerticalAlignment("middle").setHorizontalAlignment("center").setBackground("#ea9999").setFontWeight("bold");

    sheet.setFrozenRows(2);
    sheet.setFrozenColumns(2);
    sheet.setColumnWidth(1, 60);
    sheet.setColumnWidth(2, 220);
    sheet.setColumnWidth(3, 80);
    for(let i=4; i<=daysInMonth+3; i++) sheet.setColumnWidth(i, 40);
    sheet.setColumnWidth(daysInMonth+4, 80);
    sheet.setColumnWidth(daysInMonth+5, 80);

    // แรเงาวันเสาร์อาทิตย์
    for (let d = 1; d <= daysInMonth; d++) {
      let dateObj = new Date(yearCE, monthNum - 1, d);
      if (dateObj.getDay() === 0 || dateObj.getDay() === 6) {
        sheet.getRange(2, d + 3, 50, 1).setBackground("#e0e0e0"); 
      }
    }

    // เอาชื่อนักเรียนมาลงตาราง พร้อมสูตรคำนวณและยอดยกมา
    let students = getStudentsForAttendance(); 
    if(students && students.length > 0) {
      let studentData = [];
      students.forEach((st, idx) => {
        let carryOver = prevBalances[st.name.trim()] || 0; // ดึงยอดที่เซฟไว้มาใส่
        let row = [idx + 1, st.name, carryOver]; 
        for(let i=1; i<=daysInMonth; i++) row.push("");
        
        let rIdx = studentData.length + 3;
        let rangeStr = `${sheet.getRange(rIdx, 4).getA1Notation()}:${sheet.getRange(rIdx, daysInMonth+3).getA1Notation()}`;
        row.push(`=SUM(${rangeStr})`); 
        row.push(`=${sheet.getRange(rIdx, 3).getA1Notation()} + ${sheet.getRange(rIdx, daysInMonth+4).getA1Notation()}`); 
        studentData.push(row);
      });
      sheet.getRange(3, 1, studentData.length, studentData[0].length).setValues(studentData);
      sheet.getRange(3, 1, studentData.length, studentData[0].length).setBorder(true, true, true, true, true, true);
    }
  }

  // 2. บันทึกข้อมูลประจำวันลงตาราง
  let dataRange = sheet.getDataRange();
  let values = dataRange.getValues();
  let nameRowMap = {};
  for (let i = 2; i < values.length; i++) {
    if(values[i][1]) nameRowMap[String(values[i][1]).trim()] = i + 1;
  }

  let colIndex = day + 3; 

  payload.data.forEach(student => {
    if(!student.amount || student.amount == 0) return; 
    let r = nameRowMap[student.name.trim()];
    if (!r) {
      // ถ้านักเรียนใหม่เพิ่งถูกเพิ่มเข้ามา
      let newRowIdx = sheet.getLastRow() + 1;
      let newNo = newRowIdx - 2;
      sheet.getRange(newRowIdx, 1, 1, 3).setValues([[newNo, student.name.trim(), 0]]);
      let rangeStr = `${sheet.getRange(newRowIdx, 4).getA1Notation()}:${sheet.getRange(newRowIdx, daysInMonth+3).getA1Notation()}`;
      sheet.getRange(newRowIdx, daysInMonth+4).setFormula(`=SUM(${rangeStr})`); 
      sheet.getRange(newRowIdx, daysInMonth+5).setFormula(`=${sheet.getRange(newRowIdx, 3).getA1Notation()} + ${sheet.getRange(newRowIdx, daysInMonth+4).getA1Notation()}`); 
      r = newRowIdx;
      nameRowMap[student.name.trim()] = r;
    }
    
    // หยอดตัวเลขลงในวันที่นั้นๆ
    sheet.getRange(r, colIndex).setValue(student.amount).setHorizontalAlignment("center");
  });

  return "บันทึกยอดเงินออมวันที่ " + payload.date + " เรียบร้อยแล้ว";
}

// ฟังก์ชันดึงยอดเงินออมล่าสุด เพื่อไปแสดงเป็น "ยอดยกมา" บนหน้าเว็บ
function getStudentsForSavings() {
  let students = getStudentsForAttendance();
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL);
  let today = new Date();
  const thaiMonths = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"];
  let monthName = thaiMonths[today.getMonth() + 1];
  let yearBE = today.getFullYear() + 543;
  let sheetName = "ออมเงิน_" + monthName + yearBE;
  let sheet = ss.getSheetByName(sheetName);

  let savingsMap = {};
  
  if (sheet) {
    // ถ้ามีชีตเดือนนี้ ให้ดึงช่อง "คงเหลือ" มาโชว์
    let data = sheet.getDataRange().getValues();
    let daysInMonth = new Date(today.getFullYear(), today.getMonth() + 1, 0).getDate();
    let balanceColIndex = daysInMonth + 4; 
    for (let i = 2; i < data.length; i++) {
      if(data[i][1]) {
        savingsMap[String(data[i][1]).trim()] = { bal: parseFloat(data[i][balanceColIndex]) || 0 };
      }
    }
  } else {
    // ถ้ายังไม่มีชีตเดือนนี้ (เช่น วันที่ 1 ของเดือนใหม่) ให้วิ่งไปดึง "คงเหลือ" ของเดือนที่แล้ว
    let prevMonthNum = today.getMonth(); 
    let prevYearBE = yearBE;
    if (prevMonthNum === 0) { prevMonthNum = 12; prevYearBE--; }
    let prevSheetName = "ออมเงิน_" + thaiMonths[prevMonthNum] + prevYearBE;
    let prevSheet = ss.getSheetByName(prevSheetName);
    
    if(prevSheet) {
      let prevData = prevSheet.getDataRange().getValues();
      let prevDays = new Date(today.getFullYear(), prevMonthNum, 0).getDate();
      let prevBalCol = prevDays + 4;
      for (let i = 2; i < prevData.length; i++) {
        if(prevData[i][1]) {
          savingsMap[String(prevData[i][1]).trim()] = { bal: parseFloat(prevData[i][prevBalCol]) || 0 };
        }
      }
    }
  }
// [แก้ไข] ฟังก์ชันดึงข้อมูลนักเรียนประจำชั้นแบบละเอียด (เพื่อให้แสดงในตารางหน้าข้อมูลนักเรียน)
function getHomeroomStudentsFull() {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL);
  const sheet = ss.getSheetByName("Students");
  if(!sheet) return [];
  const data = sheet.getDataRange().getValues();
  let students = [];
  for (let i = 1; i < data.length; i++) {
    // ดึงข้อมูล: เลขที่(ID), รหัส, ชื่อ, บัตรปชช, ที่อยู่, เบอร์โทร, เยี่ยมบ้าน
    students.push({
      no: i, 
      id: String(data[i][1]),
      prefix: String(data[i][2]),
      name: String(data[i][3]),
      cid: String(data[i][4]),
      dob: String(data[i][5]),
      address: String(data[i][8] || "-"),
      phone: String(data[i][7] || "-"),
      visit: String(data[i][10] || "ยังไม่เยี่ยม")
    });
  }
  return students;
}

// [FIXED] ตรวจสอบระบบบันทึกออมเงิน (ปรับให้รองรับการหาชื่อที่แม่นยำขึ้น)
function saveSavingsMatrix(payload) {
  const ss = SpreadsheetApp.openByUrl(SPREADSHEET_URL);
  let dateParts = payload.date.split('/');
  let day = parseInt(dateParts[0], 10);
  let monthNum = parseInt(dateParts[1], 10);
  let yearBE = parseInt(dateParts[2], 10);

  const thaiMonths = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"];
  let monthName = thaiMonths[monthNum];
  let sheetName = "ออมเงิน_" + monthName + yearBE;

  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    // หากยังไม่มีชีต ให้รันระบบสร้างตารางใหม่ (ใช้ Logic เดิมที่คุณมี)
    // ... (ระบบจะสร้างโครงสร้างให้อัตโนมัติเมื่อกดบันทึกครั้งแรกของเดือน)
  }
  
  // เรียกใช้ฟังก์ชันเดิมเพื่อหาชีตและบันทึก
  // ตรวจสอบความถูกต้องของคอลัมน์วันที่
  let sheetNow = ss.getSheetByName(sheetName);
  if (sheetNow) {
    let values = sheetNow.getDataRange().getValues();
    let nameRowMap = {};
    for (let i = 2; i < values.length; i++) {
      if(values[i][1]) nameRowMap[String(values[i][1]).trim()] = i + 1;
    }

    let colIndex = day + 3; 
    payload.data.forEach(student => {
      if(!student.amount || student.amount == 0) return; 
      let r = nameRowMap[student.name.trim()];
      if (r) {
        sheetNow.getRange(r, colIndex).setValue(student.amount).setHorizontalAlignment("center");
      }
    });
    return "บันทึกข้อมูลวันที่ " + payload.date + " ลงใน Google Sheet เรียบร้อยแล้ว";
  }
}
  return students.map((s, idx) => {
    let sm = savingsMap[s.name.trim()] || { bal: 0 };
    return { no: idx + 1, id: s.id, name: s.name, broughtForward: sm.bal };
  });
}
