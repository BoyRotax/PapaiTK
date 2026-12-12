/**
 * ระบบบริหารจัดการศูนย์พัฒนาเด็กเล็ก - ฉบับสมบูรณ์ (Ultimate Edition)
 *
 * การแก้ไขจากฉบับเดิม (ดู apps-script/README.md):
 *  1. เพิ่ม action getAttendanceReport (ใช้พิมพ์ใบเช็คชื่อรายเดือน attendance_report.html)
 *  2. แก้ saveRoutineData ให้หาแถวเดิมเจอ (ตัด ' หน้าวันที่ก่อนเทียบ) ไม่เพิ่มแถวซ้ำ
 *  3. เพิ่มทะเบียนใบเสร็จเรียนพิเศษ เลขที่รันต่อเนื่อง (getSpecialReceipts, issueSpecialReceipts)
 *  4. เพิ่มประวัติการชำระเรียนพิเศษ (ชีต SpecialPaymentLog, getSpecialPaymentLog) และไม่ใช้สลิปเดือนเก่ากับเดือนใหม่
 *  5. getUsers ไม่ส่งรหัสผ่านออกไป, saveUser แก้ไขโดยเว้นรหัสผ่านว่าง = ใช้รหัสเดิม
 */

const SHEET_STUDENTS  = "Students";
const SHEET_USERS     = "Users";
const SHEET_TEACHERS  = "Teachers";
const SHEET_ATTEND    = "Attendance";
const SHEET_GROWTH    = "Growth";
const SHEET_HOLIDAYS  = "Holidays";
const SHEET_SPECIAL   = "SpecialStudents";
const SHEET_NEWS      = "News";
const SHEET_ROUTINE   = "DailyRoutine";
const SHEET_RECEIPTS  = "SpecialReceipts";
const SHEET_PAYLOG    = "SpecialPaymentLog";
const RECEIPT_PREFIX  = "SP";   // เลขที่ใบเสร็จ: SP2569-0001 (เริ่ม 0001 ใหม่ทุกปี พ.ศ.)
const DRIVE_FOLDER_ID = "1kY6uz84wD9oKF3Zg_4sPotO7719BdJ4P"; 

function forceDriveAuth() {
  DriveApp.createFile("dummy_test.txt", "Auth Test");
  SpreadsheetApp.getActive();
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var action = e.parameter.action;
    
    if (action === "login") return handleLogin(ss, e.parameter.username, e.parameter.password);
    if (action === "getStudents") return getAllData(ss, SHEET_STUDENTS);
    if (action === "getTeachers") return getAllData(ss, SHEET_TEACHERS);
    if (action === "searchStudent") return searchData(ss, SHEET_STUDENTS, 1, e.parameter.id);
    if (action === "checkHoliday") return createResponse(checkHoliday(e.parameter.date));
    if (action === "getKitchenData") return createResponse(getKitchenSummary());
    if (action === "getSpecialStudents") return getSpecialStudentsList();
    if (action === "getSpecialReceipts") return getSpecialReceipts();
    if (action === "getSpecialPaymentLog") return getSpecialPaymentLog(e.parameter.studentId);
    if (action === "getRoutineReport") return getRoutineReport(e.parameter);
    if (action === "getPresentStudents") return getPresentStudents(e.parameter.date);
    if (action === "getAttendanceReport") return getAttendanceReport();   // 🌟 ใหม่
    if (action === "getAllHolidays") return getAllHolidays();
    if (action === "getNews") return getNewsData(3);
    if (action === "getAllNews") return getNewsData(null);

    // 🌟 ระบบจัดการตั้งค่าและผู้ใช้
    if (action === "getUsers") return getAllUsers();
    if (action === "getSettings") return getSettings();

    return createResponse({ "status": "error", "msg": "Invalid Action in doGet" });
  } catch (error) { 
    return createResponse({ "status": "error", "msg": error.message });
  }
}

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var action = "";
    var requestData = {};

    if (e.postData && e.postData.contents) {
      try {
        requestData = JSON.parse(e.postData.contents);
        action = requestData.action;
      } catch(err) {
        action = e.parameter.action;
        requestData = e.parameter;
      }
    } else {
      action = e.parameter.action;
      requestData = e.parameter;
    }

    if (!action) return createResponse({ "status": "error", "msg": "No action specified" });
    
    if (action === "deleteStudent") return deleteData(ss, SHEET_STUDENTS, 1, requestData.studentId);
    if (action === "updateStudent" || action === "insertStudent") return saveStudent(ss, requestData, action);
    if (action === "deleteTeacher") return deleteData(ss, SHEET_TEACHERS, 1, requestData.empId); 
    if (action === "updateTeacher" || action === "insertTeacher") return saveTeacher(ss, requestData, action);
    if (action === "saveAttendance") return saveAttendanceList(requestData.data || e.parameter.data);
    if (action === "saveGrowth") return saveGrowthData(requestData.data || e.parameter.data);
    if (action === "getParentPortalData") return getParentPortalData(requestData.studentId || e.parameter.studentId);
    if (action === "saveRoutine") return saveRoutineData(requestData.data || e.parameter.data);
    
    if (action === "saveSpecialStudent") {
      var payload = typeof requestData.data === 'string' ? JSON.parse(requestData.data) : (requestData.data || requestData);
      return saveSpecialStudent(payload);
    }
    if (action === "updateSpecialPayment") {
      var payload = typeof requestData.data === 'string' ? JSON.parse(requestData.data) : (requestData.data || requestData);
      return updateSpecialPayment(payload);
    }
    if (action === "issueSpecialReceipts") {
      var payload = typeof requestData.data === 'string' ? JSON.parse(requestData.data) : (requestData.data || requestData);
      return issueSpecialReceipts(payload);
    }
    if (action === "saveNews") {
      var payload = typeof requestData.data === 'string' ? JSON.parse(requestData.data) : (requestData.data || requestData);
      return saveNewsData(payload);
    }
    if (action === "deleteNews") {
      var payload = typeof requestData.data === 'string' ? JSON.parse(requestData.data) : (requestData.data || requestData);
      return deleteNewsData(payload.newsId);
    }

    // 🌟 ระบบจัดการตั้งค่าและผู้ใช้
    if (action === "saveUser") return saveUserData(requestData.data || e.parameter.data);
    if (action === "deleteUser") return deleteUserData(requestData.username || e.parameter.username);
    if (action === "saveSettings") return saveSettingsData(requestData.data || e.parameter.data);

    return createResponse({ "status": "error", "msg": "Invalid Action in doPost: " + action });
  } catch (error) { 
    // Fallback แบบเก่าสำหรับ Form URL Encoded
    if (e.parameter && e.parameter.action) {
      if (e.parameter.action === "saveSpecialStudent") return saveSpecialStudent(JSON.parse(e.parameter.data));
      if (e.parameter.action === "updateSpecialPayment") return updateSpecialPayment(JSON.parse(e.parameter.data));
      if (e.parameter.action === "issueSpecialReceipts") return issueSpecialReceipts(JSON.parse(e.parameter.data));
      if (e.parameter.action === "saveRoutine") return saveRoutineData(JSON.parse(e.parameter.data));
      if (e.parameter.action === "saveUser") return saveUserData(JSON.parse(e.parameter.data));
      if (e.parameter.action === "saveSettings") return saveSettingsData(JSON.parse(e.parameter.data));
    }
    return createResponse({ "status": "error", "msg": "doPost Error: " + error.message });
  }
}

// ==========================================
// 🧑‍💻 ระบบจัดการผู้ใช้งาน (Users)
// ==========================================
function getAllUsers() {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_USERS);
    if (!sheet) return createResponse([]);
    var data = sheet.getDataRange().getDisplayValues();
    var users = [];
    for (var i = 1; i < data.length; i++) {
      users.push({
        Username: data[i][1], Name: data[i][3], // ไม่ส่งรหัสผ่านออกไป
        Role: data[i][4], ClassLevel: data[i][5], Room: data[i][6], Status: data[i][7]
      });
    }
    return createResponse({status: "success", data: users});
  } catch (e) { return createResponse({status: "error", msg: e.message}); }
}

function saveUserData(dataParam) {
  try {
    var dataObj = typeof dataParam === 'string' ? JSON.parse(dataParam) : dataParam;
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_USERS);
    if (!sheet) return createResponse({status: "error", msg: "ไม่พบชีต Users"});
    
    var data = sheet.getDataRange().getValues();
    var timestamp = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
    var rowIndex = -1;

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]).toLowerCase() === String(dataObj.Username).toLowerCase()) {
        rowIndex = i + 1; break;
      }
    }

    var password = String(dataObj.Password || "").trim();
    // แก้ไขผู้ใช้: เว้นรหัสผ่านว่าง = ใช้รหัสเดิม (getUsers ไม่ส่งรหัสผ่านให้หน้าเว็บแล้ว)
    if (dataObj.isEdit === true && !password && rowIndex > -1) password = data[rowIndex - 1][2];
    if (!password) return createResponse({status: "error", msg: "กรุณาตั้งรหัสผ่าน"});

    var rowData = [
      timestamp, dataObj.Username, password, dataObj.Name, 
      dataObj.Role, dataObj.ClassLevel || "", dataObj.Room || "", dataObj.Status || "เปิดใช้งาน"
    ];

    if (dataObj.isEdit === true) {
      if (rowIndex > -1) {
        sheet.getRange(rowIndex, 1, 1, 8).setValues([rowData]);
        return createResponse({status: "success", msg: "อัปเดตผู้ใช้งานเรียบร้อย"});
      } else {
        return createResponse({status: "error", msg: "ไม่พบผู้ใช้งานนี้ในระบบ"});
      }
    } else {
      if (rowIndex > -1) {
        return createResponse({status: "error", msg: "Username นี้มีอยู่ในระบบแล้ว กรุณาใช้ชื่ออื่น"});
      } else {
        sheet.appendRow(rowData);
        return createResponse({status: "success", msg: "เพิ่มผู้ใช้งานใหม่เรียบร้อย"});
      }
    }
  } catch (e) { return createResponse({status: "error", msg: e.message}); }
}

function deleteUserData(username) {
  try {
    if(String(username).toLowerCase() === 'admin') return createResponse({status: "error", msg: "ไม่สามารถลบบัญชีผู้ดูแลระบบหลักได้"});
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_USERS);
    var data = sheet.getDataRange().getValues();
    var rowIndex = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]).toLowerCase() === String(username).toLowerCase()) { rowIndex = i + 1; break; }
    }
    if (rowIndex > -1) {
      sheet.deleteRow(rowIndex);
      return createResponse({status: "success", msg: "ลบผู้ใช้งานเรียบร้อย"});
    }
    return createResponse({status: "error", msg: "ไม่พบผู้ใช้งาน"});
  } catch (e) { return createResponse({status: "error", msg: e.message}); }
}

// ==========================================
// ⚙️ ระบบตั้งค่า (Settings)
// ==========================================
function getSettings() {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Settings");
    if (!sheet) return createResponse({});
    var data = sheet.getDataRange().getDisplayValues();
    var settings = {};
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]) settings[data[i][0]] = data[i][1];
    }
    return createResponse({status: "success", data: settings});
  } catch (e) { return createResponse({status: "error", msg: e.message}); }
}

function saveSettingsData(dataParam) {
  try {
    var dataObj = typeof dataParam === 'string' ? JSON.parse(dataParam) : dataParam;
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Settings");
    if (!sheet) {
        sheet = ss.insertSheet("Settings");
        sheet.appendRow(["Key", "Value"]);
    }

    var keys = Object.keys(dataObj);
    for (var k = 0; k < keys.length; k++) {
      var keyName = keys[k];
      var val = dataObj[keyName];

      if (keyName === "SchoolLogo" && String(val).startsWith("data:image")) {
         var url = uploadImageToDrive(val, "LOGO_" + new Date().getTime() + ".png");
         if (!url.startsWith("ERROR")) val = url; 
      }

      var data = sheet.getDataRange().getValues();
      var found = false;
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === keyName) {
           sheet.getRange(i + 1, 2).setValue("'" + val); 
           found = true; break;
        }
      }
      if (!found) sheet.appendRow([keyName, "'" + val]);
    }
    return createResponse({status: "success", msg: "บันทึกการตั้งค่าเรียบร้อย"});
  } catch (e) { return createResponse({status: "error", msg: e.message}); }
}

// ==========================================
// 📰 ระบบข่าวสารและกิจกรรม (News)
// ==========================================
function getNewsData(limit) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NEWS);
    if (!sheet) return createResponse([]);
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return createResponse([]);
    
    var headers = data[0];
    var result = [];
    for (var i = data.length - 1; i >= 1; i--) {
      var obj = {};
      headers.forEach(function(h, idx) { obj[h] = data[i][idx]; });
      result.push(obj);
      if (limit && result.length >= limit) break;
    }
    return createResponse({ status: "success", data: result });
  } catch(e) { return createResponse({ status: "error", msg: e.message }); }
}

function saveNewsData(data) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NEWS) || ss.insertSheet(SHEET_NEWS);
    if (sheet.getLastRow() === 0) sheet.appendRow(["Timestamp", "NewsDate", "Title", "Content", "ImageUrl"]);

    var timestamp = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
    if (data.editId) {
       var sData = sheet.getDataRange().getValues();
       var rowIndex = -1;
       for(var i=1; i<sData.length; i++) {
         if(String(sData[i][0]) === String(data.editId)) { rowIndex = i + 1; break; }
       }
       if (rowIndex > -1) {
          var imageUrl = sData[rowIndex-1][4];
          if (data.base64Image) {
             imageUrl = uploadImageToDrive(data.base64Image, "NEWS_" + new Date().getTime() + ".jpg");
          }
          sheet.getRange(rowIndex, 2).setValue(data.newsDate);
          sheet.getRange(rowIndex, 3).setValue(data.title);
          sheet.getRange(rowIndex, 4).setValue(data.content);
          sheet.getRange(rowIndex, 5).setValue(imageUrl);
          return createResponse({ status: "success", msg: "อัปเดตข่าวสารเรียบร้อยแล้ว!" });
       }
    }

    var imageUrl = "https://images.unsplash.com/photo-1588072432836-e10032774350?auto=format&fit=crop&w=800&q=80";
    if (data.base64Image) {
      imageUrl = uploadImageToDrive(data.base64Image, "NEWS_" + new Date().getTime() + ".jpg");
      if (imageUrl.startsWith("ERROR")) throw new Error("อัปโหลดรูปไม่สำเร็จ: " + imageUrl);
    }

    sheet.appendRow([timestamp, data.newsDate, data.title, data.content, imageUrl]);
    return createResponse({ status: "success", msg: "ลงข่าวสารเรียบร้อยแล้ว!" });
  } catch (e) { return createResponse({ status: "error", msg: e.message }); }
}

function deleteNewsData(newsId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NEWS);
    if (!sheet) return createResponse({status: "error", msg: "ไม่พบฐานข้อมูลข่าวสาร"});
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(newsId)) {
        sheet.deleteRow(i + 1);
        return createResponse({ status: "success", msg: "ลบข่าวสารเรียบร้อย" });
      }
    }
    return createResponse({ status: "error", msg: "ไม่พบข้อมูลที่ต้องการลบ" });
  } catch (e) { return createResponse({ status: "error", msg: e.message }); }
}

// ==========================================
// ส่วนภาคปกติของระบบ
// ==========================================
function getSpecialStudentsList() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SPECIAL);
  if (!sheet) return createResponse([]);
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return createResponse([]);
  var headers = data[0], result = [];
  for (var i = 1; i < data.length; i++) {
    var obj = {};
    headers.forEach(function(h, idx) { obj[h] = data[i][idx]; });
    result.push(obj);
  }
  return createResponse(result);
}

function saveSpecialStudent(data) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_SPECIAL);
    if (!sheet) { 
        sheet = ss.insertSheet(SHEET_SPECIAL); 
        sheet.appendRow(["Timestamp", "StudentId", "FullName", "NickName", "ClassLevel", "Room", "StudentType", "Tel", "TimeSlot", "PaymentStatus", "SlipUrl", "PaymentMonth", "PaymentDate"]);
    } else { 
        var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (headers.indexOf("PaymentStatus") === -1) { 
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue("PaymentStatus"); 
            sheet.getRange(1, sheet.getLastColumn() + 2).setValue("SlipUrl");
        } 
        if (headers.indexOf("PaymentMonth") === -1) { 
            sheet.getRange(1, sheet.getLastColumn() + 1).setValue("PaymentMonth");
            sheet.getRange(1, sheet.getLastColumn() + 2).setValue("PaymentDate"); 
        } 
    }
    var timestamp = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
    var sId = data.studentId || "";
    if (data.studentType === "เด็กภายนอก") {
       var lastRow = sheet.getLastRow();
       var exCount = 1;
       if(lastRow > 1) { 
           var allData = sheet.getDataRange().getValues();
           for(var i = 1; i < allData.length; i++) { 
               if(String(allData[i][1]).indexOf("EX") > -1) exCount++;
           } 
       }
       sId = "EX" + String(exCount).padStart(4, '0');
    }
    
    if (sheet.getLastRow() > 1) {
      var existingData = sheet.getDataRange().getValues();
      for (var i = 1; i < existingData.length; i++) {
        if (sId !== "" && existingData[i][1] == sId && existingData[i][8] == data.timeSlot) return createResponse({ status: "error", msg: "นักเรียนรหัสนี้ ลงทะเบียนเรียนรอบเวลานี้ไปแล้วครับ" });
        if (data.studentType === "เด็กภายนอก" && existingData[i][2] == data.fullName && existingData[i][8] == data.timeSlot) return createResponse({ status: "error", msg: "มีชื่อนักเรียนคนนี้ ลงทะเบียนรอบเวลานี้ไปแล้วครับ" });
      }
    }
    
    getPaymentLogSheet_(); // สร้าง/ตั้งต้นประวัติก่อนเพิ่มแถวใหม่
    var slipUrl = "";
    if (data.base64Slip) { 
        slipUrl = uploadImageToDrive(data.base64Slip, "SLIP_" + sId + "_" + new Date().getTime() + ".jpg");
        if (slipUrl.startsWith("ERROR")) throw new Error("อัปโหลดสลิปไม่สำเร็จ: " + slipUrl); 
    }
    
    sheet.appendRow([timestamp, sId, data.fullName || "", data.nickName || "", data.classLevel || "", data.room || "-", data.studentType || "เด็กใน ศพด.", data.tel || "-", data.timeSlot || "-", data.paymentStatus || "ยังไม่ชำระ", slipUrl]);
    var newRowIndex = sheet.getLastRow();
    var updatedHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var colMonth = updatedHeaders.indexOf("PaymentMonth") + 1;
    var colDate = updatedHeaders.indexOf("PaymentDate") + 1;
    if(colMonth > 0) sheet.getRange(newRowIndex, colMonth).setValue("'" + (data.paymentMonth || "-"));
    if(colDate > 0) sheet.getRange(newRowIndex, colDate).setValue(data.paymentStatus === "ชำระแล้ว" ? timestamp : "-");
    appendPaymentLog_({
      action: "ลงทะเบียน", studentId: sId, fullName: data.fullName, timeSlot: data.timeSlot,
      paymentMonth: data.paymentMonth, paymentStatus: data.paymentStatus || "ยังไม่ชำระ",
      paymentDate: data.paymentStatus === "ชำระแล้ว" ? thaiStamp_(new Date()) : "", slipUrl: slipUrl, by: data.by
    });
    return createResponse({ status: "success", msg: "ลงทะเบียนเรียนพิเศษสำเร็จ!" });
  } catch (e) { return createResponse({ status: "error", msg: e.message }); }
}

function updateSpecialPayment(data) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(); var sheet = ss.getSheetByName(SHEET_SPECIAL);
    if(!sheet) return createResponse({ status: "error", msg: "ไม่พบฐานข้อมูลเรียนพิเศษ" });
    var sData = sheet.getDataRange().getValues(); var headers = sData[0];
    var colMonth = headers.indexOf("PaymentMonth") + 1; var colDate = headers.indexOf("PaymentDate") + 1; var colStatus = headers.indexOf("PaymentStatus") + 1;
    var colSlip = headers.indexOf("SlipUrl") + 1;
    if(colMonth === 0) { colMonth = sheet.getLastColumn() + 1; sheet.getRange(1, colMonth).setValue("PaymentMonth"); }
    if(colDate === 0) { colDate = sheet.getLastColumn() + 1; sheet.getRange(1, colDate).setValue("PaymentDate"); }
    
    var rowIndex = -1;
    for(var i=1; i<sData.length; i++) { 
        if(sData[i][1] == data.studentId && sData[i][8] == data.timeSlot) { rowIndex = i + 1; break; } 
    }
    
    if(rowIndex === -1) return createResponse({ status: "error", msg: "ไม่พบข้อมูลรหัสนักเรียนในรอบเวลานี้" });
    getPaymentLogSheet_(); // สร้าง/ตั้งต้นประวัติจากข้อมูลเดิม ก่อนจะถูกเขียนทับ
    var oldRow = sData[rowIndex-1];
    if(data.isDropOut === true) {
      appendPaymentLog_({
        action: "ยกเลิกเรียน", studentId: oldRow[1], fullName: oldRow[2], timeSlot: oldRow[8],
        paymentMonth: oldRow[colMonth-1], paymentStatus: oldRow[colStatus-1], paymentDate: "", slipUrl: "", by: data.by
      });
      sheet.deleteRow(rowIndex);
      return createResponse({ status: "success", msg: "ยกเลิกการเรียนพิเศษและลบรายชื่อเรียบร้อย" });
    }
    var timestamp = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
    var oldMonth = String(oldRow[colMonth-1] || "").replace(/'/g, "").replace(/\s+/g, " ").trim();
    var newMonth = String(data.paymentMonth || "").replace(/'/g, "").replace(/\s+/g, " ").trim();
    var sameMonth = (oldMonth === newMonth);
    // สลิปเดิมใช้ต่อได้เฉพาะเดือนเดิม ถ้าเปลี่ยนเดือนแล้วไม่ได้แนบสลิปใหม่ ให้ว่างไว้ (สลิปเก่ายังอยู่ในประวัติ)
    var slipUrl = sameMonth ? oldRow[colSlip-1] : "";
    if (data.base64Slip) {
      slipUrl = uploadImageToDrive(data.base64Slip, "SLIP_" + data.studentId + "_" + new Date().getTime() + ".jpg");
      if (String(slipUrl).indexOf("ERROR") === 0) throw new Error("อัปโหลดสลิปไม่สำเร็จ: " + slipUrl);
    }
    // บันทึกซ้ำเดือนเดิมที่ชำระแล้ว ให้คงวันที่ชำระเดิมไว้
    var keepOldDate = sameMonth && oldRow[colStatus-1] === "ชำระแล้ว" && data.paymentStatus === "ชำระแล้ว" && oldRow[colDate-1] && oldRow[colDate-1] !== "-";
    
    sheet.getRange(rowIndex, colMonth).setValue("'" + data.paymentMonth);
    sheet.getRange(rowIndex, colStatus).setValue(data.paymentStatus); 
    sheet.getRange(rowIndex, colSlip).setValue(slipUrl);
    
    if (keepOldDate) { /* คงวันที่เดิม */ }
    else if(data.paymentStatus === "ชำระแล้ว") { sheet.getRange(rowIndex, colDate).setValue(timestamp); } 
    else { sheet.getRange(rowIndex, colDate).setValue("-"); }

    appendPaymentLog_({
      action: "อัปเดตการชำระ", studentId: oldRow[1], fullName: oldRow[2], timeSlot: oldRow[8],
      paymentMonth: data.paymentMonth, paymentStatus: data.paymentStatus,
      paymentDate: data.paymentStatus === "ชำระแล้ว" ? (keepOldDate ? thaiStamp_(oldRow[colDate-1]) : thaiStamp_(new Date())) : "",
      slipUrl: slipUrl, by: data.by
    });
    
    return createResponse({ status: "success", msg: "อัปเดตข้อมูลเรียบร้อย" });
  } catch (e) { return createResponse({ status: "error", msg: e.message }); }
}

function saveStudent(ss, data, action) {
  var sheet = ss.getSheetByName(SHEET_STUDENTS) || ss.insertSheet(SHEET_STUDENTS); var timestamp = new Date();
  if(data.base64Image) { 
      var newUrl = uploadImageToDrive(data.base64Image, "STU_" + data.studentId + "_" + new Date().getTime() + ".jpg");
      if(newUrl !== "" && !newUrl.startsWith("ERROR")) data.photoUrl = newUrl; 
  }
  
  var rowData = [timestamp, data.studentId, data.classLevel || "", data.room || "", data.fullName || "", data.nickName || "", data.birthDate || "", data.gender || "", data.bloodType || "", data.province || "", data.amphoe || "", data.tambon || "", data.addressDetail || "", data.fatherName || "", data.fatherTel || "", data.motherName || "", data.motherTel || "", data.emergencyName || "", data.emergencyTel || "", data.medicalCondition || "-", data.allergies || "-", data.photoUrl || ""];
  
  var sheetData = sheet.getDataRange().getValues(); var rowIndex = -1;
  for (var i = 1; i < sheetData.length; i++) { if (sheetData[i][1] == data.studentId) { rowIndex = i + 1; break; } }
  if (action === "updateStudent") { 
      if (rowIndex > -1) { 
          sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]);
          return createResponse({ "status": "success", "msg": "อัปเดตข้อมูลสำเร็จ" }); 
      } 
      return createResponse({ "status": "not_found", "msg": "ไม่พบข้อมูลนักเรียน" });
  } 
  if (rowIndex > -1) return createResponse({ "status": "error", "msg": "มีรหัสนักเรียนนี้แล้ว" });
  sheet.appendRow(rowData);
  return createResponse({ "status": "success", "msg": "บันทึกข้อมูลใหม่เรียบร้อย" });
}

function saveTeacher(ss, data, action) {
  var sheet = ss.getSheetByName(SHEET_TEACHERS) || ss.insertSheet(SHEET_TEACHERS);
  var timestamp = new Date();
  if(data.base64Image) { 
      var newUrl = uploadImageToDrive(data.base64Image, "TCH_" + data.empId + "_" + new Date().getTime() + ".jpg");
      if(newUrl !== "" && !newUrl.startsWith("ERROR")) data.photoUrl = newUrl; 
  }
  var rowData = [timestamp, data.empId || "", data.title || "", data.name || "", data.position || "", data.assignedClass || "", data.assignedRoom || "", data.tel || "", data.startDate || "", data.status || "ปัจจุบัน", data.photoUrl || ""];
  var sheetData = sheet.getDataRange().getValues(); var rowIndex = -1;
  for (var i = 1; i < sheetData.length; i++) { if (sheetData[i][1] == data.empId) { rowIndex = i + 1; break; } }
  if (action === "updateTeacher") { 
      if (rowIndex > -1) { 
          sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]);
          return createResponse({ "status": "success", "msg": "อัปเดตข้อมูลครูเรียบร้อย" }); 
      } 
      return createResponse({ "status": "not_found", "msg": "ไม่พบข้อมูลครู" });
  } 
  if (rowIndex > -1) return createResponse({ "status": "error", "msg": "มีรหัสพนักงานนี้แล้ว" });
  sheet.appendRow(rowData);
  return createResponse({ "status": "success", "msg": "บันทึกข้อมูลครูใหม่เรียบร้อย" });
}

function saveAttendanceList(dataParam) {
  try { 
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ATTEND);
      if (!sheet) return createResponse({ status: "error", message: "หาแผ่นงาน Attendance ไม่เจอ" }); 
      var records = typeof dataParam === 'string' ? JSON.parse(dataParam) : dataParam; 
      var timestamp = new Date(); 
      records.forEach(function(rec) { sheet.appendRow([timestamp, rec.date, rec.studentId, rec.classLevel, rec.room, rec.status, rec.note]); });
      return createResponse({ status: "success", message: "บันทึกการเช็คชื่อเรียบร้อยแล้ว!" }); 
  } catch (e) { return createResponse({ status: "error", message: e.message }); }
}

function saveGrowthData(dataParam) {
  try { 
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_GROWTH);
      if (!sheet) return createResponse({ status: "error", message: "หาแผ่นงาน Growth ไม่เจอ" }); 
      var records = typeof dataParam === 'string' ? JSON.parse(dataParam) : dataParam; 
      var timestamp = new Date(); 
      records.forEach(function(rec) { if (rec.weight || rec.height) sheet.appendRow([timestamp, rec.monthYear, rec.studentId, rec.weight, rec.height]); });
      return createResponse({ status: "success", message: "บันทึกพัฒนาการเรียบร้อยแล้ว!" }); 
  } catch (e) { return createResponse({ status: "error", message: e.message }); }
}

function getKitchenSummary() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(); var studentSheet = ss.getSheetByName(SHEET_STUDENTS);
    var attendSheet = ss.getSheetByName(SHEET_ATTEND);
    var todayFmt = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy"); var parts = todayFmt.split("/"); var yyyy = parseInt(parts[2]);
    if (yyyy < 2500) yyyy += 543; var todayStr = parts[0] + "/" + parts[1] + "/" + yyyy;
    var sData = studentSheet.getDataRange().getValues(); var roomCounter = {}; 
    for (var i = 1; i < sData.length; i++) { 
        var cName = String(sData[i][2]).trim();
        var rName = String(sData[i][3]).trim(); 
        if (!cName) continue; 
        if (!roomCounter[cName]) roomCounter[cName] = new Set(); 
        if (rName) roomCounter[cName].add(rName);
    }
    var classMap = {}; var finalSummary = {};
    for (var i = 1; i < sData.length; i++) { 
        var cName = String(sData[i][2]).trim(); var rName = String(sData[i][3]).trim();
        if (!cName) continue; 
        var internalKey = cName + "||" + rName; 
        if (!classMap[internalKey]) { 
            var displayName = cName;
            if (roomCounter[cName].size > 1 && rName) displayName = cName + " (ห้อง " + rName + ")";
            classMap[internalKey] = { displayName: displayName, total: 0, present: 0, checked: false }; 
        } 
        classMap[internalKey].total++;
    }
    if (attendSheet) {
      var aData = attendSheet.getDataRange().getValues(); var seenStudentsToday = {};
      for (var j = 1; j < aData.length; j++) {
        var recordDateRaw = aData[j][1];
        var recordDateStr = "";
        if (Object.prototype.toString.call(recordDateRaw) === '[object Date]') { 
            var rFmt = Utilities.formatDate(recordDateRaw, "GMT+7", "dd/MM/yyyy"); var rParts = rFmt.split("/");
            var rYyyy = parseInt(rParts[2]); if (rYyyy < 2500) rYyyy += 543;
            recordDateStr = rParts[0] + "/" + rParts[1] + "/" + rYyyy; 
        } else { recordDateStr = String(recordDateRaw).trim(); }
        var studentId = String(aData[j][2]).trim(); var cName = String(aData[j][3]).trim(); var rName = String(aData[j][4]).trim();
        var status = String(aData[j][5]).trim(); var internalKey = cName + "||" + rName;
        if (recordDateStr === todayStr && classMap[internalKey]) { 
            classMap[internalKey].checked = true; 
            if (status === "มา" && !seenStudentsToday[studentId]) { 
                classMap[internalKey].present++;
                seenStudentsToday[studentId] = true; 
            } 
        }
      }
    }
    for (var key in classMap) { 
        var info = classMap[key];
        finalSummary[info.displayName] = { total: info.total, present: info.present, checked: info.checked };
    }
    return { status: "success", date: todayStr, summary: finalSummary };
  } catch (e) { return { status: "error", message: e.message }; }
}

function getParentPortalData(studentId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(); var studentSheet = ss.getSheetByName(SHEET_STUDENTS);
    if (!studentSheet) return createResponse({ status: "error", message: "ไม่พบแผ่นงานนักเรียน" });
    var studentData = studentSheet.getDataRange().getValues(); var headers = studentData[0];
    var studentInfo = null; var roomsInClass = new Set(); var studentClass = "";
    for (var i = 1; i < studentData.length; i++) { 
        if (studentData[i][1] == studentId) { 
            studentInfo = {};
            headers.forEach(function(h, idx) { studentInfo[h] = studentData[i][idx]; }); 
            studentInfo['Age'] = calculateAge(studentInfo['BirthDate']); 
            studentClass = studentInfo['ClassLevel'];
        } 
    }
    if (!studentInfo) return createResponse({ status: "not_found", message: "ไม่พบรหัสนักเรียนในระบบ" });
    for (var i = 1; i < studentData.length; i++) { 
        if (studentData[i][2] == studentClass) roomsInClass.add(studentData[i][3]);
    }
    studentInfo['ShowRoom'] = roomsInClass.size > 1;
    var teacherSheet = ss.getSheetByName(SHEET_TEACHERS); studentInfo['Teacher'] = "ไม่ระบุ";
    if (teacherSheet) { 
        var tData = teacherSheet.getDataRange().getValues(); 
        for(var t = 1; t < tData.length; t++) { 
            if(tData[t][5] == studentInfo['ClassLevel'] && (tData[t][6] == studentInfo['Room'] || tData[t][6] == "")) { 
                studentInfo['Teacher'] = (tData[t][2] || "") + (tData[t][3] || "");
                break; 
            } 
        } 
    }
    var attSheet = ss.getSheetByName(SHEET_ATTEND); var attendanceHistory = [];
    if (attSheet) { 
        var attData = attSheet.getDataRange().getValues(); 
        for (var i = attData.length - 1; i >= 1; i--) { 
            if (attData[i][2] == studentId) { 
                var dDate = new Date(attData[i][1]);
                var dateString = isNaN(dDate) ? attData[i][1] : Utilities.formatDate(dDate, "GMT+7", "dd/MM/yyyy"); 
                attendanceHistory.push({ date: dateString, status: attData[i][5], note: attData[i][6] || "-" });
                if (attendanceHistory.length >= 30) break; 
            } 
        } 
    }
    var growthSheet = ss.getSheetByName(SHEET_GROWTH); var latestGrowth = null;
    if (growthSheet) { 
        var growthData = growthSheet.getDataRange().getValues(); 
        for (var i = growthData.length - 1; i >= 1; i--) { 
            if (growthData[i][2] == studentId) { 
                latestGrowth = { monthYear: growthData[i][1], weight: growthData[i][3], height: growthData[i][4] };
                break; 
            } 
        } 
    }
    return createResponse({ status: "success", student: studentInfo, attendance: attendanceHistory, growth: latestGrowth });
  } catch (e) { return createResponse({ status: "error", message: e.message }); }
}

function checkHoliday(dateStr) {
  try { 
      var ss = SpreadsheetApp.getActiveSpreadsheet(); var sheet = ss.getSheetByName(SHEET_HOLIDAYS); var d = new Date(dateStr);
      var day = d.getDay(); if (day === 0 || day === 6) return { isHoliday: true, name: "วันหยุดเสาร์-อาทิตย์" };
      if (!sheet) return { isHoliday: false }; var data = sheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) { 
          var holidayDate = Utilities.formatDate(new Date(data[i][0]), "GMT+7", "yyyy-MM-dd");
          if (holidayDate === dateStr) return { isHoliday: true, name: data[i][1] }; 
      } 
      return { isHoliday: false };
  } catch (e) { return { isHoliday: false, error: e.message }; }
}

function uploadImageToDrive(base64Str, fileName) {
  if(!base64Str) return "";
  try { 
      var folder = DriveApp.getFolderById(DRIVE_FOLDER_ID); var contentType = "image/jpeg"; var data = base64Str;
      if (base64Str.indexOf('data:') === 0) { 
          contentType = base64Str.split(';')[0].substring(5); data = base64Str.split(',')[1]; 
      } 
      var blob = Utilities.newBlob(Utilities.base64Decode(data), contentType, fileName);
      var file = folder.createFile(blob); 
      return "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w500"; 
  } catch(e) { return "ERROR: " + e.message; }
}

function calculateAge(birthDateString) {
  if (!birthDateString) return "-"; var birthDate = new Date(birthDateString); if (isNaN(birthDate.getTime())) return "-";
  var bYear = birthDate.getFullYear(); if (bYear > 2400) bYear -= 543; var today = new Date();
  var years = today.getFullYear() - bYear; var months = today.getMonth() - birthDate.getMonth(); if (today.getDate() < birthDate.getDate()) months--;
  if (months < 0) { years--; months += 12; } var ageStr = "";
  if (years > 0) ageStr += years + " ปี ";
  if (months > 0) ageStr += months + " เดือน"; return ageStr.trim() || "ไม่ถึง 1 เดือน";
}

function handleLogin(ss, username, password) {
  var sheet = ss.getSheetByName(SHEET_USERS); var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) { 
      if (data[i][1] == username && data[i][2] == password) { 
          return createResponse({ "status": "success", "name": data[i][3], "role": data[i][4], "classLevel": data[i][5] || "", "room": data[i][6] || "" });
      } 
  }
  return createResponse({ "status": "error", "msg": "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง" });
}

function getAllData(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return createResponse([]); var data = sheet.getDataRange().getValues(); if (data.length <= 1) return createResponse([]);
  var headers = data[0], result = []; 
  for (var i = 1; i < data.length; i++) { 
      var obj = {};
      headers.forEach(function(h, idx) { obj[h] = data[i][idx]; }); 
      if (sheetName === SHEET_STUDENTS && obj['BirthDate']) obj['Age'] = calculateAge(obj['BirthDate']); 
      result.push(obj); 
  } 
  return createResponse(result);
}

function searchData(ss, sheetName, searchColIndex, searchValue) {
  var sheet = ss.getSheetByName(sheetName); var data = sheet.getDataRange().getValues(); var headers = data[0];
  for (var i = 1; i < data.length; i++) { 
      if (data[i][searchColIndex] == searchValue) { 
          var obj = {};
          headers.forEach(function(h, idx) { obj[h] = data[i][idx]; }); 
          if (sheetName === SHEET_STUDENTS && obj['BirthDate']) obj['Age'] = calculateAge(obj['BirthDate']);
          return createResponse({ "status": "found", "result": obj }); 
      } 
  } 
  return createResponse({ "status": "not_found", "msg": "ไม่พบข้อมูล" });
}

function deleteData(ss, sheetName, searchColIndex, searchValue) {
  var sheet = ss.getSheetByName(sheetName); var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) { 
      if (data[i][searchColIndex] == searchValue) { 
          sheet.deleteRow(i + 1);
          return createResponse({ "status": "success", "msg": "ลบข้อมูลเรียบร้อย" }); 
      } 
  } 
  return createResponse({ "status": "not_found", "msg": "ไม่พบข้อมูล" });
}

// ==========================================
// 🦷🥛 ระบบแปรงฟัน ดื่มนม (Daily Routine)
// ==========================================
function saveRoutineData(dataParam) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ROUTINE);
    if (!sheet) return createResponse({ status: "error", message: "หาแผ่นงาน DailyRoutine ไม่เจอ" });

    var records = typeof dataParam === 'string' ? JSON.parse(dataParam) : dataParam;
    var timestamp = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
    // 🌟 แก้: ใช้ค่าที่แสดงจริง (ไม่มี ' นำหน้า) เพื่อเทียบกับวันที่ที่ตัด ' ออกแล้ว
    var sheetData = sheet.getDataRange().getDisplayValues();
    
    records.forEach(function(rec) {
      var recDate = String(rec.date).replace(/'/g, "");
      var rowIndex = -1;
      for (var i = 1; i < sheetData.length; i++) {
        if (String(sheetData[i][1]).trim() === recDate && String(sheetData[i][2]).trim() === String(rec.studentId).trim()) {
          rowIndex = i + 1; break;
        }
      }

      if (rowIndex > -1) {
        sheet.getRange(rowIndex, 1).setValue(timestamp);
        sheet.getRange(rowIndex, 6).setValue(rec.brushed ? "✅ แปรงฟัน" : "❌ ไม่ได้แปรง");
        sheet.getRange(rowIndex, 7).setValue(rec.milk ? "✅ ดื่ม" : "❌ ไม่ได้ดื่ม");
      } else {
        // ใส่ ' นำหน้าวันที่ เพื่อให้ชีตเก็บเป็นข้อความ ไม่แปลงเป็นวันที่เอง
        sheet.appendRow([timestamp, "'" + recDate, rec.studentId, rec.classLevel, rec.room, (rec.brushed ? "✅ แปรงฟัน" : "❌ ไม่ได้แปรง"), (rec.milk ? "✅ ดื่ม" : "❌ ไม่ได้ดื่ม")]);
        // เพิ่มแถวใหม่ลงในข้อมูลที่เทียบ เพื่อไม่ให้ซ้ำถ้ามีรายการเดียวกันซ้ำใน batch เดียวกัน
        sheetData.push([timestamp, recDate, String(rec.studentId)]);
      }
    });
    return createResponse({ status: "success", message: "บันทึกข้อมูลแปรงฟัน-ดื่มนมเรียบร้อยแล้ว!" });
  } catch (e) { return createResponse({ status: "error", message: e.message }); }
}

// แปลงวันที่ dd/MM/yyyy (พ.ศ. หรือ ค.ศ., อาจมี ' นำหน้า) เป็นตัวเลข yyyymmdd (ค.ศ.) เพื่อเทียบช่วงวันที่
function dateKey(str) {
  var p = String(str).replace(/'/g, "").trim().split(" ")[0].split("/");
  if (p.length !== 3) return null;
  var y = parseInt(p[2], 10); if (y > 2400) y -= 543;
  return y * 10000 + parseInt(p[1], 10) * 100 + parseInt(p[0], 10);
}

// 🌟 แก้: รับพารามิเตอร์ start, end (yyyy-MM-dd), class เพื่อกรองฝั่งเซิร์ฟเวอร์ ลดข้อมูลที่ส่งกลับ
// ถ้าไม่ส่งพารามิเตอร์ (เช่น routine.html) จะคืนข้อมูลทั้งหมดเหมือนเดิม
function getRoutineReport(params) {
  try {
    params = params || {};
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ROUTINE);
    if (!sheet) return createResponse([]);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return createResponse({ status: "success", data: [] });
    // อ่านเฉพาะคอลัมน์ B-G (วันที่ ... ดื่มนม) ไม่อ่านทั้งชีต
    var data = sheet.getRange(2, 2, lastRow - 1, 6).getDisplayValues();

    var startKey = params.start ? dateKey(params.start.split("-").reverse().join("/")) : null;
    var endKey = params.end ? dateKey(params.end.split("-").reverse().join("/")) : null;
    var cls = params["class"] ? String(params["class"]).trim() : "";

    var result = [];
    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      if (startKey || endKey) {
        var k = dateKey(row[0]);
        if (k === null || (startKey && k < startKey) || (endKey && k > endKey)) continue;
      }
      if (cls && String(row[2]).trim() !== cls) continue;
      result.push({
        Date: row[0], StudentId: row[1], ClassLevel: row[2],
        Room: row[3], BrushedTeeth: row[4], DrankMilk: row[5]
      });
    }
    return createResponse({ status: "success", data: result });
  } catch (e) { return createResponse({ status: "error", message: e.message }); }
}

function getPresentStudents(dateStr) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ATTEND);
    if (!sheet) return createResponse([]);
    var data = sheet.getDataRange().getDisplayValues();
    var presentIds = [];
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] === dateStr && String(data[i][5]).indexOf("มา") > -1) {
        presentIds.push(String(data[i][2]));
      }
    }
    return createResponse({status: "success", data: presentIds});
  } catch(e) { return createResponse({status: "error", message: e.message}); }
}

// 🌟 ใหม่: ข้อมูลเช็คชื่อทั้งหมด (ใช้พิมพ์ใบเช็คชื่อรายเดือน)
// คอลัมน์ของชีต Attendance: [0]=เวลาบันทึก [1]=วันที่ [2]=รหัสนักเรียน [3]=ชั้น [4]=ห้อง [5]=สถานะ [6]=หมายเหตุ
function getAttendanceReport() {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ATTEND);
    if (!sheet) return createResponse({ status: "success", data: [] });
    var data = sheet.getDataRange().getDisplayValues();
    var result = [];
    for (var i = 1; i < data.length; i++) {
      result.push({ Date: data[i][1], StudentId: data[i][2], Status: data[i][5] });
    }
    return createResponse({ status: "success", data: result });
  } catch (e) { return createResponse({ status: "error", msg: e.message }); }
}

function getAllHolidays() {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Holidays");
    if (!sheet) return createResponse([]);
    var data = sheet.getDataRange().getDisplayValues();
    var h = [];
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]) h.push({ Date: data[i][0], Name: data[i][1] });
    }
    return createResponse({status: "success", data: h});
  } catch (e) { return createResponse({status: "error", message: e.message}); }
}

// ==========================================
// 📒 ประวัติการชำระเรียนพิเศษ (เพิ่มแถวทุกครั้ง ไม่เขียนทับ)
// ==========================================
var PAYLOG_HEADERS = ["LoggedAt", "Action", "StudentId", "FullName", "TimeSlot", "PaymentMonth", "PaymentStatus", "PaymentDate", "SlipUrl", "RecordedBy"];

// วันที่ → "dd/MM/พ.ศ. HH:mm:ss" (รับ Date หรือข้อความ)
function thaiStamp_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    var y = Number(Utilities.formatDate(v, "GMT+7", "yyyy")) + 543;
    return Utilities.formatDate(v, "GMT+7", "dd/MM/") + y + Utilities.formatDate(v, "GMT+7", " HH:mm:ss");
  }
  var s = String(v || "").replace(/'/g, "").trim();
  if (!s || s === "-") return "";
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(.*)$/);
  if (m && Number(m[3]) < 2400) return m[1] + "/" + m[2] + "/" + (Number(m[3]) + 543) + m[4];
  return s;
}

// คืนชีตประวัติ ถ้ายังไม่มีจะสร้างและใส่ข้อมูลปัจจุบันของทุกคนเป็น "ข้อมูลตั้งต้น"
function getPaymentLogSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_PAYLOG);
  if (sheet && sheet.getLastRow() > 1) return sheet; // มีประวัติแล้ว
  // ชีตใหม่ หรือแท็บที่สร้างเองแต่ยังไม่มีข้อมูล → ใส่หัวตารางและข้อมูลตั้งต้น
  if (!sheet) sheet = ss.insertSheet(SHEET_PAYLOG);
  sheet.getRange("A:J").setNumberFormat("@");
  sheet.getRange(1, 1, 1, PAYLOG_HEADERS.length).setValues([PAYLOG_HEADERS]);
  sheet.setFrozenRows(1);
  var sp = ss.getSheetByName(SHEET_SPECIAL);
  if (sp && sp.getLastRow() > 1) {
    var data = sp.getDataRange().getValues(), h = data[0];
    var cM = h.indexOf("PaymentMonth"), cS = h.indexOf("PaymentStatus"), cD = h.indexOf("PaymentDate"), cU = h.indexOf("SlipUrl");
    var now = thaiStamp_(new Date()), rows = [];
    for (var i = 1; i < data.length; i++) {
      var r = data[i];
      if (!r[1] && !r[2]) continue;
      var month = cM >= 0 ? String(r[cM] || "").replace(/'/g, "").trim() : "";
      if (!month || month === "-") continue;
      var status = cS >= 0 ? String(r[cS] || "") : "";
      rows.push([now, "ข้อมูลตั้งต้น", String(r[1] || ""), String(r[2] || ""), String(r[8] || ""), month, status,
                 status === "ชำระแล้ว" && cD >= 0 ? thaiStamp_(r[cD]) : "", cU >= 0 ? String(r[cU] || "") : "", ""]);
    }
    if (rows.length) sheet.getRange(2, 1, rows.length, PAYLOG_HEADERS.length).setNumberFormat("@").setValues(rows);
  }
  return sheet;
}

/**
 * ▶ กด Run ฟังก์ชันนี้ครั้งเดียวในหน้า Apps Script เพื่อสร้างชีตใหม่ของระบบเรียนพิเศษ
 *   - SpecialPaymentLog : ประวัติการชำระ (ใส่ข้อมูลปัจจุบันของทุกคนเป็น "ข้อมูลตั้งต้น")
 *   - SpecialReceipts   : ทะเบียนใบเสร็จ เลขที่รันต่อเนื่อง
 * ถ้ามีชีตอยู่แล้วจะไม่ทำซ้ำ (รันซ้ำได้ปลอดภัย)
 */
function setupSpecialSheets() {
  var log = getPaymentLogSheet_();
  var rec = getReceiptSheet_();
  var msg = "พร้อมใช้งาน: " + SHEET_PAYLOG + " (" + (log.getLastRow() - 1) + " แถว), " + SHEET_RECEIPTS + " (" + (rec.getLastRow() - 1) + " ใบ)";
  Logger.log(msg);
  return msg;
}

function appendPaymentLog_(e) {
  try {
    var sheet = getPaymentLogSheet_();
    var row = [thaiStamp_(new Date()), e.action || "", String(e.studentId || ""), String(e.fullName || ""), String(e.timeSlot || ""),
               String(e.paymentMonth || "").replace(/'/g, "").trim(), String(e.paymentStatus || ""), String(e.paymentDate || ""),
               String(e.slipUrl || ""), String(e.by || "")];
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setNumberFormat("@").setValues([row]);
  } catch (err) { /* ไม่ให้การบันทึกประวัติทำให้การบันทึกหลักล้มเหลว */ }
}

// studentId (ไม่บังคับ) = กรองเฉพาะนักเรียนคนนั้น
function getSpecialPaymentLog(studentId) {
  try {
    var values = getPaymentLogSheet_().getDataRange().getDisplayValues();
    var out = [];
    for (var i = 1; i < values.length; i++) {
      if (studentId && String(values[i][2]) !== String(studentId)) continue;
      var o = {};
      PAYLOG_HEADERS.forEach(function (h, j) { o[h] = values[i][j]; });
      out.push(o);
    }
    return createResponse({ status: "success", data: out });
  } catch (e) { return createResponse({ status: "error", msg: e.message }); }
}

// ==========================================
// 🧾 ทะเบียนใบเสร็จเรียนพิเศษ (เลขที่รันต่อเนื่อง)
// ==========================================
var RECEIPT_HEADERS = ["ReceiptNo", "Year", "Seq", "IssuedAt", "StudentId", "FullName", "TimeSlot", "PaymentMonth", "Amount", "Method", "Receiver", "PaymentDate"];

function getReceiptSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_RECEIPTS) || ss.insertSheet(SHEET_RECEIPTS);
  if (sheet.getLastRow() === 0) { // ชีตใหม่ หรือแท็บว่างที่สร้างเอง
    sheet.getRange("A:L").setNumberFormat("@"); // เก็บเป็นข้อความ กัน Sheets แปลงเดือน/วันที่เอง
    sheet.getRange(1, 1, 1, RECEIPT_HEADERS.length).setValues([RECEIPT_HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// รอบ 17:00-18:00 ระเบียนเก่าเขียน (600 บ.) ปัจจุบัน 500 บ. ให้ถือเป็นรอบเดียวกัน
function receiptSlotKey_(slot) {
  return String(slot || "").replace(/'/g, "").replace(/\(\s*\d+\s*บ\.?\s*\)/g, "").replace(/\s+/g, " ").trim();
}
function receiptMonthKey_(m) { return String(m || "").replace(/'/g, "").replace(/\s+/g, " ").trim(); }
function receiptKey_(studentId, slot, month) {
  return String(studentId || "").trim() + "|" + receiptSlotKey_(slot) + "|" + receiptMonthKey_(month);
}

function receiptRowToObj_(row) {
  var o = {};
  RECEIPT_HEADERS.forEach(function (h, i) { o[h] = row[i]; });
  o.Amount = Number(o.Amount) || 0;
  o.Seq = Number(o.Seq) || 0;
  return o;
}

function getSpecialReceipts() {
  try {
    var sheet = getReceiptSheet_();
    var values = sheet.getDataRange().getDisplayValues();
    var out = [];
    for (var i = 1; i < values.length; i++) if (values[i][0]) out.push(receiptRowToObj_(values[i]));
    return createResponse({ status: "success", data: out });
  } catch (e) { return createResponse({ status: "error", msg: e.message }); }
}

// payload.items = [{ studentId, fullName, timeSlot, paymentMonth, amount, method, receiver, paymentDate }]
// คืนค่า data = ใบเสร็จตามลำดับเดิม; ถ้าเคยออกแล้ว (นักเรียน+รอบ+เดือนเดียวกัน) จะคืนใบเดิม พร้อม reprint: true
function issueSpecialReceipts(payload) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    return createResponse({ status: "error", msg: "ระบบกำลังออกเลขที่ใบเสร็จให้ผู้ใช้อื่น กรุณาลองใหม่อีกครั้ง" });
  }
  try {
    var items = (payload && payload.items) || [];
    if (!items.length) return createResponse({ status: "error", msg: "ไม่มีรายการที่ต้องออกใบเสร็จ" });

    var sheet = getReceiptSheet_();
    var values = sheet.getDataRange().getDisplayValues();
    var now = new Date();
    var year = Number(Utilities.formatDate(now, "GMT+7", "yyyy")) + 543;
    var issuedAt = Utilities.formatDate(now, "GMT+7", "dd/MM/") + year + Utilities.formatDate(now, "GMT+7", " HH:mm:ss");

    var existing = {}, maxSeq = 0;
    for (var i = 1; i < values.length; i++) {
      var r = values[i];
      if (!r[0]) continue;
      existing[receiptKey_(r[4], r[6], r[7])] = receiptRowToObj_(r);
      if (Number(r[1]) === year) maxSeq = Math.max(maxSeq, Number(r[2]) || 0);
    }

    var result = [], newRows = [];
    items.forEach(function (it) {
      var key = receiptKey_(it.studentId, it.timeSlot, it.paymentMonth);
      if (existing[key]) {
        result.push(Object.assign({}, existing[key], { reprint: true }));
        return;
      }
      maxSeq++;
      var row = [
        RECEIPT_PREFIX + year + "-" + String(maxSeq).padStart(4, "0"),
        String(year), String(maxSeq), issuedAt,
        String(it.studentId || ""), String(it.fullName || ""), String(it.timeSlot || ""),
        receiptMonthKey_(it.paymentMonth), String(Number(it.amount) || 0),
        String(it.method || ""), String(it.receiver || ""), String(it.paymentDate || "")
      ];
      newRows.push(row);
      var obj = receiptRowToObj_(row);
      obj.reprint = false;
      existing[key] = obj; // กันรายการซ้ำในคำขอเดียวกัน
      result.push(obj);
    });

    if (newRows.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, RECEIPT_HEADERS.length).setNumberFormat("@").setValues(newRows);
      SpreadsheetApp.flush();
    }
    return createResponse({ status: "success", data: result, issued: newRows.length });
  } catch (e) {
    return createResponse({ status: "error", msg: e.message });
  } finally {
    lock.releaseLock();
  }
}

function createResponse(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
