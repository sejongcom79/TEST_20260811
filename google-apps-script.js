/**
 * Google Apps Script for Education Attendance and Survey Management System
 * 
 * Instructions:
 * 1. Create a new Google Sheet.
 * 2. Click Extensions > Apps Script.
 * 3. Delete any code in Code.gs and paste this entire script.
 * 4. Click Save (disk icon).
 * 5. Click Deploy > New deployment.
 * 6. Under "Select type", click the gear icon and choose "Web app".
 * 7. Set:
 *    - Description: Attendance System API
 *    - Execute as: "Me (your email)"
 *    - Who has access: "Anyone" (This is crucial so the web app can access it)
 * 8. Click Deploy.
 * 9. Authorize access if prompted (click Advanced > Go to Untitled project (unsafe) > Allow).
 * 10. Copy the Web App URL and paste it into the Web Application's Admin settings page.
 */

// Simple token/secret for basic admin authentication
var ADMIN_PASSWORD = "admin1234"; 

function doPost(e) {
  try {
    var result = handleRequest(e);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader('Access-Control-Allow-Origin', '*')
      .setHeader('Access-Control-Allow-Methods', 'POST, GET, OPTIONS')
      .setHeader('Access-Control-Allow-Headers', 'Content-Type');
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON)
      .setHeader('Access-Control-Allow-Origin', '*');
  }
}

function doGet(e) {
  return ContentService.createTextOutput("Education Management System API is running! Use POST requests to interact.")
    .setMimeType(ContentService.MimeType.TEXT)
    .setHeader('Access-Control-Allow-Origin', '*');
}

// Handle CORS Preflight OPTIONS request
function doOptions(e) {
  return ContentService.createTextOutput("")
    .setMimeType(ContentService.MimeType.TEXT)
    .setHeader('Access-Control-Allow-Origin', '*')
    .setHeader('Access-Control-Allow-Methods', 'POST, GET, OPTIONS')
    .setHeader('Access-Control-Allow-Headers', 'Content-Type');
}

function handleRequest(e) {
  // Initialize sheets if they do not exist
  initSheets();
  
  if (!e.postData || !e.postData.contents) {
    return { success: false, error: "No post data received" };
  }
  
  var requestData = JSON.parse(e.postData.contents);
  var action = requestData.action;
  var data = requestData.data || {};
  
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var studentsSheet = ss.getSheetByName("Students");
  var attendanceSheet = ss.getSheetByName("Attendance");
  var surveysSheet = ss.getSheetByName("Surveys");
  
  switch(action) {
    case "testConnection":
      return { success: true, message: "Connection successful!" };
      
    case "login":
      var birthdate = data.birthdate;
      var password = data.password;
      
      if (!birthdate || !password) {
        return { success: false, error: "생년월일과 비밀번호를 입력해주세요." };
      }
      
      var studentRow = findRowByValue(studentsSheet, 1, birthdate);
      if (!studentRow) {
        return { success: false, error: "등록되지 않은 생년월일입니다. 관리자에게 문의하세요." };
      }
      
      var dbPassword = studentsSheet.getRange(studentRow, 2).getValue().toString();
      if (dbPassword === password) {
        return { success: true, student: { birthdate: birthdate } };
      } else {
        return { success: false, error: "비밀번호가 일치하지 않습니다." };
      }
      
    case "changePassword":
      var birthdate = data.birthdate;
      var oldPassword = data.oldPassword;
      var newPassword = data.newPassword;
      
      var studentRow = findRowByValue(studentsSheet, 1, birthdate);
      if (!studentRow) {
        return { success: false, error: "학생을 찾을 수 없습니다." };
      }
      
      var dbPassword = studentsSheet.getRange(studentRow, 2).getValue().toString();
      if (dbPassword !== oldPassword) {
        return { success: false, error: "현재 비밀번호가 일치하지 않습니다." };
      }
      
      studentsSheet.getRange(studentRow, 2).setValue(newPassword);
      return { success: true, message: "비밀번호가 성공적으로 변경되었습니다." };
      
    case "submitAttendance":
      var birthdate = data.birthdate;
      var date = data.date; // YYYY-MM-DD
      var time = data.time; // HH:MM:SS
      
      // Check if student exists
      var studentRow = findRowByValue(studentsSheet, 1, birthdate);
      if (!studentRow) {
        return { success: false, error: "등록되지 않은 학생입니다." };
      }
      
      // Check if already checked in today
      var isAlreadyChecked = false;
      var attendanceRows = attendanceSheet.getDataRange().getValues();
      for (var i = 1; i < attendanceRows.length; i++) {
        var rowBirthdate = attendanceRows[i][0].toString();
        var rowDate = attendanceRows[i][1].toString();
        
        // Handle sheet date objects
        if (rowDate instanceof Date) {
          rowDate = formatDate(rowDate);
        }
        
        if (rowBirthdate === birthdate && rowDate === date) {
          isAlreadyChecked = true;
          break;
        }
      }
      
      if (isAlreadyChecked) {
        return { success: false, error: "이미 오늘 출석체크를 완료했습니다." };
      }
      
      // Save attendance
      attendanceSheet.appendRow([birthdate, date, time, new Date()]);
      return { success: true, message: "출석체크가 완료되었습니다." };
      
    case "submitSurvey":
      var birthdate = data.birthdate;
      var date = data.date;
      var q1 = data.q1;
      var q2 = data.q2;
      var q3 = data.q3;
      var comments = data.comments;
      
      surveysSheet.appendRow([birthdate, date, q1, q2, q3, comments, new Date()]);
      return { success: true, message: "설문 제출이 성공적으로 완료되었습니다." };
      
    case "adminGetData":
      var adminPw = data.adminPassword;
      if (adminPw !== ADMIN_PASSWORD) {
        return { success: false, error: "관리자 암호가 잘못되었습니다." };
      }
      
      var students = getSheetDataAsObjects(studentsSheet);
      var attendance = getSheetDataAsObjects(attendanceSheet);
      var surveys = getSheetDataAsObjects(surveysSheet);
      
      return {
        success: true,
        students: students,
        attendance: attendance,
        surveys: surveys
      };
      
    case "adminAddStudent":
      var adminPw = data.adminPassword;
      var birthdate = data.birthdate;
      
      if (adminPw !== ADMIN_PASSWORD) {
        return { success: false, error: "관리자 권한이 없습니다." };
      }
      
      if (!birthdate) {
        return { success: false, error: "생년월일을 입력해주세요." };
      }
      
      var existingRow = findRowByValue(studentsSheet, 1, birthdate);
      if (existingRow) {
        return { success: false, error: "이미 등록된 생년월일입니다." };
      }
      
      // Default password is "1234"
      studentsSheet.appendRow([birthdate, "1234", new Date()]);
      return { success: true, message: "학생이 등록되었습니다." };
      
    case "adminResetPassword":
      var adminPw = data.adminPassword;
      var birthdate = data.birthdate;
      
      if (adminPw !== ADMIN_PASSWORD) {
        return { success: false, error: "관리자 권한이 없습니다." };
      }
      
      var studentRow = findRowByValue(studentsSheet, 1, birthdate);
      if (!studentRow) {
        return { success: false, error: "학생을 찾을 수 없습니다." };
      }
      
      studentsSheet.getRange(studentRow, 2).setValue("1234");
      return { success: true, message: "비밀번호가 1234로 초기화되었습니다." };
      
    case "adminDeleteStudent":
      var adminPw = data.adminPassword;
      var birthdate = data.birthdate;
      
      if (adminPw !== ADMIN_PASSWORD) {
        return { success: false, error: "관리자 권한이 없습니다." };
      }
      
      var studentRow = findRowByValue(studentsSheet, 1, birthdate);
      if (!studentRow) {
        return { success: false, error: "학생을 찾을 수 없습니다." };
      }
      
      studentsSheet.deleteRow(studentRow);
      return { success: true, message: "학생 정보가 삭제되었습니다." };
      
    case "adminSyncLocalData":
      // Bulk load from client's localstorage to Google Sheets during initial setup
      var adminPw = data.adminPassword;
      if (adminPw !== ADMIN_PASSWORD) {
        return { success: false, error: "관리자 권한이 없습니다." };
      }
      
      var localStudents = data.students || [];
      var localAttendance = data.attendance || [];
      var localSurveys = data.surveys || [];
      
      // 1. Sync Students (prevent duplicates)
      localStudents.forEach(function(student) {
        var row = findRowByValue(studentsSheet, 1, student.birthdate);
        if (!row) {
          studentsSheet.appendRow([student.birthdate, student.password || "1234", new Date(student.created_at || new Date())]);
        } else {
          // Sync password if updated
          studentsSheet.getRange(row, 2).setValue(student.password || "1234");
        }
      });
      
      // 2. Sync Attendance (prevent duplicate logs for same student + date)
      var currentAttendance = attendanceSheet.getDataRange().getValues();
      localAttendance.forEach(function(att) {
        var exists = currentAttendance.some(function(row) {
          return row[0].toString() === att.birthdate && formatDateValue(row[1]) === att.date;
        });
        if (!exists) {
          attendanceSheet.appendRow([att.birthdate, att.date, att.time, new Date(att.created_at || new Date())]);
        }
      });
      
      // 3. Sync Surveys (prevent duplicates if we have some unique indicator, or just append)
      // Since surveys don't have unique ids, let's look for exact match of student, date, and answers
      var currentSurveys = surveysSheet.getDataRange().getValues();
      localSurveys.forEach(function(srv) {
        var exists = currentSurveys.some(function(row) {
          return row[0].toString() === srv.birthdate && 
                 formatDateValue(row[1]) === srv.date &&
                 row[2].toString() === srv.q1.toString() &&
                 row[3].toString() === srv.q2.toString() &&
                 row[4].toString() === srv.q3.toString() &&
                 row[5].toString() === srv.comments.toString();
        });
        if (!exists) {
          surveysSheet.appendRow([srv.birthdate, srv.date, srv.q1, srv.q2, srv.q3, srv.comments, new Date(srv.created_at || new Date())]);
        }
      });
      
      return { success: true, message: "로컬 데이터 동기화가 완료되었습니다!" };
      
    default:
      return { success: false, error: "알 수 없는 작업(action)입니다." };
  }
}

// --- Helper Functions ---

function initSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  if (!ss.getSheetByName("Students")) {
    var sheet = ss.insertSheet("Students");
    sheet.appendRow(["birthdate", "password", "created_at"]);
    // Prepopulate with a default admin-accessible student or instructions
    sheet.appendRow(["990101", "1234", new Date()]);
    sheet.appendRow(["000101", "1234", new Date()]);
  }
  
  if (!ss.getSheetByName("Attendance")) {
    var sheet = ss.insertSheet("Attendance");
    sheet.appendRow(["birthdate", "date", "time", "created_at"]);
  }
  
  if (!ss.getSheetByName("Surveys")) {
    var sheet = ss.insertSheet("Surveys");
    sheet.appendRow(["birthdate", "date", "q1", "q2", "q3", "comments", "created_at"]);
  }
}

function findRowByValue(sheet, columnNumber, value) {
  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][columnNumber - 1].toString() === value.toString()) {
      return i + 1; // 1-based index plus row offset
    }
  }
  return null;
}

function getSheetDataAsObjects(sheet) {
  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  if (values.length <= 1) return [];
  
  var headers = values[0];
  var result = [];
  
  for (var i = 1; i < values.length; i++) {
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      var val = values[i][j];
      // Format dates consistently
      if (val instanceof Date) {
        if (headers[j] === "date") {
          obj[headers[j]] = formatDate(val);
        } else {
          obj[headers[j]] = val.toISOString();
        }
      } else {
        obj[headers[j]] = val;
      }
    }
    result.push(obj);
  }
  return result;
}

function formatDate(date) {
  var yyyy = date.getFullYear();
  var mm = String(date.getMonth() + 1).padStart(2, '0');
  var dd = String(date.getDate()).padStart(2, '0');
  return yyyy + '-' + mm + '-' + dd;
}

function formatDateValue(val) {
  if (val instanceof Date) {
    return formatDate(val);
  }
  // Try to parse string
  var str = val.toString();
  if (str.indexOf('T') > 0) {
    return str.split('T')[0];
  }
  return str;
}
