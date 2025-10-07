// ==================== Configuration ====================
// กำหนด Google Sheet ID และ Folder ID
var SHEET_ID = '1Y9SOzA0z-gtOrw70ANNQUw9jHqGb-Th-Hlie7iDXvyQ'; // แทนที่ด้วย Google Sheet ID ของคุณ
var MAIN_FOLDER_ID = '11SEfWdH9TfE37yIgxm9AynneP27TauEF'; // แทนที่ด้วย Google Drive Folder ID หลักสำหรับเก็บโฟลเดอร์แต่ละฝ่าย

// ชื่อชีท
var RECORDS_SHEET_NAME = 'Records';
var DEPARTMENTS_SHEET_NAME = 'Departments';
var NUMBER_SETS_SHEET_NAME = 'NumberSets';

// ==================== Initialization ====================
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('ทะเบียนคุมบันทึกข้อความ - โรงเรียนบ้านห้วยบง')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function initializeSheets() {
  var ss = SpreadsheetApp.openById(SHEET_ID);

  // สร้างชีท Records
  var recordsSheet = ss.getSheetByName(RECORDS_SHEET_NAME);
  if (!recordsSheet) {
    recordsSheet = ss.insertSheet(RECORDS_SHEET_NAME);
    recordsSheet.getRange(1, 1, 1, 10).setValues([[
      'ID',
      'RecordNumber',
      'Date',
      'TeacherName',
      'Subject',
      'Department',
      'FileName',
      'FileUrl',
      'FileId',
      'CreatedAt'
    ]]);
    recordsSheet.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#4A2C6D').setFontColor('#FFFFFF');
    recordsSheet.setFrozenRows(1);
  }

  // สร้างชีท Departments
  var departmentsSheet = ss.getSheetByName(DEPARTMENTS_SHEET_NAME);
  if (!departmentsSheet) {
    departmentsSheet = ss.insertSheet(DEPARTMENTS_SHEET_NAME);
    departmentsSheet.getRange(1, 1, 1, 3).setValues([[
      'ID',
      'Name',
      'FolderId'
    ]]);
    departmentsSheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#4A2C6D').setFontColor('#FFFFFF');
    departmentsSheet.setFrozenRows(1);

    // เพิ่มฝ่ายงานเริ่มต้น
    var defaultDepartments = [
      'งานบริหารวิชาการ',
      'งานบริหารงบประมาณ',
      'งานบริหารบุคลากร',
      'งานบริหารทั่วไป'
    ];

    for (var i = 0; i < defaultDepartments.length; i++) {
      var deptId = new Date().getTime() + i;
      var folderId = createDepartmentFolder(defaultDepartments[i]);
      departmentsSheet.appendRow([deptId, defaultDepartments[i], folderId]);
    }
  }

  // สร้างชีท NumberSets
  var numberSetsSheet = ss.getSheetByName(NUMBER_SETS_SHEET_NAME);
  if (!numberSetsSheet) {
    numberSetsSheet = ss.insertSheet(NUMBER_SETS_SHEET_NAME);
    numberSetsSheet.getRange(1, 1, 1, 5).setValues([[
      'ID',
      'StartNumber',
      'AcademicYear',
      'CurrentNumber',
      'IsActive'
    ]]);
    numberSetsSheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#4A2C6D').setFontColor('#FFFFFF');
    numberSetsSheet.setFrozenRows(1);
  }

  return 'Sheets initialized successfully';
}

function createDepartmentFolder(departmentName) {
  try {
    var mainFolder = DriveApp.getFolderById(MAIN_FOLDER_ID);
    var folder = mainFolder.createFolder(departmentName);
    return folder.getId();
  } catch (e) {
    Logger.log('Error creating folder: ' + e.toString());
    return '';
  }
}

// ==================== Records Functions ====================
function getAllRecords() {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(RECORDS_SHEET_NAME);

    if (!sheet) {
      return [];
    }

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return [];
    }

    var data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    var records = [];

    for (var i = 0; i < data.length; i++) {
      if (data[i][0]) { // ถ้ามี ID
        records.push({
          id: data[i][0],
          recordNumber: data[i][1],
          date: formatDateToString(data[i][2]),
          teacherName: data[i][3],
          subject: data[i][4],
          department: data[i][5],
          fileName: data[i][6],
          fileUrl: data[i][7],
          fileId: data[i][8],
          createdAt: formatDateTimeToString(data[i][9])
        });
      }
    }

    return records;
  } catch (e) {
    Logger.log('Error in getAllRecords: ' + e.toString());
    return [];
  }
}

function saveRecord(recordData, fileData) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(RECORDS_SHEET_NAME);

    var id = recordData.id || new Date().getTime();
    var fileUrl = '';
    var fileName = '';
    var fileId = '';

    // อัพโหลดไฟล์ถ้ามี
    if (fileData && fileData.data) {
      var uploadResult = uploadFile(fileData, recordData.department);
      fileUrl = uploadResult.url;
      fileName = uploadResult.name;
      fileId = uploadResult.id;
    } else if (recordData.fileUrl) {
      fileUrl = recordData.fileUrl;
      fileName = recordData.fileName;
      fileId = recordData.fileId;
    }

    var createdAt = new Date();

    // ถ้ามี ID แล้ว = แก้ไข
    if (recordData.id) {
      var lastRow = sheet.getLastRow();
      var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

      for (var i = 0; i < data.length; i++) {
        if (data[i][0] == recordData.id) {
          var rowIndex = i + 2;
          sheet.getRange(rowIndex, 1, 1, 10).setValues([[
            id,
            recordData.recordNumber,
            recordData.date,
            recordData.teacherName,
            recordData.subject,
            recordData.department,
            fileName,
            fileUrl,
            fileId,
            createdAt
          ]]);
          return { success: true, message: 'Record updated successfully', id: id };
        }
      }
    }

    // เพิ่มใหม่
    sheet.appendRow([
      id,
      recordData.recordNumber,
      recordData.date,
      recordData.teacherName,
      recordData.subject,
      recordData.department,
      fileName,
      fileUrl,
      fileId,
      createdAt
    ]);

    return { success: true, message: 'Record saved successfully', id: id };
  } catch (e) {
    Logger.log('Error in saveRecord: ' + e.toString());
    return { success: false, message: e.toString() };
  }
}

function deleteRecord(recordId) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(RECORDS_SHEET_NAME);
    var lastRow = sheet.getLastRow();
    var data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();

    for (var i = 0; i < data.length; i++) {
      if (data[i][0] == recordId) {
        var rowIndex = i + 2;

        // ลบไฟล์ใน Google Drive ถ้ามี
        var fileId = data[i][8];
        if (fileId) {
          try {
            DriveApp.getFileById(fileId).setTrashed(true);
          } catch (e) {
            Logger.log('Error deleting file: ' + e.toString());
          }
        }

        sheet.deleteRow(rowIndex);
        return { success: true, message: 'Record deleted successfully' };
      }
    }

    return { success: false, message: 'Record not found' };
  } catch (e) {
    Logger.log('Error in deleteRecord: ' + e.toString());
    return { success: false, message: e.toString() };
  }
}

// ==================== Departments Functions ====================
function getAllDepartments() {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(DEPARTMENTS_SHEET_NAME);

    if (!sheet) {
      return [];
    }

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return [];
    }

    var data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
    var departments = [];

    for (var i = 0; i < data.length; i++) {
      if (data[i][0]) {
        departments.push({
          id: data[i][0],
          name: data[i][1],
          folderId: data[i][2]
        });
      }
    }

    return departments;
  } catch (e) {
    Logger.log('Error in getAllDepartments: ' + e.toString());
    return [];
  }
}

function saveDepartment(departmentName) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(DEPARTMENTS_SHEET_NAME);

    // ตรวจสอบว่ามีชื่อซ้ำไหม
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var data = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
      for (var i = 0; i < data.length; i++) {
        if (data[i][0] === departmentName) {
          return { success: false, message: 'Department already exists' };
        }
      }
    }

    var id = new Date().getTime();
    var folderId = createDepartmentFolder(departmentName);

    sheet.appendRow([id, departmentName, folderId]);

    return {
      success: true,
      message: 'Department saved successfully',
      department: {
        id: id,
        name: departmentName,
        folderId: folderId
      }
    };
  } catch (e) {
    Logger.log('Error in saveDepartment: ' + e.toString());
    return { success: false, message: e.toString() };
  }
}

function deleteDepartment(departmentName) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(DEPARTMENTS_SHEET_NAME);
    var lastRow = sheet.getLastRow();
    var data = sheet.getRange(2, 2, lastRow - 1, 2).getValues();

    for (var i = 0; i < data.length; i++) {
      if (data[i][0] === departmentName) {
        var rowIndex = i + 2;

        // ลบโฟลเดอร์ใน Google Drive (ย้ายไปถังขยะ)
        var folderId = data[i][1];
        if (folderId) {
          try {
            DriveApp.getFolderById(folderId).setTrashed(true);
          } catch (e) {
            Logger.log('Error deleting folder: ' + e.toString());
          }
        }

        sheet.deleteRow(rowIndex);
        return { success: true, message: 'Department deleted successfully' };
      }
    }

    return { success: false, message: 'Department not found' };
  } catch (e) {
    Logger.log('Error in deleteDepartment: ' + e.toString());
    return { success: false, message: e.toString() };
  }
}

function getDepartmentFolderId(departmentName) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(DEPARTMENTS_SHEET_NAME);
    var lastRow = sheet.getLastRow();

    if (lastRow <= 1) {
      return '';
    }

    var data = sheet.getRange(2, 2, lastRow - 1, 2).getValues();

    for (var i = 0; i < data.length; i++) {
      if (data[i][0] === departmentName) {
        return data[i][1];
      }
    }

    return '';
  } catch (e) {
    Logger.log('Error in getDepartmentFolderId: ' + e.toString());
    return '';
  }
}

// ==================== Number Sets Functions ====================
function getAllNumberSets() {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(NUMBER_SETS_SHEET_NAME);

    if (!sheet) {
      return [];
    }

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return [];
    }

    var data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
    var numberSets = [];

    for (var i = 0; i < data.length; i++) {
      if (data[i][0]) {
        numberSets.push({
          id: data[i][0],
          startNumber: data[i][1],
          academicYear: data[i][2],
          currentNumber: data[i][3],
          isActive: data[i][4]
        });
      }
    }

    return numberSets;
  } catch (e) {
    Logger.log('Error in getAllNumberSets: ' + e.toString());
    return [];
  }
}

function saveNumberSet(numberSetData) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(NUMBER_SETS_SHEET_NAME);

    var id = numberSetData.id || new Date().getTime();

    // ถ้ามี ID แล้ว = แก้ไข
    if (numberSetData.id) {
      var lastRow = sheet.getLastRow();
      var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

      for (var i = 0; i < data.length; i++) {
        if (data[i][0] == numberSetData.id) {
          var rowIndex = i + 2;
          // Ensure startNumber is treated as plain text by prepending a single quote
          sheet.getRange(rowIndex, 1, 1, 5).setValues([[
            id,
            "'" + numberSetData.startNumber, // Force plain text
            numberSetData.academicYear,
            numberSetData.currentNumber,
            numberSetData.isActive
          ]]);
          // Optionally, set the number format to plain text
          sheet.getRange(rowIndex, 2).setNumberFormat('@');
          return { success: true, message: 'Number set updated successfully', id: id };
        }
      }
    }

    // เพิ่มใหม่
    sheet.appendRow([
      id,
      "'" + numberSetData.startNumber, // Force plain text
      numberSetData.academicYear,
      numberSetData.currentNumber,
      numberSetData.isActive || false
    ]);
    // Set the format of the startNumber column (column 2) in the new row to plain text
    sheet.getRange(sheet.getLastRow(), 2).setNumberFormat('@');

    return { success: true, message: 'Number set saved successfully', id: id };
  } catch (e) {
    Logger.log('Error in saveNumberSet: ' + e.toString());
    return { success: false, message: e.toString() };
  }
}

function deleteNumberSet(numberSetId) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(NUMBER_SETS_SHEET_NAME);
    var lastRow = sheet.getLastRow();
    var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

    for (var i = 0; i < data.length; i++) {
      if (data[i][0] == numberSetId) {
        var rowIndex = i + 2;
        sheet.deleteRow(rowIndex);
        return { success: true, message: 'Number set deleted successfully' };
      }
    }

    return { success: false, message: 'Number set not found' };
  } catch (e) {
    Logger.log('Error in deleteNumberSet: ' + e.toString());
    return { success: false, message: e.toString() };
  }
}

function setActiveNumberSet(numberSetId) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(NUMBER_SETS_SHEET_NAME);
    var lastRow = sheet.getLastRow();

    if (lastRow <= 1) {
      return { success: false, message: 'No number sets found' };
    }

    var data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();

    // ตั้งค่าทุก row เป็น isActive = false
    for (var i = 0; i < data.length; i++) {
      var rowIndex = i + 2;
      if (data[i][0] == numberSetId) {
        sheet.getRange(rowIndex, 5).setValue(true);
      } else {
        sheet.getRange(rowIndex, 5).setValue(false);
      }
    }

    return { success: true, message: 'Active number set updated successfully' };
  } catch (e) {
    Logger.log('Error in setActiveNumberSet: ' + e.toString());
    return { success: false, message: e.toString() };
  }
}

function getCurrentNumberSet() {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(NUMBER_SETS_SHEET_NAME);
    var lastRow = sheet.getLastRow();

    if (lastRow <= 1) {
      return null;
    }

    var data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();

    for (var i = 0; i < data.length; i++) {
      if (data[i][4] === true) {
        return {
          id: data[i][0],
          startNumber: data[i][1],
          academicYear: data[i][2],
          currentNumber: data[i][3],
          isActive: data[i][4]
        };
      }
    }

    return null;
  } catch (e) {
    Logger.log('Error in getCurrentNumberSet: ' + e.toString());
    return null;
  }
}

function updateCurrentNumber(numberSetId, newCurrentNumber) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(NUMBER_SETS_SHEET_NAME);
    var lastRow = sheet.getLastRow();
    var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

    for (var i = 0; i < data.length; i++) {
      if (data[i][0] == numberSetId) {
        var rowIndex = i + 2;
        sheet.getRange(rowIndex, 4).setValue(newCurrentNumber);
        return { success: true, message: 'Current number updated successfully' };
      }
    }

    return { success: false, message: 'Number set not found' };
  } catch (e) {
    Logger.log('Error in updateCurrentNumber: ' + e.toString());
    return { success: false, message: e.toString() };
  }
}

// ==================== File Upload Functions ====================
function uploadFile(fileData, departmentName) {
  try {
    var folderId = getDepartmentFolderId(departmentName);

    if (!folderId) {
      throw new Error('Department folder not found');
    }

    var folder = DriveApp.getFolderById(folderId);
    var contentType = fileData.mimeType;
    var data = Utilities.base64Decode(fileData.data);
    var blob = Utilities.newBlob(data, contentType, fileData.name);

    var file = folder.createFile(blob);

    // ตั้งค่าให้ทุกคนที่มีลิงก์สามารถดูได้
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    return {
      id: file.getId(),
      name: file.getName(),
      url: file.getUrl(),
      mimeType: file.getMimeType()
    };
  } catch (e) {
    Logger.log('Error in uploadFile: ' + e.toString());
    throw new Error('File upload failed: ' + e.toString());
  }
}

// ==================== Utility Functions ====================
function formatDateToString(dateValue) {
  if (!dateValue) return '';

  try {
    var date = new Date(dateValue);
    return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  } catch (e) {
    return dateValue;
  }
}

function formatDateTimeToString(dateValue) {
  if (!dateValue) return '';

  try {
    var date = new Date(dateValue);
    return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  } catch (e) {
    return dateValue;
  }
}

function getScriptUrl() {
  return ScriptApp.getService().getUrl();
}

// ==================== Admin Functions ====================
function authenticateAdmin(username, password) {
  // Simple authentication - ในระบบจริงควรใช้วิธีที่ปลอดภัยกว่านี้
  if (username === 'admin' && password === 'admin123') {
    return { success: true, message: 'Authentication successful' };
  }
  return { success: false, message: 'Invalid credentials' };
}

// ==================== Test Functions ====================
function testInitialize() {
  Logger.log(initializeSheets());
}

function testGetRecords() {
  var records = getAllRecords();
  Logger.log('Total records: ' + records.length);
  Logger.log(records);
}

function testGetDepartments() {
  var departments = getAllDepartments();
  Logger.log('Total departments: ' + departments.length);
  Logger.log(departments);
}

function testGetNumberSets() {
  var numberSets = getAllNumberSets();
  Logger.log('Total number sets: ' + numberSets.length);
  Logger.log(numberSets);
}
