/**
 * CBT Exam System - Server Side API (Google Apps Script)
 * Tailored for MUTHU UG TRB Online Examination Portal
 * 
 * OPTIMIZED VERSION - API MODE:
 * - Added doPost to act as a REST API for GitHub Pages frontend.
 * - Implemented Global Caching for Spreadsheet & Sheet lookups to minimize slow GAS network calls.
 * - Converted all multiple sequential sheet `.appendRow()` and `.setValue()` calls into bulk `.setValues()` operations.
 */
function doPost(e) {
  var result = { success: false, message: 'Unknown error' };
  
  try {
    var postData = JSON.parse(e.postData.contents);
    var action = postData.action;
    var params = postData.params || {};
    
    switch(action) {
      case 'authenticateUser':
        result = authenticateUser(params.username, params.password);
        break;
      case 'authenticateAdmin':
        result = authenticateAdmin(params.password);
        break;
      case 'getConfig':
        result = getConfig();
        break;
      case 'getQuestions':
        result = getQuestions();
        break;
      case 'submitExam':
        result = submitExam(params.responses, params.userInfo, params.timeTakenSec, params.examTitle);
        break;
      case 'getPreviousQuestionsGrouped':
        result = getPreviousQuestionsGrouped();
        break;
      case 'getStudentsList':
        result = getStudentsList();
        break;
      case 'addSingleStudent':
        result = addSingleStudent(params.username, params.password, params.fullName);
        break;
      case 'deleteStudentRow':
        result = deleteStudentRow(params.username);
        break;
      case 'getAdminReport':
        result = getAdminReport();
        break;
      case 'updateConfig':
        result = updateConfig(params.logoUrl, params.noticeUrl, params.subjectName, params.examTitle, params.academyName, params.adminPass, params.scrollingText);
        break;
      case 'uploadFile':
        var url = uploadFile(params.base64Data, params.fileName);
        result = { success: true, url: url }; // Return an object with URL
        break;
      case 'uploadQuestionsCSV':
        result = uploadQuestionsCSV(params.csvString, params.newSubject, params.newExamTitle);
        break;
      case 'deletePracticeExamDB':
        result = deletePracticeExamDB(params.subjectName);
        break;
      case 'uploadStudentsCSV':
        result = uploadStudentsCSV(params.csvString);
        break;
      default:
        result = { success: false, message: 'Action not found: ' + action };
    }
  } catch (error) {
    result = { success: false, message: error.toString() };
  }
  
  // Return standard JSON response for fetch API
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}
function doGet(e) {
  try { ensureSheets(); } catch (err) { console.log("Setup error: " + err); }
  return ContentService.createTextOutput("MUTHU UG TRB CBT Examination API is running successfully.")
    .setMimeType(ContentService.MimeType.TEXT);
}
// Global cache variables to reduce slow Apps Script service calls
var _cachedSS = null;
var _sheetCache = {};
var _cachedFolder = null;
/**
 * Returns the spreadsheet instance, caching it for subsequent calls in the same execution.
 */
function getSS() {
  if (_cachedSS) return _cachedSS;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    var existing = PropertiesService.getScriptProperties().getProperty('SS_ID');
    if (existing) {
      try { ss = SpreadsheetApp.openById(existing); } catch(e) { ss = null; }
    }
    if (!ss) {
      ss = SpreadsheetApp.create('UG_TRB_CBT_Database');
      PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
    }
  }
  _cachedSS = ss;
  return ss;
}
/**
 * Helper to fetch a sheet by name with local caching.
 */
function getSheet(name) {
  if (_sheetCache[name]) return _sheetCache[name];
  var ss = getSS();
  var sheet = ss.getSheetByName(name);
  if (sheet) {
    _sheetCache[name] = sheet;
  }
  return sheet;
}
/**
 * Checks and creates missing sheets using batch writes instead of sequential Appends.
 */
function ensureSheets() {
  var ss = getSS();
  var sheets = ss.getSheets();
  var existingNames = sheets.map(function(s) { return s.getName(); });
  // 1. Config Sheet setup
  if (existingNames.indexOf('Config') === -1) {
    var s = ss.insertSheet('Config');
    var defaults = [
      ['Setting', 'Value'],
      ['Logo URL', ''],
      ['Notice URL', ''],
      ['Academy Name', 'MUTHU UG TRB Academy'],
      ['Exam Title', 'MUTHU UG TRB Online Exam'],
      ['Subject Name', 'Compulsory Tamil & General Knowledge'],
      ['Exam Duration (Min)', '180'],
      ['Admin Password', 'admin@trb'],
      ['Scrolling Text', 'Welcome to the MUTHUUG TRB CBT Exam Portal. Follow all instructions carefully. Best of luck!']
    ];
    s.getRange(1, 1, defaults.length, 2).setValues(defaults);
    s.getRange('A1:B1').setFontWeight('bold').setBackground('#e2e8f0');
  } else {
    var configSheet = getSheet('Config');
    var configData = configSheet.getDataRange().getValues();
    var hasScrolling = false;
    for (var i = 0; i < configData.length; i++) {
      if (configData[i][0] === 'Scrolling Text') {
        hasScrolling = true;
        break;
      }
    }
    if (!hasScrolling) {
      configSheet.appendRow(['Scrolling Text', 'Welcome to the MUTHU UG TRB CBT Exam Portal. Follow all instructions carefully. Best of luck!']);
    }
  }
  // 2. Students Sheet setup
  if (existingNames.indexOf('Students') === -1) {
    var s = ss.insertSheet('Students');
    var defaults = [
      ['Username', 'Password', 'Full Name'],
      ['trb001', 'trb123', 'Aravind Kumar'],
      ['trb002', 'trb456', 'Priya Dharshini']
    ];
    s.getRange(1, 1, defaults.length, 3).setValues(defaults);
    s.getRange('A1:C1').setFontWeight('bold').setBackground('#e2e8f0');
  }
  // 3. Questions Sheet setup
  if (existingNames.indexOf('Questions') === -1) {
    var s = ss.insertSheet('Questions');
    var defaults = [
      ['ID', 'Question', 'Option A', 'Option B', 'Option C', 'Option D', 'Correct Answer', 'Explanation'],
      [1, 'இந்தியாவின் தலைநகரம் எது? || What is the capital of India?', 'மும்பை || Mumbai', 'புது டெல்லி || New Delhi', 'கொல்கத்தா || Kolkata', 'சென்னை || Chennai', 'B', 'இந்தியாவின் தலைநகரம் புது டெல்லி ஆகும். || The capital of India is New Delhi.'],
      [2, 'ஒளிச்சேர்க்கைக்கு தேவையான முக்கிய வாயு எது? || Which gas is essential for photosynthesis?', 'ஆக்ஸிஜன் || Oxygen', 'நைட்ரஜன் || Nitrogen', 'கார்பன் டை ஆக்சைடு || Carbon Dioxide', 'ஹைட்ரஜன் || Hydrogen', 'C', 'தாவரங்கள் ஒளிச்சேர்க்கைக்கு கார்பன் டை ஆக்சைடை உறிஞ்சுகின்றன. || Plants absorb Carbon Dioxide for photosynthesis.']
    ];
    s.getRange(1, 1, defaults.length, 8).setValues(defaults);
    s.getRange('A1:H1').setFontWeight('bold').setBackground('#e2e8f0');
  }
  // 4. Submissions Sheet setup (Updated with Exam Title column)
  if (existingNames.indexOf('Submissions') === -1) {
    var s = ss.insertSheet('Submissions');
    s.appendRow(['Timestamp', 'Username', 'Name', 'Score', 'Total Questions', 'Percentage', 'Status', 'Time Taken', 'Answers', 'Exam Title']);
    s.getRange('A1:J1').setFontWeight('bold').setBackground('#e2e8f0');
  } else {
    var subSheet = getSheet('Submissions');
    var headers = subSheet.getRange(1, 1, 1, subSheet.getLastColumn()).getValues()[0];
    if (headers.indexOf('Exam Title') === -1) {
      subSheet.getRange(1, headers.length + 1).setValue('Exam Title').setFontWeight('bold').setBackground('#e2e8f0');
    }
  }
  // 5. PreviousQuestions Sheet setup
  if (existingNames.indexOf('PreviousQuestions') === -1) {
    var s = ss.insertSheet('PreviousQuestions');
    s.appendRow(['ID', 'Question', 'Option A', 'Option B', 'Option C', 'Option D', 'Correct Answer', 'Explanation', 'Subject', 'Date Archived']);
    s.getRange('A1:J1').setFontWeight('bold').setBackground('#e2e8f0');
  } else {
    var pqSheet = getSheet('PreviousQuestions');
    var lastRow = pqSheet.getLastRow();
    if (lastRow > 0) {
      var headersRange = pqSheet.getRange(1, 1, 1, 10);
      var headers = headersRange.getValues()[0];
      var changed = false;
      if (headers[8] !== 'Subject') { headers[8] = 'Subject'; changed = true; }
      if (headers[9] !== 'Date Archived') { headers[9] = 'Date Archived'; changed = true; }
      if (changed) {
        headersRange.setValues([headers]).setFontWeight('bold');
      }
    }
  }
}
/**
 * Fetch config settings from the cached Config sheet.
 */
function getConfig() {
  try {
    var sheet = getSheet('Config');
    if (!sheet) return {};
    var data = sheet.getDataRange().getValues();
    var config = {};
    for (var i = 1; i < data.length; i++) {
      if (data[i][0]) {
        config[data[i][0].toString().trim()] = data[i][1];
      }
    }
    return config;
  } catch(e) {
    return {};
  }
}
/**
 * Authenticate Student - String operations cleaned and cached.
 */
function authenticateUser(username, password) {
  try {
    var sheet = getSheet('Students');
    if (!sheet) return { success: false, message: 'Students sheet not found.' };
    var data = sheet.getDataRange().getValues();
    var uClean = username.toString().trim().toLowerCase();
    var pClean = password.toString().trim();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][1]) {
        var sheetUname = data[i][0].toString().trim().toLowerCase();
        var sheetPass = data[i][1].toString().trim();
        if (sheetUname === uClean && sheetPass === pClean) {
          return { success: true, name: data[i][2], username: username };
        }
      }
    }
    return { success: false, message: 'Invalid Username or Password' };
  } catch(e) {
    return { success: false, message: 'Server error. Please try again.' };
  }
}
/**
 * Authenticate Admin - Reuses optimized getConfig.
 */
function authenticateAdmin(password) {
  try {
    var config = getConfig();
    var validPass = config['Admin Password'] !== undefined ? config['Admin Password'].toString().trim() : 'admin@trb';
    if (password.toString().trim() === validPass) {
      return { success: true };
    }
    return { success: false, message: 'Invalid Admin Password' };
  } catch(e) {
    return { success: false, message: 'Server error: ' + e.message };
  }
}
/**
 * Fetch exam questions.
 */
function getQuestions() {
  try {
    var sheet = getSheet('Questions');
    if (!sheet) return [];
    var data = sheet.getDataRange().getValues();
    var questions = [];
    var VALID_ANS = ['A','B','C','D'];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][1] || data[i][1].toString().trim() === '') continue;
      var correct = data[i][6] ? data[i][6].toString().trim().toUpperCase() : '';
      if (VALID_ANS.indexOf(correct) === -1) continue;
      questions.push({
        id: data[i][0],
        question: data[i][1].toString().trim(),
        options: [
          (data[i][2] || '').toString().trim(),
          (data[i][3] || '').toString().trim(),
          (data[i][4] || '').toString().trim(),
          (data[i][5] || '').toString().trim()
        ],
        correct: correct,
        explanation: data[i][7] ? data[i][7].toString().trim() : ''
      });
    }
    return questions;
  } catch(e) {
    return [];
  }
}
/**
 * Submit exam responses, records them, and computes rank efficiently PER EXAM.
 */
function submitExam(responses, userInfo, timeTakenSec, examTitle) {
  try {
    var questions = getQuestions();
    var score = 0;
    var detailedResults = [];
    var answersArr = [];
    var currentExam = examTitle || 'Unknown Exam';
    questions.forEach(function(q, index) {
      var studentAns = responses[index] || '';
      answersArr.push(studentAns);
      var isCorrect = studentAns.toUpperCase() === q.correct.toUpperCase();
      if (isCorrect) score++;
      detailedResults.push({
        question: q.question,
        options: q.options,
        studentAnswer: studentAns,
        correctAnswer: q.correct,
        explanation: q.explanation,
        isCorrect: isCorrect
      });
    });
    var subSheet = getSheet('Submissions');
    var timestamp = new Date();
    var percentage = questions.length > 0 ? (score / questions.length) * 100 : 0;
    var timeTakenStr = formatTimeSec(timeTakenSec);
    var answersStr = answersArr.join(',');
    subSheet.appendRow([timestamp, userInfo.username, userInfo.name, score,
                        questions.length, percentage.toFixed(2) + '%',
                        'Submitted', timeTakenStr, answersStr, currentExam]);
    // Rank Calculation: Filter by specific Exam Title
    var studentMap = {};
    var lastRow = subSheet.getLastRow();
    if (lastRow > 1) {
      var allSubData = subSheet.getRange(2, 2, lastRow - 1, 9).getValues(); 
      for (var i = 0; i < allSubData.length; i++) {
        var rowExamTitle = allSubData[i][8] || ''; 
        if (rowExamTitle === currentExam) {
          var uname = allSubData[i][0];
          var s = parseFloat(allSubData[i][2]) || 0;
          if (!studentMap[uname] || s > studentMap[uname]) {
            studentMap[uname] = s;
          }
        }
      }
    } else {
      studentMap[userInfo.username] = score;
    }
    
    var uniqueScores = Object.values(studentMap).sort(function(a, b) { return b - a; });
    var rank = uniqueScores.indexOf(parseFloat(score)) + 1;
    return {
      score: score,
      total: questions.length,
      percentage: percentage.toFixed(2),
      studentName: userInfo.name,
      results: detailedResults,
      rank: rank,
      timeTaken: timeTakenStr
    };
  } catch(e) {
    return {
      score: 0,
      total: 0,
      percentage: '0',
      studentName: userInfo ? userInfo.name : '',
      results: [],
      rank: 0,
      timeTaken: '0m 0s'
    };
  }
}
function formatTimeSec(seconds) {
  var m = Math.floor(seconds / 60);
  var s = seconds % 60;
  return m + "m " + s + "s";
}
/**
 * Fetch consolidated admin report grouped by EXAM and STUDENT.
 */
function getAdminReport() {
  try {
    var subSheet = getSheet('Submissions');
    if (!subSheet) return { report: [], questions: [] };
    var lastRow = subSheet.getLastRow();
    
    var questions = getQuestions();
    if (lastRow <= 1) return { report: [], questions: questions };
    
    var data = subSheet.getRange(2, 1, lastRow - 1, 10).getValues(); 
    var studentMap = {};
    var correctAnswersUpper = questions.map(function(q) {
      return q.correct.toUpperCase();
    });
    for (var i = 0; i < data.length; i++) {
      var uname = data[i][1];
      var nameStr = data[i][2];
      var examTitle = data[i][9] || 'Unknown Exam'; 
      
      if (!nameStr || !uname) continue;
      
      // Create a unique key combining Username + Exam Title
      var id = uname.toString().trim().toLowerCase() + "_||_" + examTitle;
      var score = parseFloat(data[i][3]) || 0;
      if (!studentMap[id] || score > studentMap[id].score) {
        var answers = data[i][8] ? data[i][8].toString().split(',') : [];
        var studentResults = [];
        for (var idx = 0; idx < questions.length; idx++) {
          var q = questions[idx];
          var studentAns = answers[idx] || '';
          studentResults.push({
            question: q.question,
            options: q.options,
            studentAnswer: studentAns,
            correctAnswer: q.correct,
            explanation: q.explanation,
            isCorrect: studentAns.toUpperCase() === correctAnswersUpper[idx]
          });
        }
        studentMap[id] = {
          examTitle: examTitle,
          username: uname.toString().trim(),
          name: nameStr.toString().trim(),
          score: score,
          total: data[i][4],
          percentage: data[i][5],
          timeTaken: data[i][7] || 'N/A',
          results: studentResults
        };
      }
    }
    var sortedList = Object.values(studentMap).sort(function(a, b) { 
      if (a.examTitle === b.examTitle) return b.score - a.score;
      return a.examTitle.localeCompare(b.examTitle);
    });
    
    var currentExam = '';
    var currentRank = 1;
    var reportWithRank = sortedList.map(function(item) {
      if (item.examTitle !== currentExam) {
        currentExam = item.examTitle;
        currentRank = 1;
      }
      var assignedRank = currentRank++;
      return {
        examTitle: item.examTitle,
        rank: assignedRank,
        username: item.username,
        name: item.name,
        score: item.score,
        total: item.total,
        percentage: item.percentage,
        timeTaken: item.timeTaken,
        results: item.results
      };
    });
    return { report: reportWithRank, questions: questions };
  } catch(e) {
    return { report: [], questions: [] };
  }
}
/**
 * Update configuration options in bulk (one read, one write).
 */
function updateConfig(logoUrl, noticeUrl, subjectName, examTitle, academyName, adminPass, scrollingText) {
  try {
    var sheet = getSheet('Config');
    if (!sheet) return { success: false, message: 'Config sheet not found.' };
    
    var data = sheet.getDataRange().getValues();
    var updates = {
      'Logo URL': logoUrl,
      'Notice URL': noticeUrl,
      'Subject Name': subjectName,
      'Exam Title': examTitle,
      'Academy Name': academyName,
      'Admin Password': adminPass,
      'Scrolling Text': scrollingText
    };
    var keyMap = {};
    for (var i = 0; i < data.length; i++) {
      if (data[i][0]) {
        keyMap[data[i][0].toString().trim()] = i;
      }
    }
    var configChanged = false;
    for (var key in updates) {
      var val = updates[key];
      if (val !== undefined) {
        if (key === 'Admin Password' && val.toString().trim() === '') continue;
        
        var strVal = val.toString();
        if (keyMap.hasOwnProperty(key)) {
          var rowIdx = keyMap[key];
          if (data[rowIdx][1] !== strVal) {
            data[rowIdx][1] = strVal;
            configChanged = true;
          }
        } else {
          data.push([key, strVal]);
          configChanged = true;
        }
      }
    }
    if (configChanged) {
      sheet.getRange(1, 1, data.length, 2).setValues(data);
    }
    return { success: true };
  } catch(e) {
    return { success: false, message: e.message };
  }
}
/**
 * Upload assets to Google Drive - Folder cached.
 */
function uploadFile(base64Data, fileName) {
  try {
    var folder = _cachedFolder;
    if (!folder) {
      var folderName = "UG_TRB_Assets";
      var folders = DriveApp.getFoldersByName(folderName);
      folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
      _cachedFolder = folder;
    }
    var contentType = base64Data.substring(base64Data.indexOf(":") + 1, base64Data.indexOf(";"));
    var bytes = Utilities.base64Decode(base64Data.split(",")[1]);
    var blob = Utilities.newBlob(bytes, contentType, fileName);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1000";
  } catch(e) {
    return "Error: " + e.toString();
  }
}
/**
 * Proxy Drive images as Base64 to bypass CORS.
 */
function getDriveImageAsBase64(url) {
  try {
    if (!url || typeof url !== 'string' || !url.includes('id=')) return url;
    var fileId = url.split("id=")[1].split("&")[0];
    var file = DriveApp.getFileById(fileId);
    var blob = file.getBlob();
    return "data:" + blob.getContentType() + ";base64," + Utilities.base64Encode(blob.getBytes());
  } catch(e) {
    return url;
  }
}
/**
 * Import questions CSV, archives existing questions, updates config in bulk.
 */
function uploadQuestionsCSV(csvString, newSubject, newExamTitle) {
  try {
    var rows = Utilities.parseCsv(csvString);
    if (!rows || rows.length < 1) return { success: false, message: 'Empty CSV file.' };
    var qSheet = getSheet('Questions');
    var pqSheet = getSheet('PreviousQuestions');
    if (!qSheet || !pqSheet) return { success: false, message: 'Required sheets not found.' };
    var currentSubject = 'General';
    try {
      var cfg = getConfig();
      if (cfg['Subject Name']) {
        currentSubject = cfg['Subject Name'];
      }
    } catch(e) {}
    var pqLastRow = pqSheet.getLastRow();
    if (pqLastRow > 0) {
      var headersRange = pqSheet.getRange(1, 1, 1, 10);
      var headers = headersRange.getValues()[0];
      var headersChanged = false;
      if (headers[8] !== 'Subject') { headers[8] = 'Subject'; headersChanged = true; }
      if (headers[9] !== 'Date Archived') { headers[9] = 'Date Archived'; headersChanged = true; }
      if (headersChanged) {
        headersRange.setValues([headers]).setFontWeight('bold');
      }
    }
    var oldRows = qSheet.getDataRange().getValues();
    if (oldRows.length > 1) {
      var pqData = [];
      var archiveDate = new Date().toLocaleDateString();
      for (var i = 1; i < oldRows.length; i++) {
        if (!oldRows[i][1] || oldRows[i][1].toString().trim() === '') continue;
        pqData.push([
          oldRows[i][0], oldRows[i][1], oldRows[i][2], oldRows[i][3],
          oldRows[i][4], oldRows[i][5], oldRows[i][6], oldRows[i][7],
          currentSubject, archiveDate
        ]);
      }
      if (pqData.length > 0) {
        pqSheet.getRange(pqSheet.getLastRow() + 1, 1, pqData.length, 10).setValues(pqData);
      }
    }
    var VALID_ANSWERS = ['A','B','C','D'];
    var firstRowAnswer = rows[0][6] ? rows[0][6].toString().trim().toUpperCase() : '';
    var hasHeader = VALID_ANSWERS.indexOf(firstRowAnswer) === -1;
    var startIdx = hasHeader ? 1 : 0;
    var lastRow = qSheet.getLastRow();
    if (lastRow > 1) {
      qSheet.getRange(2, 1, lastRow - 1, 8).clearContent();
    }
    var newDataRows = rows.slice(startIdx).filter(function(r) {
      return r[1] && r[1].toString().trim() !== '';
    });
    if (newDataRows.length === 0) {
      return { success: false, message: 'No valid question rows found in CSV.' };
    }
    var formatted = newDataRows.map(function(row) {
      var nr = ['','','','','','','',''];
      for (var i = 0; i < Math.min(row.length, 8); i++) nr[i] = row[i];
      return nr;
    });
    qSheet.getRange(2, 1, formatted.length, 8).setValues(formatted);
    if (newSubject || newExamTitle) {
      var configSheet = getSheet('Config');
      var configData = configSheet.getDataRange().getValues();
      var subFound = false, titleFound = false;
      var configChanged = false;
      
      for (var i = 0; i < configData.length; i++) {
        var k = configData[i][0] ? configData[i][0].toString().trim() : '';
        if (k === 'Subject Name' && newSubject) {
          configData[i][1] = newSubject.toString().trim();
          subFound = true;
          configChanged = true;
        }
        if (k === 'Exam Title' && newExamTitle) {
          configData[i][1] = newExamTitle.toString().trim();
          titleFound = true;
          configChanged = true;
        }
      }
      if (!subFound && newSubject) {
        configData.push(['Subject Name', newSubject.toString().trim()]);
        configChanged = true;
      }
      if (!titleFound && newExamTitle) {
        configData.push(['Exam Title', newExamTitle.toString().trim()]);
        configChanged = true;
      }
      if (configChanged) {
        configSheet.getRange(1, 1, configData.length, 2).setValues(configData);
      }
    }
    return { success: true, message: formatted.length + ' questions uploaded. Old set archived under "' + currentSubject + '".' };
  } catch(e) {
    return { success: false, message: 'Error: ' + e.toString() };
  }
}
/**
 * Fetch previous questions grouped by Subject. Optimized to single O(N) pass.
 */
function getPreviousQuestionsGrouped() {
  try {
    var sheet = getSheet('PreviousQuestions');
    if (!sheet) return {};
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return {};
    
    var data = sheet.getDataRange().getValues();
    var grouped = {};
    for (var i = 1; i < data.length; i++) {
      if (!data[i][1] || data[i][1].toString().trim() === '') continue;
      
      var subject = (data[i][8] || 'Practice').toString().trim();
      var date = data[i][9] ? data[i][9].toString().trim() : 'N/A';
      
      if (!grouped[subject]) {
        grouped[subject] = { date: date, questions: [] };
      }
      
      grouped[subject].questions.push({
        question: data[i][1].toString().trim(),
        options: [
          (data[i][2] || '').toString().trim(),
          (data[i][3] || '').toString().trim(),
          (data[i][4] || '').toString().trim(),
          (data[i][5] || '').toString().trim()
        ],
        correct: data[i][6] ? data[i][6].toString().trim().toUpperCase() : '',
        explanation: data[i][7] ? data[i][7].toString() : ''
      });
    }
    return grouped;
  } catch(e) {
    return {};
  }
}
/**
 * Delete a practice exam subject library.
 */
function deletePracticeExamDB(subjectName) {
  try {
    var sheet = getSheet('PreviousQuestions');
    if (!sheet) return { success: false, message: 'Sheet not found' };
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, message: 'Nothing to delete.' };
    var data = sheet.getDataRange().getValues();
    var targetSub = subjectName.toString().trim();
    var kept = [];
    for (var i = 1; i < data.length; i++) {
      var sub = (data[i][8] || 'Practice').toString().trim();
      if (sub !== targetSub) {
        kept.push(data[i]);
      }
    }
    sheet.getRange(2, 1, lastRow - 1, data[0].length).clearContent();
    if (kept.length > 0) {
      sheet.getRange(2, 1, kept.length, kept[0].length).setValues(kept);
    }
    return { success: true, message: 'Deleted "' + subjectName + '" archive.' };
  } catch(e) {
    return { success: false, message: e.toString() };
  }
}
/**
 * Student Roster Management - Fetch all students.
 */
function getStudentsList() {
  try {
    var sheet = getSheet('Students');
    if (!sheet) return [];
    var data = sheet.getDataRange().getValues();
    var list = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0] || data[i][0].toString().trim() === '') continue;
      list.push({
        username: data[i][0].toString().trim(),
        password: data[i][1] ? data[i][1].toString().trim() : '',
        fullName: data[i][2] ? data[i][2].toString().trim() : ''
      });
    }
    return list;
  } catch(e) {
    return [];
  }
}
/**
 * Add a student manually.
 */
function addSingleStudent(username, password, fullName) {
  try {
    var sheet = getSheet('Students');
    if (!sheet) return { success: false, message: 'Students sheet not found.' };
    var data = sheet.getDataRange().getValues();
    var unameClean = username.toString().trim();
    var unameLower = unameClean.toLowerCase();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim().toLowerCase() === unameLower) {
        return { success: false, message: 'Username already exists.' };
      }
    }
    sheet.appendRow([unameClean, password.toString().trim(), fullName.toString().trim()]);
    return { success: true, message: 'Student ' + unameClean + ' registered successfully.' };
  } catch(e) {
    return { success: false, message: 'Error: ' + e.toString() };
  }
}
/**
 * Delete a student.
 */
function deleteStudentRow(username) {
  try {
    var sheet = getSheet('Students');
    if (!sheet) return { success: false, message: 'Students sheet not found.' };
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'No students to delete.' };
    var data = sheet.getDataRange().getValues();
    var targetUname = username.toString().trim().toLowerCase();
    var foundIndex = -1;
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim().toLowerCase() === targetUname) {
        foundIndex = i + 1; // 1-indexed for rows in Google Sheets
        break;
      }
    }
    if (foundIndex !== -1) {
      sheet.deleteRow(foundIndex);
      return { success: true, message: 'Student deleted successfully.' };
    }
    return { success: false, message: 'Student not found.' };
  } catch(e) {
    return { success: false, message: e.toString() };
  }
}
/**
 * Upload students roster from CSV.
 */
function uploadStudentsCSV(csvString) {
  try {
    var rows = Utilities.parseCsv(csvString);
    if (!rows || rows.length < 1) return { success: false, message: 'Empty CSV file.' };
    var studentSheet = getSheet('Students');
    if (!studentSheet) return { success: false, message: 'Students sheet not found.' };
    var hasHeader = rows[0][0].toString().trim().toLowerCase() === 'username';
    var startIdx = hasHeader ? 1 : 0;
    var count = 0;
    var dataRange = studentSheet.getDataRange();
    var existingValues = dataRange.getValues();
    var existingUsernames = existingValues.slice(1).map(function(r) { return r[0].toString().trim().toLowerCase(); });
    var toAppend = [];
    for (var i = startIdx; i < rows.length; i++) {
      var row = rows[i];
      if (!row[0] || row[0].toString().trim() === '') continue;
      var uname = row[0].toString().trim();
      var pass = row[1] ? row[1].toString().trim() : '123456';
      var fname = row[2] ? row[2].toString().trim() : uname;
      if (existingUsernames.indexOf(uname.toLowerCase()) === -1) {
        toAppend.push([uname, pass, fname]);
        existingUsernames.push(uname.toLowerCase());
        count++;
      }
    }
    if (toAppend.length > 0) {
      studentSheet.getRange(studentSheet.getLastRow() + 1, 1, toAppend.length, 3).setValues(toAppend);
    }
    return { success: true, message: count + ' students imported successfully. Duplicates skipped.' };
  } catch(e) {
    return { success: false, message: 'Error: ' + e.toString() };
  }
}
