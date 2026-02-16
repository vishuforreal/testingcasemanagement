// Google Apps Script for Atul's Legal Diary
// Deploy as Web App with "Anyone" access

function doGet(e) {
  if (e.parameter.action === 'getCases') {
    return ContentService.createTextOutput(JSON.stringify(getCases()))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(JSON.stringify({ error: 'Invalid action' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    let result;
    
    switch(data.action) {
      case 'addCase':
        result = addCase(data.data);
        break;
      case 'updateCase':
        result = updateCase(data.data);
        break;
      case 'deleteCase':
        result = deleteCase(data.rowIndex);
        break;
      default:
        result = { success: false, message: 'Invalid action' };
    }
    
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ 
      success: false, 
      message: error.toString() 
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function getCases() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  const cases = [];
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      cases.push({
        rowIndex: i + 1,
        previousDate: formatDate(data[i][0]),
        caseNo: data[i][1],
        courtName: data[i][2],
        party1: data[i][3],
        party2: data[i][4],
        position: data[i][5],
        remarks: data[i][6],
        nextDate: formatDate(data[i][7])
      });
    }
  }
  return cases;
}

function addCase(caseData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    sheet.appendRow([
      caseData.previousDate,
      caseData.caseNo,
      caseData.courtName,
      caseData.party1,
      caseData.party2,
      caseData.position,
      caseData.remarks,
      caseData.nextDate
    ]);
    return { success: true };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function updateCase(caseData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    sheet.getRange(caseData.rowIndex, 1, 1, 8).setValues([[
      caseData.previousDate,
      caseData.caseNo,
      caseData.courtName,
      caseData.party1,
      caseData.party2,
      caseData.position,
      caseData.remarks,
      caseData.nextDate
    ]]);
    return { success: true };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function deleteCase(rowIndex) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    sheet.deleteRow(rowIndex);
    return { success: true };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function formatDate(date) {
  if (!date) return '';
  if (typeof date === 'string') return date;
  const d = new Date(date);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}
