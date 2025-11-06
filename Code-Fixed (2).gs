// ===== הגדרות כלליות =====
var SHEET_NAME_ACTIVE = "פניות פעילות";
var SHEET_NAME_ARCHIVE = "ארכיון";

// ===== פונקציית קבלת נתונים מהטופס =====
function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // וידוא שהלשונית קיימת
    var sheet = ss.getSheetByName(SHEET_NAME_ACTIVE);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME_ACTIVE);
    }
    
    // אם זו הפעם הראשונה - צור כותרות
    if (sheet.getLastRow() === 0) {
      createHeaders(sheet);
    }
    
    // קבלת הנתונים מהבקשה
    var data = JSON.parse(e.postData.contents);
    
    // הוספת שורה חדשה
    var newRow = [
      data.timestamp,
      data.notes || '', // הערות
      data.firstName,
      data.lastName,
      data.area,
      data.phone,
      data.email,
      data.question,
      '', // תשובת הרב - ריק
      data.supporter,
      'ממתין לתשובה' // סטטוס
    ];
    
    sheet.appendRow(newRow);
    
    // עיצוב השורה החדשה
    var lastRow = sheet.getLastRow();
    formatRow(sheet, lastRow);
    
    // החזרת תשובת הצלחה
    return ContentService
      .createTextOutput(JSON.stringify({
        'status': 'success',
        'message': 'הנתונים נשמרו בהצלחה',
        'row': lastRow
      }))
      .setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error in doPost: ' + error.toString());
    
    return ContentService
      .createTextOutput(JSON.stringify({
        'status': 'error',
        'message': error.toString()
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ===== יצירת כותרות =====
function createHeaders(sheet) {
  var headers = [
    'תאריך ושעה',
    'מגדר',
    'שם',
    'שם משפחה',
    'אזור מגורים',
    'מספר טלפון',
    'מייל',
    'שאלה/ברכה',
    'תשובת הרב',
    'תומך/ת?',
    'סטטוס'
  ];
  
  sheet.appendRow(headers);
  
  // עיצוב כותרות
  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#667eea');
  headerRange.setFontColor('#ffffff');
  headerRange.setHorizontalAlignment('center');
  headerRange.setVerticalAlignment('middle');
  headerRange.setFontSize(12);
  
  // הגדרת רוחב עמודות
  sheet.setColumnWidth(1, 150);  // תאריך ושעה
  sheet.setColumnWidth(2, 80);   // מגדר
  sheet.setColumnWidth(3, 120);  // שם
  sheet.setColumnWidth(4, 120);  // שם משפחה
  sheet.setColumnWidth(5, 150);  // אזור מגורים
  sheet.setColumnWidth(6, 130);  // טלפון
  sheet.setColumnWidth(7, 200);  // מייל
  sheet.setColumnWidth(8, 300);  // שאלה
  sheet.setColumnWidth(9, 300);  // תשובת הרב
  sheet.setColumnWidth(10, 80);  // תומך
  sheet.setColumnWidth(11, 150); // סטטוס
  
  // הקפאת שורת הכותרת
  sheet.setFrozenRows(1);
}

// ===== עיצוב שורה =====
function formatRow(sheet, rowNumber) {
  var dataRange = sheet.getRange(rowNumber, 1, 1, 11);
  
  // צבע רקע לסירוגין
  if (rowNumber % 2 === 0) {
    dataRange.setBackground('#f8f9fa');
  }
  
  // גבולות
  dataRange.setBorder(true, true, true, true, true, true);
  
  // יישור לימין
  dataRange.setHorizontalAlignment('right');
  dataRange.setVerticalAlignment('middle');
  
  // גופן
  dataRange.setFontSize(11);
  
  // סימון תומכים בצבע ירוק
  var supporterCell = sheet.getRange(rowNumber, 10);
  if (supporterCell.getValue() === 'כן') {
    supporterCell.setBackground('#d4edda').setFontWeight('bold');
  }
  
  // סטטוס בצבע צהוב (ממתין)
  var statusCell = sheet.getRange(rowNumber, 11);
  statusCell.setBackground('#fff3cd').setFontWeight('bold');
}

// ===== פונקציה לשליחת מייל עם תשובת הרב =====
function sendRabbiAnswer(rowNumber) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME_ACTIVE);
    
    if (!sheet) {
      throw new Error('לא נמצאה לשונית "פניות פעילות"');
    }
    
    // קבלת נתוני השורה
    var row = sheet.getRange(rowNumber, 1, 1, 11).getValues()[0];
    
    var timestamp = row[0];
    var notes = row[1];
    var firstName = row[2];
    var lastName = row[3];
    var area = row[4];
    var phone = row[5];
    var email = row[6];
    var question = row[7];
    var rabbiAnswer = row[8];
    var supporter = row[9];
    
    // בדיקות
    if (!rabbiAnswer || rabbiAnswer.toString().trim() === '') {
      throw new Error('אין תשובת רב בשורה זו');
    }
    
    if (!email || email.toString().trim() === '') {
      throw new Error('אין כתובת מייל בשורה זו');
    }
    
    // הכנת תוכן המייל
    var subject = 'תשובת הרב - ' + firstName + ' ' + lastName;
    
    var htmlBody = `
      <!DOCTYPE html>
      <html dir="rtl" lang="he">
      <head>
        <meta charset="UTF-8">
        <style>
          body {
            font-family: Arial, sans-serif;
            direction: rtl;
            text-align: right;
            background-color: #f5f5f5;
            padding: 20px;
          }
          .container {
            max-width: 600px;
            margin: 0 auto;
            background: white;
            border-radius: 10px;
            padding: 30px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
          }
          .header {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 20px;
            border-radius: 8px;
            text-align: center;
            margin-bottom: 20px;
          }
          .content {
            line-height: 1.8;
          }
          .question-box {
            background: #f8f9ff;
            border-right: 4px solid #667eea;
            padding: 15px;
            margin: 20px 0;
            border-radius: 5px;
          }
          .answer-box {
            background: #fff9e6;
            border-right: 4px solid #ffc107;
            padding: 15px;
            margin: 20px 0;
            border-radius: 5px;
          }
          .footer {
            text-align: center;
            margin-top: 30px;
            padding-top: 20px;
            border-top: 2px solid #eee;
            color: #666;
            font-size: 14px;
          }
          .blessing {
            color: #667eea;
            font-weight: bold;
            font-size: 16px;
            text-align: center;
            margin-top: 20px;
          }
        </style>
      </head>
      <body>
        <div class="container">
          <div class="header">
            <h1>תשובת הרב</h1>
          </div>
          
          <div class="content">
            <p><strong>שלום ${firstName} ${lastName},</strong></p>
            
            <p>תודה על פנייתך. להלן תשובת הרב לשאלתך:</p>
            
            <div class="question-box">
              <strong>השאלה שלך:</strong><br>
              ${question.toString().replace(/\n/g, '<br>')}
            </div>
            
            <div class="answer-box">
              <strong>תשובת הרב:</strong><br>
              ${rabbiAnswer.toString().replace(/\n/g, '<br>')}
            </div>
            
            <p><strong>פרטי הפנייה:</strong></p>
            <ul>
              <li>תאריך: ${timestamp}</li>
              <li>אזור מגורים: ${area}</li>
              <li>טלפון: ${phone}</li>
            </ul>
            ${notes ? '<p><strong>הערות:</strong> ' + notes + '</p>' : ''}
          </div>
          
          <div class="blessing">
            ברכה והצלחה ניסים ונפלאות!!
          </div>
          
          <div class="footer">
            <p>מייל זה נשלח אוטומטית ממערכת רישום מבקרי קבלת הקהל</p>
            <p>אנא אל תשיבו למייל זה</p>
          </div>
        </div>
      </body>
      </html>
    `;
    
    // שליחת המייל
    MailApp.sendEmail({
      to: email,
      subject: subject,
      htmlBody: htmlBody
    });
    
    Logger.log('מייל נשלח בהצלחה ל-' + email);
    return true;
    
  } catch (error) {
    Logger.log('Error in sendRabbiAnswer: ' + error.toString());
    throw error;
  }
}

// ===== פונקציה להעברה לארכיון =====
function moveToArchive(rowNumber) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var activeSheet = ss.getSheetByName(SHEET_NAME_ACTIVE);
    
    if (!activeSheet) {
      throw new Error('לא נמצאה לשונית "פניות פעילות"');
    }
    
    // יצירת או קבלת לשונית ארכיון
    var archiveSheet = ss.getSheetByName(SHEET_NAME_ARCHIVE);
    if (!archiveSheet) {
      archiveSheet = ss.insertSheet(SHEET_NAME_ARCHIVE);
    }
    
    // אם זו הפעם הראשונה בארכיון - צור כותרות
    if (archiveSheet.getLastRow() === 0) {
      createHeaders(archiveSheet);
    }
    
    // העתקת השורה
    var sourceRange = activeSheet.getRange(rowNumber, 1, 1, 11);
    var values = sourceRange.getValues();
    var formats = sourceRange.getBackgrounds();
    var fontWeights = sourceRange.getFontWeights();
    
    // הוספה לארכיון
    archiveSheet.appendRow(values[0]);
    var lastRow = archiveSheet.getLastRow();
    
    // העתקת עיצוב
    var targetRange = archiveSheet.getRange(lastRow, 1, 1, 11);
    targetRange.setBackgrounds(formats);
    targetRange.setFontWeights(fontWeights);
    
    // מחיקת השורה המקורית
    activeSheet.deleteRow(rowNumber);
    
    Logger.log('רשומה הועברה לארכיון בהצלחה');
    return true;
    
  } catch (error) {
    Logger.log('Error in moveToArchive: ' + error.toString());
    throw error;
  }
}

// ===== פונקציה משולבת: שליחת מייל והעברה לארכיון =====
function processRabbiAnswer(rowNumber) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME_ACTIVE);
    
    // שליחת מייל
    sendRabbiAnswer(rowNumber);
    
    // עדכון סטטוס לנענה
    var statusCell = sheet.getRange(rowNumber, 11);
    statusCell.setValue('נענה');
    statusCell.setBackground('#d4edda'); // ירוק
    statusCell.setFontWeight('bold');
    
    // המתנה קצרה
    Utilities.sleep(500);
    
    // העברה לארכיון
    moveToArchive(rowNumber);
    
    return {
      success: true,
      message: 'המייל נשלח והרשומה הועברה לארכיון בהצלחה!'
    };
    
  } catch (error) {
    Logger.log('Error in processRabbiAnswer: ' + error.toString());
    return {
      success: false,
      message: 'שגיאה: ' + error.toString()
    };
  }
}

// ===== טריגר אוטומטי לעריכה =====
function onEdit(e) {
  try {
    var sheet = e.source.getActiveSheet();
    var range = e.range;
    
    // בדיקה שזה בלשונית הנכונה
    if (sheet.getName() !== SHEET_NAME_ACTIVE) {
      return;
    }
    
    var rowNumber = range.getRow();
    var colNumber = range.getColumn();
    
    // אם זו שורת הכותרת - התעלם
    if (rowNumber === 1) {
      return;
    }
    
    // בדיקה 1: עריכה בעמודת תשובת הרב (עמודה 9)
    if (colNumber === 9) {
      var rabbiAnswer = range.getValue();
      
      // אם יש תשובה - הצע לשלוח מייל
      if (rabbiAnswer && rabbiAnswer.toString().trim() !== '') {
        var ui = SpreadsheetApp.getUi();
        var response = ui.alert(
          'שליחת מייל',
          'האם ברצונך לשלוח את התשובה למייל של המבקר?',
          ui.ButtonSet.YES_NO
        );
        
        if (response === ui.Button.YES) {
          try {
            sendRabbiAnswer(rowNumber);
            ui.alert('✓ הצלחה', 'המייל נשלח בהצלחה!', ui.ButtonSet.OK);
          } catch (error) {
            ui.alert('✗ שגיאה', 'שגיאה בשליחת המייל: ' + error.message, ui.ButtonSet.OK);
          }
        }
      }
    }
    
    // בדיקה 2: עריכה בעמודת סטטוס (עמודה 11)
    if (colNumber === 11) {
      var status = range.getValue();
      
      // אם הסטטוס שונה ל-"נענה" - העבר לארכיון
      if (status && status.toString().trim() === 'נענה') {
        var ui = SpreadsheetApp.getUi();
        var response = ui.alert(
          'העברה לארכיון',
          'האם להעביר את הרשומה לארכיון?',
          ui.ButtonSet.YES_NO
        );
        
        if (response === ui.Button.YES) {
          try {
            // צביעת התא בירוק לפני ההעברה
            range.setBackground('#d4edda');
            range.setFontWeight('bold');
            
            // המתנה קצרה
            Utilities.sleep(500);
            
            // העברה לארכיון
            moveToArchive(rowNumber);
            
            ui.alert('✓ הצלחה', 'הרשומה הועברה לארכיון בהצלחה!', ui.ButtonSet.OK);
          } catch (error) {
            ui.alert('✗ שגיאה', 'שגיאה בהעברה לארכיון: ' + error.message, ui.ButtonSet.OK);
          }
        }
      }
    }
    
  } catch (error) {
    Logger.log('Error in onEdit: ' + error.toString());
  }
}

// ===== פונקציה לבדיקה ידנית =====
function testScript() {
  var testData = {
    postData: {
      contents: JSON.stringify({
        timestamp: new Date().toLocaleString('he-IL'),
        notes: 'הערת בדיקה',
        firstName: 'בדיקה',
        lastName: 'טסט',
        area: 'תל אביב',
        phone: '050-1234567',
        email: 'test@example.com',
        question: 'זו שאלת בדיקה',
        supporter: 'כן'
      })
    }
  };
  
  var result = doPost(testData);
  Logger.log(result.getContent());
}

// ===== פונקציה לבדיקת שליחת מייל =====
function testEmail() {
  // שנה את מספר השורה למספר השורה שברצונך לבדוק
  var rowNumber = 2;
  
  try {
    var result = processRabbiAnswer(rowNumber);
    Logger.log(result);
  } catch (error) {
    Logger.log('Error: ' + error.toString());
  }
}

// ===== פונקציה לבדיקת GET =====
function doGet(e) {
  return ContentService.createTextOutput('✓ הסקריפט פועל כראוי! Google Apps Script מוכן לקבל נתונים.');
}
