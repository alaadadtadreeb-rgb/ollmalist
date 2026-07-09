/**
 * كود Google Apps Script لإدارة استمارة النشاطات والربط بجوجل درايف
 * هذا الكود يربط تطبيق الويب بملف Google Sheets وجوجل درايف (Google Drive) الخاص بك.
 * 
 * طريقة الإعداد والنشر:
 * 1. افتح جدول بيانات Google (Google Sheets) الخاص بك.
 * 2. من القائمة العلوية، اختر: الامتدادات (Extensions) -> Apps Script.
 * 3. امسح أي كود موجود في المحرر، ثم الصق هذا الكود بالكامل.
 * 4. اضغط على زر حفظ (أيقونة القرص).
 * 5. اضغط على زر "نشر" (Deploy) -> "نشر جديد" (New deployment).
 * 6. اختر نوع النشر: "تطبيق ويب" (Web app).
 * 7. اضبط الإعدادات التالية:
 *    - الوصف: قاعدة بيانات النشاطات والربط بجوجل درايف
 *    - تنفيذ التطبيق باسم (Execute as): "أنا" (Me - بريدك الإلكتروني).
 *    - من لديه صلاحية الوصول (Who has access): "أي شخص" (Anyone).
 * 8. اضغط على "نشر" (Deploy)، ثم قم بالموافقة على الصلاحيات المطلوبة (Authorize access) والسماح للتطبيق بالوصول إلى Google Drive و Google Sheets.
 * 9. انسخ "رابط تطبيق الويب" (Web App URL) الناتج، والصقه في إعدادات الأدمن بالتطبيق.
 */

// البريد الإلكتروني الذي ستصل إليه نسخ الاستمارات. 
// إذا تُرِك فارغاً ""، فسيتم الإرسال تلقائياً إلى البريد الإلكتروني لمالك الجدول/من قام بنشر تطبيق الويب.
var ADMIN_EMAIL = ""; 

function doGet(e) {
  var sheet = getOrCreateSheet();
  var data = sheet.getDataRange().getValues();
  var records = [];
  
  if (data.length > 1) {
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row[0]) continue; // تخطي الصفوف الفارغة
      try {
        records.push({
          id: row[0].toString(),
          timestamp: Number(row[1]),
          date: row[2].toString(),
          month: row[3].toString(),
          year: row[4].toString(),
          employee: row[5].toString(),
          workplace: row[6].toString(),
          activities: JSON.parse(row[7]),
          savedBy: row[8] ? row[8].toString() : "",
          expiryDate: row[9] ? Number(row[9]) : 0,
          lastUpdated: row[10] ? row[10].toString() : "",
          updatedBy: row[11] ? row[11].toString() : ""
        });
      } catch (err) {
        console.error("خطأ في قراءة الصف: " + (i + 1), err);
      }
    }
  }
  
  // ترتيب تنازلي حسب وقت الحفظ
  records.sort(function(a, b) {
    return (b.timestamp || 0) - (a.timestamp || 0);
  });
  
  return ContentService.createTextOutput(JSON.stringify(records))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput(JSON.stringify({ success: false, error: "No data sent" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    var postData = JSON.parse(e.postData.contents);
    var sheet = getOrCreateSheet();
    var data = sheet.getDataRange().getValues();
    
    // حالة الحذف
    if (postData.action === 'delete') {
      var idToDelete = postData.id;
      for (var i = 1; i < data.length; i++) {
        if (data[i][0].toString() === idToDelete.toString()) {
          sheet.deleteRow(i + 1); // الصفوف في شيت تبدأ من 1 (العناوين هي الصف 1)
          return ContentService.createTextOutput(JSON.stringify({ success: true, message: "تم الحذف بنجاح" }))
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ success: false, message: "السجل غير موجود" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    // حالة الحفظ أو التعديل
    var record = postData;
    var recordId = record.id;
    var foundRowIndex = -1;
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString() === recordId.toString()) {
        foundRowIndex = i + 1;
        break;
      }
    }
    
    var rowValues = [
      record.id,
      record.timestamp,
      record.date,
      record.month,
      record.year,
      record.employee,
      record.workplace,
      JSON.stringify(record.activities),
      record.savedBy || "",
      record.expiryDate || 0,
      record.lastUpdated || "",
      record.updatedBy || ""
    ];
    
    if (foundRowIndex !== -1) {
      // تحديث الصف الحالي في جوجل شيت لمنع التكرار ودعم الحفظ التراكمي
      sheet.getRange(foundRowIndex, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      // إضافة صف جديد
      sheet.appendRow(rowValues);
    }
    
    // حفظ نسخة من الاستمارة في جوجل درايف وإرسال بريد إلكتروني بالنسخة للمسؤول
    try {
      var content = saveToGoogleDrive(record);
      sendEmailNotification(record, content);
    } catch (driveErr) {
      console.error("فشل حفظ الملف في جوجل درايف أو إرسال البريد ولكنه حُفظ في الشيت: ", driveErr);
    }
    
    return ContentService.createTextOutput(JSON.stringify({ success: true, message: "تم الحفظ والتحديث بنجاح" }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getOrCreateSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Records");
  if (!sheet) {
    sheet = ss.insertSheet("Records");
    var headers = [
      "id", "timestamp", "date", "month", "year", "employee", "workplace", 
      "activities", "savedBy", "expiryDate", "lastUpdated", "updatedBy"
    ];
    sheet.appendRow(headers);
    // تنسيق العناوين بشكل احترافي
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight("bold")
      .setBackground("#1e3c72")
      .setFontColor("#ffffff")
      .setHorizontalAlignment("center");
  }
  return sheet;
}

/**
 * دالة لحفظ وتحديث نسخة من الاستمارة على شكل ملف نصي منسق داخل مجلد بجوجل درايف
 */
function saveToGoogleDrive(record) {
  var folderName = "استمارات النشاطات الشهرية";
  var folders = DriveApp.getFoldersByName(folderName);
  var folder;
  
  if (folders.hasNext()) {
    folder = folders.next();
  } else {
    folder = DriveApp.createFolder(folderName);
  }
  
  // اسم الملف: اسم الموظف - الشهر السنة - مكان العمل
  var fileName = record.employee + " - " + record.month + " " + record.year + " - " + record.workplace + ".txt";
  
  // البحث عن الملف الحالي إذا كان موجوداً لتعديله (حفظ تراكمي) أو إنشاء ملف جديد
  var files = folder.getFilesByName(fileName);
  var file;
  if (files.hasNext()) {
    file = files.next();
  }
  
  // بناء نص الاستمارة بشكل منسق واحترافي
  var content = "==================================================\n";
  content += "      استمارة النشاطات الشهرية - قسم الاعداد والتدريب\n";
  content += "        المديرية العامة لتربية المثنى - وزارة التربية\n";
  content += "==================================================\n\n";
  content += "الموظف المسؤول: " + record.employee + "\n";
  content += "مكان العمل:     " + record.workplace + "\n";
  content += "الشهر / السنة:  " + record.month + " " + record.year + "\n";
  content += "تاريخ الإرسال:   " + record.date + "\n";
  if (record.lastUpdated) {
    content += "آخر تحديث:      " + record.lastUpdated + " (بواسطة: " + (record.updatedBy || "") + ")\n";
  }
  content += "إجمالي الأنشطة: " + (record.activities ? record.activities.length : 0) + "\n\n";
  content += "--------------------------------------------------\n";
  content += "تفاصيل الأنشطة في الاستمارة:\n";
  content += "--------------------------------------------------\n";
  
  if (record.activities && record.activities.length > 0) {
    record.activities.forEach(function(act, idx) {
      content += (idx + 1) + ". اسم النشاط:  " + (act.name || "") + "\n";
      content += "   التفاصيل:    " + (act.details || "") + "\n";
      content += "   المشاركين:   " + (act.participants || 0) + " مشارك\n";
      content += "   جهة التنفيذ:  " + (act.executor || "") + "\n";
      content += "   الجهة المستهدفة: " + (act.target || "") + "\n";
      content += "   المرفقات:    " + (act.attachments || "") + "\n";
      content += "   التاريخ:      " + (act.date || "") + "\n";
      content += "   الملاحظات:   " + (act.notes || "") + "\n";
      content += "--------------------------------------------------\n";
    });
  } else {
    content += "لا توجد أنشطة مدخلة في هذه الاستمارة.\n";
  }
  
  content += "\nتم التوليد تلقائياً بواسطة نظام إدارة الاستمارات - المديرية العامة لتربية المثنى.\n";
  
  if (file) {
    // تحديث المحتوى الحالي للملف (الحفظ التراكمي)
    file.setContent(content);
  } else {
    // إنشاء ملف جديد
    folder.createFile(fileName, content, MimeType.PLAIN_TEXT);
  }
  return content; // إرجاع المحتوى لاستخدامه في الإيميل
}

/**
 * دالة لإرسال نسخة من الاستمارة عبر البريد الإلكتروني للمسؤول
 */
function sendEmailNotification(record, content) {
  try {
    var recipientEmail = ADMIN_EMAIL || Session.getEffectiveUser().getEmail();
    
    if (!recipientEmail) {
      console.warn("لم يتم العثور على بريد إلكتروني لإرسال الاستمارة إليه.");
      return;
    }
    
    var subject = "نسخة استمارة: " + record.employee + " - " + record.month + " " + record.year + " - " + record.workplace;
    
    MailApp.sendEmail({
      to: recipientEmail,
      subject: subject,
      body: content
    });
    
    console.log("تم إرسال نسخة من الاستمارة بنجاح إلى: " + recipientEmail);
  } catch (emailErr) {
    console.error("فشل إرسال البريد الإلكتروني: ", emailErr);
  }
}
