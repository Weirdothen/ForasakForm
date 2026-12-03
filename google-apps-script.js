/**
 * =========================================================================
 * سكريبت جوجل لتخزين بيانات مسجلي "فُرَصَك" (Forasak) في Google Sheets تلقائيًا
 * رابط الشيت المستهدف:
 * https://docs.google.com/spreadsheets/d/1BAT6H18VDpjjoF1AbcVNPhha9JzlLwON8QkiEe-U_BU/edit?usp=sharing
 *
 * ترتيب الأعمدة في الشيت (مطابق لجدول Mailing List):
 * - A: Name
 * - B: Email
 * - C: Source
 * - D: Registered At  (YYYY-MM-DD HH:mm)
 * - E: Subscribed     ("Yes")
 * - F: Token          (16-char unique URL-safe token)
 * - G: Status         ("")
 * - H: Sent At        ("")
 * =========================================================================
 *
 * ⚠️ تنبيه مهم جداً قبل اللصق:
 * هذا الشيت يحتوي بالفعل على إضافة/سكريبت خاص بـ "Mailer".
 * لا تحذف الكود الموجود حالياً!
 * بدلاً من ذلك:
 * 1. افتح Extensions -> Apps Script داخل الشيت.
 * 2. اضغط على علامة (+) بجانب Files واختر Script، وسمّه مثلاً: FormWebhook
 * 3. الصق هذا الكود بالكامل داخل الملف الجديد FormWebhook.gs ثم احفظ (Ctrl + S).
 *    (أو تأكد فقط من عدم وجود دالة أخرى بنفس الاسم doPost / doGet).
 * 4. اضغط Deploy -> New deployment -> اختر Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. انسخ رابط Web app URL (ينتهي بـ /exec) وضعه في FORM_ENDPOINT داخل index.html.
 *
 * 🔒 الخصوصية: لا تحتاج لمشاركة الشيت نفسه مع "Anyone with the link" — اتركه خاصاً (Restricted).
 * =========================================================================
 */

var TARGET_SPREADSHEET_ID = "1BAT6H18VDpjjoF1AbcVNPhha9JzlLwON8QkiEe-U_BU";

function generateToken_(email) {
  var seed = Utilities.getUuid() + "|" + (email || "") + "|" + Date.now() + "|" + Math.random();
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, seed, Utilities.Charset.UTF_8);
  var token = Utilities.base64EncodeWebSafe(digest).replace(/=/g, "").slice(0, 16);
  // منع أن يبدأ التوكن بعلامة (-) حتى لا يفسره جوجل شيت كمعادلة
  if (token.charAt(0) === "-") {
    var safeChars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
    token = safeChars.charAt(Math.floor(Math.random() * safeChars.length)) + token.slice(1);
  }
  return token;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    var ss;
    try {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    } catch (err) {}

    if (!ss) {
      ss = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
    }

    var sheet = ss.getSheets()[0];

    var name = "";
    var email = "";
    var source = "Website";

    if (e && e.postData && e.postData.contents) {
      try {
        var parsed = JSON.parse(e.postData.contents);
        name = (parsed.name || "").toString().trim();
        email = (parsed.email || "").toString().trim();
        if (parsed.source) {
          source = parsed.source.toString().trim();
        }
      } catch (err) {
        name = (e.parameter && e.parameter.name) ? e.parameter.name.toString().trim() : "";
        email = (e.parameter && e.parameter.email) ? e.parameter.email.toString().trim() : "";
        if (e.parameter && e.parameter.source) {
          source = e.parameter.source.toString().trim();
        }
      }
    } else if (e && e.parameter) {
      name = (e.parameter.name || "").toString().trim();
      email = (e.parameter.email || "").toString().trim();
      if (e.parameter.source) {
        source = e.parameter.source.toString().trim();
      }
    }

    var now = new Date();
    var registeredAt = Utilities.formatDate(now, "Africa/Cairo", "yyyy-MM-dd HH:mm");
    var subscribed = "Yes";
    var token = generateToken_(email);
    var status = "";
    var sentAt = "";

    console.log("Forasak signup:", JSON.stringify({
      name: name,
      email: email,
      source: source,
      registeredAt: registeredAt,
      subscribed: subscribed,
      token: token
    }));

    // إنشاء العناوين تلقائياً فقط إذا كان الشيت فارغاً تماماً
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Name", "Email", "Source", "Registered At", "Subscribed", "Token", "Status", "Sent At"]);
      var headerRange = sheet.getRange(1, 1, 1, 8);
      headerRange.setFontWeight("bold");
      headerRange.setBackground("#1B263B");
      headerRange.setFontColor("#FFFFFF");
      headerRange.setHorizontalAlignment("center");
    }

    // إضافة الصف بالترتيب المطابق لأعمدة الشيت (A -> H)
    sheet.appendRow([name, email, source, registeredAt, subscribed, token, status, sentAt]);

    // تثبيت تنسيق التوكن والوقت كنص واضح في الصف المضاف
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 4).setNumberFormat("@"); // Registered At
    sheet.getRange(lastRow, 6).setNumberFormat("@"); // Token

    return ContentService
      .createTextOutput(JSON.stringify({
        status: "success",
        name: name,
        email: email,
        source: source,
        registeredAt: registeredAt,
        subscribed: subscribed,
        token: token
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    console.error("Forasak webhook error:", error);
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({
      status: "ok",
      service: "Forasak Google Sheet Webhook",
      message: "الخدمة تعمل بنجاح وجاهزة لاستقبال البيانات من موقع فُرَصَك."
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function testAddRow() {
  doPost({
    postData: {
      contents: JSON.stringify({
        name: "تجربة فُرَصَك",
        email: "test@forasak.com",
        source: "Website"
      })
    }
  });
}
