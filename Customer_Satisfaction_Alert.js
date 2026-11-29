/**
 * نظام تقييم رضا العملاء - التنبيهات الفورية والمتابعة
 * يعمل تلقائياً عند إرسال استبيان جديد من Google Forms إلى Google Sheets
 */
function onFormSubmit(e) {
  // === إعدادات التنبيه (عدّل البيانات التالية) ===
  const ALERT_EMAIL = "your-email@example.com"; // ضع بريدك الإلكتروني هنا
  const MIN_ACCEPTABLE_SCORE = 3; // الحد الأدنى للتقييم المقبول (أقل من 3 يطلق تنبيهاً)
  const MIN_ACCEPTABLE_NPS = 6;   // الحد الأدنى المقبول لمؤشر NPS (0-6 يُعد منتقداً)
  
  // إعدادات واتساب الاختيارية (عبر CallMeBot API المجاني)
  const ENABLE_WHATSAPP = false; // غيّرها إلى true لتفعيل إشعارات واتساب
  const WHATSAPP_PHONE = "96777XXXXXXX"; // رقمك بصيغة دولية بدون + أو 00
  const CALLMEBOT_API_KEY = "YOUR_API_KEY"; // مفتاح الربط الخاص بك
  // ============================================

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const rowValues = e ? e.values : sheet.getRange(lastRow, 1, 1, lastCol).getValues()[0];

  let lowRatings = [];
  let summaryText = "";

  // فحص جميع الأعمدة للبحث عن تقييمات منخفضة وتجميع ملخص الرد
  for (let i = 0; i < headers.length; i++) {
    const question = headers[i];
    const answer = rowValues[i];
    
    if (question === "حالة المتابعة") continue;
    summaryText += `• ${question}: ${answer}\n`;

    const numericVal = Number(answer);
    if (!isNaN(numericVal) && answer !== "") {
      // التحقق من أسئلة NPS (تحتوي على NPS أو التوصية ومقياسها من 0 إلى 10)
      if (question.includes("NPS") || question.includes("توصي")) {
        if (numericVal >= 0 && numericVal <= MIN_ACCEPTABLE_NPS) {
          lowRatings.push(`${question} (درجة NPS منخفضة: ${numericVal}/10)`);
        }
      } 
      // التحقق من أسئلة الرضا الخماسية (1 إلى 5)
      else if (numericVal >= 1 && numericVal <= 5 && numericVal < MIN_ACCEPTABLE_SCORE) {
        lowRatings.push(`${question} (التقييم: ${numericVal}/5)`);
      }
    }
  }

  // إضافة/تحديث عمود حالة المتابعة تلقائياً
  let statusColIndex = headers.indexOf("حالة المتابعة") + 1;
  if (statusColIndex === 0) {
    statusColIndex = lastCol + 1;
    sheet.getRange(1, statusColIndex).setValue("حالة المتابعة");
  }

  if (lowRatings.length > 0) {
    sheet.getRange(lastRow, statusColIndex).setValue("⚠️ يحتاج متابعة عاجلة");
    
    const subject = `⚠️ تنبيه جودة: تقييم منخفض من عميل (${lowRatings.length} بنود)`;
    const body = `ورد تقييم جديد يحتاج إلى متابعة عاجلة:\n\n` +
                 `--- البنود ذات التقييم المنخفض ---\n` +
                 `${lowRatings.join("\n")}\n\n` +
                 `--- تفاصيل الاستبيان بالكامل ---\n` +
                 `${summaryText}`;

    // 1. إرسال تنبيه عبر البريد الإلكتروني
    if (ALERT_EMAIL !== "" && ALERT_EMAIL !== "your-email@example.com") {
      MailApp.sendEmail(ALERT_EMAIL, subject, body);
    }

    // 2. إرسال تنبيه عبر واتساب (إذا كان مفعلاً)
    if (ENABLE_WHATSAPP && WHATSAPP_PHONE !== "" && CALLMEBOT_API_KEY !== "") {
      const waMessage = encodeURIComponent(subject + "\n\n" + lowRatings.join("\n"));
      const url = `https://api.callmebot.com/whatsapp.php?phone=${WHATSAPP_PHONE}&text=${waMessage}&apikey=${CALLMEBOT_API_KEY}`;
      try {
        UrlFetchApp.fetch(url);
      } catch (err) {
        Logger.log("خطأ في إرسال رسالة واتساب: " + err);
      }
    }
  } else {
    sheet.getRange(lastRow, statusColIndex).setValue("✅ مقبول");
  }
}
