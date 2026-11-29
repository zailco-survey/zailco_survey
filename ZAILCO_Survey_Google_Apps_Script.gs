/**
 * ZAILCO Customer Satisfaction Survey
 * Google Apps Script Web App
 *
 * 1) أنشئ Google Sheet جديداً.
 * 2) افتح Extensions > Apps Script.
 * 3) الصق هذا الكود.
 * 4) عدّل SPREADSHEET_ID إلى معرّف ملف Google Sheets.
 * 5) Deploy > New deployment > Web app.
 * 6) Execute as: Me
 * 7) Who has access: Anyone
 * 8) انسخ Web app URL وضعه في ZAILCO_API_URL داخل ملف HTML.
 */

const SPREADSHEET_ID = "ضع_معرف_ملف_Google_Sheets_هنا";
const SHEET_NAME = "Survey Responses";

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sh = ss.getSheetByName(SHEET_NAME);

    const headers = [
      "Timestamp","Product","Form Code","Customer","Activity","Phone",
      "Date","Notes",
      "Sales Appearance","Sales Handling","Sales Response","Product Knowledge","Negotiation",
      "Price","Product Appearance","Quality","Demand","Weight","Packaging","Consistency","Shelf/Cooling/Freezing","Availability",
      "Staff Handling","Communication","After Sales","Commitment","Delivery Speed","Invoices/Documents","Complaints"
    ];

    if (!sh) {
      sh = ss.insertSheet(SHEET_NAME);
      sh.appendRow(headers);
    }

    const r = data.ratings || {};
    const row = [
      new Date(),
      data.product || "",
      data.code || "",
      data.customer || "",
      data.activity || "",
      data.phone || "",
      data.date || "",
      data.notes || "",
      r[0] ?? "", r[1] ?? "", r[2] ?? "", r[3] ?? "", r[4] ?? "",
      r[5] ?? "", r[6] ?? "", r[7] ?? "", r[8] ?? "", r[9] ?? "", r[10] ?? "",
      r[11] ?? "", r[12] ?? "", r[13] ?? "", r[14] ?? "",
      r[15] ?? "", r[16] ?? "", r[17] ?? "", r[18] ?? "", r[19] ?? "", r[20] ?? "", r[21] ?? ""
    ];

    sh.appendRow(row);
    return ContentService
      .createTextOutput(JSON.stringify({ok:true}))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ok:false, error:String(err)}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return ContentService
    .createTextOutput("ZAILCO Survey API is running.")
    .setMimeType(ContentService.MimeType.TEXT);
}
