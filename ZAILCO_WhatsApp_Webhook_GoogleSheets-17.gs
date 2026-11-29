/**
 * ZAILCO WhatsApp Survey Webhook -> Google Sheets
 *
 * 1) أنشئ Google Sheet جديداً.
 * 2) Extensions > Apps Script.
 * 3) الصق هذا الملف.
 * 4) ضع VERIFY_TOKEN وSPREADSHEET_ID وSHEET_NAME في أعلى الملف.
 * 5) Deploy > New deployment > Web app.
 *    Execute as: Me
 *    Who has access: Anyone
 * 6) استخدم رابط Web App كـ Callback URL في Meta.
 *
 * ملاحظة:
 * هذا الـ Webhook يلتقط ردود WhatsApp Flow المكتملة من
 * interactive.nfm_reply.response_json، ويضيفها إلى Google Sheets.
 */

const VERIFY_TOKEN = "CHANGE_ME_ZAILCO_VERIFY_TOKEN";
const SPREADSHEET_ID = "CHANGE_ME_SPREADSHEET_ID";
const SHEET_NAME = "ZAILCO_Surveys";

function doGet(e) {
  const p = e && e.parameter ? e.parameter : {};
  if (p["hub.mode"] === "subscribe" &&
      p["hub.verify_token"] === VERIFY_TOKEN) {
    return ContentService.createTextOutput(p["hub.challenge"]);
  }
  return ContentService.createTextOutput("OK");
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || "{}");
    const rows = extractFlowRows_(body);

    if (rows.length) {
      const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
      let sh = ss.getSheetByName(SHEET_NAME);
      if (!sh) sh = ss.insertSheet(SHEET_NAME);

      const headers = [
        "received_at","wa_from","product","customer_name","activity","phone","survey_date",
        "sales_appearance","sales_dealing","sales_response","sales_knowledge","sales_negotiation",
        "product_price","product_shape","product_quality","product_demand","product_weight",
        "product_packaging","product_consistency","product_shelf","product_availability",
        "staff_dealing","staff_contact","staff_after_sales","staff_commitment","staff_delivery",
        "staff_documents","staff_complaints","notes","raw_response_json"
      ];

      if (sh.getLastRow() === 0) sh.appendRow(headers);

      rows.forEach(r => {
        sh.appendRow(headers.map(h => r[h] !== undefined ? r[h] : ""));
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify({ok:true, saved:rows.length}))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    console.error(err);
    return ContentService
      .createTextOutput(JSON.stringify({ok:false,error:String(err)}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function extractFlowRows_(body) {
  const out = [];
  const entries = body.entry || [];

  entries.forEach(entry => {
    const changes = entry.changes || [];
    changes.forEach(ch => {
      const value = ch.value || {};
      const messages = value.messages || [];
      messages.forEach(msg => {
        if (!msg.interactive || !msg.interactive.nfm_reply) return;

        const nfm = msg.interactive.nfm_reply;
        const raw = nfm.response_json || "{}";
        let data = {};
        try { data = JSON.parse(raw); } catch (_) {}

        // complete action payloads are returned as Flow response fields.
        // The exact nesting can vary by API version, so we preserve raw JSON too.
        const r = {};
        r.received_at = new Date().toISOString();
        r.wa_from = msg.from || "";
        Object.keys(data).forEach(k => r[k] = data[k]);
        r.raw_response_json = raw;

        // If the Flow was built with terminal completion payload only,
        // the fields may be present directly. If not, keep the raw JSON
        // for later mapping/debugging.
        out.push(r);
      });
    });
  });

  return out;
}
