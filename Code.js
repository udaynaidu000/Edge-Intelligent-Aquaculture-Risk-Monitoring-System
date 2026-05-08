/***************************
  Catfish Pro Backend – 3 Sensors Only
  Sensors: Temperature, pH, TDS
***************************/

/* =========================================================
   DATABASE ACCESS
   =========================================================
   IMPORTANT:
   This script MUST be bound to the Google Sheet.
   (Open the Sheet → Extensions → Apps Script)
========================================================= */

function getDB() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/* ===== SHEET NAMES ===== */
const SHEET_RAW      = "RawData";
const SHEET_LATEST   = "Latest";
const SHEET_SETTINGS = "Settings";
const SHEET_ADMINS   = "Admins";
const SHEET_PONDS    = "Ponds";

/* ---------- Twilio ---------- */
const accountSid = PropertiesService.getScriptProperties().getProperty("TWILIO_SID");
const TWILIO_TOKEN = PropertiesService.getScriptProperties().getProperty("TWILIO_TOKEN");
const TWILIO_FROM = PropertiesService.getScriptProperties().getProperty("TWILIO_FROM");
/* =========================================================
   UTILITIES
========================================================= */
function safeNum(v) {
  if (v === null || v === undefined || v === "") return "";
  const n = Number(v);
  return isNaN(n) ? "" : n;
}

function getOrCreateSheet(name, headers) {
  const ss = getDB();
  let sh = ss.getSheetByName(name);

  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sh;
}

/* =========================================================
   BOOTSTRAP (RUN ONCE)
========================================================= */
function bootstrap() {

  getOrCreateSheet("RawData", [
    "timestamp",
    "pond_id",
    "temp_c",
    "pH",
    "tds_ppm",
    "do_mgL",
    "aerator",
    "other"
  ]);

  getOrCreateSheet("Latest", [
    "pond_id",
    "timestamp",
    "temp_c",
    "pH",
    "tds_ppm",
    "do_mgL",
    "aerator_status"
  ]);

  getOrCreateSheet("Settings", [
    "param",
    "min",
    "max",
    "notify_email",
    "cooldown_minutes",
    "notify_whatsapp"
  ]);

  getOrCreateSheet("Admins", ["email"]);
  getOrCreateSheet("Ponds", ["pond_id", "label", "location", "notes"]);

  return { status: "ok" };
}

/* =========================================================
   ESP32 → GOOGLE SHEET (POST API)
========================================================= */
function doPost(e) {
  try {
    if (!e || !e.parameter) {
      throw new Error("No POST data received");
    }

    const p = e.parameter;

    const pond = p.pond_id || "pond01";
    const temp = Number(p.temp_c);
    const ph   = Number(p.pH);
    const tds  = Number(p.tds_ppm);
    const do_mgL = Number(p.do_mgL);   // ✅ ADD
    const ts   = new Date();

    const ss = getDB();

    /* ===== RAW DATA ===== */
    ss.getSheetByName(SHEET_RAW).appendRow([
      ts,
      pond,
      temp,
      ph,
      tds,
      do_mgL,
      "",
      ""
    ]);
    checkAlerts(ss, {
  pond_id: pond,
  temp_c: temp,
  pH: ph,
  tds_ppm: tds,
  do_mgL: do_mgL
}, ts);


    /* ===== LATEST DATA ===== */
    const latest = ss.getSheetByName(SHEET_LATEST);
    const data = latest.getDataRange().getValues();

    let row = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === pond) {
        row = i + 1;
        break;
      }
    }

    const latestRow = [
      pond,
      ts,
      temp,
      ph,
      tds,
      do_mgL,
      "OFF"
    ];

    if (row === -1) {
      latest.appendRow(latestRow);
    } else {
      latest.getRange(row, 1, 1, latestRow.length).setValues([latestRow]);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({
        status: "error",
        message: err.toString()
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
}

/* =========================================================
   FRONTEND APIs (Dashboard)
========================================================= */
function getLatestData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName("RawData");
    
    if (!sh) return [];

    const lastRow = sh.getLastRow();
    if (lastRow < 2) return [];

    const startRow = Math.max(2, lastRow - 19); 
    const numRows = lastRow - startRow + 1;
    const values = sh.getRange(startRow, 1, numRows, 6).getValues();

    return values.map(row => {
      // FIX: Check if the first column is a Date and convert to string
      let ts = row[0];
      if (ts instanceof Date) {
        ts = ts.toLocaleString(); // Convert Date object to readable string
      }

      return {
        timestamp: ts, // Now safe to send to HTML
        pond_id:   row[1],
        temp_c:    row[2],
        pH:        row[3],
        tds_ppm:   row[4],
        do_mgL:    row[5]
      };
    });
    
  } catch (e) {
    return null; 
  }
}
function getRawDataLast24Hrs() {
  const sh = getDB().getSheetByName("RawData");
  if (!sh) return [];

  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];

  const now = new Date();
  const last24 = new Date(now.getTime() - 24 * 60 * 60 * 1000);

  // headers:
  // 0 timestamp | 1 pond_id | 2 temp_c | 3 pH | 4 tds_ppm
  return values
    .slice(1)
    .filter(r => new Date(r[0]) >= last24)
    .map(r => ({
      time: r[0],
      temp_c: r[2],
      pH: r[3],
      tds_ppm: r[4],
      do_mgL: r[5]
    }));
}

function getPondList() {
  const sh = getDB().getSheetByName(SHEET_PONDS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1)
           .getValues()
           .flat();
}

function toggleAerator(pond, state) {
  const sh = getDB().getSheetByName(SHEET_LATEST);
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === pond) {
      sh.getRange(i + 1, 6).setValue(state);
      sh.getRange(i + 1, 2).setValue(new Date());
      return { status: "ok" };
    }
  }
  return { status: "not_found" };
}

/* ---------- ALERT CHECK ---------- */
function checkAlerts(ss, data, ts) {
  const settings = ss.getSheetByName(SHEET_SETTINGS).getDataRange().getValues();


  settings.slice(1).forEach(row => {
    const [param, min, max, email, cooldown, whatsapp] = row;
    const value = data[param];

    if (value === undefined) return;

    if (value < min || value > max) {
      sendEmailAlert(email, param, value, min, max, data.pond_id, ts);
      sendWhatsAppAlert(whatsapp, param, value, min, max, data.pond_id, ts);
    }
  });
}

/* ---------- EMAIL ---------- */
function sendEmailAlert(to, param, val, min, max, pond, ts) {
  if (!to) return; // ✅ prevent crash

  const msg =
`⚠️ Catfish Alert
Pond: ${pond}
Parameter: ${param}
Value: ${val}
Range: ${min} - ${max}
Time: ${ts}`;

  MailApp.sendEmail(to, "Catfish IoT Alert", msg);
}


/* ---------- WHATSAPP (TWILIO) ---------- */
function sendWhatsAppAlert(to, param, val, min, max, pond, ts) {
  if (!to) return;

  const numbers = to.split(",").map(n => n.trim());

  const msg =
`⚠️ Catfish Alert
Pond: ${pond}
${param}: ${val}
Allowed: ${min} - ${max}
Time: ${ts}`;

  numbers.forEach(num => {
    const payload = {
      To: num,
      From: TWILIO_FROM,
      Body: msg
    };

    const options = {
      method: "post",
      payload: payload,
      headers: {
        Authorization: "Basic " +
          Utilities.base64Encode(TWILIO_SID + ":" + TWILIO_TOKEN)
      }
    };

    UrlFetchApp.fetch(
      `https://api.twilio.com/2010-04-01/Accounts/${TWILIO_SID}/Messages.json`,
      options
    );
  });
}


/* =========================================================
   DASHBOARD UI
========================================================= */
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile("index")
    .setTitle("IZZ AQUATICS | IoT Dashboard")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* =========================================================
   FORCE AUTHORIZATION (RUN ONCE)
========================================================= */
function forceAuth() {
  SpreadsheetApp.getActiveSpreadsheet();
}
function saveAlertSettings(d) {
  const sh = getDB().getSheetByName("Settings");

  sh.appendRow([
    d.param,
    d.min,
    d.max,
    d.email,
    10,
    d.whatsapp
  ]);

  return { status: "ok" };
}


