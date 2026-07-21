// ==========================
// CONFIG
// ==========================

// Admin Emails (who can see the dashboard)
const ADMIN_EMAILS = [
  'devesh@saadaa.in',    
  'fabricwarehouse@saadaa.in'
];

function isAdmin_(email) {
  if (!email) return false;
  return ADMIN_EMAILS.indexOf(email) !== -1;
}

const SPREADSHEET_ID = '1Ls_7METpJ0-GyIFFSFYtarVe8-jcakUHSXKl9hycRWI';

// Sheet Names
const SHEET_MR   = 'Material Requisition (Purchase) Form Data';
const SHEET_RFQ  = 'Request for Quotation (RFQ) Form Data';
const SHEET_PO   = 'PO Detail Form Data'; 
const SHEET_TRIM = 'Type of Trims';
const SHEET_FAB  = 'Fabric SKU Code';
const SHEET_EXP  = 'Expected Delivery Days';
const SHEET_SUP  = 'Supplier Codes DB';
const SHEET_VENDOR_MASTER = 'Vendor name and emails MASTER'; // tab name exactly


// Drive Folders
const FOLDER_COLOR_QTY = '1BCR6f_ssCH4jh0AqtK2R1YFehv5Rrli0';
const FOLDER_FAB_STD   = '1CEQA63QmRpl-PPXEQw0eCLk5qkbG7f99';
const FOLDER_PO_DOCS   = '1y19dathoCauwX08JTuI-NxJD9qIC2gyA';

// MR sheet: numeric serial counter column (col P, right after the 15 data columns).
// Every submitted requisition writes its number here (R-042 → 42), and the ID
// generator uses this as a second source of truth so the sequence can never reset.
const MR_COUNTER_COL = 16;
const MR_COUNTER_HEADER = 'Counter';

// Google Sign-In (OAuth client from GCP project "RM Dashboard WO").
// Client IDs are public by design — only used to verify token audience.
const GOOGLE_CLIENT_ID = '598563218741-4vui54o8g9kju2hl3segg28pe4kiidth.apps.googleusercontent.com';


// ==========================
// WEB APP ENTRY (OPTIMIZED FOR SPEED)
// ==========================
function doGet(e) {
  const view = e && e.parameter && e.parameter.view ? e.parameter.view : 'index';
  const fileName = (view === 'admin') ? 'admin' : 'index';

  // 1. Fetch data on the server side BEFORE rendering the page
  let initialData = {};
  if (view !== 'admin') { 
     initialData = initFast(); 
  }

  const template = HtmlService.createTemplateFromFile(fileName);
  
  // 2. Inject data directly into the HTML
  template.initialData = JSON.stringify(initialData);

  return template
    .evaluate()
    .setTitle(view === 'admin' ? 'Purchase & RFQ Dashboard' : 'Purchase & RFQ Desk')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}


// ==========================
// USER EMAIL (Fixed for Hybrid Auth)
// ==========================
function getCurrentUserEmail() {
  // In USER_DEPLOYING mode:
  // 1. Returns email for users in your Workspace (@saadaa.in)
  // 2. Returns "" (blank) for public Gmail users
  try {
    return Session.getActiveUser().getEmail();
  } catch (err) {
    return "";
  }
}

function lookupUserInVendorMaster_(email) {
  if (!email) return null;

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_VENDOR_MASTER);
  if (!sh) return null;

  const last = sh.getLastRow();
  if (last < 2) return null;

  // A = Vendor Name, B = Email
  const rows = sh.getRange(2, 1, last - 1, 2).getValues();
  const target = String(email).toLowerCase().trim();

  // Standard loop
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const name = row[0];
    const em = row[1];

    const e = String(em || "").toLowerCase().trim();
    if (e && e === target) {
      return {
        name: String(name || "").trim(),
        email: email
      };
    }
  }
  return null;
}

// ==========================
// GOOGLE SIGN-IN (verified identity for external vendors)
// ==========================
// Frontend sends the Google ID token from the sign-in popup. We verify it with
// Google's tokeninfo endpoint (validates signature + expiry server-side), check
// it was issued for THIS app (aud), then apply the normal access rules.
function loginWithGoogle(idToken) {
  if (!idToken) {
    return { success: false, message: "Missing Google credential. Please try signing in again." };
  }

  let info;
  try {
    const resp = UrlFetchApp.fetch(
      "https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(idToken),
      { muteHttpExceptions: true }
    );
    if (resp.getResponseCode() !== 200) {
      return { success: false, message: "Google sign-in could not be verified. Please try again." };
    }
    info = JSON.parse(resp.getContentText());
  } catch (e) {
    return { success: false, message: "Google verification failed: " + e };
  }

  if (info.aud !== GOOGLE_CLIENT_ID) {
    return { success: false, message: "Sign-in came from an unrecognised app." };
  }
  if (String(info.email_verified) !== "true" || !info.email) {
    return { success: false, message: "This Google account's email is not verified." };
  }

  // Email is now cryptographically verified — apply the normal access rules
  return loginVendorByEmail_(info.email);
}

// ==========================
// ACCESS RULES BY EMAIL (internal — only called with a VERIFIED email)
// ==========================
function loginVendorByEmail_(emailInput) {
  const cleanEmail = String(emailInput || "").toLowerCase().trim();
  
  // 1. Check if email exists in Master Sheet
  const masterUser = lookupUserInVendorMaster_(cleanEmail);
  const isAdmin = isAdmin_(cleanEmail);
  
  // ✅ FIX: Automatically allow any @saadaa.in email
  const isInternal = cleanEmail.endsWith("@saadaa.in");

  // 2. If not found, reject
  if (!masterUser && !isAdmin && !isInternal) {
    return { 
      success: false, 
      message: "Access Denied: This email is not registered in the Vendor Master list." 
    };
  }

  // 3. If found, load all the app data
  const masters = getMasterDropdowns();
  const requisitions = getRequisitionOptions();

  // Get RFQs with remaining orderable qty
  const availableRfqs = getAvailableRFQs();

  return {
    success: true,
    data: {
      email: cleanEmail,
      displayName: (masterUser && masterUser.name) ? masterUser.name : cleanEmail,
      isValidUser: true,
      masters: masters,
      requisitions: requisitions,
      rfqs: availableRfqs,
      isAdmin: isAdmin
    }
  };
}


// ==========================
// MASTER DROPDOWNS
// ==========================
function getMasterDropdowns() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  function readColA(sheetName) {
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return [];
    const last = sh.getLastRow();
    if (last < 2) return [];
    return sh.getRange(2, 1, last - 1, 1)
      .getValues()
      .map(r => String(r[0]).trim())
      .filter(v => v !== "");
  }

  let vendorList = [];
  try {
    vendorList = getVendors_();   
  } catch (e) {
    Logger.log("Vendor read error: " + e);
    vendorList = [];
  }

  let trims = [];
  try {
    trims = getTrimOptions_();
  } catch (e) {
    Logger.log("Trims read error: " + e);
    trims = [];
  }

  let fabricSku = [];
  try {
    fabricSku = getFabricOptions_();
  } catch (e) {
    Logger.log("Fabric SKU read error: " + e);
    fabricSku = [];
  }

  let expectedDays = {};
  try {
    expectedDays = getExpectedDays_();
  } catch (e) {
    Logger.log("Expected Days error: " + e);
    expectedDays = {};
  }

  return {
    trims,
    fabricSku,
    expectedDays,
    supplierCodes: readColA(SHEET_SUP),
    vendorList
  };
}

// ==========================
// MATERIAL REQUISITION SHEET SETUP
// ==========================
function ensureMRSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_MR);

  if (!sh) {
    sh = ss.insertSheet(SHEET_MR);
    sh.getRange(1, 1, 1, 15).setValues([[
      'Requisition ID', 'User Email', 'Timestamp', 'Requisition Date',
      'Requisition Type', 'Type of Trims', 'Fabric SKU Code',
      'No. of Colors', 'Color-wise Qty File', 'Fabric Std File',
      'Qty', 'Fulfilment (Days)', 'Expected Delivery', 'Benchmark Price', 'Remarks'
    ]]);
  }
  return sh;
}

// Scan the WHOLE ID column and return the highest numeric part.
// Reading only the last row caused ID resets (e.g. R-057 → R-001) whenever
// the last row was blank or non-matching.
function maxIdNumber_(sh, idRegex) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const vals = sh.getRange(2, 1, last - 1, 1).getValues();
  let max = 0;
  vals.forEach(r => {
    const m = String(r[0] || "").match(idRegex);
    if (m) {
      const n = Number(m[1]);
      if (n > max) max = n;
    }
  });
  return max;
}

// Ensure the Counter column (col P) exists with its header
function ensureMRCounterColumn_(sh) {
  if (sh.getMaxColumns() < MR_COUNTER_COL) {
    sh.insertColumnsAfter(sh.getMaxColumns(), MR_COUNTER_COL - sh.getMaxColumns());
  }
  sh.getRange(1, MR_COUNTER_COL).setValue(MR_COUNTER_HEADER);
}

// Highest value in the Counter column — second source of truth for the sequence
function maxCounterValue_(sh) {
  if (sh.getMaxColumns() < MR_COUNTER_COL) return 0;
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const vals = sh.getRange(2, MR_COUNTER_COL, last - 1, 1).getValues();
  let max = 0;
  vals.forEach(r => {
    const n = Number(r[0]);
    if (!isNaN(n) && n > max) max = n;
  });
  return max;
}

function nextRequisitionId_() {
  const sh = ensureMRSheet_();
  // Take the max of BOTH the ID column and the Counter column — even if one
  // gets corrupted/edited, the other keeps the sequence from ever resetting.
  const num = Math.max(maxIdNumber_(sh, /R-(\d+)/i), maxCounterValue_(sh)) + 1;
  return "R-" + String(num).padStart(3, "0");
}

// ==========================
// FILE UPLOAD HANDLER
// ==========================
function saveUpload_(fileObj, folderId) {
  if (!fileObj || !fileObj.data) return "";
  const folder = DriveApp.getFolderById(folderId);
  const base64 = fileObj.data.includes(",")
    ? fileObj.data.split(",")[1]
    : fileObj.data;
  const bytes = Utilities.base64Decode(base64);
  const blob = Utilities.newBlob(bytes, fileObj.mimeType, fileObj.name);
  const file = folder.createFile(blob);
  return file.getUrl();
}

// ==========================
// SUBMIT MATERIAL REQUISITION
// ==========================
function submitMaterialRequisition(mr) {
  const sh = ensureMRSheet_();
  const tz = SpreadsheetApp.openById(SPREADSHEET_ID).getSpreadsheetTimeZone();
  const now = new Date();

  const timestampStr = Utilities.formatDate(now, tz, "dd-MM-yyyy HH:mm:ss");
  const reqDateObj = mr.requisitionDateISO ? new Date(mr.requisitionDateISO) : now;
  const reqDateStr = Utilities.formatDate(reqDateObj, tz, "dd-MM-yyyy");

  let expectedDeliveryDateStr = "";
  const daysToAdd = Number(mr.expectedDays) || 0;

  if (daysToAdd > 0) {
    const expectedDateObj = new Date(reqDateObj.getTime() + (daysToAdd * 24 * 60 * 60 * 1000));
    expectedDeliveryDateStr = Utilities.formatDate(expectedDateObj, tz, "dd-MM-yyyy");
  }

  // Slow Drive uploads happen BEFORE taking the lock
  const colorUrl = saveUpload_(mr.colorFile, FOLDER_COLOR_QTY);
  const stdUrl = saveUpload_(mr.fabricStdFile, FOLDER_FAB_STD);

  // Lock around ID generation + append so concurrent submits can't mint the same ID
  ensureMRCounterColumn_(sh);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let id;
  try {
    id = nextRequisitionId_();
    sh.appendRow([
      id,
      mr.email || "",
      timestampStr,
      reqDateStr,
      mr.requisitionType || "",
      mr.trimsType || "",
      mr.fabricSku || "",
      mr.numColors || "",
      colorUrl,
      stdUrl,
      mr.qty || "",
      mr.fulfilDays || "",
      expectedDeliveryDateStr,
      mr.benchmarkPrice || "",
      mr.remarks || ""
    ]);
    // Write the numeric counter (col P) for this row — R-042 → 42
    const counterNum = Number((id.match(/R-(\d+)/i) || [])[1]) || 0;
    sh.getRange(sh.getLastRow(), MR_COUNTER_COL).setValue(counterNum);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  return { 
    success: true, 
    requisitionId: id,
    data: {
      id: id,
      requisitionType: mr.requisitionType,
      trimsType: mr.trimsType,
      fabricSku: mr.fabricSku,
      numColors: mr.numColors,
      colorFileUrl: colorUrl,
      stdFileUrl: stdUrl,
      qty: mr.qty,
      expectedDays: expectedDeliveryDateStr,
      benchmarkPrice: mr.benchmarkPrice,
      remarks: mr.remarks,
      productCode: (mr.fabricSku ? mr.fabricSku : mr.trimsType)
    }
  };
}

// ==========================
// REQUISITION LIST
// ==========================
function getRequisitionOptions() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_MR);
  const tz = ss.getSpreadsheetTimeZone();

  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < 2) return [];

  const data = sh.getRange(2, 1, last - 1, 15).getValues();

  return data.map(r => {
    const expectedDeliveryVal = normalizeToDMY_(r[12], tz);
    
    const fabricSku = String(r[6] || "").trim();
    const trimsType = String(r[5] || "").trim();
    const productCode = fabricSku ? fabricSku : trimsType;

    return {
      id: r[0],
      requisitionType: r[4],
      trimsType: trimsType,
      fabricSku: fabricSku,
      numColors: r[7],
      colorFileUrl: r[8],
      stdFileUrl: r[9],
      qty: r[10],
      expectedDays: expectedDeliveryVal,
      benchmarkPrice: r[13],
      remarks: r[14] || "",
      productCode: productCode, 
      summary: [
        r[4] && ("Type: " + r[4]),
        trimsType && ("Trims: " + trimsType),
        fabricSku && ("Fabric SKU: " + fabricSku),
        r[7] && ("Colors: " + r[7]),
        r[10] && ("Qty: " + r[10]),
        expectedDeliveryVal && ("Expected: " + expectedDeliveryVal),
        r[13] && ("Benchmark: " + r[13]),
        r[14] && ("Remarks: " + r[14])
      ].filter(Boolean).join(" | ")
    };
  });
}

// ==========================
// RFQ SHEET SETUP
// ==========================
function ensureRFQSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_RFQ);

  if (!sh) sh = ss.insertSheet(SHEET_RFQ);

  const HEADERS = [
    'RFQ ID',            // Col 1
    'User Email',        // Col 2
    'RFQ Timestamp',     // Col 3
    'Requisition ID',    // Col 4
    'RFQ Date',          // Col 5
    'Requisition Detail',
    'Supplier Type',
    'Supplier Name',
    'Contact Person',
    'Phone',
    'MOQ',
    'Cost Per Unit',
    'Payment Terms',
    'Delivery TAT',
    'Freight Charges',
    'Remarks'
  ];

  const currentCols = sh.getLastColumn();
  if (currentCols < HEADERS.length) sh.insertColumnsAfter(currentCols, HEADERS.length - currentCols);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  return sh;
}

// ==========================
// GENERATE NEXT RFQ ID
// ==========================
function nextRFQId_() {
  const sh = ensureRFQSheet_();
  const num = maxIdNumber_(sh, /RFQ-(\d+)/i) + 1;
  return "RFQ-" + String(num).padStart(3, "0");
}

// ==========================
// SUBMIT RFQ FORM
// ==========================
function submitRFQ(rfq) {
  const sh = ensureRFQSheet_();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();
  const now = new Date();

  const rfqTimestampText = Utilities.formatDate(now, tz, "dd-MM-yyyy HH:mm:ss");
  const rfqDateText = Utilities.formatDate(now, tz, "dd-MM-yyyy");

  // Lock around ID generation + append so concurrent submits can't mint the same ID
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let rfqId;
  try {
    rfqId = nextRFQId_();
    sh.appendRow([
      rfqId,
      rfq.email || "",
      rfqTimestampText,
      rfq.requisitionId || "",
      rfqDateText,
      rfq.requisitionDetail || "",
      rfq.supplierType || "",
      rfq.supplierName || "",
      rfq.contactPerson || "",
      rfq.phone || "",
      rfq.moq || "",
      rfq.costPerUnit || "",
      rfq.paymentTerms || "",
      rfq.deliveryTat || "",
      rfq.freightCharges || "",
      rfq.remarks || ""
    ]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  return { 
    success: true, 
    rfqId: rfqId,
    data: {
      rfqId: rfqId,
      requisitionId: rfq.requisitionId || "",
      rfqDateISO: rfqDateText,   
      rfqDate: rfqDateText,
      supplierName: rfq.supplierName || "",
      costPerUnit: rfq.costPerUnit || ""
    }
  };
}

function getVendors_() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName("Supplier Codes DB");
    const last = sh.getLastRow();
    if (last < 2) return [];
    
    // Read up to 7 columns to include Phone, MOQ, Payment Terms, and Delivery TAT
    const width = sh.getLastColumn();
    const safeWidth = Math.min(width, 7); 
    const rows = sh.getRange(2, 1, last - 1, safeWidth).getValues();
    
    return rows.map(r => ({
        vendor: r[0] || "",
        code: r[1] || "",
        type: r[2] || "",
        phone: r[3] || "",         // Col D: Phone Number
        moq: r[4] || "",           // Col E: MOQ
        paymentTerms: r[5] || "",  // Col F: Payment Terms
        tat: r[6] || ""            // Col G: Delivery TAT
    }));
}

function getTrimOptions_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName("Type of Trims");
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, 3).getValues();
  return rows.map(r => ({
    display: `${r[0]} | ${r[1]} | ${r[2]}`,  
    category: r[0],
    sku: r[1],
    name: r[2]
  }));
}

function getFabricOptions_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName("Fabric SKU Code");
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, 3).getValues();
  return rows.map(r => ({
    display: `${r[0]} | ${r[1]} | ${r[2]}`,  
    sku: r[0],      
    name: r[1],
    category: r[2]
  }));
}

// ==========================
// GET ALL RFQs
// ==========================
function getAllRFQs_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName(SHEET_RFQ);
  if (!sh) return [];

  const last = sh.getLastRow();
  if (last < 2) return [];

  // Read 16 columns
  const data = sh.getRange(2, 1, last - 1, 16).getValues();

  return data.map(r => {
    const rfqId = String(r[0] || "").trim(); // Col A
    const reqId = String(r[3] || "").trim(); // Col D
    const rfqDateText = normalizeToDMY_(r[4], tz); // Col E

    return {
      rfqId: rfqId,
      requisitionId: reqId,
      rfqDateISO: rfqDateText,   
      rfqDate: rfqDateText,
      supplierName: r[7] || "", // Col H (Index 7)
      costPerUnit: r[11] || "", // Col L
      paymentTerms: r[12] || "" // Col M (Index 12) <--- ✅ ADDED THIS LINE
    };
  }).filter(item => item.rfqId !== "" && item.requisitionId !== "");
}

function getAllRFQsPublic() {
  return getAllRFQs_();
}

function getExpectedDays_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_EXP);
  const last = sh.getLastRow();
  if (last < 2) return {};
  const rows = sh.getRange(2, 1, last - 1, 2).getValues();
  const map = {};
  rows.forEach(r => {
    const type = String(r[0]).trim();
    const days = Number(r[1]);
    if (type && days) map[type] = days;
  });
  return map; 
}

// ==========================
// QTY TRACKING HELPERS
// ==========================
function parseQty_(v) {
  const n = Number(String(v == null ? "" : v).replace(/,/g, "").trim());
  return isNaN(n) ? 0 : n;
}

// Map: Requisition ID → total MR qty (col K)
function getMRQtyByReq_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_MR);
  const map = {};
  if (!sh) return map;
  const last = sh.getLastRow();
  if (last < 2) return map;
  const data = sh.getRange(2, 1, last - 1, 11).getValues(); // A..K
  data.forEach(r => {
    const id = String(r[0] || "").trim();
    if (id) map[id] = parseQty_(r[10]);
  });
  return map;
}

// Map: Requisition ID → total qty already committed on POs (col M)
function getPOQtyByReq_(posOpt) {
  const list = posOpt || getAllPOs_();
  const map = {};
  list.forEach(p => {
    const id = String(p.requisitionId || "").trim();
    if (!id) return;
    map[id] = (map[id] || 0) + parseQty_(p.poQty);
  });
  return map;
}

// Set of Requisition IDs with no remaining qty to order.
// Fallback: if MR qty is unparseable, treat any PO as fully consuming (old single-PO rule).
function getFullyConsumedReqIds_(mrQtyMap, usedQtyMap) {
  const full = new Set();
  Object.keys(usedQtyMap).forEach(id => {
    const total = mrQtyMap[id] || 0;
    if (total > 0 ? usedQtyMap[id] >= total : usedQtyMap[id] > 0) full.add(id);
  });
  return full;
}

// ==========================
// ✅ Helper to get RFQs with remaining orderable qty
// ==========================
function getAvailableRFQs() {
  const mrQtyMap = getMRQtyByReq_();
  const usedQtyMap = getPOQtyByReq_();
  const fullReqIds = getFullyConsumedReqIds_(mrQtyMap, usedQtyMap);

  return getAllRFQs_()
    .filter(r => !fullReqIds.has(String(r.requisitionId).trim()))
    .map(r => {
      const id = String(r.requisitionId).trim();
      const total = mrQtyMap[id] || 0;
      const used = usedQtyMap[id] || 0;
      return Object.assign({}, r, {
        totalQty: total,
        usedQty: used,
        remainingQty: Math.max(0, total - used)
      });
    });
}

// ==========================
// INIT APP
// ==========================
function initFast() {
  const email = getCurrentUserEmail(); // Will be "user@saadaa.in" or ""

  // If email is found (Internal), check permissions
  // If email is blank (External), masterUser will be null
  const masterUser = lookupUserInVendorMaster_(email);
  const isAdmin = isAdmin_(email);
  
  // ✅ FIX: Allow ANY email ending in @saadaa.in to access
  const isInternal = email && email.toLowerCase().endsWith("@saadaa.in");

  // Auto-login valid if we found an email AND (they are in the list OR admin OR internal domain)
  const isValidUser = (!!email && (!!masterUser || isAdmin || isInternal));

  const masters = getMasterDropdowns();
  const requisitions = getRequisitionOptions();
  const availableRfqs = getAvailableRFQs();

  return {
    email: email, 
    displayName: (masterUser && masterUser.name) ? masterUser.name : (email || ""),
    isValidUser,
    masters,
    requisitions,
    rfqs: availableRfqs,
    isAdmin
  };
}


// ==========================
// ADMIN DASHBOARD DATA
// ==========================
function getDashboardData() {
  const email = getCurrentUserEmail();
  if (!isAdmin_(email)) throw new Error('Not authorised to view dashboard');

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();

  const out = {
    mrs: [],
    rfqs: [],
    pos: [],    
    stats: { totalMR: 0, totalRFQ: 0, totalPO: 0, linkedMR: 0, openMR: 0, byType: {} }
  };

  const mrSh = ss.getSheetByName(SHEET_MR);
  if (mrSh) {
    const last = mrSh.getLastRow();
    if (last > 1) {
      const data = mrSh.getRange(2, 1, last - 1, 15).getValues();
      out.mrs = data.map(r => ({
        id: r[0], email: r[1], timestamp: normalizeToDMY_(r[2], tz, true),        
        requisitionDate: normalizeToDMY_(r[3], tz), type: r[4], trimsType: r[5],
        fabricSku: r[6], numColors: r[7], qty: r[10], expectedDays: normalizeToDMY_(r[12], tz), 
        expectedDate: normalizeToDMY_(r[12], tz), benchmarkPrice: r[13], remarks: r[14]
      }));
    }
  }

  // 1. Fetch POs first to know which RFQs are selected
  out.pos = getAllPOs_();

  // Create sets for fast lookup of status
  const acceptedRfqIds = new Set(out.pos.map(p => String(p.rfqId).trim()));
  // Requisitions with no remaining orderable qty (multi-PO aware)
  const fullyConsumedReqIds = getFullyConsumedReqIds_(getMRQtyByReq_(), getPOQtyByReq_(out.pos));

  const rfqSh = ss.getSheetByName(SHEET_RFQ);
  if (rfqSh) {
    const last = rfqSh.getLastRow();
    if (last > 1) {
      const data = rfqSh.getRange(2, 1, last - 1, 16).getValues();
      out.rfqs = data.map(r => {
        const rfqId = String(r[0] || "").trim();
        const reqId = String(r[3] || "").trim();

        // ✅ Determine Status Logic (multi-PO aware)
        let status = "Pending";
        if (acceptedRfqIds.has(rfqId)) {
          status = "Selected"; // This RFQ has at least one PO
        } else if (fullyConsumedReqIds.has(reqId)) {
          status = "Rejected"; // Requisition qty fully consumed and this RFQ was never selected
        }

        return {
          id: rfqId, email: r[1], timestamp: normalizeToDMY_(r[2], tz, true),
          requisitionId: reqId, rfqDate: normalizeToDMY_(r[4], tz), requisitionDetail: r[5],
          supplierType: r[6], supplierName: r[7], contactPerson: r[8], phone: r[9],
          moq: r[10], costPerUnit: r[11], paymentTerms: r[12], deliveryTat: r[13],
          freightCharges: r[14], remarks: r[15],
          status: status // ✅ Sending status to frontend
        };
      });
    }
  }

  const stats = out.stats;
  stats.totalMR = out.mrs.length;
  stats.totalRFQ = out.rfqs.length;
  stats.totalPO = out.pos.length;

  const linkedMap = {};
  out.rfqs.forEach(r => {
    if (r.requisitionId) linkedMap[r.requisitionId] = (linkedMap[r.requisitionId] || 0) + 1;
  });

  stats.linkedMR = Object.keys(linkedMap).length;
  stats.openMR = out.mrs.filter(m => !linkedMap[m.id]).length;

  const byType = {};
  out.mrs.forEach(m => {
    const t = m.type || "Unknown";
    byType[t] = (byType[t] || 0) + 1;
  });
  stats.byType = byType;

  return out;
}

function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}

// ======================================================
// PO DETAIL FORM
// ======================================================

function ensurePOSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_PO);

  const HEADERS = [
    'User Email',                 // 1
    'PO Detail Timestamp',        // 2
    'RFQ ID',                     // 3 
    'RFQ Date',                   // 4
    'Requisition ID',             // 5
    'Requisition Detail',         // 6
    'Product Code',               // 7
    'PO/JO Number',               // 8   
    'EasyEcom PO Number',         // 9   
    'Vendor Name',                // 10
    'PO Issue Date',              // 11
    'PO Closer Date',             // 12
    'PO Qty',                     // 13
    'PO Approved Cost',           // 14
    'Payment Days',               // 15
    'PO/JO Type',                 // 16
    'Fabric invoice Serial no',   // 17
    'Fabric SKU Code',            // 18
    'Greige sample approval date',// 19
    'Lab dip approval date',      // 20
    'Production Sample approval date', // 21
    'Expected Dispatch date',     // 22
    'Signed PO Document',         // 23
    'PO / TNA Link',              // 24
    'Remarks'                     // 25
  ];

  if (!sh) {
    sh = ss.insertSheet(SHEET_PO);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    return sh;
  }

  const currentCols = sh.getLastColumn();
  if (currentCols < HEADERS.length) {
    sh.insertColumnsAfter(currentCols, HEADERS.length - currentCols);
  }
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  return sh;
}

// ==========================
// VALIDATION: PO QTY WITHIN REQUISITION REMAINING QTY
// ==========================
// Multiple POs per requisition are allowed, but their combined qty must not
// exceed the total qty on the Material Requisition.
function validatePOQtyAvailable_(reqId, poQty) {
  const id = String(reqId || "").trim();
  const newQty = parseQty_(poQty);
  if (newQty <= 0) throw new Error("PO Qty must be a positive number.");

  const total = getMRQtyByReq_()[id] || 0;
  const used = getPOQtyByReq_()[id] || 0;

  if (total <= 0) {
    // Unparseable MR qty — fall back to the old single-PO rule
    if (used > 0) {
      throw new Error(`A PO already exists for Requisition ID ${id} and its total qty could not be read. Fix the Qty on the requisition row to allow multiple POs.`);
    }
    return;
  }

  const remaining = total - used;
  if (newQty > remaining) {
    throw new Error(`PO Qty exceeds remaining quantity for ${id}. Requisition total: ${total}, already on POs: ${used}, remaining: ${remaining}.`);
  }
}

// --------------------------
// Submit PO Detail (qty-capped, with status re-sync)
// --------------------------
function submitPODetail(po) {
  const sh = ensurePOSheet_();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();
  const now = new Date();

  // 1. DATA INTEGRITY CHECK — combined PO qty must stay within the requisition qty
  validatePOQtyAvailable_(po.requisitionId, po.poQty);

  const poTimestampText = Utilities.formatDate(now, tz, "dd-MM-yyyy HH:mm:ss");
  const poDocUrl = saveUpload_(po.signedPoDocument, FOLDER_PO_DOCS);
  
  const rfq = getRFQByRequisitionId_(po.requisitionId);
  const rfqDateText = (rfq && rfq.rfqDate) ? normalizeToDMY_(rfq.rfqDate, tz) : "";

  sh.appendRow([
    po.email || "",
    poTimestampText,
    po.rfqId || "",               
    rfqDateText,                  
    po.requisitionId || "",       
    (rfq && rfq.requisitionDetail) ? rfq.requisitionDetail : "",
    po.productCode || "",
    po.poJoNumber || "",
    po.easyEcomPoNumber || "",
    po.vendorName || "",
    po.poIssueDate || "",
    po.poCloserDate || "",
    po.poQty || "",
    po.poApprovedCost || "",
    po.paymentDays || "",
    po.pojoType || "",
    po.fabricInvoiceSerialNo || "",
    po.fabricSku || "",
    po.greigeApprovalDate || "",
    po.labDipApprovalDate || "",
    po.productionSampleApprovalDate || "",
    po.expectedDispatchDate || "",
    poDocUrl || "",
    po.poTnaLink || "",
    po.remarks || ""
  ]);

  // ✅ RE-SYNC ALL RFQ COLORS (green = has PO, red = requisition fully consumed)
  try {
    syncRFQColors_();
  } catch (e) {
    Logger.log("Error updating RFQ colors: " + e);
  }

  return { success: true, poJoNumber: po.poJoNumber || "" };
}

// Updated to account for column shift (+1 column)
function getAllPOs_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName(SHEET_PO);
  if (!sh) return [];

  const last = sh.getLastRow();
  if (last < 2) return [];

  // Read 25 columns now
  const data = sh.getRange(2, 1, last - 1, 25).getValues();

  return data.map(r => ({
    email: r[0],
    timestamp: normalizeToDMY_(r[1], tz, true),
    rfqId: r[2],                  
    rfqDate: normalizeToDMY_(r[3], tz), 
    requisitionId: r[4],          
    poJoNumber: r[7],             
    vendorName: r[9],             
    poIssueDate: normalizeToDMY_(r[10], tz),
    poCloserDate: normalizeToDMY_(r[11], tz),
    poQty: r[12],
    poApprovedCost: r[13],
    pojoType: r[15],
    signedPoDocument: r[22],
    poTnaLink: r[23]
  }));
}

// ==========================
// GET RFQ BY REQ ID
// ==========================
function getRFQByRequisitionId_(reqId) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName(SHEET_RFQ);
  if (!sh) return null;
  const last = sh.getLastRow();
  if (last < 2) return null;
  // Read 16 columns
  const data = sh.getRange(2, 1, last - 1, 16).getValues();
  for (let r of data) {
    if (String(r[3] || "").trim() === String(reqId || "").trim()) { 
      return {
        rfqDate: normalizeToDMY_(r[4], tz),  
        requisitionDetail: r[5]              
      };
    }
  }
  return null;
}

function pad2_(n){ return String(n).padStart(2,'0'); }

function normalizeToDMY_(val, tz, includeTime = false) {
  if (!val) return "";
  if (val instanceof Date) {
    const fmt = includeTime ? "dd-MM-yyyy HH:mm:ss" : "dd-MM-yyyy";
    return Utilities.formatDate(val, tz, fmt);
  }
  const s = String(val).trim();
  if (!s) return "";
  if (/^\d{2}-\d{2}-\d{4}/.test(s)) return s; 
  if (/^\d+$/.test(s) && s.length < 5) return s + " days"; 
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    const fmt = includeTime ? "dd-MM-yyyy HH:mm:ss" : "dd-MM-yyyy";
    return Utilities.formatDate(d, tz, fmt);
  }
  return s;
}


// ======================================================
// AUTOMATION: SYNC COLORS ON PO DELETE / CHANGE
// ======================================================

/**
 * Scans PO sheet and re-applies colors to RFQ sheet (multi-PO aware).
 * Green  = this RFQ has at least one PO.
 * Red    = requisition qty fully consumed and this RFQ was never selected.
 * White  = requisition still has remaining qty (or PO was deleted).
 */
function syncRFQColors_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const poSheet = ss.getSheetByName(SHEET_PO);
  const rfqSheet = ss.getSheetByName(SHEET_RFQ);

  if (!poSheet || !rfqSheet) return;

  // 1. Current PO state: which RFQs are "winners", which requisitions are fully consumed
  const pos = getAllPOs_();
  const winningRfqIds = new Set(
    pos.map(p => String(p.rfqId || "").trim()).filter(Boolean)
  );
  const fullReqIds = getFullyConsumedReqIds_(getMRQtyByReq_(), getPOQtyByReq_(pos));

  // 2. Iterate RFQ Sheet and apply colors based on CURRENT PO data
  const rfqLast = rfqSheet.getLastRow();
  if (rfqLast < 2) return;

  const rfqCols = rfqSheet.getLastColumn();
  const rfqRange = rfqSheet.getRange(2, 1, rfqLast - 1, rfqCols);

  // RFQ Sheet: Col A (Index 0) is RFQ ID, Col D (Index 3) is Requisition ID
  const rfqData = rfqSheet.getRange(2, 1, rfqLast - 1, 4).getValues();

  const COLOR_WIN = '#bbf7d0';  // Light Green
  const COLOR_LOSS = '#fecaca'; // Light Red
  const COLOR_NONE = null;      // White/Reset

  // Build a matrix of colors for the whole range
  const backgroundColors = rfqData.map(r => {
    const rfqId = String(r[0] || "").trim();
    const reqId = String(r[3] || "").trim();

    let rowColor = COLOR_NONE;
    if (winningRfqIds.has(rfqId)) {
      rowColor = COLOR_WIN;   // This RFQ has a PO
    } else if (fullReqIds.has(reqId)) {
      rowColor = COLOR_LOSS;  // Requisition fully consumed, this RFQ never selected
    }
    // Otherwise white: requisition still open (or POs were deleted)

    // Fill the whole row with this color
    return new Array(rfqCols).fill(rowColor);
  });

  // 3. Apply all changes at once
  rfqRange.setBackgrounds(backgroundColors);
}

/**
 * ⚠️ IMPORTANT: RUN THIS FUNCTION ONCE MANUALLY
 * This sets up the automatic trigger to watch for deleted rows.
 */
function setupAutoSync() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  
  // Check if trigger exists to avoid duplicates
  const triggers = ScriptApp.getProjectTriggers();
  for (let t of triggers) {
    if (t.getHandlerFunction() === 'syncRFQColors_') {
      Logger.log("Trigger already exists.");
      return; 
    }
  }
  
  ScriptApp.newTrigger('syncRFQColors_')
    .forSpreadsheet(ss)
    .onChange() // This trigger fires on Row Deletions, Insertions, etc.
    .create();

  Logger.log("Trigger created successfully. RFQ colors will now auto-sync.");
}


// ======================================================
// ONE-OFF DATA REPAIR: SEQUENTIAL REQUISITION ID RENUMBER
// ======================================================
// Renumbers MR col A strictly sequentially top-to-bottom (R-001, R-002, …)
// and remaps every RFQ (col D) and PO (col E) reference to the new numbers.
// Before renumbering, the CURRENT ID/reference of every row is copied to a new
// "Old Requisition ID" column appended at the end of each of the three sheets,
// so the duplicate history stays traceable.
//
// Usage (from the Apps Script editor):
//   1. Run previewSequentialRenumber()        — logs the full plan, changes nothing.
//   2. Run renumberRequisitionIdsSequential() — applies backup column + renumber + remap.
//
// Requires MR col A values to be unique (true after the V1/V2 de-duplication pass).

const OLD_ID_HEADER = 'Old Requisition ID';
const MR_OLD_ID_COL = 17;  // MR: col P is the Counter → backup in col Q
const RFQ_OLD_ID_COL = 17; // RFQ data = 16 cols → backup in col Q
const PO_OLD_ID_COL = 26;  // PO data = 25 cols → backup in col Z

function buildSequentialRenumberPlan_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const mrSh = ss.getSheetByName(SHEET_MR);
  const plan = { mrRows: [], rfqUpdates: [], poUpdates: [], unmatchedRefs: [], duplicateOldIds: [] };
  if (!mrSh) return plan;

  const last = mrSh.getLastRow();
  if (last < 2) return plan;

  const ids = mrSh.getRange(2, 1, last - 1, 1).getValues();
  const map = {}; // old ID → new ID
  const seen = new Set();
  let n = 0;
  ids.forEach((r, i) => {
    const oldId = String(r[0] || "").trim();
    if (!oldId) return; // skip blank rows
    n++;
    const newId = "R-" + String(n).padStart(3, "0");
    plan.mrRows.push({ rowNum: i + 2, oldId, newId });
    if (seen.has(oldId)) plan.duplicateOldIds.push(oldId); // ambiguous mapping — abort in apply
    seen.add(oldId);
    map[oldId] = newId;
  });

  // RFQ sheet: col D (index 3) references the MR ID
  const rfqSh = ss.getSheetByName(SHEET_RFQ);
  if (rfqSh && rfqSh.getLastRow() > 1) {
    const rows = rfqSh.getRange(2, 1, rfqSh.getLastRow() - 1, 4).getValues();
    rows.forEach((r, i) => {
      const ref = String(r[3] || "").trim();
      if (!ref) return;
      if (map[ref]) {
        plan.rfqUpdates.push({ rowNum: i + 2, rfqId: String(r[0] || "").trim(), oldId: ref, newId: map[ref] });
      } else {
        plan.unmatchedRefs.push({ sheet: 'RFQ', rowNum: i + 2, ref: ref });
      }
    });
  }

  // PO sheet: col E (index 4) references the MR ID
  const poSh = ss.getSheetByName(SHEET_PO);
  if (poSh && poSh.getLastRow() > 1) {
    const rows = poSh.getRange(2, 1, poSh.getLastRow() - 1, 8).getValues();
    rows.forEach((r, i) => {
      const ref = String(r[4] || "").trim();
      if (!ref) return;
      if (map[ref]) {
        plan.poUpdates.push({ rowNum: i + 2, poJoNumber: String(r[7] || "").trim(), oldId: ref, newId: map[ref] });
      } else {
        plan.unmatchedRefs.push({ sheet: 'PO', rowNum: i + 2, ref: ref });
      }
    });
  }

  return plan;
}

function previewSequentialRenumber() {
  const plan = buildSequentialRenumberPlan_();
  plan.mrRows.forEach(x => Logger.log("MR row %s: %s → %s", x.rowNum, x.oldId, x.newId));
  plan.rfqUpdates.forEach(x => Logger.log("RFQ row %s (%s): %s → %s", x.rowNum, x.rfqId, x.oldId, x.newId));
  plan.poUpdates.forEach(x => Logger.log("PO row %s (%s): %s → %s", x.rowNum, x.poJoNumber, x.oldId, x.newId));
  plan.unmatchedRefs.forEach(x => Logger.log("⚠️ UNMATCHED %s row %s: reference '%s' not found in MR — will be left unchanged", x.sheet, x.rowNum, x.ref));
  if (plan.duplicateOldIds.length) {
    Logger.log("❌ DUPLICATE current IDs in MR col A: %s — renumber would be ambiguous. Fix these first.", JSON.stringify(plan.duplicateOldIds));
  }
  Logger.log("TOTAL: %s MR rows renumbered (last = R-%s), %s RFQ refs, %s PO refs, %s unmatched. Nothing changed.",
    plan.mrRows.length, String(plan.mrRows.length).padStart(3, "0"),
    plan.rfqUpdates.length, plan.poUpdates.length, plan.unmatchedRefs.length);
  return plan;
}

function ensureOldIdColumn_(sh, colIndex) {
  if (sh.getMaxColumns() < colIndex) {
    sh.insertColumnsAfter(sh.getMaxColumns(), colIndex - sh.getMaxColumns());
  }
  sh.getRange(1, colIndex).setValue(OLD_ID_HEADER);
}

function renumberRequisitionIdsSequential() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const plan = buildSequentialRenumberPlan_();

  if (!plan.mrRows.length) {
    Logger.log("No MR rows found. Nothing to do.");
    return "Nothing to do.";
  }
  if (plan.duplicateOldIds.length) {
    throw new Error("Duplicate current IDs in MR col A (" + plan.duplicateOldIds.join(", ") +
      ") — mapping would be ambiguous. Make col A unique first.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // 1. MR: backup current col A into Old Requisition ID column, then renumber
    //    col A and fill the Counter column (1, 2, 3, …)
    const mrSh = ss.getSheetByName(SHEET_MR);
    ensureMRCounterColumn_(mrSh);
    ensureOldIdColumn_(mrSh, MR_OLD_ID_COL);
    plan.mrRows.forEach(x => {
      mrSh.getRange(x.rowNum, MR_OLD_ID_COL).setValue(x.oldId);
      mrSh.getRange(x.rowNum, 1).setValue(x.newId);
      mrSh.getRange(x.rowNum, MR_COUNTER_COL).setValue(Number((x.newId.match(/R-(\d+)/i) || [])[1]) || 0);
    });

    // 2. RFQ: backup current col D reference, then remap to new ID
    const rfqSh = ss.getSheetByName(SHEET_RFQ);
    if (rfqSh) {
      ensureOldIdColumn_(rfqSh, RFQ_OLD_ID_COL);
      plan.rfqUpdates.forEach(x => {
        rfqSh.getRange(x.rowNum, RFQ_OLD_ID_COL).setValue(x.oldId);
        rfqSh.getRange(x.rowNum, 4).setValue(x.newId);
      });
    }

    // 3. PO: backup current col E reference, then remap to new ID
    const poSh = ss.getSheetByName(SHEET_PO);
    if (poSh) {
      ensureOldIdColumn_(poSh, PO_OLD_ID_COL);
      plan.poUpdates.forEach(x => {
        poSh.getRange(x.rowNum, PO_OLD_ID_COL).setValue(x.oldId);
        poSh.getRange(x.rowNum, 5).setValue(x.newId);
      });
    }

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  // Re-sync colors now that requisition IDs changed
  try { syncRFQColors_(); } catch (e) { Logger.log("Color re-sync error: " + e); }

  const msg = "Renumbered " + plan.mrRows.length + " MR rows (R-001 … R-" +
    String(plan.mrRows.length).padStart(3, "0") + ") with Counter column filled, remapped " + plan.rfqUpdates.length +
    " RFQ refs and " + plan.poUpdates.length + " PO refs. Old IDs kept in '" + OLD_ID_HEADER +
    "' column on all three sheets." +
    (plan.unmatchedRefs.length ? " ⚠️ " + plan.unmatchedRefs.length + " unmatched references left unchanged (see preview log)." : "");
  Logger.log(msg);
  return msg;
}