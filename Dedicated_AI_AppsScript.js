// ============================================================================
// Unified Code.gs for "Bill Sub WebApp" (1YvMBpPb3s1BVri5WvSSnbbjb0i3zIRk026eJVfciBKY)
// ZERO Drive File Uploads — Does NOT use any Google Drive file storage quota!
// Handles:
//   1. UserData (Encrypted Passwords, Lifecycle Status, Module RBAC | MODS:...)
//   2. Announcements
//   3. Text-Only Cell Edits in "Bill Sub WebApp Requests" (Billing & Enrollment Details)
//   4. Dedicated Free AI Statement Extractions ("AI_SOA_Extractions") Keyed by Request ID (Col A)
//   5. Running Historical Account Status ("Account_Status_History") — Append-only on UserData workbook
//   6. Direct Read-Only Bills Processing V2027 Feed (?action=getIrV2027) from "Utility Bill V2027"
// ============================================================================
var USER_DATA_SPREADSHEET_ID = '1YvMBpPb3s1BVri5WvSSnbbjb0i3zIRk026eJVfciBKY';
var UTILITY_SPREADSHEET_ID = '1WI4CA4hy1s3oyCZLvgDVA1SeJSj9gN2BfLLeRpUmZDA';
var AI_EXTRACTION_SPREADSHEET_ID = '1YvMBpPb3s1BVri5WvSSnbbjb0i3zIRk026eJVfciBKY';
var AI_EXTRACTION_SHEET_NAME = 'AI_SOA_Extractions';
var BILLS_PROCESSING_V2027_SPREADSHEET_ID = '1gcA-Mia4mQowKvCqFAQD0bJUuxDzpirgkowPqz04swc';

function getUserSpreadsheet(customId) {
  try {
    return SpreadsheetApp.openById(customId || USER_DATA_SPREADSHEET_ID);
  } catch (e) {
    return SpreadsheetApp.getActiveSpreadsheet();
  }
}

function getUtilitySpreadsheet() {
  return SpreadsheetApp.openById(UTILITY_SPREADSHEET_ID);
}

function getAiSpreadsheet(customId) {
  try {
    return SpreadsheetApp.openById(customId || AI_EXTRACTION_SPREADSHEET_ID);
  } catch (e) {
    return getUserSpreadsheet(customId);
  }
}

function ensureAiExtractionHeaders(sheet) {
  var headers = [
    'Request ID',              // Col A (1) - Foreign Key referencing Request Bill Payments
    'Account Number',          // Col B (2)
    'Site',                    // Col C (3)
    'Biller',                  // Col D (4)
    'Cycle From',              // Col E (5)
    'Cycle To',                // Col F (6)
    'AI Due Date',             // Col G (7)
    'Grace Period',            // Col H (8) - Explicit "Grace Period" ONLY (never Due-to-Discon)
    'Consumption',             // Col I (9)
    'Arrears',                 // Col J (10)
    'Current Amount',          // Col K (11)
    'Total Amount',            // Col L (12)
    'Amount Before Due',       // Col M (13)
    'Detected Format',         // Col N (14)
    'Legibility',              // Col O (15)
    'Pages Scanned',           // Col P (16)
    'Scanned At',              // Col Q (17)
    'Extracted Account / SIN', // Col R (18)
    'All Extracted Refs',      // Col S (19)
    'Account Match Status',    // Col T (20)
    'Wrong Attachment Tag',    // Col U (21)
    'Match Explanation'        // Col V (22)
  ];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#d1fae5');
    sheet.setFrozenRows(1);
    return;
  }
  var firstCell = String(sheet.getRange(1, 1).getValue() || '').trim();
  if (firstCell !== 'Request ID') {
    sheet.insertRowBefore(1);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#d1fae5');
    sheet.setFrozenRows(1);
  } else {
    var col18Header = String(sheet.getRange(1, 18).getValue() || '').trim();
    if (!col18Header) {
      sheet.getRange(1, 18, 1, 5).setValues([headers.slice(17)]).setFontWeight('bold').setBackground('#d1fae5');
    }
  }
}

// 1-click manual authorization function — select this in the Apps Script toolbar and click (▶ Run) once to authorize Drive & Sheets
function ensureAccountStatusHistorySheet(userSs) {
  var tabName = 'Account_Status_History';
  var sheet = userSs.getSheetByName(tabName) || userSs.insertSheet(tabName);
  var headers = [
    'Timestamp',       // Col A (1)
    'Account Number',  // Col B (2)
    'Status',          // Col C (3) ACTIVE or INACTIVE
    'Effective Date',  // Col D (4) YYYY-MM-DD
    'Changed By',      // Col E (5)
    'Reason / Notes',  // Col F (6)
    'Site',            // Col G (7)
    'Biller'           // Col H (8)
  ];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#dbeafe');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function authorizeDriveAndSheets() {
  var userSs = getUserSpreadsheet();
  var ashSheet = ensureAccountStatusHistorySheet(userSs);
  var aiSs = getAiSpreadsheet();
  var aiSheet = aiSs.getSheetByName(AI_EXTRACTION_SHEET_NAME) || aiSs.insertSheet(AI_EXTRACTION_SHEET_NAME);
  ensureAiExtractionHeaders(aiSheet);
  var utilSs = getUtilitySpreadsheet();
  var otpSheet = utilSs.getSheetByName('One Time Bill Payments') || utilSs.insertSheet('One Time Bill Payments');
  var folder = DriveApp.getFolderById('1u7lR6OCbzoYfmLXe4TGeQ2LyGJiLHDa5');
  Logger.log('Authorized Sheets & Drive Folder: ' + folder.getName() + ' | Status History Tab: ' + ashSheet.getName() + ' | One-Time Tab: ' + otpSheet.getName());
  return aiSheet.getName();
}

function setupAiExtractionSheetNow() {
  return authorizeDriveAndSheets();
}

/**
 * Strictly READ-ONLY direct feed from private "Utility Bill V2027" (1gcA-Mia4mQowKvCqFAQD0bJUuxDzpirgkowPqz04swc).
 * Joins RFP_Request + SOA + Online_Payment + CV_OR in memory (Request ID primary, Account+Year+Month fallback)
 * and caches the compact JSON payload in CacheService for 60 seconds (zero IMPORTRANGE, zero writes).
 */
function readV2027DirectFeed(forceRefresh) {
  var CACHE_PREFIX = 'v2027_direct_feed_v2_';
  var CACHE_TTL_SEC = 60;
  var CHUNK_SIZE = 85000;
  var cache = CacheService.getScriptCache();

  if (!forceRefresh) {
    try {
      var metaRaw = cache.get(CACHE_PREFIX + 'meta');
      if (metaRaw) {
        var meta = JSON.parse(metaRaw);
        if (meta && meta.chunks > 0) {
          var keys = [];
          for (var ci = 0; ci < meta.chunks; ci++) keys.push(CACHE_PREFIX + 'c' + ci);
          var parts = cache.getAll(keys);
          var assembled = '';
          var complete = true;
          for (var cj = 0; cj < keys.length; cj++) {
            if (!parts[keys[cj]]) { complete = false; break; }
            assembled += parts[keys[cj]];
          }
          if (complete && assembled) {
            return assembled;
          }
        }
      }
    } catch (cacheReadErr) {}
  }

  var BILL_MONTHS = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ];
  function parseMonthIndex(raw) {
    var s = String(raw || '').trim().toLowerCase();
    if (!s) return -1;
    for (var i = 0; i < BILL_MONTHS.length; i++) {
      if (BILL_MONTHS[i].toLowerCase() === s || BILL_MONTHS[i].slice(0, 3).toLowerCase() === s) return i;
    }
    return -1;
  }
  function normAcc(acc) {
    return String(acc || '').split('_')[0].trim().toLowerCase().replace(/^0+(?=\d)/, '');
  }
  function acctYmKey(acc, yr, mIdx) {
    var a = normAcc(acc);
    if (!a || isNaN(yr) || mIdx < 0 || mIdx > 11) return '';
    return yr + '|' + mIdx + '|' + a;
  }
  function headerMap(headerRow) {
    var map = {};
    for (var i = 0; i < headerRow.length; i++) {
      var norm = String(headerRow[i] || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
      if (norm && map[norm] === undefined) map[norm] = i;
    }
    return map;
  }
  function colIdx(hMap, names, fallback) {
    for (var i = 0; i < names.length; i++) {
      if (hMap[names[i]] !== undefined) return hMap[names[i]];
    }
    return fallback;
  }
  function valAt(row, idx) {
    return (idx >= 0 && idx < row.length) ? String(row[idx] || '').trim() : '';
  }

  var ss = SpreadsheetApp.openById(BILLS_PROCESSING_V2027_SPREADSHEET_ID);

  // 1. CV_OR (A:Developer, B:RFP No, C:CV No, D:CV Date, E:Receipt Type, F:Receipt Date)
  var cvByRfp = {};
  var cvSheet = ss.getSheetByName('CV_OR');
  if (cvSheet && cvSheet.getLastRow() >= 2) {
    var cvVals = cvSheet.getDataRange().getDisplayValues();
    var cvH = headerMap(cvVals[0]);
    var iCvRfp = colIdx(cvH, ['rfpno', 'rfpnumber', 'rfp'], 1);
    var iCvNo = colIdx(cvH, ['cvno', 'cvnumber', 'cv'], 2);
    var iCvDate = colIdx(cvH, ['cvdate'], 3);
    var iRcptDate = colIdx(cvH, ['receiptdate', 'ordate', 'datepaid'], 5);
    for (var r = 1; r < cvVals.length; r++) {
      var rfpKey = valAt(cvVals[r], iCvRfp).toUpperCase();
      if (!rfpKey) continue;
      var existingCv = cvByRfp[rfpKey] || { cvNo: '', cvDate: '', receiptDate: '' };
      var cNo = valAt(cvVals[r], iCvNo);
      var cDate = valAt(cvVals[r], iCvDate);
      var rDate = valAt(cvVals[r], iRcptDate);
      if (cNo && !existingCv.cvNo) existingCv.cvNo = cNo;
      if (cDate && !existingCv.cvDate) existingCv.cvDate = cDate;
      if (rDate && !existingCv.receiptDate) existingCv.receiptDate = rDate;
      cvByRfp[rfpKey] = existingCv;
    }
  }

  // 2. SOA (A:SOA ID, B:Type, C:Year, D:Month, E:Account No, H:From, I:To, J:Due Date, L:Consumption, P:Total Due, T:Defer Status)
  var soaById = {};
  var soaByAcctYm = {};
  var soaList = [];
  var soaSheet = ss.getSheetByName('SOA');
  if (soaSheet && soaSheet.getLastRow() >= 2) {
    var soaVals = soaSheet.getDataRange().getDisplayValues();
    var soaH = headerMap(soaVals[0]);
    var iSId = colIdx(soaH, ['soaid', 'requestid', 'reqid'], 0);
    var iSType = colIdx(soaH, ['type', 'transactiontype'], 1);
    var iSYear = colIdx(soaH, ['year', 'billyear'], 2);
    var iSMonth = colIdx(soaH, ['month', 'billmonth'], 3);
    var iSAcc = colIdx(soaH, ['accountno', 'accountnumber'], 4);
    var iSFrom = colIdx(soaH, ['from', 'datefrom'], 7);
    var iSTo = colIdx(soaH, ['to', 'dateto'], 8);
    var iSDue = colIdx(soaH, ['duedate', 'due'], 9);
    var iSCons = colIdx(soaH, ['consumption'], 11);
    var iSTotal = colIdx(soaH, ['totaldue', 'amount', 'currentdue'], 15);
    var iSDefer = colIdx(soaH, ['deferstatus'], 19);
    for (var s = 1; s < soaVals.length; s++) {
      var sType = valAt(soaVals[s], iSType);
      var sId = valAt(soaVals[s], iSId);
      if (sType && !/^bills?$/i.test(sType) && !/^REQ-/i.test(sId)) continue;
      var sAcc = valAt(soaVals[s], iSAcc);
      var sYr = parseInt(valAt(soaVals[s], iSYear), 10);
      var sMIdx = parseMonthIndex(valAt(soaVals[s], iSMonth));
      var sDefer = valAt(soaVals[s], iSDefer);
      if (/^(cancel(led)?|removed)$/i.test(sDefer)) continue;
      var sObj = {
        requestId: sId,
        accountNumber: sAcc,
        year: sYr,
        monthIndex: sMIdx,
        dateFrom: valAt(soaVals[s], iSFrom),
        dateTo: valAt(soaVals[s], iSTo),
        dueDate: valAt(soaVals[s], iSDue),
        consumption: valAt(soaVals[s], iSCons),
        amount: valAt(soaVals[s], iSTotal),
        deferStatus: sDefer
      };
      if (sId) soaById[sId.toUpperCase()] = sObj;
      var sKey = acctYmKey(sAcc, sYr, sMIdx);
      if (sKey && !soaByAcctYm[sKey]) soaByAcctYm[sKey] = sObj;
      soaList.push(sObj);
    }
  }

  // 3. Online_Payment (A:SOA ID, B:Account No, C:Due Date, E:Total Due, F:Pay Type, G:Status, J:Payment Date, K:Actual Amount Paid, S:Type, T:Year, U:Month)
  var onlineById = {};
  var onlineByAcctYm = {};
  var onlineList = [];
  var opSheet = ss.getSheetByName('Online_Payment');
  if (opSheet && opSheet.getLastRow() >= 2) {
    var opVals = opSheet.getDataRange().getDisplayValues();
    var opH = headerMap(opVals[0]);
    var iOId = colIdx(opH, ['soaid', 'requestid', 'reqid'], 0);
    var iOAcc = colIdx(opH, ['accountno', 'accountnumber'], 1);
    var iODue = colIdx(opH, ['duedate', 'due'], 2);
    var iOTotal = colIdx(opH, ['totaldue'], 4);
    var iOPayType = colIdx(opH, ['paytype'], 5);
    var iOStatus = colIdx(opH, ['status'], 6);
    var iOPayDate = colIdx(opH, ['paymentdate', 'paydate'], 9);
    var iOActual = colIdx(opH, ['actualamountpaid', 'amount'], 10);
    var iOType = colIdx(opH, ['type', 'transactiontype'], 18);
    var iOYear = colIdx(opH, ['year'], 19);
    var iOMonth = colIdx(opH, ['month'], 20);
    for (var o = 1; o < opVals.length; o++) {
      var oSt = valAt(opVals[o], iOStatus);
      if (/^(cancel(led)?|removed)$/i.test(oSt)) continue;
      var oId = valAt(opVals[o], iOId);
      var oType = valAt(opVals[o], iOType);
      if (oType && !/^bills?$/i.test(oType) && !/^REQ-/i.test(oId)) continue;
      var oAcc = valAt(opVals[o], iOAcc);
      var oYr = parseInt(valAt(opVals[o], iOYear), 10);
      var oMIdx = parseMonthIndex(valAt(opVals[o], iOMonth));
      var oObj = {
        requestId: oId,
        accountNumber: oAcc,
        year: oYr,
        monthIndex: oMIdx,
        dueDate: valAt(opVals[o], iODue),
        amount: valAt(opVals[o], iOActual) || valAt(opVals[o], iOTotal),
        payType: valAt(opVals[o], iOPayType) || 'Online Payment',
        status: oSt,
        paymentDate: valAt(opVals[o], iOPayDate)
      };
      if (oId) onlineById[oId.toUpperCase()] = oObj;
      var oKey = acctYmKey(oAcc, oYr, oMIdx);
      if (oKey && !onlineByAcctYm[oKey]) onlineByAcctYm[oKey] = oObj;
      onlineList.push(oObj);
    }
  }

  // 4. RFP_Request (A:Request ID, B:Account_No, C:Year, D:Month, E:Transaction Type, H:Pay Type, I:RFP No, J:RFP Date, K:RFP Amount, L:RFP Cancel, M:RFP Status, N:CV Number, O:CV Date, P:Payment Date)
  var records = [];
  var emittedReqIds = {};
  var emittedAcctYm = {};
  var rfpSheet = ss.getSheetByName('RFP_Request');
  if (rfpSheet && rfpSheet.getLastRow() >= 2) {
    var rfpVals = rfpSheet.getDataRange().getDisplayValues();
    var rfpH = headerMap(rfpVals[0]);
    var iRId = colIdx(rfpH, ['requestid', 'reqid'], 0);
    var iRAcc = colIdx(rfpH, ['accountno', 'accountnumber'], 1);
    var iRYear = colIdx(rfpH, ['year'], 2);
    var iRMonth = colIdx(rfpH, ['month'], 3);
    var iRTx = colIdx(rfpH, ['transactiontype', 'type'], 4);
    var iRPayType = colIdx(rfpH, ['paytype'], 7);
    var iRNo = colIdx(rfpH, ['rfpno', 'rfpnumber'], 8);
    var iRDate = colIdx(rfpH, ['rfpdate'], 9);
    var iRAmt = colIdx(rfpH, ['rfpamount', 'amount'], 10);
    var iRCancel = colIdx(rfpH, ['rfpcancel', 'cancel'], 11);
    var iRStatus = colIdx(rfpH, ['rfpstatus', 'status'], 12);
    var iRCvNo = colIdx(rfpH, ['cvnumber', 'cvno'], 13);
    var iRCvDate = colIdx(rfpH, ['cvdate'], 14);
    var iRPayDate = colIdx(rfpH, ['paymentdate', 'paydate'], 15);

    for (var k = 1; k < rfpVals.length; k++) {
      var rCancel = valAt(rfpVals[k], iRCancel);
      var rStatus = valAt(rfpVals[k], iRStatus);
      if (/cancel|removed/i.test(rCancel) || /^(cancel(led)?|removed)$/i.test(rStatus)) continue;

      var rId = valAt(rfpVals[k], iRId);
      var rTx = valAt(rfpVals[k], iRTx);
      if (rTx && !/^bills?$/i.test(rTx) && !/^REQ-/i.test(rId)) continue;

      var rAcc = valAt(rfpVals[k], iRAcc);
      var rYr = parseInt(valAt(rfpVals[k], iRYear), 10);
      var rMIdx = parseMonthIndex(valAt(rfpVals[k], iRMonth));
      if (!rAcc || isNaN(rYr) || rMIdx < 0) continue;

      var rIdKey = rId ? rId.toUpperCase() : '';
      var rAcctYm = acctYmKey(rAcc, rYr, rMIdx);
      var soaHit = (rIdKey && soaById[rIdKey]) || (rAcctYm && soaByAcctYm[rAcctYm]) || null;
      var opHit = (rIdKey && onlineById[rIdKey]) || (rAcctYm && onlineByAcctYm[rAcctYm]) || null;
      var rfpNo = valAt(rfpVals[k], iRNo);
      var cvHit = rfpNo ? cvByRfp[rfpNo.toUpperCase()] : null;

      var cvNo = valAt(rfpVals[k], iRCvNo) || (cvHit ? cvHit.cvNo : '');
      var cvDate = valAt(rfpVals[k], iRCvDate) || (cvHit ? cvHit.cvDate : '');
      // Online/PRF is PAID immediately when Online_Payment has a Payment Date (even without CV); Regular/Cheque uses RFP Payment Date or CV_OR Receipt Date
      var payDate = valAt(rfpVals[k], iRPayDate) || (opHit ? opHit.paymentDate : '') || (cvHit ? cvHit.receiptDate : '');
      var resolvedStatus = payDate
        ? (rStatus && /paid/i.test(rStatus) ? rStatus : 'PAID')
        : (cvNo || cvDate)
        ? 'CHEQUE REL'
        : (rStatus || (rfpNo ? 'WITH RFP' : 'UNDER REVIEW'));

      records.push([
        rId,                                                      // 0: requestId
        rAcc,                                                     // 1: accountNumber
        rYr,                                                      // 2: year
        rMIdx,                                                    // 3: monthIndex (0..11)
        (soaHit ? soaHit.dueDate : '') || (opHit ? opHit.dueDate : ''), // 4: dueDate
        soaHit ? soaHit.dateFrom : '',                            // 5: dateFrom
        soaHit ? soaHit.dateTo : '',                              // 6: dateTo
        valAt(rfpVals[k], iRAmt) || (soaHit ? soaHit.amount : '') || (opHit ? opHit.amount : ''), // 7: amount
        soaHit ? soaHit.consumption : '',                         // 8: consumption
        valAt(rfpVals[k], iRPayType) || (opHit ? opHit.payType : ''), // 9: payType
        rfpNo,                                                    // 10: rfpNumber
        valAt(rfpVals[k], iRDate),                                // 11: rfpDate
        cvNo,                                                     // 12: cvReference
        cvDate,                                                   // 13: cvDate
        payDate,                                                  // 14: paymentDate
        resolvedStatus                                            // 15: status
      ]);
      if (rIdKey) emittedReqIds[rIdKey] = true;
      if (rAcctYm) emittedAcctYm[rAcctYm] = true;
    }
  }

  // 5. Include Online_Payment bills not yet in RFP_Request (both PAID online and pending/in-process online bills -> UNDER REVIEW)
  for (var m = 0; m < onlineList.length; m++) {
    var op = onlineList[m];
    if (!op.accountNumber || isNaN(op.year) || op.monthIndex < 0) continue;
    var opIdKey = op.requestId ? op.requestId.toUpperCase() : '';
    var opKey = acctYmKey(op.accountNumber, op.year, op.monthIndex);
    if ((opIdKey && emittedReqIds[opIdKey]) || (opKey && emittedAcctYm[opKey])) continue;
    var sHit = (opIdKey && soaById[opIdKey]) || (opKey && soaByAcctYm[opKey]) || null;
    var opResolvedStatus = op.paymentDate ? 'PAID' : (op.status && /paid/i.test(op.status) ? 'PAID' : 'UNDER REVIEW');
    records.push([
      op.requestId,
      op.accountNumber,
      op.year,
      op.monthIndex,
      op.dueDate || (sHit ? sHit.dueDate : ''),
      sHit ? sHit.dateFrom : '',
      sHit ? sHit.dateTo : '',
      op.amount || (sHit ? sHit.amount : ''),
      sHit ? sHit.consumption : '',
      op.payType || 'Online Payment',
      '',
      '',
      '',
      '',
      op.paymentDate,
      opResolvedStatus
    ]);
    if (opIdKey) emittedReqIds[opIdKey] = true;
    if (opKey) emittedAcctYm[opKey] = true;
  }

  // 6. Include SOA bills already logged in Utility Bill V2027 awaiting RFP / Online Payment -> UNDER REVIEW
  for (var si = 0; si < soaList.length; si++) {
    var soa = soaList[si];
    if (!soa.accountNumber || isNaN(soa.year) || soa.monthIndex < 0) continue;
    var soaIdKey = soa.requestId ? soa.requestId.toUpperCase() : '';
    var soaKey = acctYmKey(soa.accountNumber, soa.year, soa.monthIndex);
    if ((soaIdKey && emittedReqIds[soaIdKey]) || (soaKey && emittedAcctYm[soaKey])) continue;
    records.push([
      soa.requestId,
      soa.accountNumber,
      soa.year,
      soa.monthIndex,
      soa.dueDate,
      soa.dateFrom,
      soa.dateTo,
      soa.amount,
      soa.consumption,
      'SOA Logged',
      '',
      '',
      '',
      '',
      '',
      'UNDER REVIEW'
    ]);
    if (soaIdKey) emittedReqIds[soaIdKey] = true;
    if (soaKey) emittedAcctYm[soaKey] = true;
  }

  var payload = JSON.stringify({
    status: 'success',
    source: 'Utility Bill V2027 Direct',
    scriptVersion: 'v3.8.1-direct-v2027',
    count: records.length,
    records: records
  });

  try {
    var chunkCount = Math.ceil(payload.length / CHUNK_SIZE);
    var toPut = {};
    toPut[CACHE_PREFIX + 'meta'] = JSON.stringify({ chunks: chunkCount });
    for (var p = 0; p < chunkCount; p++) {
      toPut[CACHE_PREFIX + 'c' + p] = payload.slice(p * CHUNK_SIZE, (p + 1) * CHUNK_SIZE);
    }
    cache.putAll(toPut, CACHE_TTL_SEC);
  } catch (cacheWriteErr) {}

  return payload;
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : '';
  if (action === 'getIrV2027') {
    try {
      var forceRefresh = Boolean(e && e.parameter && (e.parameter.force === '1' || e.parameter.force === 'true'));
      var feedJson = readV2027DirectFeed(forceRefresh);
      return ContentService.createTextOutput(feedJson).setMimeType(ContentService.MimeType.JSON);
    } catch (feedErr) {
      return ContentService.createTextOutput(JSON.stringify({
        status: 'error',
        message: 'Failed to read Utility Bill V2027: ' + feedErr.toString()
      })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  var ss = getUserSpreadsheet();
  var userSheet = ss.getSheetByName('UserData') || ss.getSheets()[0];
  var annSheet = ss.getSheetByName('Announcements') || ss.insertSheet('Announcements');
  var ashSheet = ensureAccountStatusHistorySheet(ss);
  var aiSs = getAiSpreadsheet();
  var aiSheet = aiSs.getSheetByName(AI_EXTRACTION_SHEET_NAME) || aiSs.insertSheet(AI_EXTRACTION_SHEET_NAME);
  ensureAiExtractionHeaders(aiSheet);
  return ContentService.createTextOutput(JSON.stringify({
    status: 'success',
    scriptVersion: 'v3.8.1-direct-v2027',
    spreadsheet: 'Bill Sub WebApp (UserData, Announcements, Account_Status_History, Cell Edits, Dedicated AI_SOA_Extractions, One-Time Bill Payment & Direct V2027 Feed)',
    oneTimePaymentEnabled: true,
    oneTimeSequentialUploadEnabled: true,
    accountStatusHistoryEnabled: true,
    directV2027FeedEnabled: true,
    userRows: userSheet ? userSheet.getLastRow() : 0,
    announcementRows: annSheet ? annSheet.getLastRow() : 0,
    accountStatusHistoryRows: ashSheet ? ashSheet.getLastRow() : 0,
    aiExtractionRows: aiSheet ? aiSheet.getLastRow() : 0
  })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(30000);
  try {
    var raw = e.postData.contents;
    var data = JSON.parse(raw);
    var userSs = getUserSpreadsheet(data.spreadsheetId);

    // 1. Update Password (ENC$ SHA-256) in UserData Col C
    if (data.action === 'updatePassword' && (data.username || data.userId)) {
      var userSheet = userSs.getSheetByName('UserData') || userSs.getSheets()[0];
      var updatedRow = -1;
      if (userSheet) {
        var uVals = userSheet.getDataRange().getValues();
        var targetUname = String(data.username || '').trim().toLowerCase();
        var targetUid = String(data.userId || '').trim().toLowerCase();
        for (var uIdx = 1; uIdx < uVals.length; uIdx++) {
          var rowUid = String(uVals[uIdx][0] || '').trim().toLowerCase();
          var rowUname = String(uVals[uIdx][1] || '').trim().toLowerCase();
          if ((targetUname && rowUname === targetUname) || (!targetUname && targetUid && rowUid === targetUid)) {
            userSheet.getRange(uIdx + 1, 3).setValue(String(data.newPassword || '').trim());
            if (data.clearDefaultPassword) {
              userSheet.getRange(uIdx + 1, 4).setValue('');
            }
            updatedRow = uIdx + 1;
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({
        status: updatedRow > 0 ? 'success' : 'not_found',
        updatedRow: updatedRow
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 2. Save / Edit User Record, Lifecycle Status & Module Permissions (MODS) in UserData
    if (data.action === 'saveUser' && data.user) {
      var saveSheet = userSs.getSheetByName('UserData') || userSs.getSheets()[0];
      if (saveSheet) {
        var sVals = saveSheet.getDataRange().getValues();
        var uObj = data.user;
        var sUname = String(uObj.username || '').trim().toLowerCase();
        var sUid = String(uObj.userId || '').trim().toLowerCase();
        var stNorm = String(uObj.status || 'ACTIVE').trim().toUpperCase();
        var rawAcc = String(uObj.accessLevel || 'Level 1').trim();
        var modsPart = '';
        var modsM = rawAcc.match(/\|\s*MODS:[A-Z0-9_,]+/i);
        if (modsM) {
          modsPart = ' ' + modsM[0].trim();
          rawAcc = rawAcc.replace(/\s*\|\s*MODS:[A-Z0-9_,]+/i, '').trim();
        }
        var baseAccess = rawAcc.replace(/\s*\[(ACTIVE|SUSPENDED|BANNED|RETIRED)\]\s*$/i, '').trim() || 'Level 1';
        var statusTag = (stNorm === 'SUSPENDED' || stNorm === 'BANNED' || stNorm === 'RETIRED') ? (' [' + stNorm + ']') : '';
        var encodedAccess = baseAccess + statusTag + modsPart;
        var rowData = [
          uObj.userId || '',
          uObj.username || '',
          uObj.currentPassword || '',
          uObj.defaultPassword || '',
          uObj.firstName || '',
          uObj.lastName || '',
          encodedAccess
        ];
        var foundIdx = -1;
        for (var sIdx = 1; sIdx < sVals.length; sIdx++) {
          var exUid = String(sVals[sIdx][0] || '').trim().toLowerCase();
          var exUname = String(sVals[sIdx][1] || '').trim().toLowerCase();
          if ((sUname && exUname === sUname) || (sUid && exUid === sUid)) {
            foundIdx = sIdx + 1;
            break;
          }
        }
        if (foundIdx > 0) {
          saveSheet.getRange(foundIdx, 1, 1, 7).setValues([rowData]);
        } else {
          saveSheet.appendRow(rowData);
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ status: 'success' })).setMimeType(ContentService.MimeType.JSON);
    }

    // 3. Reset User Password to Default PW (Col D) & Clear Col C
    if (data.action === 'resetPassword' && (data.username || data.userId)) {
      var resetSheet = userSs.getSheetByName('UserData') || userSs.getSheets()[0];
      if (resetSheet) {
        var rVals = resetSheet.getDataRange().getValues();
        var rUname = String(data.username || '').trim().toLowerCase();
        var rUid = String(data.userId || '').trim().toLowerCase();
        for (var rIdx = 1; rIdx < rVals.length; rIdx++) {
          var cUid = String(rVals[rIdx][0] || '').trim().toLowerCase();
          var cUname = String(rVals[rIdx][1] || '').trim().toLowerCase();
          if ((rUname && cUname === rUname) || (!rUname && rUid && cUid === rUid)) {
            resetSheet.getRange(rIdx + 1, 3).setValue('');
            resetSheet.getRange(rIdx + 1, 4).setValue(String(data.defaultPassword || '123456').trim());
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ status: 'success' })).setMimeType(ContentService.MimeType.JSON);
    }

    // 4. Update Announcement in Announcements Tab
    if (data.action === 'updateAnnouncement') {
      var annSheet = userSs.getSheetByName('Announcements') || userSs.insertSheet('Announcements');
      if (annSheet.getLastRow() === 0) {
        annSheet.appendRow(['Date / ID', 'Title', 'Content', 'Action Link', 'Priority', 'Posted By']);
      }
      var rowArr = [
        data.dateOrTime || new Date().toLocaleString(),
        data.title || 'Welcome to APECHOMES Utility Portal',
        data.content || '',
        data.actionLink || 'Request Bill Payment',
        data.priority || 'Normal',
        data.postedBy || 'Administrator'
      ];
      if (annSheet.getLastRow() >= 2) {
        annSheet.getRange(2, 1, 1, 6).setValues([rowArr]);
      } else {
        annSheet.appendRow(rowArr);
      }
      return ContentService.createTextOutput(JSON.stringify({ status: 'success' })).setMimeType(ContentService.MimeType.JSON);
    }

    // 5a. Initialize Dedicated AI Sheet Tab & Row 1 Headers (Cols A–V) on Demand
    if (data.action === 'initAiExtractionSheet') {
      var initAiSs = getAiSpreadsheet(data.spreadsheetId);
      var initTabName = String(data.targetSheetName || AI_EXTRACTION_SHEET_NAME).trim();
      var initAiSheet = initAiSs.getSheetByName(initTabName) || initAiSs.insertSheet(initTabName);
      ensureAiExtractionHeaders(initAiSheet);
      return ContentService.createTextOutput(JSON.stringify({
        status: 'success',
        sheetName: initTabName,
        rows: initAiSheet.getLastRow()
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 5b. Save Free AI Extracted Statement Fields to Dedicated Sheet ("AI_SOA_Extractions") Keyed by Request ID (Col A)
    if ((data.action === 'saveAiExtractedData' || data.subAction === 'saveAiExtractedData') && data.requestId) {
      var aiSs = getAiSpreadsheet(data.spreadsheetId);
      var aiTabName = String(data.targetSheetName || AI_EXTRACTION_SHEET_NAME).trim();
      var aiSheet = aiSs.getSheetByName(aiTabName) || aiSs.insertSheet(aiTabName);
      ensureAiExtractionHeaders(aiSheet);

      var targetReqId = String(data.requestId).trim();
      var extractedAccPrimary = String(data.extractedAccountNumber || data.primaryAccountNumber || data.meralcoSin || '').trim();
      var allRefsStr = Array.isArray(data.extractedAccountReferences)
        ? data.extractedAccountReferences.join(', ')
        : String(data.extractedAccountReferences || '').trim();
      var accMatchStatus = String(data.accountMatchStatus || '').trim().toUpperCase();
      var isWrongAtt = data.wrongAttachmentTag === true || accMatchStatus === 'WRONG_ATTACHMENT';
      var wrongTagStr = isWrongAtt ? 'WRONG ATTACHMENT' : (accMatchStatus === 'MATCHED' ? 'OK' : '');
      var matchExplStr = String(data.matchExplanation || '').trim();

      var aiRowValues = [
        targetReqId,
        String(data.accountNumber || ''),
        String(data.site || ''),
        String(data.biller || ''),
        String(data.cycleFrom || 'UNREADABLE'),
        String(data.cycleTo || 'UNREADABLE'),
        String(data.aiDueDate || data.dueDate || 'UNREADABLE'),
        String(data.gracePeriod || 'NOT ON BILL'),
        String(data.consumption || 'UNREADABLE'),
        String(data.arrears || 'NOT ON BILL'),
        String(data.currentAmount || 'UNREADABLE'),
        String(data.totalAmount || 'UNREADABLE'),
        String(data.amountBeforeDue || 'NOT ON BILL'),
        String(data.detectedFormat || 'Utility Statement'),
        String(data.readabilityStatus || data.legibilityStatus || 'READABLE'),
        String(data.pagesAnalyzed || data.pageCountDetected || 1),
        String(data.extractedAt || data.scannedAt || new Date().toISOString()),
        extractedAccPrimary,
        allRefsStr,
        accMatchStatus,
        wrongTagStr,
        matchExplStr
      ];

      // Upsert by Request ID (Column A): update existing row if found, otherwise append new row
      var aiVals = aiSheet.getDataRange().getValues();
      var foundAiRow = -1;
      for (var aIdx = 1; aIdx < aiVals.length; aIdx++) {
        if (String(aiVals[aIdx][0] || '').trim() === targetReqId) {
          foundAiRow = aIdx + 1;
          break;
        }
      }
      if (foundAiRow > 0) {
        var prevRow = aiVals[foundAiRow - 1] || [];
        if (!aiRowValues[1] && prevRow[1]) aiRowValues[1] = String(prevRow[1]);
        if (!aiRowValues[2] && prevRow[2]) aiRowValues[2] = String(prevRow[2]);
        if (!aiRowValues[3] && prevRow[3]) aiRowValues[3] = String(prevRow[3]);
        if (!accMatchStatus && prevRow.length >= 22) {
          if (!aiRowValues[17] && prevRow[17]) aiRowValues[17] = String(prevRow[17]);
          if (!aiRowValues[18] && prevRow[18]) aiRowValues[18] = String(prevRow[18]);
          if (!aiRowValues[19] && prevRow[19]) aiRowValues[19] = String(prevRow[19]);
          if (!aiRowValues[20] && prevRow[20]) aiRowValues[20] = String(prevRow[20]);
          if (!aiRowValues[21] && prevRow[21]) aiRowValues[21] = String(prevRow[21]);
        }
        aiSheet.getRange(foundAiRow, 1, 1, aiRowValues.length).setValues([aiRowValues]);
      } else {
        aiSheet.appendRow(aiRowValues);
        foundAiRow = aiSheet.getLastRow();
      }
      try {
        aiSheet.getRange(foundAiRow, 18, 1, 2).setNumberFormat('@');
        aiSheet.getRange(foundAiRow, 18).setValue(String(aiRowValues[17] || ''));
        aiSheet.getRange(foundAiRow, 19).setValue(String(aiRowValues[18] || ''));
      } catch (fmtErr) {}
      return ContentService.createTextOutput(JSON.stringify({
        status: 'success',
        requestId: targetReqId,
        sheetName: aiTabName,
        row: foundAiRow
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 5c. Fetch Google Drive attachment bytes as Base64 for static-host multi-page PDF/image AI reading
    if (data.action === 'fetchDriveFileBase64' && data.fileId) {
      var driveFile = DriveApp.getFileById(String(data.fileId).trim());
      var driveBlob = driveFile.getBlob();
      var driveBytes = driveBlob.getBytes();
      if (driveBytes.length > 12 * 1024 * 1024) {
        return ContentService.createTextOutput(JSON.stringify({
          status: 'error',
          message: 'File exceeds 12MB static relay limit.'
        })).setMimeType(ContentService.MimeType.JSON);
      }
      return ContentService.createTextOutput(JSON.stringify({
        status: 'success',
        fileId: driveFile.getId(),
        fileName: driveFile.getName(),
        mimeType: driveBlob.getContentType() || 'application/pdf',
        base64: Utilities.base64Encode(driveBytes)
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6. Edit Billing Details in "Bill Sub WebApp Requests" -> Request Bill Payments (Text Cells Only)
    if (data.action === 'updateBillingDetails' && data.requestId) {
      var utilSs = getUtilitySpreadsheet();
      var payEditSheet = utilSs.getSheetByName('Request Bill Payments');
      if (payEditSheet) {
        var pVals = payEditSheet.getDataRange().getValues();
        for (var pIdx = 1; pIdx < pVals.length; pIdx++) {
          if (String(pVals[pIdx][0]).trim() === String(data.requestId).trim()) {
            var rNum = pIdx + 1;
            if (data.requestorName !== undefined) payEditSheet.getRange(rNum, 3).setValue(data.requestorName);
            if (data.viberNumber !== undefined) payEditSheet.getRange(rNum, 4).setValue(data.viberNumber);
            if (data.billMonth !== undefined) payEditSheet.getRange(rNum, 5).setValue(data.billMonth);
            if (data.billType !== undefined) payEditSheet.getRange(rNum, 6).setValue(data.billType);
            if (data.dueDate !== undefined) payEditSheet.getRange(rNum, 7).setValue(data.dueDate);
            if (data.site !== undefined) payEditSheet.getRange(rNum, 8).setValue(data.site);
            if (data.biller !== undefined) payEditSheet.getRange(rNum, 9).setValue(data.biller);
            if (data.accountNumber !== undefined) payEditSheet.getRange(rNum, 10).setValue(data.accountNumber);
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ status: 'success' })).setMimeType(ContentService.MimeType.JSON);
    }

    // 7. Edit Enrollment Details in "Bill Sub WebApp Requests" -> New Bill Endorsement (Text Cells Only)
    if (data.action === 'updateEnrollmentDetails' && data.requestId) {
      var utilSs2 = getUtilitySpreadsheet();
      var enrEditSheet = utilSs2.getSheetByName('New Bill Endorsement');
      if (enrEditSheet) {
        var eVals = enrEditSheet.getDataRange().getValues();
        for (var eIdx = 1; eIdx < eVals.length; eIdx++) {
          if (String(eVals[eIdx][0]).trim() === String(data.requestId).trim()) {
            var erNum = eIdx + 1;
            if (data.email !== undefined) enrEditSheet.getRange(erNum, 3).setValue(data.email);
            if (data.viberNumber !== undefined) enrEditSheet.getRange(erNum, 4).setValue(data.viberNumber);
            if (data.accountNumber !== undefined) enrEditSheet.getRange(erNum, 5).setValue(data.accountNumber);
            if (data.site !== undefined) enrEditSheet.getRange(erNum, 6).setValue(data.site);
            if (data.biller !== undefined) enrEditSheet.getRange(erNum, 7).setValue(data.biller);
            break;
          }
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ status: 'success' })).setMimeType(ContentService.MimeType.JSON);
    }

    // 8. One-Time Bill Payment (Tab: "One Time Bill Payments" in 1WI4CA4hy1s3oyCZLvgDVA1SeJSj9gN2BfLLeRpUmZDA + Personal Drive Folder 1u7lR6OCbzoYfmLXe4TGeQ2LyGJiLHDa5)
    var ONE_TIME_SHEET_NAME = 'One Time Bill Payments';
    var DEFAULT_OTP_FOLDER_ID = '1u7lR6OCbzoYfmLXe4TGeQ2LyGJiLHDa5';
    var ONE_TIME_HEADERS = [
      'Request ID', 'User ID', 'Requestor', 'Viber Number', 'Account No', 'Site', 'Biller',
      'Approved Request Letter', 'Current Billing / SOA', 'Management Approved RLF',
      'One-Time Acknowledgement', 'Status', 'RFP Number', 'RFP Date', 'Amount', 'Date Paid', 'Date Submitted'
    ];
    function isDirectDriveFileUrl(u) {
      return Boolean(u && /^https?:\/\/drive\.google\.com\/(file\/d\/[a-zA-Z0-9_-]+|open\?id=[a-zA-Z0-9_-]+)/i.test(String(u).trim()));
    }
    function ensureOtpSheet() {
      var uSs = getUtilitySpreadsheet();
      var otpS = uSs.getSheetByName(ONE_TIME_SHEET_NAME) || uSs.insertSheet(ONE_TIME_SHEET_NAME);
      if (otpS.getLastRow() === 0) {
        otpS.appendRow(ONE_TIME_HEADERS);
        otpS.getRange(1, 1, 1, ONE_TIME_HEADERS.length).setFontWeight('bold');
        otpS.setFrozenRows(1);
      }
      return otpS;
    }
    function resolveOtpDriveFolderOnce(folderId) {
      var targetId = String(folderId || DEFAULT_OTP_FOLDER_ID).trim();
      var folder;
      try {
        folder = DriveApp.getFolderById(targetId);
      } catch (e) {
        throw new Error('Cannot access Google Drive folder "' + targetId + '": ' + (e && e.message ? e.message : String(e)) + '. Run authorizeDriveAndSheets() in script.google.com and deploy a New Version.');
      }
      try {
        var propKey = 'FOLDER_SHARED_' + targetId;
        if (PropertiesService.getScriptProperties().getProperty(propKey) !== '1') {
          folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          PropertiesService.getScriptProperties().setProperty(propKey, '1');
        }
      } catch (sErr) {}
      return folder;
    }
    function saveOtpBase64ToFolder(b64, fName, mime, preResolvedFolder, folderId) {
      var safeName = String(fName || 'OneTime_Doc.pdf').trim();
      if (!b64) {
        throw new Error('Empty file payload received for "' + safeName + '".');
      }
      var rawStr = String(b64);
      var commaIdx = rawStr.indexOf(',');
      var clean = (commaIdx !== -1 ? rawStr.substring(commaIdx + 1) : rawStr).replace(/\s+/g, '');
      if (!clean) {
        throw new Error('Base64 content is empty for "' + safeName + '".');
      }
      var bytes;
      try {
        bytes = Utilities.base64Decode(clean);
      } catch (decErr) {
        throw new Error('Base64 decode failed for "' + safeName + '": ' + (decErr && decErr.message ? decErr.message : String(decErr)));
      }
      var blob = Utilities.newBlob(bytes, mime || 'application/pdf', safeName);
      var folder = preResolvedFolder || resolveOtpDriveFolderOnce(folderId);
      var file;
      try {
        file = folder.createFile(blob);
      } catch (createErr) {
        throw new Error('Drive createFile failed for "' + safeName + '" in folder "' + folder.getId() + '": ' + (createErr && createErr.message ? createErr.message : String(createErr)));
      }
      return {
        fileId: file.getId(),
        fileUrl: 'https://drive.google.com/file/d/' + file.getId() + '/view'
      };
    }

    if (data.action === 'setOneTimeDriveFolder') {
      var savedFId = String(data.targetFolderId || DEFAULT_OTP_FOLDER_ID).trim();
      try { PropertiesService.getScriptProperties().setProperty('ONETIME_DRIVE_FOLDER_ID', savedFId); } catch (pErr) {}
      return ContentService.createTextOutput(JSON.stringify({ status: 'success', targetFolderId: savedFId })).setMimeType(ContentService.MimeType.JSON);
    }

    if (data.action === 'init_onetime_sheet') {
      var otpInitSheet = ensureOtpSheet();
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        status: 'success',
        sheetName: ONE_TIME_SHEET_NAME,
        rows: otpInitSheet.getLastRow()
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if (data.action === 'uploadOneTimeFile') {
      var upFolderId = String(data.targetFolderId || DEFAULT_OTP_FOLDER_ID).trim();
      var fObj = data.file || {};
      var b64 = fObj.base64 || data.fileBase64 || data.base64 || '';
      var fName = fObj.name || data.fileName || ('OTP_' + new Date().getTime() + '.pdf');
      var fMime = fObj.type || fObj.mimeType || data.mimeType || 'application/pdf';
      var cachedUpFolder = resolveOtpDriveFolderOnce(upFolderId);
      var uploaded = saveOtpBase64ToFolder(b64, fName, fMime, cachedUpFolder, upFolderId);
      return ContentService.createTextOutput(JSON.stringify({
        status: 'success',
        requestId: String(data.requestId || ''),
        docType: String(data.docType || ''),
        fileId: uploaded.fileId,
        fileName: fName,
        fileUrl: uploaded.fileUrl,
        folderId: upFolderId
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if (data.action === 'submitOneTimePayment') {
      var otpSheet = ensureOtpSheet();
      var otpReqId = String(data.requestId || ('OTP-' + Utilities.formatDate(new Date(), 'GMT+8', 'yyyyMMdd') + '-' + Math.floor(1000 + Math.random() * 9000))).trim();
      var otpFolderId = String(data.targetFolderId || DEFAULT_OTP_FOLDER_ID).trim();

      var lObj = data.letterFile || {};
      var sObj = data.soaFile || {};
      var rObj = data.rlfFile || {};
      var lB64 = lObj.base64 || data.letterFileBase64 || '';
      var sB64 = sObj.base64 || data.soaFileBase64 || '';
      var rB64 = rObj.base64 || data.rlfFileBase64 || '';
      var cachedFolder = (lB64 || sB64 || rB64) ? resolveOtpDriveFolderOnce(otpFolderId) : null;

      var lUrl = isDirectDriveFileUrl(data.letterUrl)
        ? String(data.letterUrl).trim()
        : (isDirectDriveFileUrl(data.driveLetterFolderUrl)
            ? String(data.driveLetterFolderUrl).trim()
            : (lB64 ? saveOtpBase64ToFolder(lB64, lObj.name || data.requestLetterFileName, lObj.type || data.letterMimeType, cachedFolder, otpFolderId).fileUrl : ''));
      var sUrl = isDirectDriveFileUrl(data.soaUrl)
        ? String(data.soaUrl).trim()
        : (isDirectDriveFileUrl(data.driveSoaFolderUrl)
            ? String(data.driveSoaFolderUrl).trim()
            : (sB64 ? saveOtpBase64ToFolder(sB64, sObj.name || data.soaFileName, sObj.type || data.soaMimeType, cachedFolder, otpFolderId).fileUrl : ''));
      var rUrl = isDirectDriveFileUrl(data.rlfUrl)
        ? String(data.rlfUrl).trim()
        : (isDirectDriveFileUrl(data.driveRlfFolderUrl)
            ? String(data.driveRlfFolderUrl).trim()
            : (rB64 ? saveOtpBase64ToFolder(rB64, rObj.name || data.rlfFileName, rObj.type || data.rlfMimeType, cachedFolder, otpFolderId).fileUrl : ''));

      var colH = isDirectDriveFileUrl(lUrl) ? ('=HYPERLINK("' + lUrl + '", "' + lUrl + '")') : String(data.requestLetterFileName || '');
      var colI = isDirectDriveFileUrl(sUrl) ? ('=HYPERLINK("' + sUrl + '", "' + sUrl + '")') : String(data.soaFileName || '');
      var colJ = isDirectDriveFileUrl(rUrl) ? ('=HYPERLINK("' + rUrl + '", "' + rUrl + '")') : String(data.rlfFileName || '');

      var otpRow = [
        otpReqId,
        String(data.userId || ''),
        String(data.email || ''),
        String(data.viberNumber || ''),
        String(data.accountNumber || ''),
        String(data.site || ''),
        String(data.biller || ''),
        colH,
        colI,
        colJ,
        String(data.acknowledgementText || 'YES - ONE-TIME PAYMENT ONLY (NO SUCCEEDING PAYMENTS)'),
        String(data.status || 'PENDING').toUpperCase(),
        String(data.rfpNumber || ''),
        String(data.rfpDate || ''),
        String(data.amount || ''),
        String(data.datePaid || ''),
        String(data.submittedAt || new Date().toLocaleString())
      ];

      var existingOtpVals = otpSheet.getDataRange().getValues();
      var foundOtpRow = -1;
      for (var oIdx = 1; oIdx < existingOtpVals.length; oIdx++) {
        if (String(existingOtpVals[oIdx][0] || '').trim() === otpReqId) {
          foundOtpRow = oIdx + 1;
          break;
        }
      }
      if (foundOtpRow > 0) {
        otpSheet.getRange(foundOtpRow, 1, 1, otpRow.length).setValues([otpRow]);
      } else {
        otpSheet.appendRow(otpRow);
        foundOtpRow = otpSheet.getLastRow();
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        status: 'success',
        requestId: otpReqId,
        row: foundOtpRow,
        sheetName: ONE_TIME_SHEET_NAME,
        letterUrl: lUrl,
        soaUrl: sUrl,
        rlfUrl: rUrl,
        uploads: {
          letter: { uploaded: isDirectDriveFileUrl(lUrl), url: lUrl },
          soa: { uploaded: isDirectDriveFileUrl(sUrl), url: sUrl },
          rlf: { uploaded: isDirectDriveFileUrl(rUrl), url: rUrl }
        }
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if ((data.action === 'updateOneTimePaymentDetails' || data.action === 'updateStatus') && data.requestId) {
      var otpUpdSheet = ensureOtpSheet();
      var otpUpdVals = otpUpdSheet.getDataRange().getValues();
      var updatedRowN = -1;
      for (var uRowIdx = 1; uRowIdx < otpUpdVals.length; uRowIdx++) {
        if (String(otpUpdVals[uRowIdx][0] || '').trim() === String(data.requestId).trim()) {
          var rowN = uRowIdx + 1;
          if (data.email !== undefined) otpUpdSheet.getRange(rowN, 3).setValue(data.email);
          if (data.viberNumber !== undefined) otpUpdSheet.getRange(rowN, 4).setValue(data.viberNumber);
          if (data.accountNumber !== undefined) otpUpdSheet.getRange(rowN, 5).setValue(data.accountNumber);
          if (data.site !== undefined) otpUpdSheet.getRange(rowN, 6).setValue(data.site);
          if (data.biller !== undefined) otpUpdSheet.getRange(rowN, 7).setValue(data.biller);
          if (data.status !== undefined) otpUpdSheet.getRange(rowN, 12).setValue(String(data.status).toUpperCase());
          if (data.rfpNumber !== undefined) otpUpdSheet.getRange(rowN, 13).setValue(data.rfpNumber);
          if (data.rfpDate !== undefined) otpUpdSheet.getRange(rowN, 14).setValue(data.rfpDate);
          if (data.amount !== undefined) otpUpdSheet.getRange(rowN, 15).setValue(data.amount);
          if (data.datePaid !== undefined) otpUpdSheet.getRange(rowN, 16).setValue(data.datePaid);
          updatedRowN = rowN;
          break;
        }
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        status: updatedRowN > 0 ? 'success' : 'error',
        requestId: data.requestId,
        row: updatedRowN,
        message: updatedRowN > 0 ? 'Updated.' : 'Request ID not found: ' + data.requestId
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if (data.action === 'linkOneTimeUploads') {
      var linkSheet = ensureOtpSheet();
      var lVals = linkSheet.getDataRange().getValues();
      var linkFolderId = String(data.targetFolderId || DEFAULT_OTP_FOLDER_ID).trim();
      var filterReqId = data.requestId ? String(data.requestId).trim() : '';
      var linkedCount = 0;
      var folderObj = resolveOtpDriveFolderOnce(linkFolderId);
      var fIter = folderObj.getFiles();
      var fileEntries = [];
      while (fIter.hasNext()) {
        var f = fIter.next();
        fileEntries.push({ name: f.getName(), url: 'https://drive.google.com/file/d/' + f.getId() + '/view' });
      }
      for (var rIdx = 1; rIdx < lVals.length; rIdx++) {
        var rowId = String(lVals[rIdx][0] || '').trim();
        if (!rowId || (filterReqId && rowId !== filterReqId)) continue;
        var rowAcc = String(lVals[rIdx][4] || '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase();
        var rowUpdated = false;
        for (var k = 0; k < fileEntries.length; k++) {
          var fname = fileEntries[k].name;
          var fnameLower = fname.toLowerCase();
          var furl = fileEntries[k].url;
          if (fname.indexOf(rowId) > -1 || (rowAcc && fnameLower.indexOf(rowAcc) > -1)) {
            if (fnameLower.indexOf('requestletter') > -1 || fnameLower.indexOf('letter') > -1) {
              linkSheet.getRange(rIdx + 1, 8).setValue('=HYPERLINK("' + furl + '", "' + furl + '")');
              rowUpdated = true;
            } else if (fnameLower.indexOf('soa') > -1 || fnameLower.indexOf('billing') > -1) {
              linkSheet.getRange(rIdx + 1, 9).setValue('=HYPERLINK("' + furl + '", "' + furl + '")');
              rowUpdated = true;
            } else if (fnameLower.indexOf('rlf') > -1 || fnameLower.indexOf('mgmt') > -1) {
              linkSheet.getRange(rIdx + 1, 10).setValue('=HYPERLINK("' + furl + '", "' + furl + '")');
              rowUpdated = true;
            }
          }
        }
        if (rowUpdated) linkedCount++;
      }
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({ status: 'success', linkedCount: linkedCount, targetFolderId: linkFolderId })).setMimeType(ContentService.MimeType.JSON);
    }

    // Running Historical Account Status (append-only on USER_DATA_SPREADSHEET_ID — never touches Billers upload sheet)
    if (data.action === 'appendAccountStatus' && data.accountNumber) {
      var ashSheet = ensureAccountStatusHistorySheet(userSs);
      var normStatus = String(data.status || 'ACTIVE').trim().toUpperCase() === 'INACTIVE' ? 'INACTIVE' : 'ACTIVE';
      var tsStr = String(data.timestamp || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss')).trim();
      var effDateStr = String(data.effectiveDate || tsStr.slice(0, 10)).trim();
      ashSheet.appendRow([
        tsStr,
        String(data.accountNumber).trim(),
        normStatus,
        effDateStr,
        String(data.changedBy || 'Admin').trim(),
        String(data.reason || '').trim(),
        String(data.site || '').trim(),
        String(data.biller || '').trim()
      ]);
      SpreadsheetApp.flush();
      return ContentService.createTextOutput(JSON.stringify({
        status: 'success',
        tab: 'Account_Status_History',
        row: ashSheet.getLastRow(),
        accountNumber: String(data.accountNumber).trim(),
        currentStatus: normStatus
      })).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: 'Unknown action: ' + String(data.action || '(none)')
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: err && err.message ? err.message : String(err)
    })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}