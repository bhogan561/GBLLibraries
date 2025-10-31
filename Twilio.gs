const TWILIO_SID_PROP = 'TWILIO_ACCOUNT_SID';
const TWILIO_AUTH_PROP = 'TWILIO_AUTH_TOKEN';
const TWILIO_FROM_PROP = 'TWILIO_FROM';
const WEBAPP_URL = 'WEBAPP_URL';
const SPREADSHEET_ID = 'SPREADSHEET_ID';
const id = PropertiesService.getScriptProperties().getProperty(SPREADSHEET_ID);
const OUTBOUD_SHEET = 'Outbound';
const INBOUND_SHEET = 'Inbound';
const SUPPRESSION_SHEET = 'Suppression';
const AUTO_REPLY_TEXT = 'Thanks - we received your message!';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Twilio')
    .addItem('Send pending messages', 'sendPendingMessages')
    .addItem('Refresh statuses', 'refreshStatuses')
    .addToUi();
}

function sendSms_(to, body) {
  const props = PropertiesService.getScriptProperties();
  const sid = props.getProperty(TWILIO_SID_PROP);
  const auth = props.getProperty(TWILIO_AUTH_PROP);
  const from = props.getProperty(TWILIO_FROM_PROP);
  const webapp = props.getProperty(WEBAPP_URL);
  if (!sid || !auth || !from || !webapp)
    throw new Error('Set TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN, TWILIO_FROM, WEBAPP_URL in Script Properties.');

  const url = `https://api.twilio.com/2010-04-01/Accounts/${sid}/Messages.json`;
  const payload = { To: to, Body: body };
  // Use 'From' for phone number, or 'MessagingServiceSid' if you're using a Messaging Service
  if (from.startsWith('MG')) payload.MessagingServiceSid = from;
  else payload.From = from;

  payload.StatusCallback = webapp + '?route=status';

  const options = {
    method: 'post',
    payload,
    muteHttpExceptions: true,
    headers: {
      Authorization: 'Basic ' + Utilities.base64Encode(`${sid}:${auth}`)
    }
  };

  const res = UrlFetchApp.fetch(url, options);
  const status = res.getResponseCode();
  const json = JSON.parse(res.getContentText() || '{}');
  if (status >= 200 && status < 300) return json; // includes sid, status, error_message=null
  const msg = json && (json.message || json.detail) ? `${status}: ${json.message || json.detail}` : `HTTP ${status}`;
  throw new Error(msg);
}

function sendPendingMessages() {
  const sh = getSS_().getSheetByName(OUTBOUD_SHEET);
  const values = sh.getDataRange().getValues();
  // Find column indexes
  const header = values[0];
  const col = (name) => header.indexOf(name);
  const cTo = col('To'), cMsg = col('Message'), cStatus = col('Status'), cSID = col('SID'), cErr = col('Error'), cSent = col('SentAt');

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const already = (row[cStatus] || '').toString().toLowerCase();
    const to = row[cTo], body = row[cMsg];

    if (!to || !body) continue;
    if (already === 'sent') continue;

    try {
      const resp = sendSms_(to, body);
      sh.getRange(r + 1, cStatus + 1).setValue('Sent');
      sh.getRange(r + 1, cSID + 1).setValue(resp.sid || '');
      sh.getRange(r + 1, cErr + 1).setValue('');
      sh.getRange(r + 1, cSent + 1).setValue(new Date());
      Utilities.sleep(250); // light pacing
    } catch (e) {
      sh.getRange(r + 1, cStatus + 1).setValue('Failed');
      sh.getRange(r + 1, cErr + 1).setValue(e.message);
    }
  }
}

function fetchStatus_(sid) {
  const props = PropertiesService.getScriptProperties();
  const accountSid = props.getProperty('TWILIO_ACCOUNT_SID');
  const authToken  = props.getProperty('TWILIO_AUTH_TOKEN');
  if (!accountSid || !authToken) 
    throw new Error('Missing SID/AUTH token.');

  const url = `https://api.twilio.com/2010-04-01/Accounts/${accountSid}/Messages/${sid}.json`;
  const res = UrlFetchApp.fetch(url, {
    method: 'get',
    muteHttpExceptions: true,
    headers: { Authorization: 'Basic ' + Utilities.base64Encode(`${accountSid}:${authToken}`) }
  });
  const status = res.getResponseCode();
  const body = res.getContentText() || '{}';
  const json = JSON.parse(body);
  if (status >= 200 && status < 300) return json;
  throw new Error(`${status}: ${json.message || body}`);
}

function refreshStatuses() {
  const sh = getSS_().getSheetByName('Outbound');
  const values = sh.getDataRange().getValues();
  const header = values[0];
  const col = (name) => header.indexOf(name);
  const cStatus = col('Status'), cSID = col('SID'), cErr = col('Error');

  for (let r = 1; r < values.length; r++) {
    const sid = (values[r][cSID] || '').toString().trim();
    if (!sid) continue;
    const current = (values[r][cStatus] || '').toString().toLowerCase();
    // Only poll if not terminal
    if (['delivered','failed','undelivered'].includes(current)) continue;

    try {
      const m = fetchStatus_(sid);
      const newStatus = (m.status || '').toString();
      sh.getRange(r + 1, cStatus + 1).setValue(cap_(newStatus));
      const err = (m.error_message || m.subresource_uris && m.subresource_uris['delivery_receipts']) ? (m.error_message || '') : '';
      const errCode = m.error_code ? ` (code ${m.error_code})` : '';
      sh.getRange(r + 1, cErr + 1).setValue((m.error_message || '') + errCode);
    } catch (e) {
      sh.getRange(r + 1, cErr + 1).setValue(`Status lookup failed: ${e.message}`);
    }
    Utilities.sleep(200);
  }
}

function cap_(s){
  return s ? s.charAt(0).toUpperCase()+s.slice(1) : s;
}

function ensureSheet_(name) {
  const ss = getSS_();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function appendOnceBySid_(sh, sid, rowValues) {
  const data = sh.getDataRange().getValues();
  const header = data[0] || [];
  const cSid = header.indexOf('MessageSid');
  if (cSid >= 0) {
    for (var r = 1; r < data.length; r++) {
      if ((data[r][cSid] || '').toString() === sid)
        return false; // already logged
    }
  }
  sh.appendRow(rowValues);
  return true;
}

function extractMedia_(params) {
  const n = parseInt(params.NumMedia || '0', 10) || 0;
  const urls = [];
  for (var i = 0; i < n; i++) {
    const u = params['MediaUrl' + i];
    if (u)
      urls.push(u);
  }
  return {count: n, urls: urls.join(' ')};
}

function isStopLike_(body) {
  if (!body)
    return false;
  const t = body.trim().toUpperCase();
  return ['STOP', 'STOPALL', 'UNSUBSCRIBE', 'CANCEL', 'END', 'QUIT'].includes(t);
}

function addSuppression_(e164) {
  const sh = getSS_().getSheetByName(SUPPRESSION_SHEET);
  if (!sh)
    return;
  const range = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 0), 1);
  const vals = (range.getValues() || []).flat().map(String);
  if (!vals.includes(e164)) sh.appendRow([e164]);
}

/*** BROKEN PLEASE DO NOT CHANGE (Breaks Reply Messages) ***/
// Enable by setting VALIDATE_SIGNATURE = true. Requires Script property TWILIO_AUTH_TOKEN (same token you use for outbound).
const VALIDATE_SIGNATURE = false;

// Helper: append ?route=... to a base URL safely
function withRoute_(baseUrl, route) {
  if (!baseUrl)
    return '';
  const sep = baseUrl.includes('?') ? '&' : '?';
  return baseUrl + sep + 'route=' + encodeURIComponent(route);
}

function isValidTwilioSignature_(e) {
  try{
    const props = PropertiesService.getScriptProperties();
    const auth  = props.getProperty(TWILIO_AUTH_PROP); // TWILIO_AUTH_TOKEN
    if (!auth)
      return false;

    const headerSig = (e?.headers?.['X-Twilio-Signature'] || e?.headers?.['x-twilio-signature'] || '').toString();
    if (!headerSig)
      return false;

    const p = e.parameter || {};
    // Prefer the explicit route in the query; default to 'inbound' if missing
    const route = (p.route || '').toLowerCase() || 'inbound';

    // Build the EXACT URL Twilio called from your single base property
    const base = props.getProperty(WEBAPP_URL);
    if (!base)
      return false;
    const fullUrl = withRoute_(base, route);

    // Twilio signature payload = full URL (incl. querystring) + concatenated sorted POST params (key+value).
    // e.parameter includes query params too, so EXCLUDE 'route' to avoid double-counting.
    const keys = Object.keys(p).filter(k => k !== 'route').sort();

    var data = fullUrl;
    keys.forEach(k => { data += k + p[k]; });

    const raw = Utilities.computeHmacSha1Signature(data, auth);
    const b64 = Utilities.base64Encode(raw);
    return b64 === headerSig;
  }catch(e){
    return false;
  }
}

/*** Web app endpoints ***/
function doGet() {
  // Handy for testing in a browser
  return ContentService.createTextOutput('OK');
}

function getSS_() {
  const id = PropertiesService.getScriptProperties().getProperty(SPREADSHEET_ID);
  if (!id) 
    throw new Error('Missing Script Property: SPREADSHEET_ID');
  return SpreadsheetApp.openById(id);
}

// Log to a Debug tab so you can see which path ran
function logDebug_(tag, obj) {
  const ss = getSS_();
  const sh = ss.getSheetByName('Debug') || ss.insertSheet('Debug');
  if (sh.getLastRow() === 0) sh.appendRow(['Timestamp','Tag','Data']);
  let dataStr = '';
  try { dataStr = JSON.stringify(obj); } catch(_) { dataStr = String(obj); }
  sh.appendRow([new Date(), tag, dataStr]);
}

/***** STATUS CALLBACK HANDLER (updates Outbound) *****/
function handleStatusCallback_(p) {
  const sh = getSS_().getSheetByName('Outbound');
  if (!sh) { logDebug_('STATUS_NO_SHEET', {}); return ContentService.createTextOutput('OK'); }

  const data = sh.getDataRange().getValues();
  if (!data.length) return ContentService.createTextOutput('OK');

  const header = data[0];
  const cSID    = header.indexOf('SID');
  const cStatus = header.indexOf('Status');
  const cErr    = header.indexOf('Error');

  if (cSID < 0 || cStatus < 0 || cErr < 0) {
    logDebug_('STATUS_BAD_HEADERS', header);
    return ContentService.createTextOutput('OK');
  }

  const sid = (p.MessageSid || '').toString();
  const statusVal = p.MessageStatus || p.SmsStatus || ''; // some carriers send SmsStatus
  const errVal = (p.ErrorMessage || '') + (p.ErrorCode ? ` (code ${p.ErrorCode})` : '');

  for (var r = 1; r < data.length; r++) {
    if ((data[r][cSID] || '').toString() === sid) {
      if (statusVal)
        sh.getRange(r + 1, cStatus + 1).setValue(statusVal);
      if (errVal)
        sh.getRange(r + 1, cErr + 1).setValue(errVal);
      break;
    }
  }
  logDebug_('STATUS_HANDLED', { sid, status: statusVal, error: errVal });
  return ContentService.createTextOutput('OK');
}

/***** INBOUND HANDLER (logs to Inbound, optional auto-reply + STOP) *****/
function handleInboundMessage_(p) {
  try {
    const sh = ensureSheet_('Inbound');
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Timestamp','From','To','Body','MessageSid','MessagingServiceSid','NumMedia','MediaUrls','Raw','Notes']);
    }
    const n = parseInt(p.NumMedia || '0', 10) || 0;
    const urls = [];
    for (let i = 0; i < n; i++) if (p['MediaUrl' + i]) urls.push(p['MediaUrl' + i]);

    sh.appendRow([
      new Date(),
      p.From || '',
      p.To || '',
      p.Body || '',
      p.MessageSid || '',
      p.MessagingServiceSid || '',
      n,
      urls.join(' '),
      JSON.stringify(p),
      ''
    ]);
    logDebug_('INBOUND_WROTE', { sid: p.MessageSid || '', from: p.From || '', body: p.Body || '' });
  } catch (err) {
    logDebug_('INBOUND_EXCEPTION', String(err));
  }
  return ContentService.createTextOutput('OK');
}


//TESTING AREA
function doPost(e) {
  try {
    // (Optional) Signature validation
    if (VALIDATE_SIGNATURE && !isValidTwilioSignature_(e)) {
      return ContentService.createTextOutput('Forbidden')
        .setMimeType(ContentService.MimeType.TEXT)
        .setResponseCode(403);
    }

    const p = (e && e.parameter) ? e.parameter : {};
    const routeHint = (p.route || '').toLowerCase();

    // Decide which handler to run
    const isStatus  = routeHint === 'status'  || !!p.MessageStatus;                 // queued/sent/delivered/…
    const isInbound = routeHint === 'inbound' || p.SmsStatus === 'received' || (!!p.Body && !!p.From);

    logDebug_('ENTRY', { routeHint, keys: Object.keys(p || {}) });

    if (isStatus && !isInbound) {
      return handleStatusCallback_(p);
    } else if (isInbound) {
      return handleInboundMessage_(p);
    } else {
      logDebug_('UNKNOWN_PAYLOAD', p);
      return ContentService.createTextOutput('OK');
    }
  } catch (err) {
    logDebug_('EXCEPTION', String(err));
    return ContentService.createTextOutput('OK');
  }
}



function doGet() { return ContentService.createTextOutput('OK'); }

function smokeWriteTest() {
  const ss = getSS_();
  const sh = ss.getSheetByName('Inbound') || ss.insertSheet('Inbound');
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Timestamp','From','To','Body','MessageSid','MessagingServiceSid','NumMedia','MediaUrls','Raw','Notes']);
  }
  sh.appendRow([new Date(), 'SMOKE', 'SMOKE', 'hello', 'SMOKE-'+Date.now(), '', 0, '', 'smoke-test', '']);
  SpreadsheetApp.getActiveSpreadsheet && SpreadsheetApp.getActiveSpreadsheet().toast('Smoke row appended', 'OK', 3);
}

