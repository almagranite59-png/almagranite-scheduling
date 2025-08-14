/**** ===================== CONFIG (YOUR REAL IDs) ===================== ****/
const SPREADSHEET_ID   = '1FlTn2J1gFau6uiiN_7hG-yXc4SNZM2cKDc6uaKUJneU'; // LIVE sheet
const PARENT_FOLDER_ID = '1et8R5E2jE08BEh1DqAXMi9Hg9-AS_iQs';             // Drive parent folder
// Measurements calendar (where events are created):
const CALENDAR_ID      = 'cc0bb01e50c7780c6f388a10d12b3a0864550704f3fa8772dc7cfbc0fdd9d43e@group.calendar.google.com';
const TZ               = 'America/New_York';

const DEFAULT_START_HOUR   = 9;
const DEFAULT_START_MINUTE = 0;
const DEFAULT_DURATION_MIN = 120;

const ETA_PADDING_MIN = 10; // add buffer to ETA
const DUP_WINDOW_MIN  = 5;  // block re-sends within N minutes

/**** ===================== HEADERS (flex regex) ===================== ****/
const HEADER_PATTERNS = {
  // inputs
  name:        [/^customer\s*name/i, /^name$/i],
  address:     [/^address/i],
  phone:       [/^phone/i, /phone\s*number/i],
  email:       [/^email/i],
  notes:       [/^notes/i, /^job\s*(details|description|notes)/i],
  backsplash:  [/backsplash/i],
  removal:     [/removal/i, /remove existing/i],
  sink:        [/^is a sink needed/i, /^sink/i],
  firstFloor:  [/^this job is a first fl/i, /^first\s*floor/i],
  attachments: [/^upload\s*pictures.*pdf.*hand\s*drawing/i], // your long column name

  // outputs we write
  eventId:     [/^event\s*id/i],
  eventLink:   [/^event\s*link/i],
  folderLink:  [/^folder\s*link/i, /^google\s*drive\s*link/i],
  onTheWay:    [/^on\s*the\s*way\s*link/i],
  repliesOwner:[/^repl(?:y|ies)\s*owner/i],
  sentStatus:  [/^sent\s*status/i, /^sms\s*status/i],
  lastSentIso: [/^last\s*sent\s*iso/i],
  status:      [/^status/i],
  error:       [/^error/i],
};

const REQUIRED_COLUMNS = [
  { key: 'eventId',     label: 'Event ID' },
  { key: 'eventLink',   label: 'Event Link' },
  { key: 'folderLink',  label: 'Google Drive Link' },
  { key: 'onTheWay',    label: 'On The Way Link' },
  { key: 'repliesOwner',label: 'Replies Owner' },
  { key: 'sentStatus',  label: 'Sent Status' },
  { key: 'lastSentIso', label: 'Last Sent ISO' },
  { key: 'status',      label: 'Status' },
  { key: 'error',       label: 'Error' },
];

/**** ===================== MENUS ===================== ****/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Calendar & Drive')
      .addItem('Process selected row', 'processSelectedRow')
      .addItem('Install trigger (On form submit)', 'installTrigger')
      .addToUi();

  SpreadsheetApp.getUi()
    .createMenu('Messaging')
      .addItem('Create/Update “On the way” link (selected row)', 'createOrUpdateOnTheWayLinkForRow')
      .addItem('Show Web App URL', 'showWebAppUrl_')
      .addToUi();

  SpreadsheetApp.getUi()
    .createMenu('Diagnostics')
      .addItem('Quick self-check', 'runDiagnostics_')
      .addToUi();
}

/**** ===================== CORE FLOW ===================== ****/
function processSelectedRow() {
  const sheet = SpreadsheetApp.getActive().getActiveSheet();
  ensureColumns_(sheet);
  const row = sheet.getActiveCell().getRow();
  if (row === 1) throw new Error('Select a data row (not the header).');

  const headers = getHeaders_(sheet);
  const rowValues = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
  const data = extractRowData_({ headers, rowValues });

  const validation = validateRowInputs_({ sheet, row, headers, ...data });
  if (!validation.ok) throw new Error('Missing required fields. Highlighted in yellow. ' + validation.message);

  const result = createAssets_({ data });
  writeBack_({ sheet, row, headers, result });
}

function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onFormSubmit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(SPREADSHEET_ID).onFormSubmit().create();
  SpreadsheetApp.getActive().toast('Trigger installed ✔');
}

function onFormSubmit(e) {
  try {
    const sheet = e.range.getSheet();
    ensureColumns_(sheet);

    const row = e.range.getRow();
    const headers = getHeaders_(sheet);
    const rowValues = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
    const data = extractRowData_({ headers, rowValues });

    const validation = validateRowInputs_({ sheet, row, headers, ...data });
    if (!validation.ok) return;

    const result = createAssets_({ data, submissionTimestamp: new Date() });
    writeBack_({ sheet, row, headers, result });
  } catch (err) {
    const sheet = e && e.range ? e.range.getSheet() : SpreadsheetApp.getActiveSheet();
    const row = e && e.range ? e.range.getRow() : null;
    if (row) {
      const headers = getHeaders_(sheet);
      safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.status), '❌ Failed');
      safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.error), String(err));
    }
    throw err;
  }
}

/**** ===================== CREATE EVENT + FOLDER + ATTACHMENTS ===================== ****/
function createAssets_({ data, submissionTimestamp = null }) {
  const { name, address, phone, email, notes, backsplash, removal, sink, firstFloor, attachments } = data;

  // Normalize address (server-side) using your MAPS_API_KEY
  const norm = normalizeAddress_(address);
  const canonicalAddress = norm.formatted || address;
  const shortAddr   = norm.shortStreet || getShortStreet_(address);

  // Schedule for TOMORROW
  const now = submissionTimestamp || new Date();
  const start = new Date(now);
  start.setDate(start.getDate() + 1);
  start.setHours(DEFAULT_START_HOUR, DEFAULT_START_MINUTE, 0, 0);
  const end = new Date(start.getTime() + DEFAULT_DURATION_MIN * 60000);

  // Title: First Last — 123 Maple St — Month YYYY
  const prettyMonth = Utilities.formatDate(now, TZ, 'MMMM yyyy');
  const displayName = `${name} — ${shortAddr} — ${prettyMonth}`;

  // Create Drive folder
  const parent = getFolderByIdOrUrl_(PARENT_FOLDER_ID);
  const folder = parent.createFolder(displayName);

  // Copy attachments (images/PDF) into the folder
  const urlsFromCell = normalizeAttachmentUrls_(attachments);
  const copied = copyAttachmentsIntoFolder_(urlsFromCell, folder, displayName); // {count, names}

  // Nearby measurements (next 2 weeks, top-3)
  const near3 = computeNearestMeasurements_(canonicalAddress, start, 14, 3);

  // Description (clean, spaced)
  const description = buildEventDescription_({
    name, address: canonicalAddress, phone, email, notes, folderUrl: folder.getUrl(),
    backsplash, removal, sink, firstFloor,
    attachmentsCopied: copied,
    nearbyList: near3
  });

  // Create calendar event on Measurements calendar
  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  if (!cal) throw new Error('Measurements calendar not found. Check CALENDAR_ID.');
  const ev  = cal.createEvent(displayName, start, end, { description, location: canonicalAddress });

  // Web URL (Calendar web)
  const eventUrl = makeEventUrl_(CALENDAR_ID, ev.getId());

  return {
    eventId: ev.getId(),
    eventLink: eventUrl,
    folderLink: folder.getUrl(),
    status: '✅ Created'
  };
}

/**** ===================== DESCRIPTION BUILDER ===================== ****/
function buildEventDescription_({ name, address, phone, email, notes, folderUrl, backsplash, removal, sink, firstFloor, attachmentsCopied, nearbyList }) {
  const out = [];

  if (notes) out.push('JOB NOTES', notes, '');

  const details = [];
  if (backsplash) details.push(`Backsplash: ${backsplash}`);
  if (removal)    details.push(`Removal of existing: ${removal}`);
  if (sink)       details.push(`Sink: ${sink}`);
  if (firstFloor) details.push(`First floor: ${firstFloor}`);
  if (details.length) out.push('DETAILS', details.join('\n'), '');

  const contact = [];
  if (address) contact.push(`Address: ${address}`);
  if (phone)   contact.push(`Phone: ${phone}`);
  if (email)   contact.push(`Email: ${email}`);
  if (contact.length) out.push('CONTACT', contact.join('\n'), '');

  if (folderUrl) {
    out.push('📁 CUSTOMER FOLDER (DRIVE)');
    out.push(folderUrl);
    if (attachmentsCopied && attachmentsCopied.count) {
      out.push(`(Files copied: ${attachmentsCopied.count})`);
    }
    out.push('(This is NOT the ETA link / Este NO es el enlace de ETA)', '');
  }

  if (nearbyList && nearbyList.length) {
    out.push('NEARBY MEASUREMENTS (next 2 weeks)');
    nearbyList.forEach(line => out.push('• ' + line));
    out.push('');
  }

  return out.join('\n');
}

/**** ===================== "ON THE WAY" LINK ===================== ****/
function createOrUpdateOnTheWayLinkForRow() {
  const sheet = SpreadsheetApp.getActiveSheet();
  ensureColumns_(sheet);

  const headers = getHeaders_(sheet);
  const row = sheet.getActiveCell().getRow();
  if (row === 1) throw new Error('Select a data row.');

  const get = (pat) => {
    const i = findHeader_(headers, pat);
    return i >= 0 ? String(sheet.getRange(row, i + 1).getValue()).trim() : '';
  };

  const eventId = get(HEADER_PATTERNS.eventId);
  if (!eventId) throw new Error('Missing Event ID.');

  const base = ScriptApp.getService().getUrl();
  if (!/^https?:\/\//i.test(base)) throw new Error('Deploy the Web App first (Messaging → Show Web App URL).');

  // Short launch URL: only eventId; server will look up address/phone/eventLink
  const token = getSecret_('SECRET_TOKEN', null);
  const q = [`eid=${encodeURIComponent(eventId)}`];
  if (token) q.push(`token=${encodeURIComponent(token)}`);
  const launchUrl = `${base}?${q.join('&')}`;

  const markerStartVis   = '--- On The Way ---';   // legacy visible
  const markerEndVis     = '--- End On The Way ---';
  const markerStartInvis = '\u2063OTW-START\u2063'; // invisible
  const markerEndInvis   = '\u2063OTW-END\u2063';

  const labelLine = '🚗 ON THE WAY — SEND ETA TO CUSTOMER / EN CAMINO — ENVÍA LA HORA ESTIMADA AL CLIENTE';
  const clickLine = `👉 TAP THIS TO SEND ETA / TOCA ESTO PARA ENVIAR ETA: ${launchUrl}`;
  const block = [markerStartInvis, labelLine, clickLine, markerEndInvis].join('\n');

  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  const ev  = cal.getEventById(eventId);
  if (!ev) throw new Error('Event not found.');

  let desc = ev.getDescription() || '';
  desc = stripOldOtwBlocks_(desc, markerStartVis, markerEndVis, markerStartInvis, markerEndInvis).trim();
  ev.setDescription((block + '\n\n' + (desc ? desc : '')).trim());

  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.onTheWay), launchUrl);
  SpreadsheetApp.getActive().toast('"On the way" link updated ✔');
}

function showWebAppUrl_() {
  const url = ScriptApp.getService().getUrl() || '(Deploy first: Deploy → New deployment → Web app)';
  SpreadsheetApp.getUi().alert('Web App URL', url, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**** ===================== WEB APP (Confirm + Send + Replies) ===================== ****/
function doGet(e) {
  const tokenProp = getSecret_('SECRET_TOKEN', null);
  const reqToken  = (e.parameter.token || '').trim();
  if (tokenProp && reqToken !== tokenProp) {
    return HtmlService.createHtmlOutput('<h3>Unauthorized</h3>');
  }

  const tmpl = HtmlService.createTemplateFromFile('on_the_way_page');
  
  // Support both simplified (eid) and full parameter approaches
  let eventId, addr, cust, eventLink;
  
  if (e.parameter.eid) {
    // Simplified approach: lookup data by eventId
    eventId = (e.parameter.eid || '').trim();
    const rowData = getRowDataByEventId_(eventId);
    if (!rowData) {
      return HtmlService.createHtmlOutput('<h3>Event not found</h3>');
    }
    addr = rowData.address;
    cust = rowData.phone;
    eventLink = rowData.eventLink || '';
  } else {
    // Original approach: use provided parameters
    eventId = (e.parameter.eventId || '').trim();
    addr = (e.parameter.addr || '').trim();
    cust = (e.parameter.cust || '').trim();
    eventLink = (e.parameter.eventLink || '').trim();
  }

  tmpl.params = {
    eventId,
    addr,
    cust,
    eventLink,
    dupWindowMin: DUP_WINDOW_MIN
  };
  return tmpl.evaluate().setTitle('Confirm: On The Way').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  const p = e.parameter || {};
  if ((p.path || '') === 'twilio') return handleTwilioInbound_(p); // Twilio webhook

  try {
    const eventId    = (p.eventId || '').trim();
    const addr       = (p.addr || '').trim();
    const custPhone  = normalizePhone_(p.cust || '');
    const ownerName  = (p.ownerName || '').trim();
    const ownerPhone = normalizePhone_(p.ownerPhone || '');
    const ownerEmail = (p.ownerEmail || '').trim();
    const lat        = parseFloat(p.lat || 'NaN');
    const lng        = parseFloat(p.lng || 'NaN');
    const eventLink  = (p.eventLink || '').trim();

    if (!eventId || !addr || !custPhone || !ownerPhone) return json_({ ok:false, error:'Missing fields.' });

    // duplicate guard
    const lastSentIso = getLastSentIsoByEventId_(eventId);
    if (lastSentIso && wasSentRecentlyIso_(lastSentIso, DUP_WINDOW_MIN)) {
      return json_({ ok:false, error:`Already sent within ${DUP_WINDOW_MIN} min.` });
    }

    // ETA via Maps service + padding
    let etaText = `~${ETA_PADDING_MIN} min+`;
    try {
      if (!isNaN(lat) && !isNaN(lng)) {
        const dir = Maps.newDirectionFinder()
          .setOrigin(`${lat},${lng}`)
          .setDestination(addr)
          .setMode(Maps.DirectionFinder.Mode.DRIVING)
          .getDirections();
        const secs = dir.routes[0].legs[0].duration.value;
        const totalMin = Math.round(secs/60) + ETA_PADDING_MIN;
        etaText = `${totalMin} min`;
      }
    } catch (_) {}

    // Send SMS to customer (prefers Messaging Service SID if set)
    const body = `Hello! We're on our way. Estimated arrival: ${etaText}.
If you need anything, reply to this message.`;
    const smsOk = sendTwilioSms_(custPhone, body);

    // Update reply routing (last click wins)
    upsertRouting_(custPhone, { ownerName, ownerPhone, ownerEmail, eventId, eventLink });

    // Update the block with owner line
    try {
      const cal = CalendarApp.getCalendarById(CALENDAR_ID);
      const ev  = cal.getEventById(eventId);
      if (ev) {
        let desc = ev.getDescription() || '';

        const markerStartVis   = '--- On The Way ---';
        const markerEndVis     = '--- End On The Way ---';
        const markerStartInvis = '\u2063OTW-START\u2063';
        const markerEndInvis   = '\u2063OTW-END\u2063';

        const labelLine = '🚗 ON THE WAY — SEND ETA TO CUSTOMER / EN CAMINO — ENVÍA LA HORA ESTIMADA AL CLIENTE';
        const clickLineMatch = desc.match(/TAP THIS TO SEND ETA.*$/m);
        const clickLine = clickLineMatch ? clickLineMatch[0] : '';
        const ownerLine = `Replies owner / Propietario de respuestas: ${ownerName} (${ownerPhone})`;

        const newBlock = [markerStartInvis, labelLine, clickLine, ownerLine, markerEndInvis].join('\n');

        desc = stripOldOtwBlocks_(desc, markerStartVis, markerEndVis, markerStartInvis, markerEndInvis).trim();
        ev.setDescription((newBlock + '\n\n' + (desc ? desc : '')).trim());
      }
    } catch (_) {}

    // Email copy to you + installer (if provided)
    try {
      const OWNER_EMAIL = getSecret_('OWNER_EMAIL', 'almagranite59@gmail.com');
      const subject = `On the way → ${custPhone} | ${etaText}`;
      const html = `
        <p><b>Sent to customer:</b> ${custPhone}</p>
        <p><b>ETA:</b> ${etaText}</p>
        ${eventLink ? `<p><b>Event:</b> <a href="${eventLink}">open</a></p>` : ''}
        <p><b>Installer:</b> ${ownerName} (${ownerPhone}) ${ownerEmail ? '&lt;'+ownerEmail+'&gt;' : ''}</p>
        <hr><pre>${body}</pre>`;
      GmailApp.sendEmail(OWNER_EMAIL, subject, body, { htmlBody: html, cc: ownerEmail || undefined });
    } catch (_) {}

    writeSmsStatusByEventId_(eventId, smsOk);
    setRepliesOwnerByEventId_(eventId, `${ownerName} (${ownerPhone})`);

    return json_({ ok:true, eta:etaText, smsOk });
  } catch (err) {
    return json_({ ok:false, error:String(err) });
  }
}

/**** ===================== TWILIO HELPERS ===================== ****/
function sendTwilioSms_(toE164, message) {
  const SID  = getSecret_('TWILIO_ACCOUNT_SID');
  const TOK  = getSecret_('TWILIO_AUTH_TOKEN');
  const FROM = getSecret_('TWILIO_FROM', '');
  const MSID = PropertiesService.getScriptProperties().getProperty('TWILIO_MESSAGING_SERVICE_SID'); // optional MG... SID

  const url = `https://api.twilio.com/2010-04-01/Accounts/${encodeURIComponent(SID)}/Messages.json`;
  const payload = { To: toE164, Body: message };
  if (MSID) payload.MessagingServiceSid = MSID; else payload.From = FROM;

  const resp = UrlFetchApp.fetch(url, {
    method: 'post',
    payload,
    muteHttpExceptions: true,
    headers: { 'Authorization': 'Basic ' + Utilities.base64Encode(`${SID}:${TOK}`) }
  });
  const code = resp.getResponseCode();
  return code >= 200 && code < 300;
}

function handleTwilioInbound_(p) {
  const from = normalizePhone_(p.From || '');
  const to   = normalizePhone_(p.To   || '');
  const body = (p.Body || '').trim();

  const route = findRoutingByCustomer_(from);
  const OWNER_EMAIL = getSecret_('OWNER_EMAIL', 'almagranite59@gmail.com');

  try {
    const subject = `Customer replied (${from})`;
    const html = `
      <p><b>From:</b> ${from}</p>
      <p><b>To (Twilio):</b> ${to}</p>
      ${route?.eventLink ? `<p><b>Event:</b> <a href="${route.eventLink}">open</a></p>` : ''}
      ${route ? `<p><b>Replies owner:</b> ${route.ownerName} (${route.ownerPhone}) ${route.ownerEmail ? '&lt;'+route.ownerEmail+'&gt;' : ''}</p>` : ''}
      <hr><pre>${body}</pre>`;
    GmailApp.sendEmail(OWNER_EMAIL, subject, body, { htmlBody: html, cc: route?.ownerEmail || undefined });
  } catch (_) {}

  if (route?.ownerPhone) {
    const fwd = `Customer (${from}) replied:\n${body}`;
    sendTwilioSms_(route.ownerPhone, fwd);
  }
  return ContentService.createTextOutput('').setMimeType(ContentService.MimeType.TEXT);
}

/**** ===================== REPLY ROUTING SHEET ===================== ****/
const ROUTING_SHEET = 'Reply Routing'; // CustomerPhone | OwnerName | OwnerPhone | OwnerEmail | EventId | EventLink | LastClick

function getRoutingSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(ROUTING_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ROUTING_SHEET);
    sh.getRange(1,1,1,7).setValues([['CustomerPhone','OwnerName','OwnerPhone','OwnerEmail','EventId','EventLink','LastClick']]);
  }
  return sh;
}
function upsertRouting_(customerPhone, { ownerName, ownerPhone, ownerEmail, eventId, eventLink }) {
  const sh = getRoutingSheet_();
  const data = sh.getDataRange().getValues();
  const now = new Date();
  for (let i=1;i<data.length;i++){
    if (normalizePhone_(data[i][0]) === customerPhone) {
      sh.getRange(i+1,2,1,6).setValues([[ownerName, ownerPhone, ownerEmail, eventId, eventLink, now]]);
      return;
    }
  }
  sh.appendRow([customerPhone, ownerName, ownerPhone, ownerEmail, eventId, eventLink, now]);
}
function findRoutingByCustomer_(customerPhone) {
  const sh = getRoutingSheet_();
  const data = sh.getDataRange().getValues();
  for (let i=data.length-1;i>=1;i--){
    if (normalizePhone_(data[i][0]) === customerPhone) {
      return {
        ownerName: data[i][1],
        ownerPhone: normalizePhone_(data[i][2]),
        ownerEmail: data[i][3],
        eventId: data[i][4],
        eventLink: data[i][5]
      };
    }
  }
  return null;
}

/**** ===================== SHEET HELPERS ===================== ****/
function ensureColumns_(sheet) {
  const headers = getHeaders_(sheet);
  let changed = false;
  REQUIRED_COLUMNS.forEach(({key,label}) => {
    if (findHeader_(headers, HEADER_PATTERNS[key]) < 0) {
      headers.push(label);
      changed = true;
    }
  });
  if (changed) sheet.getRange(1,1,1,headers.length).setValues([headers]);
}

function writeBack_({ sheet, row, headers, result }) {
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.eventId),   result.eventId);
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.eventLink), result.eventLink);
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.folderLink),result.folderLink);
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.status),    result.status);
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.error),     '');
}

/**** ===================== GENERAL HELPERS ===================== ****/
function getRowDataByEventId_(eventId) {
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getActiveSheet();
  const headers = getHeaders_(sh);
  const idCol = findHeader_(headers, HEADER_PATTERNS.eventId);
  if (idCol < 0) return null;
  
  const lastRow = sh.getLastRow();
  for (let r = 2; r <= lastRow; r++) {
    if (String(sh.getRange(r, idCol + 1).getValue()) === eventId) {
      const rowValues = sh.getRange(r, 1, 1, headers.length).getValues()[0];
      const data = extractRowData_({ headers, rowValues });
      return {
        address: data.address,
        phone: normalizePhone_(data.phone),
        eventLink: sh.getRange(r, findHeader_(headers, HEADER_PATTERNS.eventLink) + 1).getValue()
      };
    }
  }
  return null;
}

function getHeaders_(sheet) {
  const lastCol = sheet.getLastColumn() || 1;
  const headers = sheet.getRange(1,1,1,lastCol).getValues()[0];
  return headers.map(h => String(h || '').trim());
}
function findHeader_(headers, regexList) {
  for (let i=0;i<headers.length;i++){
    const h = headers[i];
    for (const re of regexList) if (re.test(h)) return i;
  }
  return -1;
}
function safeWriteCell_(sheet, row, colIndex0, value) {
  if (colIndex0 < 0) return;
  sheet.getRange(row, colIndex0 + 1).setValue(value);
}
function extractRowData_({ headers, rowValues }) {
  const pick = (key) => {
    const idx = findHeader_(headers, HEADER_PATTERNS[key]);
    return idx >= 0 ? String(rowValues[idx] || '').toString().trim() : '';
  };
  return {
    name:        pick('name'),
    address:     pick('address'),
    phone:       pick('phone'),
    email:       pick('email'),
    notes:       pick('notes'),
    backsplash:  pick('backsplash'),
    removal:     pick('removal'),
    sink:        pick('sink'),
    firstFloor:  pick('firstFloor'),
    attachments: pick('attachments'),
  };
}
function validateRowInputs_({ sheet, row, headers, name, address, phone, email }) {
  const missing = [];
  const yellow = '#fff3b0';

  const mark = (key) => {
    const idx = findHeader_(headers, HEADER_PATTERNS[key]);
    if (idx >= 0) sheet.getRange(row, idx+1).setBackground(yellow);
  };

  // Required: Name, Address, and (Phone OR Email)
  if (!name)    { missing.push('Name');    mark('name'); }
  if (!address) { missing.push('Address'); mark('address'); }
  if (!phone && !email) { missing.push('Phone or Email'); mark('phone'); mark('email'); }

  return { ok: missing.length === 0, message: missing.join(', ') };
}

function getFolderByIdOrUrl_(idOrUrl) {
  let id = idOrUrl;
  const m = String(idOrUrl).match(/[-\w]{25,}/);
  if (m) id = m[0];
  return DriveApp.getFolderById(id);
}

function normalizeAttachmentUrls_(cell) {
  const s = String(cell || '');
  if (!s) return [];
  return s.split(/[\s,;\n]+/).map(u => u.trim()).filter(Boolean);
}

function copyAttachmentsIntoFolder_(urls, folder, baseName) {
  let count = 0;
  const names = [];
  urls.forEach((u, i) => {
    try {
      const idMatch = u.match(/[-\w]{25,}/);
      if (!idMatch) return;
      const file = DriveApp.getFileById(idMatch[0]);
      const copy = file.makeCopy(`${baseName} - ${file.getName()}`, folder);
      names.push(copy.getName());
      count++;
    } catch (_) {}
  });
  return { count, names };
}

function computeNearestMeasurements_(address, startDate, daysForward, takeN) {
  try {
    const cal = CalendarApp.getCalendarById(CALENDAR_ID);
    const end = new Date(startDate.getTime() + (daysForward * 24 * 3600 * 1000));
    const events = cal.getEvents(startDate, end);
    // For simplicity, we just list the closest by driving minutes from the same address (self ETA is 0).
    // In practice you’d geocode each event’s location and compute distance; here we just return next few.
    return events.slice(0, takeN).map(ev => {
      const when = Utilities.formatDate(ev.getStartTime(), TZ, 'EEE M/d h:mma');
      const loc = ev.getLocation() || '(no location)';
      return `${when} — ${loc}`;
    });
  } catch (_) { return []; }
}

function makeEventUrl_(calendarId, eventId) {
  // Google Calendar event link uses eid = base64_websafe(eventId + " " + calendarId)
  const eid = Utilities.base64EncodeWebSafe(`${eventId} ${calendarId}`);
  return `https://calendar.google.com/calendar/event?eid=${eid}`;
}

function shortenUrl_(url) { return url; } // no shortener configured; return as-is
function makeCalendarSafeLink_(url) { return url; }

function stripOldOtwBlocks_(desc, visStart, visEnd, invStart, invEnd) {
  const re = new RegExp(`${invStart}[\\s\\S]*?${invEnd}`, 'g');
  desc = desc.replace(re, '');
  const re2 = new RegExp(`${visStart}[\\s\\S]*?${visEnd}`, 'g');
  desc = desc.replace(re2, '');
  return desc;
}

function getLastSentIsoByEventId_(eventId) {
  const sh = SpreadsheetApp.getActiveSheet();
  const headers = getHeaders_(sh);
  const idCol = findHeader_(headers, HEADER_PATTERNS.eventId);
  const isoCol = findHeader_(headers, HEADER_PATTERNS.lastSentIso);
  if (idCol < 0 || isoCol < 0) return '';
  const values = sh.getRange(2,1,sh.getLastRow()-1,Math.max(idCol,isoCol)+1).getValues();
  for (let i=0;i<values.length;i++){
    if (String(values[i][idCol]) === eventId) return String(values[i][isoCol] || '');
  }
  return '';
}
function writeSmsStatusByEventId_(eventId, ok) {
  const sh = SpreadsheetApp.getActiveSheet();
  const headers = getHeaders_(sh);
  const idCol = findHeader_(headers, HEADER_PATTERNS.eventId);
  const statusCol = findHeader_(headers, HEADER_PATTERNS.sentStatus);
  const isoCol = findHeader_(headers, HEADER_PATTERNS.lastSentIso);
  if (idCol < 0) return;
  const lastRow = sh.getLastRow();
  for (let r=2;r<=lastRow;r++){
    if (String(sh.getRange(r, idCol+1).getValue()) === eventId) {
      if (statusCol >= 0) sh.getRange(r, statusCol+1).setValue(ok ? '✅ Sent' : '❌ Failed');
      if (isoCol >= 0) sh.getRange(r, isoCol+1).setValue(new Date().toISOString());
      return;
    }
  }
}
function setRepliesOwnerByEventId_(eventId, text) {
  const sh = SpreadsheetApp.getActiveSheet();
  const headers = getHeaders_(sh);
  const idCol = findHeader_(headers, HEADER_PATTERNS.eventId);
  const col = findHeader_(headers, HEADER_PATTERNS.repliesOwner);
  if (idCol < 0 || col < 0) return;
  const lastRow = sh.getLastRow();
  for (let r=2;r<=lastRow;r++){
    if (String(sh.getRange(r, idCol+1).getValue()) === eventId) {
      sh.getRange(r, col+1).setValue(text);
      return;
    }
  }
}
function wasSentRecentlyIso_(iso, windowMin) {
  try {
    const t = new Date(iso).getTime();
    return (Date.now() - t) < windowMin*60*1000;
  } catch(_) { return false; }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function normalizePhone_(raw) {
  let d = String(raw || '').replace(/\D+/g, '');
  if (d.length === 11 && d.startsWith('1')) d = d.slice(1);
  if (d.length === 10) return '+1' + d;
  if (d.length >= 11 && d.startsWith('+')) return '+' + d.replace(/\D+/g,'');
  return d ? '+1' + d : '';
}

function getShortStreet_(full) {
  const s = String(full || '');
  if (!s) return '';
  const first = s.split(',')[0].trim();
  // Enforce "number + street name"
  const m = first.match(/^\s*(\d+\s+.*)$/);
  return m ? m[1].trim() : first;
}

function getSecret_(key, fallback = '') {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  return (v == null || v === '') ? fallback : v;
}

/**** ===================== ADDRESS NORMALIZATION (Geocoding API) ===================== ****/
function normalizeAddress_(raw) {
  const addr = String(raw || '').trim();
  if (!addr) return { ok:false, formatted:addr, shortStreet:addr };

  const key = getSecret_('MAPS_API_KEY', null);
  if (!key) throw new Error('Missing MAPS_API_KEY in Script properties.');

  const url = 'https://maps.googleapis.com/maps/api/geocode/json'
    + '?address=' + encodeURIComponent(addr)
    + '&components=country:US'
    + '&key=' + encodeURIComponent(key);

  const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const data = JSON.parse(resp.getContentText() || '{}');

  if (data.status !== 'OK' || !data.results || !data.results.length) {
    return { ok:false, formatted:addr, shortStreet:getShortStreet_(addr) };
  }

  const r = data.results[0];
  const comps = {};
  (r.address_components || []).forEach(c => (c.types || []).forEach(t => comps[t] = c.long_name));
  const shortStreet = [comps.street_number, comps.route].filter(Boolean).join(' ');

  return { ok:true, formatted: r.formatted_address || addr, shortStreet: shortStreet || getShortStreet_(addr) };
}

/**** ===================== DIAGNOSTICS ===================== ****/
function runDiagnostics_() {
  const props = PropertiesService.getScriptProperties();
  const hasKey = !!props.getProperty('MAPS_API_KEY');
  SpreadsheetApp.getActive().toast(`Diagnostics: MAPS_API_KEY ${hasKey ? '✅ set' : '❌ missing'}`);
}
