// ================================================================
// LEAK GUARD KANBAN — Apps Script Web App
// ================================================================
// Standalone Apps Script project. Independent of sync.gs / wa_admin_bot.gs.
// Reads/writes the LIVE production sheet using HEADER NAMES (immune to
// column-letter shifts).
//
// SETUP (one-time):
//   1. https://script.google.com/home → New Project → Name: "Leak Guard Kanban"
//   2. Replace Code.gs with this file's contents
//   3. Save → Deploy → New deployment → type: Web app
//      - Execute as:   Me
//      - Who has access: Anyone
//   4. Copy the Web app URL → paste into team_kanban.html `WEBAPP_URL`
//   5. After any change here, redeploy: Deploy → Manage deployments → Edit → New version → Deploy
//
// SECURITY:
//   Soft secret in body.secret — must match SHARED_SECRET below.
//   Real auth (Google Sign-In + email allowlist) is v2.
// ================================================================

const LIVE_SHEET_ID = '1FnuiZcOSy5UMQpW81I7qtU6a7NGlnHtJbH2EkVM7PLQ';
const SHEET_NAME    = 'Leak Guard Leads';
const SHARED_SECRET = 'ABC'; // matches team_kanban.html
const N8N_BOOKING_URL = 'https://leakguard.app.n8n.cloud/webhook/lg-booking';
const N8N_WAGROUP_URL = 'https://gate.whapi.cloud/messages/text';
const N8N_RENAME_GROUP_URL = 'https://leakguard.app.n8n.cloud/webhook/lg-rename-group'; // Round 70 — auto-rename WA group on QT-PDF detection
const N8N_QT_READ_URL = 'https://leakguard.app.n8n.cloud/webhook/lg-quotation-read'; // Round 92 — read AutoCount QT total value + sqft by docNo
const WHAPI_TOKEN     = 'tjJeSotqcmnYBfQulcRxcFHHQ8QtDcC5';

// ================================================================
// doPost — single entry point. Routes by body.action.
// ================================================================

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);

    if (body.secret !== SHARED_SECRET) {
      return jsonResponse({status: 'error', message: 'unauthorized'});
    }

    switch (body.action) {
      case 'updateStatus':       return handleUpdateStatus(body);
      case 'updateTag':          return handleUpdateTag(body);
      case 'updateAssignee':     return handleUpdateAssignee(body);
      case 'updateNotes':        return handleUpdateNotes(body);
      case 'updateQuotation':    return handleUpdateQuotation(body);
      case 'archiveLead':        return handleArchive(body);
      case 'restoreLead':        return handleRestore(body);
      case 'sendRescheduleLink': return handleSendReschedule(body);
      case 'createLead':         return handleCreateLead(body);
      case 'expressLead':        return handleExpressLead(body);  // round 106 — express pre-booking intake (upsert by phone)
      case 'resetTestLead':      return handleResetTestLead(body);
      case 'setPending':         return handleSetPending(body);  // round 12 — v2 agent pending-confirmation slot
      case 'bulkMoveStatus':     return handleBulkMoveStatus(body);  // round 32 — kanban bulk move-to-phase
      case 'bulkUpdateAssignee': return handleBulkUpdateAssignee(body);  // round 89 — bulk assign selected cards
      case 'bulkInviteLinks':    return handleBulkInviteLinks(body);  // round 89 — fetch/return WA invite links for selected cards
      case 'callerJobs':         return handleCallerJobs(body);  // round 90 — caller mini-page due list
      case 'logCall':            return handleLogCall(body);     // round 90 — caller logs an outcome
      case 'phaseScanState':     return handlePhaseScanState(body);  // round 134 — phase-scan notes + snooze
      case 'logScanNote':        return handleLogScanNote(body);     // round 134 — phase-scan note / follow-up
      case 'logChaseAct':        return handleLogChaseAct(body);     // round 139 — booking-chase call/book activity log
      case 'chaseReport':        return handleChaseReport(body);     // round 139 — booking-chase daily performance report
      case 'callerReport':       return handleCallerReport(body);  // round 90 — caller performance report
      case 'callerAdmin':        return handleCallerAdmin(body);   // round 141 — admin review: all callers' queues + stats + note history
      case 'opsConfirmQueue':    return handleOpsConfirmQueue(body);   // ops P1 — coordinator: jobs awaiting installation scheduling (ops.gs)
      case 'opsConfirmSave':     return handleOpsConfirmSave(body);    // ops P1 — coordinator confirms date+subcon → QC assign + calendar block (ops.gs)
      case 'opsOnsiteJobs':      return handleOpsOnsiteJobs(body);     // ops P1 — on-site QC team: active jobs (ops.gs)
      case 'opsEditCompletion':  return handleOpsEditCompletion(body); // ops P1 — extend/shorten → reflow check-slots (ops.gs)
      case 'opsMarkCheck':       return handleOpsMarkCheck(body);      // ops P1 — on-site team marks a daily check done (ops.gs)
      case 'qcCalCheck':         return handleQcCalCheck(body);        // ops P1 — diagnostic: can the script see both QC calendars? (ops.gs)
      case 'opsCockpit':         return handleOpsCockpit(body);        // ops P2 — coordinator cockpit: 3-panel snapshot (ops.gs)
      case 'opsSaveAssessment':  return handleOpsSaveAssessment(body); // ops P2 — QC day-1 substrate assessment (ops.gs)
      case 'opsTickPhase':       return handleOpsTickPhase(body);      // ops P2 — tick a WIP phase proof photo (ops.gs)
      case 'opsUploadPhoto':     return handleOpsUploadPhoto(body);    // ops P2 — upload a WIP phase proof photo to Drive + tick (ops.gs)
      case 'opsMarkResponded':   return handleOpsMarkResponded(body);  // ops P2 — defect: coordinator responded (ops.gs)
      case 'opsMarkRepaired':    return handleOpsMarkRepaired(body);   // ops P2 — defect: mark repaired / close (ops.gs)
      case 'opsAlertStaff':      return handleOpsAlertStaff(body);     // ops P2 — defect: Telegram staff about overdue SLA (ops.gs)
      case 'setGroupLink':       return handleSetGroupLink(body);      // ops P2 — manual set site WA group link (ops.gs)
      case 'jtpList':            return handleJtpList(body);           // Job Track Pro P1 — fulfillment job list (ops.gs)
      case 'jtpJob':             return handleJtpJob(body);            // Job Track Pro P1 — one job detail + capture/seed tasks (ops.gs)
      case 'jtpTaskAdd':         return handleJtpTaskAdd(body);        // Job Track Pro P1 — add a task (ops.gs)
      case 'jtpTaskUpdate':      return handleJtpTaskUpdate(body);     // Job Track Pro P1 — patch a task (status/title/due/assignee) (ops.gs)
      case 'jtpTaskDelete':      return handleJtpTaskDelete(body);     // Job Track Pro P1 — delete a task (ops.gs)
      case 'jtpSetStatus':       return handleJtpSetStatus(body);      // Job Track Pro P1 — set job status (writes back to kanban) (ops.gs)
      case 'jtpUploadPhoto':     return handleJtpUploadPhoto(body);    // Job Track Pro P1 — upload a task proof photo to Drive (ops.gs)
      case 'updateLeadDetails':  return handleUpdateLeadDetails(body);  // task 2 — kanban edit-lead modal
      case 'cancelAppointment':  return handleCancelAppointment(body);  // round 45 — SVC -> PSV via kanban appt modal
      case 'bulkLinkGroups':     return handleBulkLinkGroups(body);  // round 48 — bulk-link pre-CRM WA groups
      case 'claimCooldown':      return handleClaimCooldown(body);  // round 54 — atomic check-and-set for v2 link cooldown
      case 'updateStatusByGroup': return handleUpdateStatusByGroup(body);  // round 61 — auto phase-shift from template detection
      case 'addTagByGroup':      return handleAddTagByGroup(body);  // round 63 — auto-tag from template detection
      case 'addTagByPhone':      return handleAddTagByPhone(body);  // round 136 — idempotent tag append by phone (RollTrack "Flag repair")
      case 'setRepairDate':      return handleSetRepairDate(body);  // report link — persist defect/warranty visit date (+team) for the kanban card
      case 'setSiNo':            return handleSetSiNo(body);        // round 137 — set/correct AutoCount SI No by phone (kanban badge)
      case 'addPaymentVerification':   return handleAddPaymentVerification(body);  // round 64 — payment-noted template
      case 'clearPaymentVerification': return handleClearPaymentVerification(body);  // round 64 — account tick verify
      case 'updateLastAdminMsg': return handleUpdateLastAdminMsg(body);  // round 68 — admin-msg capture from Parse & Route
      case 'nextSeNumber':       return handleNextSeNumber(body);  // round 71 — atomic SE-MMYY-NNN counter for Estimation Builder
      case 'uploadEstimationPhoto': return handleUploadEstimationPhoto(body);  // round 72 — Drive upload from Estimation Builder
      case 'login':              return handleLogin(body);  // round 76 — kanban login gate (Users tab)
      case 'staffJobs':          return handleStaffJobs(body);  // round 76 phase 2/3 — staff assigned + repair cards
      case 'staffCommand':       return handleStaffCommand(body);  // round 76 phase 3 — WA -myjobs/-pending text command
      case 'createUser':         return handleCreateUser(body);  // round 80 — admin Manage Staff panel
      case 'listUsers':          return handleListUsers(body);   // round 80 — roster + assignee picker source
      case 'saveEstimation':     return handleSaveEstimation(body);  // round 83 — persist SE summary (autocount.gs)
      case 'syncAutocount':      return handleSyncAutocount(body);   // round 83 — AutoCount QT + group rename + value tag (autocount.gs)
      case 'uploadEstimationPdf': return handleUploadEstimationPdf(body);  // round 83.3 — archive SE PDF to Drive (autocount.gs)
      case 'loadEstimation':     return handleLoadEstimation(body);  // round 120 — reload full editable state to amend an SE (autocount.gs)
      case 'fetchEstimationPhoto': return handleFetchEstimationPhoto(body);  // round 120 — re-hydrate a Drive photo as base64 (autocount.gs)
      case 'listEstimations':    return handleListEstimations(body);  // round 121 — lead's estimations for the amend picker (autocount.gs)
      case 'linkQt':             return handleLinkQt(body);  // round 93 — link an existing AutoCount QT to a card (autocount.gs)
      case 'adminScan':          return handleAdminScan(body);  // round 85 — phase-scan violation board
      case 'salesReport':        return handleSalesReport(body);  // round 86 — sales scoreboard + weekly meeting agenda
      case 'adReport':           return handleAdReport(body);  // round 110 — job cards per Ad ID by funnel phase
      case 'ping':               return jsonResponse({status: 'ok', pong: new Date().toISOString()});
      default:
        return jsonResponse({status: 'error', message: 'unknown action: ' + body.action});
    }
  } catch (err) {
    Logger.log('doPost error: ' + err.toString());
    return jsonResponse({status: 'error', message: err.toString()});
  }
}

// ================================================================
// Helpers
// ================================================================

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  return SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(SHEET_NAME);
}

// Returns {headers: string[], colByName: {name -> 1-based col index}}
function getHeaders(sheet) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(function(h) { return String(h || '').trim(); });
  const colByName = {};
  for (let i = 0; i < headers.length; i++) {
    if (headers[i]) colByName[headers[i]] = i + 1;
  }
  return {headers: headers, colByName: colByName};
}

// Find lead row by phone (Phone column). Returns 1-based row number, or null.
function findRowByPhone(sheet, phone) {
  if (!phone) return null;
  const target = String(phone).trim();
  const last8 = target.length >= 8 ? target.slice(-8) : target;

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const phoneCol = headers.indexOf('Phone');
  if (phoneCol === -1) return null;

  // Round 136 — exact match must win globally, not just within its own row.
  // The old single pass returned a last-8 SUFFIX match on an earlier row before
  // ever reaching an EXACT match on a later row, so even a byte-exact phone
  // wasn't guaranteed the right lead (a real hazard on write paths — tagging /
  // status moves on the wrong customer). Two passes: exact wins immediately;
  // the first suffix match is only a fallback when no exact row exists.
  let fallback = null;
  for (let i = 1; i < data.length; i++) {
    const cell = String(data[i][phoneCol] || '').trim();
    if (cell === target) return i + 1;
    if (fallback === null && cell.length >= 8 && cell.endsWith(last8)) fallback = i + 1;
  }
  return fallback;
}

// Centralized cell update by header name
function setCellByHeader(sheet, rowNum, headerName, value) {
  const h = getHeaders(sheet);
  const col = h.colByName[headerName];
  if (!col) throw new Error('Header not found: ' + headerName);
  sheet.getRange(rowNum, col).setValue(value);
}

// Round 79.2 — when a lead enters a follow-up-relevant phase (PSV or QS)
// from a DIFFERENT prior phase, reset the LG - Follow Up cadence so the
// next phase gets a fresh 5h / 1d / 3d / 7d nudge sequence. Without this
// the count "carries over" from the prior phase and the new-phase
// cadence is much slower than intended. Called by every handler that
// mutates the Status column. Returns true if a reset actually fired.
const _FU_RESET_PHASES = ['Pending Site Visit', 'Quotation Sent'];
function _resetFuCadenceIfPhaseChanged(sheet, rowNum, prevStatus, newStatus) {
  if (_FU_RESET_PHASES.indexOf(newStatus) === -1) return false;
  if (String(prevStatus || '').trim() === String(newStatus || '').trim()) return false;
  const h = getHeaders(sheet);
  const fuCountCol = h.colByName['Follow Up Count (AK)'];
  const fuAtCol    = h.colByName['Last Follow Up At (AL)'];
  if (fuCountCol) sheet.getRange(rowNum, fuCountCol).setValue(0);
  if (fuAtCol)    sheet.getRange(rowNum, fuAtCol).setValue('');
  return true;
}

// ================================================================
// Round 90 — caller (telesales) round-robin on Quotation Sent
// ================================================================
const CALLERS = ['Alvin', 'Ken'];          // round-robin call agents
const CALL_DELAY_DAYS = 2;                  // first call due = QS entry + 2 days
// Round 90.1 — phases the caller may move an Accepted card to (everything
// after Quotation Sent). First entry is the default if none/invalid given.
// Round 91 — canonical back-half order: I.Date → Downpayment → Job In Progress
// → Pending Balance (matches the kanban columns; fixes the old reversed order
// that blocked the I.Date→Downpayment auto-template shift).
const ACCEPT_PHASES = ['Pending I.Date', 'I.Date Confirmed', 'Pending Downpayment',
  'Job In Progress', 'Pending Balance', 'Job Complete', 'Receipt Sent', 'Completed'];

// Atomic round-robin: returns the next caller name, alternating globally
// regardless of which salesperson attended. Pointer in Script Properties.
function _nextCaller() {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(5000); } catch (_e) { /* fall through, best-effort */ }
  try {
    const props = PropertiesService.getScriptProperties();
    let idx = Number(props.getProperty('callerRrIdx') || 0);
    const caller = CALLERS[idx % CALLERS.length];
    props.setProperty('callerRrIdx', String((idx + 1) % CALLERS.length));
    return caller;
  } finally {
    try { lock.releaseLock(); } catch (_e) {}
  }
}

// today + n days as YYYY-MM-DD (MYT).
function _mytDatePlus(days) {
  const m = new Date(Date.now() + 8 * 60 * 60 * 1000 + (days || 0) * 86400000);
  return m.getUTCFullYear() + '-' +
    String(m.getUTCMonth() + 1).padStart(2, '0') + '-' +
    String(m.getUTCDate()).padStart(2, '0');
}

// Hook: assign a caller + first-call date when a card enters Quotation Sent.
// Idempotent — only fires on the transition into QS and only if no Caller yet.
// Called at the same sites as _resetFuCadenceIfPhaseChanged.
function _assignCallerOnQuotationSent(sheet, rowNum, prevStatus, newStatus) {
  if (String(newStatus || '').trim() !== 'Quotation Sent') return false;
  if (String(prevStatus || '').trim() === 'Quotation Sent') return false;
  const h = getHeaders(sheet);
  const callerCol = h.colByName['Caller'];
  if (!callerCol) return false; // columns not bootstrapped yet
  const existing = String(sheet.getRange(rowNum, callerCol).getValue() || '').trim();
  if (existing) return false;
  const caller = _nextCaller();
  try { setCellByHeader(sheet, rowNum, 'Caller', caller); } catch (_e) {}
  try { setCellByHeader(sheet, rowNum, 'Next Call Date', _mytDatePlus(CALL_DELAY_DAYS)); } catch (_e) {}
  try { setCellByHeader(sheet, rowNum, 'Call Outcome', ''); } catch (_e) {}
  try { setCellByHeader(sheet, rowNum, 'Call Count', 0); } catch (_e) {}
  return true;
}

// Round 70 — compute the new group name when a QT-MMYY-NNN PDF is detected.
// - Strips a leading SV-/SVJB- booking prefix
// - If a QT-MMYY-NNN[/NNN...] prefix already exists with the same MMYY,
//   slash-appends NNN; if NNN is already present, returns null (no-op)
// - Otherwise prepends QT-MMYY-NNN
function _buildQtGroupName(currentName, qtCode) {
  if (!/^\d{4}-\d{3}$/.test(String(qtCode || ''))) return null;
  const mmyy = qtCode.slice(0, 4);
  const nnn  = qtCode.slice(5);
  const work = String(currentName || '').replace(/^(SV|SVJB)-\d{4}-\d{3}\s*/i, '').trim();
  const m = work.match(/^(?:QT-)?(\d{4})-([\d\/]+)\b(.*)$/i);
  if (m) {
    const exMmyy = m[1];
    const exCodes = m[2].split('/').filter(function(s) { return s; });
    const tail = (m[3] || '').replace(/^\s+/, ' ');
    if (exMmyy === mmyy) {
      if (exCodes.indexOf(nnn) !== -1) return null;
      exCodes.push(nnn);
      return ('QT-' + mmyy + '-' + exCodes.join('/') + (tail ? ' ' + tail.trim() : '')).trim();
    }
    return ('QT-' + exMmyy + '-' + exCodes.join('/') + '/' + mmyy + '-' + nnn + (tail ? ' ' + tail.trim() : '')).trim();
  }
  return ('QT-' + mmyy + '-' + nnn + (work ? ' ' + work : '')).trim();
}

// Round 82 — compute the new group name when an SI-MMYY-NNN invoice PDF is detected.
// Mirrors _buildQtGroupName but uses the SI- prefix and preserves any existing QT- prefix.
function _buildSiGroupName(currentName, siCode) {
  if (!/^\d{4}-\d{3}$/.test(String(siCode || ''))) return null;
  var mmyy = siCode.slice(0, 4);
  var nnn  = siCode.slice(5);
  var work = String(currentName || '').trim();
  // Check if an SI- prefix already exists
  var m = work.match(/^(.*?\s)?SI-(\d{4})-([\d\/]+)\b(.*)$/i);
  if (m) {
    var before  = (m[1] || '').trim();
    var exMmyy  = m[2];
    var exCodes = m[3].split('/').filter(function(s) { return s; });
    var tail    = (m[4] || '').trim();
    if (exMmyy === mmyy) {
      if (exCodes.indexOf(nnn) !== -1) return null; // already present
      exCodes.push(nnn);
      return ((before ? before + ' ' : '') + 'SI-' + mmyy + '-' + exCodes.join('/') + (tail ? ' ' + tail : '')).trim();
    }
    // Different MMYY — slash-append
    return ((before ? before + ' ' : '') + 'SI-' + exMmyy + '-' + exCodes.join('/') + '/' + mmyy + '-' + nnn + (tail ? ' ' + tail : '')).trim();
  }
  // No existing SI- prefix — append SI-MMYY-NNN at the end
  return (work + ' SI-' + mmyy + '-' + nnn).trim();
}

// Round 137 — normalize an SI invoice number to the canonical AutoCount form
// SI-MMYY-NNN. Mirrors handleLinkQt's QT rule exactly (uppercase, strip spaces,
// accept the bare "MMYY-NNN", prefix it, reject anything else). AutoCount doc
// numbers are uniformly PREFIX-MMYY-NNN (verified: all live QT numbers match),
// so a non-matching entry is a typo, not a valid invoice. Returns '' on invalid.
function _normSiNo(raw) {
  var v = String(raw == null ? '' : raw).trim().toUpperCase().replace(/\s+/g, '');
  if (!v) return '';
  if (/^\d{4}-\d{3}$/.test(v)) v = 'SI-' + v;
  return /^SI-\d{4}-\d{3}$/.test(v) ? v : '';
}

// Capture the AutoCount invoice (SI) number when a card is set to Pending
// Balance. Protocol: proformas run through the job, then ONE real invoice is
// raised at the end. Typed via the kanban prompt (the WA bot that detected the
// PDF is gone). Fires on ANY update where newStatus is Pending Balance — NOT
// gated on prevStatus — so a correction re-submitted on an already-Balance card
// still lands; the non-empty guard means a skip never overwrites an existing
// number with blank. A blank 'AutoCount SI No' on a Pending Balance card is a
// deliberate signal (invoice not recorded, or card moved early). Safe no-op if
// the column isn't bootstrapped yet. Returns {status, value}:
//   'na' (not Pending Balance) | 'blank' (skipped) | 'invalid' (typo, not written)
//   | 'ok' (written, value = normalized) | 'error' (write failed).
function _captureSiNo(sheet, rowNum, newStatus, siNo) {
  if (newStatus !== 'Pending Balance') return { status: 'na', value: '' };
  var raw = String(siNo == null ? '' : siNo).trim();
  if (!raw) return { status: 'blank', value: '' };
  var v = _normSiNo(raw);
  if (!v) return { status: 'invalid', value: '' };
  try { setCellByHeader(sheet, rowNum, 'AutoCount SI No', v); return { status: 'ok', value: v }; }
  catch (_e) { return { status: 'error', value: '' }; }
}

// action 'setSiNo' — set / correct / clear the AutoCount SI No on a lead by
// phone WITHOUT touching Status or Status Changed At (editing the invoice #
// must not reset the phase clock the payment reminders key on). Used by the
// clickable SI badge on Pending Balance cards, and to fix a rejected typo or
// fill in the number after the Round-65 auto-jump. Normalizes to SI-MMYY-NNN;
// an empty siNo explicitly clears the cell. body: {action, secret, phone, siNo}
function handleSetSiNo(body) {
  var phone = String(body.phone || '').trim();
  if (!phone) return jsonResponse({status: 'error', message: 'phone required'});
  var sheet = getSheet();
  var row = findRowByPhone(sheet, phone);
  if (!row) return jsonResponse({status: 'error', message: 'lead not found', phone: phone});
  var raw = String(body.siNo == null ? '' : body.siNo).trim();
  if (!raw) {
    try { setCellByHeader(sheet, row, 'AutoCount SI No', ''); } catch (_e) {}
    return jsonResponse({status: 'ok', siNoStatus: 'blank', siNo: ''});
  }
  var v = _normSiNo(raw);
  if (!v) return jsonResponse({status: 'ok', siNoStatus: 'invalid', siNo: ''});
  try { setCellByHeader(sheet, row, 'AutoCount SI No', v); }
  catch (_e) { return jsonResponse({status: 'error', message: 'write failed (column missing?)'}); }
  return jsonResponse({status: 'ok', siNoStatus: 'ok', siNo: v});
}

// ================================================================
// Action handlers
// ================================================================

function handleUpdateStatus(body) {
  // body: {action, phone, status, changedBy, secret, siNo?}
  const sheet = getSheet();
  const rowNum = findRowByPhone(sheet, body.phone);
  if (!rowNum) return jsonResponse({status: 'error', message: 'lead not found'});

  const h = getHeaders(sheet);
  const statusCol    = h.colByName['Status'];
  const changedAt    = h.colByName['Status Changed At'];
  const changedBy    = h.colByName['Changed By'];

  if (!statusCol) return jsonResponse({status: 'error', message: 'Status column not found'});

  // Round 79.2 — capture prior status BEFORE the write so the FU
  // cadence reset can compare prev vs new.
  const prevStatus = String(sheet.getRange(rowNum, statusCol).getValue() || '').trim();

  sheet.getRange(rowNum, statusCol).setValue(body.status);
  if (changedAt) sheet.getRange(rowNum, changedAt).setValue(new Date().toISOString());
  if (changedBy) sheet.getRange(rowNum, changedBy).setValue(body.changedBy || 'Kanban');

  const fuReset = _resetFuCadenceIfPhaseChanged(sheet, rowNum, prevStatus, body.status);
  _assignCallerOnQuotationSent(sheet, rowNum, prevStatus, body.status);  // round 90
  const _si = _captureSiNo(sheet, rowNum, body.status, body.siNo);  // round 137

  return jsonResponse({status: 'ok', rowNum: rowNum, fuReset: fuReset, siNoStatus: _si.status, siNo: _si.value});
}

function handleUpdateTag(body) {
  // body: {phone, tags, secret}  — tags is comma-separated string
  const sheet = getSheet();
  const rowNum = findRowByPhone(sheet, body.phone);
  if (!rowNum) return jsonResponse({status: 'error', message: 'lead not found'});

  setCellByHeader(sheet, rowNum, 'Tags', body.tags || '');
  return jsonResponse({status: 'ok'});
}

function handleUpdateAssignee(body) {
  // body: {phone, assignee, secret}
  const sheet = getSheet();
  const rowNum = findRowByPhone(sheet, body.phone);
  if (!rowNum) return jsonResponse({status: 'error', message: 'lead not found'});

  setCellByHeader(sheet, rowNum, 'Assigned To', body.assignee || '');
  return jsonResponse({status: 'ok'});
}

function handleUpdateNotes(body) {
  // body: {phone, notes, secret}
  const sheet = getSheet();
  const rowNum = findRowByPhone(sheet, body.phone);
  if (!rowNum) return jsonResponse({status: 'error', message: 'lead not found'});

  setCellByHeader(sheet, rowNum, 'Notes', body.notes || '');
  return jsonResponse({status: 'ok'});
}

// Round 71 — atomic SE-MMYY-NNN counter for the Estimation Builder.
// Estimations live outside AutoCount; this handler owns the numbering.
// Resets count to 1 on MMYY rollover. Uses LockService for atomicity.
function handleNextSeNumber(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const sheet = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName('Counters');
    if (!sheet) return jsonResponse({status: 'error', message: 'Counters sheet missing — run bootstrapCountersSheet() once from the editor'});
    const data = sheet.getDataRange().getValues();
    let rowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0] || '').trim().toUpperCase() === 'SE') { rowIdx = i; break; }
    }
    if (rowIdx < 0) return jsonResponse({status: 'error', message: 'SE row missing in Counters — run bootstrapCountersSheet()'});
    // MYT-correct MMYY (CLAUDE.md gotcha #3 idiom — extract via getUTC* only)
    const mytNow = new Date(Date.now() + 8 * 60 * 60 * 1000);
    const mmyy = String(mytNow.getUTCMonth() + 1).padStart(2, '0') + String(mytNow.getUTCFullYear()).slice(-2);
    // Round 83.5 — pad on read: Sheets stores '0626' as the NUMBER 626, so the
    // raw comparison never matched and the counter reset to 1 on EVERY call
    // (every SE since Round 71 was -001). padStart restores the leading zero.
    const sheetMmyy = String(data[rowIdx][1] || '').trim().padStart(4, '0');
    let count = Number(data[rowIdx][2] || 0);
    if (sheetMmyy !== mmyy) count = 0;
    count = count + 1;
    // setNumberFormat('@') forces the cell to text so future writes keep '0726' etc.
    sheet.getRange(rowIdx + 1, 2).setNumberFormat('@').setValue(mmyy);
    sheet.getRange(rowIdx + 1, 3).setValue(count);
    const docNo = 'SE-' + mmyy + '-' + String(count).padStart(3, '0');
    return jsonResponse({status: 'ok', docNo: docNo});
  } finally {
    lock.releaseLock();
  }
}

function handleUpdateQuotation(body) {
  // body: {phone, quotation, secret}
  const sheet = getSheet();
  const rowNum = findRowByPhone(sheet, body.phone);
  if (!rowNum) return jsonResponse({status: 'error', message: 'lead not found'});

  setCellByHeader(sheet, rowNum, 'Quotation (RM)', body.quotation || '');
  return jsonResponse({status: 'ok'});
}

// ================================================================
// Round 61 — phase shift by Group ID (called from WA Receiver template detect)
// ================================================================
// WA Receiver detects admin template messages in groups and fires this handler
// to flip the phase, audit Changed By, and DM the main admin a confirmation.
// Idempotent: if the row is already at the target status, the inner
// handleUpdateStatus is a no-op and the admin DM is skipped.

function handleUpdateStatusByGroup(body) {
  // body: {action, secret, groupId, status, changedBy?, notifyAdmin?}
  if (!body.groupId || !body.status) {
    return jsonResponse({status: 'error', message: 'groupId and status required'});
  }
  const sheet = getSheet();
  const headers = getHeaders(sheet);
  const groupIdCol = headers.colByName['Group ID (AB)'];
  const phoneCol   = headers.colByName['Phone'];
  const nameCol    = headers.colByName['Name'];
  const gnameCol   = headers.colByName['Group Name (AE)'];
  const statusCol  = headers.colByName['Status'];
  if (!groupIdCol || !phoneCol) {
    return jsonResponse({status: 'error', message: 'required columns missing'});
  }

  const data = sheet.getDataRange().getValues();
  const target = String(body.groupId).trim();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][groupIdCol - 1] || '').trim() !== target) continue;
    const phone     = String(data[i][phoneCol  - 1] || '').trim();
    const name      = nameCol  ? String(data[i][nameCol  - 1] || '').trim() : '';
    const groupName = gnameCol ? String(data[i][gnameCol - 1] || '').trim() : '';
    const prevStatus = statusCol ? String(data[i][statusCol - 1] || '').trim() : '';

    // Round 70: if Parse & Route attached a QT code (Round 70 n8n patch),
    // rebuild Group Name (AE) with "QT-MMYY-NNN" prefix (slash-append on
    // subsequent QTs) and push the new subject to the live WA group via
    // lg-rename-group. Runs BEFORE the regression guard so a revised QT
    // sent to a card already past QS still updates the group name even
    // when the status shift itself is blocked.
    if (body.qtCode && /^\d{4}-\d{3}$/.test(body.qtCode)) {
      const newName = _buildQtGroupName(groupName, body.qtCode);
      if (newName && newName !== groupName) {
        const rowNum = i + 1;
        try { setCellByHeader(sheet, rowNum, 'Group Name (AE)', newName); } catch (_e) {}
        try {
          UrlFetchApp.fetch(N8N_RENAME_GROUP_URL, {
            method: 'post',
            contentType: 'application/json',
            payload: JSON.stringify({secret: SHARED_SECRET, groupId: target, newGroupName: newName}),
            muteHttpExceptions: true,
          });
        } catch (_e) { /* best-effort; CRM is source of truth either way */ }
      }

      // Round 92 — also pull the AutoCount quotation's total value + total
      // sqft (for QTs created manually in AutoCount, not via the estimation
      // builder) and record them on the card, mirroring autocount.gs. Reads
      // via the lg-quotation-read webhook (creds live in n8n). Best-effort;
      // a docNo not found in AutoCount just leaves the columns untouched.
      try {
        const _qtRow = i + 1;
        const _docNo = 'QT-' + body.qtCode;
        const _resp = UrlFetchApp.fetch(N8N_QT_READ_URL, {
          method: 'post',
          contentType: 'application/json',
          payload: JSON.stringify({docNo: _docNo}),
          muteHttpExceptions: true,
        });
        if (_resp.getResponseCode() === 200) {
          const _d = JSON.parse(_resp.getContentText());
          if (_d && _d.success) {
            try { setCellByHeader(sheet, _qtRow, 'AutoCount QT No', _docNo); } catch (_e) {}
            if (_d.total)    { try { setCellByHeader(sheet, _qtRow, 'Quotation (RM)', _d.total); } catch (_e) {} }
            if (_d.totalSqft) { try { setCellByHeader(sheet, _qtRow, 'Total Sqft', _d.totalSqft); } catch (_e) {} }
            // Round 92.1 — also add/refresh the value tag so the card shows
            // "RM<v> · <s>sqft" (matches the estimation-builder path in
            // autocount.gs _applyCrmSideEffects — same format for the filter).
            if (_d.total) {
              try {
                const _tagsCol = headers.colByName['Tags'];
                if (_tagsCol) {
                  const _newTag = 'RM' + Math.round(_d.total) + ' · ' + Math.round(_d.totalSqft || 0) + 'sqft';
                  const _cur = String(sheet.getRange(_qtRow, _tagsCol).getValue() || '').trim();
                  const _list = _cur.split(',').map(function(t){ return t.trim(); })
                    .filter(function(t){ return t && !/^RM\d.*sqft$/i.test(t); });
                  _list.push(_newTag);
                  sheet.getRange(_qtRow, _tagsCol).setValue(_list.join(','));
                }
              } catch (_e) {}
            }
          }
        }
      } catch (_e) { /* best-effort; phase shift + rename already done */ }
    }

    // Round 82: if Parse & Route attached an SI code (invoice PDF detected),
    // append SI-MMYY-NNN to Group Name (AE) and push rename to WA group.
    // Runs before the regression guard so the group name updates even if the
    // status shift itself is blocked.
    if (body.siCode && /^\d{4}-\d{3}$/.test(body.siCode)) {
      var siName = _buildSiGroupName(groupName, body.siCode);
      if (siName && siName !== groupName) {
        var siRow = i + 1;
        try { setCellByHeader(sheet, siRow, 'Group Name (AE)', siName); } catch (_e) {}
        // Round 137 — same field + same canonical SI-MMYY-NNN form the manual
        // Pending Balance prompt writes (body.siCode is the bare guarded code),
        // so a future passive detector and the manual path share one format.
        try { setCellByHeader(sheet, siRow, 'AutoCount SI No', 'SI-' + body.siCode); } catch (_e) {}
        try {
          UrlFetchApp.fetch(N8N_RENAME_GROUP_URL, {
            method: 'post',
            contentType: 'application/json',
            payload: JSON.stringify({secret: SHARED_SECRET, groupId: target, newGroupName: siName}),
            muteHttpExceptions: true,
          });
        } catch (_e) { /* best-effort */ }
      }
    }

    // Round 69: refuse auto-template shifts that would regress a card backward
    // in the funnel. Prevents re-sent quotation PDFs (and accidental template
    // re-sends) from pulling Pending Downpayment / Balance / Completed cards
    // back to an earlier phase. Manual kanban clicks (changedBy='Kanban') are
    // unaffected; only calls tagged 'Auto-Template:*' from Parse & Route gate.
    if (String(body.changedBy || '').indexOf('Auto-Template') === 0) {
      // Round 91 — I.Date before Downpayment so the I.Date→Downpayment
      // template shift counts as forward (allowed), not a regression.
      const _funnel = ['New Lead','Pending Invitation','Pending Site Visit',
                       'Site Visit Confirmed','Pending QT','Quotation Sent',
                       'Pending I.Date','I.Date Confirmed','Pending Downpayment',
                       'Job In Progress','Pending Balance','Job Complete',
                       'Receipt Sent','Completed'];
      const _cur = _funnel.indexOf(prevStatus);
      const _tgt = _funnel.indexOf(body.status);
      if (_cur >= 0 && _tgt >= 0 && _tgt < _cur) {
        return jsonResponse({status: 'ignored',
                             reason: 'auto-template regression blocked',
                             prev: prevStatus, attempted: body.status});
      }
    }

    // Delegate to existing handleUpdateStatus — inherits Round 58 CAPI fan-out,
    // Status Changed At update, Changed By audit, prev-status snapshot.
    const result = handleUpdateStatus({
      action: 'updateStatus',
      phone: phone,
      status: body.status,
      changedBy: body.changedBy || 'Auto-Template'
    });

    // Round 64: when shifting INTO Completed (via the Google review template),
    // defensively clear pending_verification — by this point payment is settled
    // so the account-team queue should drop this row.
    if (body.status === 'Completed' && prevStatus !== 'Completed') {
      const rowNum = i + 1;
      const tagsColX = headers.colByName['Tags'];
      if (tagsColX) {
        const cur = String(data[i][tagsColX - 1] || '').trim();
        const cleaned = cur.split(',').map(function(t){ return t.trim(); }).filter(function(t){ return t && t !== 'pending_verification'; }).join(',');
        if (cleaned !== cur) {
          setCellByHeader(sheet, rowNum, 'Tags', cleaned);
          try { setCellByHeader(sheet, rowNum, 'Verification Amount', ''); } catch (_e) {}
          try { setCellByHeader(sheet, rowNum, 'Verification Date', ''); } catch (_e) {}
        }
      }
    }

    // Round 61.1: reset FU clock so LG-Follow Up doesn't fire moments after a
    // template-triggered phase change. Admin's template message is itself the
    // outbound communication — LG-Follow Up should start its window from now.
    // Touches: Last Bot Msg Time (AD), Last Follow Up At (AL), Follow Up Count (AK).
    if (prevStatus !== body.status) {
      const rowNum = i + 1;
      const nowIso = new Date().toISOString();
      try { setCellByHeader(sheet, rowNum, 'Last Bot Msg Time (AD)', nowIso); } catch (_e) {}
      try { setCellByHeader(sheet, rowNum, 'Last Follow Up At (AL)', nowIso); } catch (_e) {}
      try { setCellByHeader(sheet, rowNum, 'Follow Up Count (AK)', 0); } catch (_e) {}
    }

    // Round 62: admin DM disabled per user directive ("stop all notification msg
    // that will send back to admin"). To re-enable, restore the block below.
    // if (body.notifyAdmin !== false && prevStatus !== body.status) {
    //   try {
    //     UrlFetchApp.fetch(N8N_WAGROUP_URL, {
    //       method: 'post',
    //       contentType: 'application/json',
    //       headers: {'Authorization': 'Bearer ' + WHAPI_TOKEN},
    //       payload: JSON.stringify({
    //         to: '60183639321',  // main admin
    //         body: '✓ Auto-shifted ' + (groupName || ('group ' + target)) +
    //               '\n  ' + prevStatus + ' → ' + body.status +
    //               '\n  (template detected from ' + (body.changedBy || 'staff') + ')',
    //         typing_time: 0
    //       }),
    //       muteHttpExceptions: true
    //     });
    //   } catch (_e) { /* best-effort */ }
    // }

    return result;
  }
  return jsonResponse({status: 'error', message: 'group not found', groupId: target});
}

// ================================================================
// Round 63 — append a tag to a row by Group ID (called from WA Receiver
// template detection — currently used for the 'repair' tag fired by the
// senior-inspection-team callback template).
// ================================================================
// Idempotent: if the tag is already present in the comma-separated Tags
// cell, it's not added again (no duplicate). Returns the final tag list
// so the caller can audit if needed.

function handleAddTagByGroup(body) {
  // body: {action, secret, groupId, tag, changedBy?}
  if (!body.groupId || !body.tag) {
    return jsonResponse({status: 'error', message: 'groupId and tag required'});
  }
  const sheet = getSheet();
  const headers = getHeaders(sheet);
  const groupIdCol = headers.colByName['Group ID (AB)'];
  const tagsCol    = headers.colByName['Tags'];
  if (!groupIdCol || !tagsCol) {
    return jsonResponse({status: 'error', message: 'required columns missing'});
  }

  const data = sheet.getDataRange().getValues();
  const target = String(body.groupId).trim();
  const newTag = String(body.tag).trim();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][groupIdCol - 1] || '').trim() !== target) continue;
    const rowNum = i + 1;
    const existing = String(data[i][tagsCol - 1] || '').trim();
    const tagList = existing.split(',').map(function(t){ return t.trim(); }).filter(function(t){ return t; });
    let added = false;
    if (tagList.indexOf(newTag) === -1) {
      tagList.push(newTag);
      setCellByHeader(sheet, rowNum, 'Tags', tagList.join(','));
      added = true;
    }
    return jsonResponse({status: 'ok', rowNum: rowNum, tags: tagList.join(','), added: added});
  }
  return jsonResponse({status: 'error', message: 'group not found', groupId: target});
}

// ================================================================
// Round 136 — append a tag to a lead by PHONE (idempotent). Mirror of
// handleAddTagByGroup for callers that only have the phone — e.g. the
// RollTrack "Flag repair" control: the superior who finds repairs approves
// in RollTrack and never touches the kanban/WA group, so group ID isn't
// available there. Read-modify-write PRESERVES existing tags; unlike
// handleUpdateTag (which overwrites the whole Tags cell) it can't clobber a
// concurrent kanban tag edit. Phone resolves via findRowByPhone (digit-norm
// + last-8 fallback), so 60-prefixed / 0-prefixed variants all match.
// ================================================================
function handleAddTagByPhone(body) {
  // body: {action, secret, phone, tag, changedBy?}
  const phone  = String(body.phone || '').trim();
  const newTag = String(body.tag || '').trim();
  if (!phone || !newTag) {
    return jsonResponse({status: 'error', message: 'phone and tag required'});
  }
  const sheet = getSheet();
  const row = findRowByPhone(sheet, phone);
  if (!row) return jsonResponse({status: 'error', message: 'lead not found', phone: phone});
  const h = getHeaders(sheet);
  const tagsCol = h.colByName['Tags'];
  if (!tagsCol) return jsonResponse({status: 'error', message: 'Tags column missing'});

  // Round 136 — serialise the read-modify-write so two concurrent tag appends
  // (e.g. this + the WA-template addTagByGroup) can't lose one. NOTE: this does
  // NOT protect against the kanban's handleUpdateTag, which overwrites the whole
  // Tags cell with a client-computed list — see the residual-race note there.
  const lock = LockService.getScriptLock();
  try { lock.waitLock(5000); } catch (_e) { /* best-effort */ }
  try {
    const existing = String(sheet.getRange(row, tagsCol).getValue() || '').trim();
    const tagList = existing.split(',').map(function(t){ return t.trim(); }).filter(function(t){ return t; });
    let added = false;
    if (tagList.indexOf(newTag) === -1) {
      tagList.push(newTag);
      setCellByHeader(sheet, row, 'Tags', tagList.join(','));
      added = true;
    }
    if (body.changedBy) { try { setCellByHeader(sheet, row, 'Changed By', String(body.changedBy)); } catch (_e) {} }
    return jsonResponse({status: 'ok', rowNum: row, phone: phone, tag: newTag, added: added, tags: tagList.join(',')});
  } finally {
    try { lock.releaseLock(); } catch (_e) {}
  }
}

// ================================================================
// Report link — persist the booked defect/warranty visit date (+ QC team)
// so the kanban card can show "Repair visit: <date>". Lazily creates the
// 'Repair Date' / 'Repair QC Team' columns. Called server-side from the n8n
// LG-QC-Report booking workflow (phone matched robustly via findRowByPhone).
// ================================================================
function handleSetRepairDate(body) {
  // body: {action, secret, phone, date, team?}
  const phone = String(body.phone || '').trim();
  const date  = String(body.date || '').trim();
  if (!phone || !date) return jsonResponse({status: 'error', message: 'phone and date required'});
  const sheet = getSheet();
  const row = findRowByPhone(sheet, phone);
  if (!row) return jsonResponse({status: 'error', message: 'lead not found', phone: phone});

  let col = getHeaders(sheet).colByName['Repair Date'];
  if (!col) { col = sheet.getLastColumn() + 1; sheet.getRange(1, col).setValue('Repair Date'); }
  sheet.getRange(row, col).setValue(date);

  if (body.team) {
    let tc = getHeaders(sheet).colByName['Repair QC Team'];
    if (!tc) { tc = sheet.getLastColumn() + 1; sheet.getRange(1, tc).setValue('Repair QC Team'); }
    sheet.getRange(row, tc).setValue(String(body.team));
  }
  return jsonResponse({status: 'ok', row: row, date: date});
}

// ================================================================
// Round 68 — capture admin's last message into a CRM column
// ================================================================
// Parse & Route fires this for every staff message in a linked group (commands
// are routed away upstream). Apps Script writes "<senderName>: <text>" to the
// 'Last Admin Msg' column so the kanban can show what admin most recently said
// to that lead — symmetric to the existing 'Last Customer Msg (AM)' display.
// Idempotent overwrite: latest message wins. Silently no-ops if group not linked.

function handleUpdateLastAdminMsg(body) {
  // body: {action, secret, groupId, senderName, msgText}
  if (!body.groupId) return jsonResponse({status: 'error', message: 'groupId required'});
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const gidCol = h.colByName['Group ID (AB)'];
  const lamCol = h.colByName['Last Admin Msg'];
  if (!gidCol) return jsonResponse({status: 'error', message: 'Group ID (AB) column missing'});
  if (!lamCol) return jsonResponse({status: 'error', message: 'Last Admin Msg column missing — run bootstrapLastAdminMsgColumn()'});
  const data = sheet.getDataRange().getValues();
  const target = String(body.groupId).trim();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][gidCol - 1] || '').trim() !== target) continue;
    const sender = String(body.senderName || '').trim() || 'Staff';
    const text = String(body.msgText || '').trim().slice(0, 500); // cap storage
    setCellByHeader(sheet, i + 1, 'Last Admin Msg', sender + ': ' + text);
    // Round 85 — timestamp powers the phase-scan follow-up compliance checks
    // (Quotation Sent 3-day cadence, daily payment reminders).
    try { setCellByHeader(sheet, i + 1, 'Last Admin Msg At', new Date().toISOString()); } catch (_e) { /* column missing until bootstrap runs */ }
    return jsonResponse({status: 'ok', rowNum: i + 1});
  }
  return jsonResponse({status: 'ok', skipped: true, reason: 'group not linked'});
}

// ================================================================
// Round 64 — payment verification queue (Round 94: all post-quote phases)
// ================================================================
// Phases in which the admin's "payment received" template adds the
// pending_verification tag. Round 94 widened this from just
// Downpayment/Balance to the whole post-quote region (Round 91 funnel
// reorder parks cards at Pending I.Date before Downpayment).
const PAY_VERIFY_PHASES = ['Pending I.Date', 'I.Date Confirmed', 'Pending Downpayment', 'Job In Progress', 'Pending Balance'];

// WA Receiver detects admin's "Noted with thx" template, extracts the RM amount,
// and fires this handler. Adds 'pending_verification' tag + writes the amount
// + sent date to two CRM columns so account team can see the queue at a glance.
//
// Companion handler handleClearPaymentVerification is fired by the kanban
// ✓ Verify button when account confirms payment received.

function handleAddPaymentVerification(body) {
  // body: {action, secret, groupId, amount, changedBy?}
  if (!body.groupId) {
    return jsonResponse({status: 'error', message: 'groupId required'});
  }
  const sheet = getSheet();
  const headers = getHeaders(sheet);
  const groupIdCol = headers.colByName['Group ID (AB)'];
  const tagsCol    = headers.colByName['Tags'];
  const statusCol  = headers.colByName['Status'];
  const amountCol  = headers.colByName['Verification Amount'];
  const dateCol    = headers.colByName['Verification Date'];
  if (!groupIdCol || !tagsCol) {
    return jsonResponse({status: 'error', message: 'required columns missing'});
  }
  if (!amountCol || !dateCol) {
    return jsonResponse({status: 'error', message: 'run bootstrapVerificationColumns() first'});
  }

  const data = sheet.getDataRange().getValues();
  const target = String(body.groupId).trim();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][groupIdCol - 1] || '').trim() !== target) continue;
    const rowNum = i + 1;
    const status = String(data[i][statusCol - 1] || '').trim();

    // Gate: fire for any post-quote phase. Round 91 reordered the funnel so
    // cards now sit at Pending I.Date (before Downpayment) when a payment is
    // acknowledged — restricting to Downpayment/Balance silently dropped those
    // (Round 94). Still no-ops for pre-quote phases / wrong group.
    if (PAY_VERIFY_PHASES.indexOf(status) === -1) {
      return jsonResponse({status: 'ok', skipped: true, reason: 'phase not eligible: ' + status, rowNum: rowNum});
    }

    // Round 65: route account verification to Alvin regardless of original sales owner
    try { setCellByHeader(sheet, rowNum, 'Assigned To', 'Alvin'); } catch (_e) {}

    // Append pending_verification tag (idempotent)
    const existing = String(data[i][tagsCol - 1] || '').trim();
    const tagList = existing.split(',').map(function(t){ return t.trim(); }).filter(function(t){ return t; });
    if (tagList.indexOf('pending_verification') === -1) tagList.push('pending_verification');
    setCellByHeader(sheet, rowNum, 'Tags', tagList.join(','));

    // Write amount (whatever bot parsed, e.g., "RM850") + date (now)
    if (body.amount) {
      setCellByHeader(sheet, rowNum, 'Verification Amount', String(body.amount));
    }
    setCellByHeader(sheet, rowNum, 'Verification Date', new Date().toISOString());

    return jsonResponse({status: 'ok', rowNum: rowNum, tags: tagList.join(','), amount: body.amount || ''});
  }
  return jsonResponse({status: 'error', message: 'group not found', groupId: target});
}

function handleClearPaymentVerification(body) {
  // body: {action, secret, phone, changedBy?}
  // Removes 'pending_verification' tag + clears Verification Amount + Verification Date.
  // Called from the kanban ✓ Verify button.
  if (!body.phone) return jsonResponse({status: 'error', message: 'phone required'});
  const sheet = getSheet();
  const rowNum = findRowByPhone(sheet, body.phone);
  if (!rowNum) return jsonResponse({status: 'error', message: 'lead not found'});

  const h = getHeaders(sheet);
  const tagsCol = h.colByName['Tags'];
  if (!tagsCol) return jsonResponse({status: 'error', message: 'Tags column missing'});

  // Round 65: capture current status before mutating so we can decide auto-jump.
  const _statusColR65 = h.colByName['Status'];
  const curStatus = _statusColR65 ? String(sheet.getRange(rowNum, _statusColR65).getValue() || '').trim() : '';

  const existing = String(sheet.getRange(rowNum, tagsCol).getValue() || '').trim();
  const next = existing.split(',').map(function(t){ return t.trim(); }).filter(function(t){ return t && t !== 'pending_verification'; });
  setCellByHeader(sheet, rowNum, 'Tags', next.join(','));
  // Round 66: don't clear amount/date — repurpose Verification Date as
  // "last verification activity timestamp" (queue OR completion). With the
  // pending_verification tag gone after this handler runs, the kanban's
  // notification panel reads: tag present + date = queued event; tag absent
  // + date = completed event. Amount stays so the panel can display "RM850".
  try { setCellByHeader(sheet, rowNum, 'Verification Date', new Date().toISOString()); } catch (_e) {}
  if (h.colByName['Changed By']) {
    sheet.getRange(rowNum, h.colByName['Changed By']).setValue(body.changedBy || 'Account-Verified');
  }

  // Round 91.1: a verified downpayment means the job starts → auto-jump to
  // Job In Progress (was Pending Balance). Pending Balance is reached later
  // (work done); Pending Balance itself is template-driven (Google-review
  // template -> Completed via R64.2).
  let newStatus = curStatus;
  if (curStatus === 'Pending Downpayment') {
    handleUpdateStatus({
      action: 'updateStatus',
      phone: body.phone,
      status: 'Job In Progress',
      changedBy: body.changedBy || 'Kanban_Verify_AutoShift'
    });
    newStatus = 'Job In Progress';
  }

  // Round 91 — notify every admin that a payment was verified (best-effort).
  try {
    const nm = h.colByName['Name'] ? String(sheet.getRange(rowNum, h.colByName['Name']).getValue() || '').trim() : '';
    // Round 91.2 — the amount cell already includes "RM" (from the
    // "Noted with thx RM850" template), so strip any leading RM before
    // prepending one — avoids "RMRM850".
    const amtRaw = h.colByName['Verification Amount'] ? String(sheet.getRange(rowNum, h.colByName['Verification Amount']).getValue() || '').trim() : '';
    const amt = amtRaw.replace(/^\s*RM\s*/i, '');
    const link = h.colByName['Group Invite Link (AJ)'] ? String(sheet.getRange(rowNum, h.colByName['Group Invite Link (AJ)']).getValue() || '').trim() : '';
    const msg = '✅ *Payment verified*\n' + (nm || body.phone) + (amt ? ' — RM' + amt : '') +
      '\n' + curStatus + (newStatus !== curStatus ? ' → ' + newStatus : '') +
      '\n_by ' + (body.changedBy || 'Account') + '_' +
      (link ? '\n🔗 ' + link : '');
    _adminPhones().forEach(function(p) { _sendWhapiText(p, msg); });
  } catch (_e) { /* never block the verify response */ }

  return jsonResponse({status: 'ok', rowNum: rowNum, tags: next.join(','), newStatus: newStatus});
}

// Run ONCE from Apps Script editor to add the two new columns.
// Round 72 — one-time creation of the Drive folder for Estimation photos.
// Idempotent: looks for an existing folder by name, stores ID in
// ScriptProperties so handleUploadEstimationPhoto can find it without
// hardcoding. Run ONCE from the Apps Script editor.
function bootstrapEstimationPhotosFolder() {
  const props = PropertiesService.getScriptProperties();
  const existingId = props.getProperty('EST_PHOTOS_FOLDER_ID');
  if (existingId) {
    try {
      const f = DriveApp.getFolderById(existingId);
      Logger.log('bootstrapEstimationPhotosFolder: existing folder found — ' + f.getName() + ' (' + existingId + ')');
      return;
    } catch (_e) {
      Logger.log('bootstrapEstimationPhotosFolder: stored ID no longer valid, recreating');
    }
  }
  const name = 'Leak Guard Estimation Photos';
  const it = DriveApp.getFoldersByName(name);
  let folder;
  if (it.hasNext()) {
    folder = it.next();
    Logger.log('bootstrapEstimationPhotosFolder: reusing existing folder named ' + name);
  } else {
    folder = DriveApp.createFolder(name);
    Logger.log('bootstrapEstimationPhotosFolder: created folder ' + name);
  }
  props.setProperty('EST_PHOTOS_FOLDER_ID', folder.getId());
  Logger.log('bootstrapEstimationPhotosFolder: stored ID ' + folder.getId());
}

// Round 72 — accept a base64 dataURL photo from the Estimation Builder,
// save into the Drive folder, return a shareable URL for audit. Best-effort:
// caller fires-and-forgets, PDF render does not depend on this returning.
function handleUploadEstimationPhoto(body) {
  if (!body.phone || !body.dataUrl) {
    return jsonResponse({status: 'error', message: 'phone and dataUrl required'});
  }
  const props = PropertiesService.getScriptProperties();
  const folderId = props.getProperty('EST_PHOTOS_FOLDER_ID');
  if (!folderId) {
    return jsonResponse({status: 'error', message: 'EST_PHOTOS_FOLDER_ID not set — run bootstrapEstimationPhotosFolder() once'});
  }
  try {
    const folder = DriveApp.getFolderById(folderId);
    // dataUrl format: "data:image/jpeg;base64,<base64>"
    const comma = String(body.dataUrl).indexOf(',');
    if (comma < 0) return jsonResponse({status: 'error', message: 'malformed dataUrl'});
    const meta = String(body.dataUrl).slice(0, comma);
    const b64 = String(body.dataUrl).slice(comma + 1);
    const mime = (meta.match(/data:([^;]+);/) || [])[1] || 'image/jpeg';
    const ext = mime.indexOf('png') >= 0 ? 'png' : 'jpg';
    const ts = Utilities.formatDate(new Date(Date.now() + 8*60*60*1000), 'UTC', 'yyyyMMdd-HHmmss');
    const slabPart = String(body.slabName || 'slab').replace(/[^A-Za-z0-9-_]+/g, '-').slice(0, 30);
    const filename = String(body.phone) + '_' + slabPart + '_' + ts + '.' + ext;
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, filename);
    const file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (_e) {}
    return jsonResponse({status: 'ok', url: file.getUrl(), id: file.getId()});
  } catch (e) {
    return jsonResponse({status: 'error', message: String(e && e.message || e)});
  }
}

// ================================================================
// Round 103 — daily Drive backup of the CRM sheet
// ================================================================
// Independent dated snapshots in Drive (beyond Google's built-in version
// history) so the CRM survives accidental corruption/deletion. One-time setup:
// run bootstrapCrmBackupFolder() then installCrmBackupTrigger() from the editor.
// Mirrors the EST_PHOTOS_FOLDER bootstrap pattern above.
const CRM_BACKUP_FOLDER_NAME = 'Leak Guard CRM Backups';
const CRM_BACKUP_KEEP = 30; // newest N copies retained; older ones trashed

// Run ONCE — find/create the backup folder, store its ID in Script Properties.
function bootstrapCrmBackupFolder() {
  const props = PropertiesService.getScriptProperties();
  const existingId = props.getProperty('CRM_BACKUP_FOLDER_ID');
  if (existingId) {
    try {
      const f = DriveApp.getFolderById(existingId);
      Logger.log('bootstrapCrmBackupFolder: existing folder — ' + f.getName() + ' (' + existingId + ')');
      return;
    } catch (_e) {
      Logger.log('bootstrapCrmBackupFolder: stored ID no longer valid, recreating');
    }
  }
  const it = DriveApp.getFoldersByName(CRM_BACKUP_FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(CRM_BACKUP_FOLDER_NAME);
  props.setProperty('CRM_BACKUP_FOLDER_ID', folder.getId());
  Logger.log('bootstrapCrmBackupFolder: stored ID ' + folder.getId());
}

// Copy the live spreadsheet into the backup folder, then prune to the newest
// CRM_BACKUP_KEEP. Safe to run manually or from the daily trigger.
function backupCrmSheet() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('CRM_BACKUP_FOLDER_ID');
  if (!folderId) { bootstrapCrmBackupFolder(); folderId = props.getProperty('CRM_BACKUP_FOLDER_ID'); }
  const folder = DriveApp.getFolderById(folderId);

  const name = 'LG CRM Backup ' + _mytDateStr();
  const copy = SpreadsheetApp.openById(LIVE_SHEET_ID).copy(name);
  DriveApp.getFileById(copy.getId()).moveTo(folder); // copy lands in My Drive root; relocate it

  // prune: keep newest CRM_BACKUP_KEEP by creation date, trash the rest
  const files = [];
  const it = folder.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort(function(a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
  let trashed = 0;
  for (let i = CRM_BACKUP_KEEP; i < files.length; i++) {
    try { files[i].setTrashed(true); trashed++; } catch (_e) {}
  }
  Logger.log('backupCrmSheet: saved "' + name + '"; kept ' +
    Math.min(files.length, CRM_BACKUP_KEEP) + ', trashed ' + trashed);
}

// Run ONCE — install a daily (~2 AM) trigger for backupCrmSheet. Idempotent.
function installCrmBackupTrigger() {
  const exists = ScriptApp.getProjectTriggers().some(function(t) {
    return t.getHandlerFunction() === 'backupCrmSheet';
  });
  if (exists) { Logger.log('installCrmBackupTrigger: already installed'); return; }
  ScriptApp.newTrigger('backupCrmSheet').timeBased().everyDays(1).atHour(2).create();
  Logger.log('installCrmBackupTrigger: daily ~2 AM trigger created');
}

// Round 71 — one-time creation of the Counters tab + seeding the SE row.
// Idempotent: skips if tab exists, only seeds SE row if missing.
function bootstrapCountersSheet() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  let sheet = ss.getSheetByName('Counters');
  if (!sheet) {
    sheet = ss.insertSheet('Counters');
    sheet.getRange(1, 1, 1, 3).setValues([['Type', 'Last MMYY', 'Last Count']]);
    sheet.setFrozenRows(1);
    Logger.log('bootstrapCountersSheet: created Counters tab');
  }
  const data = sheet.getDataRange().getValues();
  let hasSe = false;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim().toUpperCase() === 'SE') { hasSe = true; break; }
  }
  if (!hasSe) {
    const mytNow = new Date(Date.now() + 8 * 60 * 60 * 1000);
    const mmyy = String(mytNow.getUTCMonth() + 1).padStart(2, '0') + String(mytNow.getUTCFullYear()).slice(-2);
    sheet.appendRow(['SE', mmyy, 0]);
    Logger.log('bootstrapCountersSheet: seeded SE row at MMYY=' + mmyy + ', count=0');
  } else {
    Logger.log('bootstrapCountersSheet: SE row already present, nothing to do');
  }
}

function bootstrapVerificationColumns() {
  const sheet = getSheet();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h || '').trim(); });
  const wanted = ['Verification Amount', 'Verification Date'];
  const missing = wanted.filter(function(n){ return headers.indexOf(n) === -1; });
  if (missing.length === 0) {
    Logger.log('bootstrapVerificationColumns: both columns already present.');
    return;
  }
  sheet.getRange(1, lastCol + 1, 1, missing.length).setValues([missing]);
  Logger.log('bootstrapVerificationColumns: appended ' + missing.length + ' column(s) at col ' + (lastCol + 1) + ': ' + missing.join(', '));
}

// Round 68 — Run ONCE from Apps Script editor to add the Last Admin Msg column.
// Idempotent: re-running is a no-op if the column already exists.
function bootstrapLastAdminMsgColumn() {
  const sheet = getSheet();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h || '').trim(); });
  if (headers.indexOf('Last Admin Msg') !== -1) {
    Logger.log('bootstrapLastAdminMsgColumn: column already present.');
    return;
  }
  sheet.getRange(1, lastCol + 1).setValue('Last Admin Msg');
  Logger.log('bootstrapLastAdminMsgColumn: appended at col ' + (lastCol + 1));
}

// Round 65.1 — one-off backfill: any row already tagged 'pending_verification'
// gets re-assigned to Alvin. Use this after the initial R65 deploy to fix
// pre-existing tagged rows that missed the auto-assign in handleAddPaymentVerification.
// Idempotent: re-running skips rows already assigned to Alvin.
function backfillPendingVerifAlvin() {
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const tagsCol = h.colByName['Tags'];
  const assignedCol = h.colByName['Assigned To'];
  if (!tagsCol || !assignedCol) {
    Logger.log('backfillPendingVerifAlvin: Tags or Assigned To column missing.');
    return;
  }
  const data = sheet.getDataRange().getValues();
  let fixed = 0;
  for (let i = 1; i < data.length; i++) {
    const tags = String(data[i][tagsCol - 1] || '').toLowerCase();
    if (tags.indexOf('pending_verification') === -1) continue;
    const cur = String(data[i][assignedCol - 1] || '').trim();
    if (cur === 'Alvin') continue;
    setCellByHeader(sheet, i + 1, 'Assigned To', 'Alvin');
    Logger.log('Row ' + (i + 1) + ': "' + cur + '" -> Alvin');
    fixed++;
  }
  Logger.log('backfillPendingVerifAlvin: ' + fixed + ' row(s) reassigned.');
}

// Round 78 B.12 — one-off migration: rename every 'Assigned To = William'
// row to 'Team A' so the kanban filter + WA-msg lookup + reminders all
// match the new canonical name written by lg-booking. Idempotent:
// re-running skips rows already on 'Team A'.
function backfillRenameAssignedTo() {
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const col = h.colByName['Assigned To'];
  if (!col) { Logger.log('backfillRenameAssignedTo: Assigned To column missing.'); return; }
  const data = sheet.getDataRange().getValues();
  let fixed = 0;
  for (let i = 1; i < data.length; i++) {
    const cur = String(data[i][col - 1] || '').trim();
    if (cur !== 'William') continue;
    setCellByHeader(sheet, i + 1, 'Assigned To', 'Team A');
    Logger.log('Row ' + (i + 1) + ': "William" -> "Team A"');
    fixed++;
  }
  Logger.log('backfillRenameAssignedTo: ' + fixed + ' row(s) renamed from William to Team A.');
}

function handleArchive(body) {
  // body: {phone, archiveStatus, archiveNote, secret}
  //   archiveStatus = Lost / Cold Lead / Rejected / Out of Area / Human Handoff
  //   archiveNote   = optional admin reason; appended to Notes with date prefix
  const archiveStatus = body.archiveStatus || 'Lost';
  const sheet = getSheet();
  const rowNum = findRowByPhone(sheet, body.phone);
  if (!rowNum) return jsonResponse({status: 'error', message: 'lead not found'});

  // 1) Status flip + audit cols (reuses handleUpdateStatus path)
  handleUpdateStatus({
    phone: body.phone,
    status: archiveStatus,
    changedBy: body.changedBy || 'Kanban (archive)'
  });

  // 2) Tag with `archived` so v2 chat bot stays silent (defense-in-depth)
  try {
    const existingTags = String(sheet.getRange(rowNum, getHeaders(sheet).colByName['Tags'] || 0).getValue() || '').trim();
    const tagSet = new Set(existingTags.split(',').map(s => s.trim()).filter(Boolean));
    tagSet.add('archived');
    setCellByHeader(sheet, rowNum, 'Tags', Array.from(tagSet).join(','));
  } catch (_) {}

  // 3) Append archive note to Notes column
  if (body.archiveNote && String(body.archiveNote).trim()) {
    try {
      const existing = String(sheet.getRange(rowNum, getHeaders(sheet).colByName['Notes'] || 0).getValue() || '').trim();
      const datePrefix = new Date().toISOString().slice(0, 10);
      const entry = `[${datePrefix}] Archived (${archiveStatus}): ${String(body.archiveNote).trim()}`;
      const merged = existing ? (existing + '\n' + entry) : entry;
      setCellByHeader(sheet, rowNum, 'Notes', merged);
    } catch (_) {}
  }

  return jsonResponse({status: 'ok', rowNum: rowNum, archivedAs: archiveStatus});
}

function handleRestore(body) {
  // body: {phone, restoreToStatus, secret}
  return handleUpdateStatus({
    phone: body.phone,
    status: body.restoreToStatus || 'Pending Site Visit',
    changedBy: body.changedBy || 'Kanban (restore)'
  });
}

function handleSendReschedule(body) {
  // body: {phone, groupId, secret}
  // Sends a reschedule link to the lead's WhatsApp group via Whapi.
  // Pulls existing slot/calEventId from sheet for the bare URL.
  const sheet = getSheet();
  const rowNum = findRowByPhone(sheet, body.phone);
  if (!rowNum) return jsonResponse({status: 'error', message: 'lead not found'});

  const h = getHeaders(sheet);
  const row = sheet.getRange(rowNum, 1, 1, sheet.getLastColumn()).getValues()[0];
  const get = function(name) { return h.colByName[name] ? row[h.colByName[name] - 1] : ''; };

  const phone     = String(get('Phone') || '').trim();
  const name      = String(get('Name') || '').trim();
  const groupName = String(get('Group Name (AE)') || '').trim();
  const groupId   = body.groupId || String(get('Group ID (AB)') || '').trim();

  if (!groupId) return jsonResponse({status: 'error', message: 'no group ID'});

  // Round 57: canonical short URL. Booking page reads ?p=<phone> and resolves
  // name/group/existingAppt via lg-availability. Matches every other booking-link
  // callsite migrated in rounds 18-24.
  const url = 'https://leakguard.my/appointment/' + (phone ? ('?p=' + encodeURIComponent(phone)) : '');

  const msg = 'Hi ' + (name || 'there') + ', here\'s the link to reschedule your site visit.\n\n' +
    'Check Real Time Availability / Book Your Slot Instantly: ' + url;

  try {
    UrlFetchApp.fetch(N8N_WAGROUP_URL, {
      method: 'post',
      contentType: 'application/json',
      headers: {'Authorization': 'Bearer ' + WHAPI_TOKEN},
      payload: JSON.stringify({to: groupId, body: msg, typing_time: 2}),
      muteHttpExceptions: true
    });
    return jsonResponse({status: 'ok', url: url});
  } catch (err) {
    return jsonResponse({status: 'error', message: 'whapi: ' + err.toString()});
  }
}

// ================================================================
// Create New Lead (kanban "+ New Lead" button)
// ================================================================

// Returns ALL rows matching phone (last-8 digits), each {rowNum, status}.
function findAllMatchesByPhone(sheet, phone) {
  if (!phone) return [];
  const target = String(phone).replace(/\D/g, '');
  if (target.length < 8) return [];
  const last8 = target.slice(-8);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const phoneCol = headers.indexOf('Phone');
  const statusCol = headers.indexOf('Status');
  if (phoneCol === -1) return [];
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const cell = String(data[i][phoneCol] || '').replace(/\D/g, '');
    if (cell.length >= 8 && cell.endsWith(last8)) {
      out.push({rowNum: i + 1, status: String(data[i][statusCol] || '').trim()});
    }
  }
  return out;
}

function handleCreateLead(body) {
  // body: {action, name, phone, status, source, location, address, problemType,
  //        notes, assignedTo, allowDuplicate, changedBy, secret}
  if (!body.name || !body.phone || !body.status) {
    return jsonResponse({status: 'error', message: 'name, phone, status required'});
  }
  const ACTIVE = ['New Lead','Pending Invitation','Pending Site Visit','Site Visit Confirmed',
                  'Pending QT','Quotation Sent','Follow Up','Pending I.Date',
                  'I.Date Confirmed','Job In Progress'];
  const sheet = getSheet();

  // Server-side duplicate gate (defence-in-depth — frontend already filters)
  const matches = findAllMatchesByPhone(sheet, body.phone);
  const activeMatch = matches.find(function(m) { return ACTIVE.indexOf(m.status) !== -1; });
  if (activeMatch && !body.allowDuplicate) {
    return jsonResponse({
      status: 'error', code: 'active_duplicate',
      existingRow: activeMatch.rowNum, existingStatus: activeMatch.status
    });
  }

  const newRow = sheet.getLastRow() + 1;
  const nowIso = new Date().toISOString();
  const todayStr = nowIso.slice(0, 10);

  setCellByHeader(sheet, newRow, 'Timestamp', nowIso);
  setCellByHeader(sheet, newRow, 'Phone', body.phone);
  setCellByHeader(sheet, newRow, 'Name', body.name);
  setCellByHeader(sheet, newRow, 'Status', body.status);
  setCellByHeader(sheet, newRow, 'Status Changed At', nowIso);
  setCellByHeader(sheet, newRow, 'Changed By', body.changedBy || 'Kanban (create)');
  setCellByHeader(sheet, newRow, 'Date Lead In', todayStr);
  setCellByHeader(sheet, newRow, 'Source', body.source || 'Other');
  if (body.location)    setCellByHeader(sheet, newRow, 'Location', body.location);
  if (body.address)     setCellByHeader(sheet, newRow, 'Full Address', body.address);
  if (body.problemType) setCellByHeader(sheet, newRow, 'Problem Type', body.problemType);
  if (body.notes)       setCellByHeader(sheet, newRow, 'Notes', body.notes);
  if (body.assignedTo)  setCellByHeader(sheet, newRow, 'Assigned To', body.assignedTo);

  return jsonResponse({status: 'ok', rowNum: newRow});
}

// ================================================================
// Round 106 — Express pre-booking intake
// ================================================================
// The express form (express/index.html) collects Name / Full Address / Contact
// / Problem and posts here BEFORE the booking page. Upsert by phone (fill an
// existing row if the lead already exists, else create), tag it
// 'pending_group_creation', set Source=Express. The booking page then promotes
// the row to Site Visit Confirmed. No WA group is created yet — admin links one
// later (see the Pending Group Creation flow). Status is only set on CREATE so
// we never downgrade an existing active lead.
// Round 106.1 — states the teams cover (others get manual follow-up, not a
// direct booking). Johor → JB team; the rest → KL team.
const EXPRESS_SERVICEABLE_STATES = ['kuala lumpur', 'selangor', 'johor', 'putrajaya', 'negeri sembilan'];

// Round 108 — canonical Malaysian phone (60XXXXXXXXX): strip non-digits, drop a
// leading 0, ensure the 60 prefix. Avoids the Sheet dropping a leading 0 (number
// coercion) and keeps WA-matching consistent. Foreign numbers pass through.
function _normMyPhone(raw) {
  var d = String(raw || '').replace(/\D/g, '');
  if (!d) return '';
  if (d.indexOf('60') === 0) return d;        // already 60...
  if (d.charAt(0) === '0') return '60' + d.slice(1); // 0xx -> 60xx
  if (d.charAt(0) === '1') return '60' + d;   // bare mobile (1x...) -> 60 1x...
  return d;
}

function handleExpressLead(body) {
  // body: {action, name, phone, address, problemType, state, secret}
  if (!body.name || !body.phone) {
    return jsonResponse({status: 'error', message: 'name and phone required'});
  }
  const phone = _normMyPhone(body.phone);  // round 108 — store/return canonical 60-format
  const state = String(body.state || '').trim();
  const stateLc = state.toLowerCase();
  // Round 107.2 — Johor has no toilet service yet: a Johor lead who picks a
  // toilet service is NOT auto-bookable (→ thank-you / manual follow-up).
  const TOILET_PROBLEMS = ['toilet leaking', 'e-gel injection'];
  const isJohorToilet = stateLc === 'johor' &&
    TOILET_PROBLEMS.indexOf(String(body.problemType || '').trim().toLowerCase()) !== -1;
  const serviceable = EXPRESS_SERVICEABLE_STATES.indexOf(stateLc) !== -1 && !isJohorToilet;
  const team = stateLc === 'johor' ? 'JB' : 'KL';

  const sheet = getSheet();
  const nowIso = new Date().toISOString();
  let rowNum = findRowByPhone(sheet, phone);
  const created = !rowNum;
  if (created) {
    rowNum = sheet.getLastRow() + 1;
    setCellByHeader(sheet, rowNum, 'Timestamp', nowIso);
    setCellByHeader(sheet, rowNum, 'Phone', phone);
    setCellByHeader(sheet, rowNum, 'Status', 'New Lead');
    setCellByHeader(sheet, rowNum, 'Status Changed At', nowIso);
    setCellByHeader(sheet, rowNum, 'Date Lead In', nowIso.slice(0, 10));
  }
  // Round 127: never clobber existing data with blanks (an old cached form can POST
  // empty name/address/problem). Only write a field when the form actually sent it,
  // and preserve an existing acquisition Source (e.g. a CTWA/ChatsHero lead that
  // later used the express link) instead of overwriting it with 'Express'.
  if (body.name)        setCellByHeader(sheet, rowNum, 'Name', body.name);
  const _srcCol = getHeaders(sheet).colByName['Source'];
  const _curSrc = _srcCol ? String(sheet.getRange(rowNum, _srcCol).getValue() || '').trim() : '';
  if (!_curSrc)         setCellByHeader(sheet, rowNum, 'Source', 'Express');
  setCellByHeader(sheet, rowNum, 'Changed By', 'Express_Form');
  if (body.address)     setCellByHeader(sheet, rowNum, 'Full Address', body.address);
  if (body.problemType) setCellByHeader(sheet, rowNum, 'Problem Type', body.problemType);
  if (state)            setCellByHeader(sheet, rowNum, 'Location', state);

  // Round 140 — staff express link. The public link has no 'by' (Booked By stays
  // blank = self-serve); the telemarketer link is express/?by=<name>, which
  // records who booked on the lead. Lazily creates the 'Booked By' column the
  // first time a staff booking needs it, so no separate bootstrap is required.
  const _bookedBy = String(body.by || '').trim().slice(0, 40);
  if (_bookedBy) {
    try {
      let bcol = getHeaders(sheet).colByName['Booked By'];
      if (!bcol) { bcol = sheet.getLastColumn() + 1; sheet.getRange(1, bcol).setValue('Booked By'); }
      sheet.getRange(rowNum, bcol).setValue(_bookedBy);
      setCellByHeader(sheet, rowNum, 'Changed By', 'Express:' + _bookedBy);
    } catch (_e) {}
    // Immutable, append-only booking event so the daily staff-performance
    // report can count bookings per person per day. Only serviceable leads
    // proceed to slot-picking; the report cross-checks each phone against
    // Date Appt Confirmed to show which actually booked a site visit.
    if (serviceable) {
      try {
        _callsSheet_().appendRow([ new Date().toISOString(), phone, String(body.name || '').trim(),
          _bookedBy, 'express_book', '', 'Express booking (' + team + ')' ]);
      } catch (_e) {}
    }
  }

  // Append the right tag (merge, don't clobber): serviceable leads go on to
  // booking → 'pending_group_creation'; out-of-coverage leads need manual
  // contact → 'manual_booking'. Skip 'pending_group_creation' if a WA group
  // is already linked.
  try {
    const h = getHeaders(sheet);
    const tagsCol = h.colByName['Tags'];
    const gidCol = h.colByName['Group ID (AB)'];
    const hasGroup = gidCol ? String(sheet.getRange(rowNum, gidCol).getValue() || '').trim() : '';
    if (tagsCol) {
      const wantTag = serviceable ? (hasGroup ? '' : 'pending_group_creation') : 'manual_booking';
      if (wantTag) {
        const cur = String(sheet.getRange(rowNum, tagsCol).getValue() || '').trim();
        const list = cur.split(',').map(function(t){ return t.trim(); }).filter(function(t){ return t; });
        if (list.indexOf(wantTag) === -1) list.push(wantTag);
        sheet.getRange(rowNum, tagsCol).setValue(list.join(','));
      }
    }
  } catch (_e) {}

  // Round 128: out-of-coverage express leads get their own 'Other State' status (a
  // dedicated kanban column) instead of hiding among 'New Lead', plus a loud Note.
  // Guard: never downgrade a lead already progressing in the funnel — only stamp it
  // when the lead is brand new or still 'New Lead'/'Other State'.
  if (!serviceable) {
    try {
      const stCol = getHeaders(sheet).colByName['Status'];
      const curStatus = stCol ? String(sheet.getRange(rowNum, stCol).getValue() || '').trim() : '';
      if (!curStatus || curStatus === 'New Lead' || curStatus === 'Other State') {
        setCellByHeader(sheet, rowNum, 'Status', 'Other State');
        setCellByHeader(sheet, rowNum, 'Status Changed At', nowIso);
      }
    } catch (_e) {}
    try {
      const notesCol = getHeaders(sheet).colByName['Notes'];
      if (notesCol) {
        const note = '⚠ Out-of-coverage: ' + (state || 'unknown state') +
          ' — manual WhatsApp follow-up (express ' + nowIso.slice(0, 10) + ')';
        const cur = String(sheet.getRange(rowNum, notesCol).getValue() || '').trim();
        if (cur.indexOf('Out-of-coverage') === -1) {
          sheet.getRange(rowNum, notesCol).setValue(cur ? (cur + '\n' + note) : note);
        }
      }
    } catch (_e) {}
  }

  return jsonResponse({status: 'ok', rowNum: rowNum, phone: phone,
    created: created, serviceable: serviceable, team: team, bookedBy: _bookedBy});
}

// ================================================================
// Reset Test Lead — wipes chat-state CRM fields for v2 agent sandbox
// ================================================================

function handleResetTestLead(body) {
  // body: {action, groupName, secret, deleteCalEvent? (default false)}
  if (!body.groupName) {
    return jsonResponse({status: 'error', message: 'groupName required'});
  }
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const gnIdx = headers.indexOf('Group Name (AE)');
  if (gnIdx === -1) return jsonResponse({status: 'error', message: 'Group Name (AE) header missing'});

  let rowNum = null;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][gnIdx] || '').trim() === body.groupName.trim()) {
      rowNum = i + 1;
      break;
    }
  }
  if (!rowNum) return jsonResponse({status: 'error', message: 'group not found: ' + body.groupName});

  const calEventIdIdx = headers.indexOf('Cal Event ID (AH)');
  const oldCalEventId = calEventIdIdx >= 0 ? String(data[rowNum-1][calEventIdIdx] || '').trim() : '';

  // Fields to blank — chat lifecycle state
  const fieldsToBlank = [
    'Slot Chosen',
    'Date Appt Confirmed',
    'Cal Event ID (AH)',
    'Tags',
    'Pending Date (AF)',
    'Pending Slot (AG)',
    'Pending Confirmation (AI)',
    'Last Bot Msg Time (AD)',
    'Follow Up Count (AK)',
    'Last Customer Msg (AM)',
    'Last Follow Up At (AL)',
    'Bot Cooldown'
  ];
  const cleared = [];
  fieldsToBlank.forEach(function(f) {
    try {
      setCellByHeader(sheet, rowNum, f, '');
      cleared.push(f);
    } catch (_e) {
      // header missing — silently skip (defensive against future column rename)
    }
  });

  // Reset to known-good baseline
  setCellByHeader(sheet, rowNum, 'Status', 'Pending Site Visit');
  try { setCellByHeader(sheet, rowNum, 'Flow Stage (AC)', 'welcome_sent'); } catch (_e) {}
  setCellByHeader(sheet, rowNum, 'Status Changed At', new Date().toISOString());
  setCellByHeader(sheet, rowNum, 'Changed By', body.changedBy || 'v2 reset');

  return jsonResponse({
    status: 'ok',
    rowNum: rowNum,
    group: body.groupName,
    clearedFields: cleared,
    oldCalEventId: oldCalEventId,
    note: oldCalEventId ? 'Calendar event NOT deleted automatically — delete from Google Calendar UI if you want the slot freed for testing' : 'no calendar event was set'
  });
}

// ================================================================
// Set Pending — store/clear v2 agent's pending-confirmation slot
// ================================================================
// Called by n8n's Send Whapi Reply (when bot emits [PROPOSE] marker) and
// Debug Skip Echo (to clear pending on escalation interruption).
// Pass empty strings for pendingDate / pendingSlot / pendingCreatedAt to clear.

// ================================================================
// Round 54 — atomic cooldown claim for v2 chat link-send
// Body: { action, secret, groupName, durationMin? (default 60) }
// Returns: { status:'ok', claimed: true }  on fresh claim (timestamp written)
//          { status:'ok', claimed: false, ageMin } when still in cooldown
// LockService serialises concurrent calls so two parallel requests can't
// both claim. Eliminates the read-after-write race we hit with Sheets'
// eventual consistency (Nithia case — 2 messages 21s apart, both saw
// empty Pending Confirmation (AI) and both sent the link).
// ================================================================
function handleClaimCooldown(body) {
  if (!body.groupName) return jsonResponse({status: 'error', message: 'groupName required'});
  const durationMin = Number(body.durationMin) || 60;

  const lock = LockService.getScriptLock();
  try { lock.waitLock(5000); } catch (e) {
    return jsonResponse({status: 'error', message: 'lock timeout'});
  }
  try {
    const sheet = getSheet();
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const gnIdx = headers.indexOf('Group Name (AE)');
    const pcIdx = headers.indexOf('Pending Confirmation (AI)');
    if (gnIdx === -1 || pcIdx === -1) {
      return jsonResponse({status: 'error', message: 'columns missing'});
    }
    let rowNum = null;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][gnIdx] || '').trim() === body.groupName.trim()) {
        rowNum = i + 1; break;
      }
    }
    if (!rowNum) return jsonResponse({status: 'error', message: 'group not found'});

    const cellVal = String(data[rowNum-1][pcIdx] || '').trim();
    if (cellVal) {
      const lastTs = new Date(cellVal);
      const ageMs = Date.now() - lastTs.getTime();
      if (!isNaN(ageMs) && ageMs >= 0 && ageMs < durationMin * 60 * 1000) {
        return jsonResponse({status: 'ok', claimed: false, ageMin: Math.round(ageMs / 60000)});
      }
    }
    sheet.getRange(rowNum, pcIdx + 1).setValue(new Date().toISOString());
    SpreadsheetApp.flush();  // force the write to commit before releasing lock
    return jsonResponse({status: 'ok', claimed: true, rowNum: rowNum});
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function handleSetPending(body) {
  // body: {action: 'setPending', secret, groupName, pendingDate, pendingSlot, pendingCreatedAt}
  if (!body.groupName) {
    return jsonResponse({status: 'error', message: 'groupName required'});
  }
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const gnIdx = headers.indexOf('Group Name (AE)');
  if (gnIdx === -1) return jsonResponse({status: 'error', message: 'Group Name (AE) header missing'});

  let rowNum = null;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][gnIdx] || '').trim() === body.groupName.trim()) {
      rowNum = i + 1;
      break;
    }
  }
  if (!rowNum) return jsonResponse({status: 'error', message: 'group not found: ' + body.groupName});

  // Set or clear all three pending fields atomically. Empty string = clear.
  const pendingDate      = body.pendingDate || '';
  const pendingSlot      = body.pendingSlot || '';
  const pendingCreatedAt = body.pendingCreatedAt || '';

  try { setCellByHeader(sheet, rowNum, 'Pending Date (AF)',         pendingDate); } catch (_e) {}
  try { setCellByHeader(sheet, rowNum, 'Pending Slot (AG)',         pendingSlot); } catch (_e) {}
  try { setCellByHeader(sheet, rowNum, 'Pending Confirmation (AI)', pendingCreatedAt); } catch (_e) {}

  return jsonResponse({
    status: 'ok',
    rowNum: rowNum,
    group: body.groupName,
    pendingDate: pendingDate,
    pendingSlot: pendingSlot,
    pendingCreatedAt: pendingCreatedAt
  });
}

// Round 32 — kanban bulk move-to-phase
function handleBulkMoveStatus(body) {
  const phones = Array.isArray(body.phones) ? body.phones : [];
  const newStatus = String(body.newStatus || '').trim();
  if (!phones.length) return jsonResponse({status: 'error', message: 'no phones'});

  // Whitelist all known statuses (active + terminal). Reject anything else to
  // catch typos before they corrupt the sheet.
  const ALLOWED = [
    'New Lead','Pending Invitation','Pending Site Visit','Site Visit Confirmed',
    'Pending QT','Quotation Sent','Pending I.Date','I.Date Confirmed','Pending Downpayment',
    'Job In Progress','Pending Balance','Completed','Job Complete','Receipt Sent',
    'Lost','Cold Lead','Rejected','Out of Area','Human Handoff'
  ];
  if (ALLOWED.indexOf(newStatus) === -1) {
    return jsonResponse({status: 'error', message: 'invalid newStatus: ' + newStatus});
  }

  const sheet = getSheet();
  const ts = new Date().toISOString();
  const _statusCol = getHeaders(sheet).colByName['Status'];
  let updated = 0;
  let fuResets = 0;
  const missing = [];
  phones.forEach(function(phone) {
    const row = findRowByPhone(sheet, phone);
    if (!row) { missing.push(phone); return; }
    // Round 79.2 — capture prev status for the FU cadence reset.
    let prevStatus = '';
    try { if (_statusCol) prevStatus = String(sheet.getRange(row, _statusCol).getValue() || '').trim(); } catch (_e) {}
    try { setCellByHeader(sheet, row, 'Status',            newStatus); } catch (_e) {}
    try { setCellByHeader(sheet, row, 'Status Changed At', ts);        } catch (_e) {}
    try { setCellByHeader(sheet, row, 'Changed By',        'Kanban_Bulk'); } catch (_e) {}
    if (_resetFuCadenceIfPhaseChanged(sheet, row, prevStatus, newStatus)) fuResets++;
    _assignCallerOnQuotationSent(sheet, row, prevStatus, newStatus);  // round 90
    updated++;
  });
  return jsonResponse({status: 'ok', updated: updated, missing: missing, newStatus: newStatus, fuResets: fuResets});
}

// ================================================================
// Round 89 — bulk assign selected cards to one staff name
// ================================================================
// body: {phones:[], assignee, secret}  — assignee '' clears (Unassigned)
function handleBulkUpdateAssignee(body) {
  const phones = Array.isArray(body.phones) ? body.phones : [];
  if (!phones.length) return jsonResponse({status: 'error', message: 'no phones'});
  const assignee = String(body.assignee || '').trim();
  const sheet = getSheet();
  let updated = 0;
  const missing = [];
  phones.forEach(function(phone) {
    const row = findRowByPhone(sheet, phone);
    if (!row) { missing.push(phone); return; }
    try { setCellByHeader(sheet, row, 'Assigned To', assignee); updated++; } catch (_e) {}
  });
  return jsonResponse({status: 'ok', updated: updated, missing: missing, assignee: assignee});
}

// ================================================================
// Round 89 — return WA invite links for selected cards
// ================================================================
// body: {phones:[], secret}
// Uses the saved link when present; otherwise fetches from Whapi (and
// writes it back). Live fetches are capped per call so a big selection
// can't blow the Apps Script 6-min limit (each fetch may 8s-retry on 429).
function handleBulkInviteLinks(body) {
  const phones = Array.isArray(body.phones) ? body.phones : [];
  if (!phones.length) return jsonResponse({status: 'error', message: 'no phones'});
  const MAX_FETCH = 12;
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const gidCol    = h.colByName['Group ID (AB)'];
  const inviteCol = h.colByName['Group Invite Link (AJ)'];
  const nameCol   = h.colByName['Name'];
  const results = [];
  let fetched = 0, skipped = 0;
  phones.forEach(function(phone) {
    const row = findRowByPhone(sheet, phone);
    if (!row) { results.push({phone: phone, name: '', link: '', source: 'not_found'}); return; }
    const name = nameCol ? String(sheet.getRange(row, nameCol).getValue() || '').trim() : '';
    const saved = inviteCol ? String(sheet.getRange(row, inviteCol).getValue() || '').trim() : '';
    if (saved) { results.push({phone: phone, name: name, link: saved, source: 'saved'}); return; }
    const groupId = gidCol ? String(sheet.getRange(row, gidCol).getValue() || '').trim() : '';
    if (!groupId) { results.push({phone: phone, name: name, link: '', source: 'no_group'}); return; }
    if (fetched >= MAX_FETCH) { results.push({phone: phone, name: name, link: '', source: 'skipped'}); skipped++; return; }
    fetched++;
    const link = fetchInviteLinkForGroup(groupId);
    if (link) {
      if (inviteCol) { try { sheet.getRange(row, inviteCol).setValue(link); } catch (_e) {} }
      results.push({phone: phone, name: name, link: link, source: 'fetched'});
    } else {
      results.push({phone: phone, name: name, link: '', source: 'failed'});
    }
  });
  return jsonResponse({status: 'ok', results: results, fetched: fetched, skipped: skipped});
}

// ================================================================
// Round 48 — Bulk-link pre-CRM WhatsApp groups
// Body: {
//   action, secret, dryRun: bool, changedBy?,
//   groups: [
//     { kind: 'link_existing', phone, groupId, groupName, inviteLink, newStatus? },
//     { kind: 'create_orphan',  phone, name, status, groupId, groupName, inviteLink }
//   ]
// }
// Returns: { status:'ok', linked, created, skipped, errors:[{reason,payload}] }
// Per-row try/catch — partial failure surfaces in `errors`, not as 500.
// Idempotent: any groupId already present in CRM goes to `skipped` regardless of kind.
// ================================================================

function handleBulkLinkGroups(body) {
  if (!Array.isArray(body.groups)) {
    return jsonResponse({status: 'error', message: 'groups[] required'});
  }
  const result = { status: 'ok', linked: 0, created: 0, skipped: 0, errors: [] };

  // Dry-run: validate shape, count classifications, no writes.
  if (body.dryRun === true) {
    body.groups.forEach(function(g) {
      if (!g || !g.kind || !g.groupId) { result.errors.push({reason: 'invalid entry', payload: g}); return; }
      if (g.kind === 'link_existing') result.linked++;
      else if (g.kind === 'create_orphan') result.created++;
      else result.errors.push({reason: 'unknown kind: ' + g.kind, payload: g});
    });
    result.dryRun = true;
    return jsonResponse(result);
  }

  const sheet = getSheet();
  const ts = new Date().toISOString();
  const todayStr = ts.slice(0, 10);
  const changedBy = body.changedBy || 'Kanban_BulkLink';
  const headers = getHeaders(sheet);
  const gidCol = headers.colByName['Group ID (AB)'];
  if (!gidCol) return jsonResponse({status: 'error', message: 'Group ID (AB) column not found'});
  const tagsColBL = headers.colByName['Tags'];  // round 107 — to drop pending_group_creation on link

  // Pre-fetch existing Group IDs once for idempotent skip.
  const allData = sheet.getDataRange().getValues();
  const existingGids = new Set();
  for (let i = 1; i < allData.length; i++) {
    const v = String(allData[i][gidCol - 1] || '').trim();
    if (v) existingGids.add(v);
  }

  body.groups.forEach(function(g) {
    try {
      if (!g || !g.kind || !g.groupId) {
        result.errors.push({reason: 'invalid entry', payload: g});
        return;
      }
      // Idempotent skip: any groupId already linked anywhere → skip.
      if (existingGids.has(g.groupId)) { result.skipped++; return; }

      if (g.kind === 'link_existing') {
        if (!g.phone) { result.errors.push({reason: 'phone required for link_existing', groupId: g.groupId}); return; }
        const row = findRowByPhone(sheet, g.phone);
        if (!row) {
          result.errors.push({reason: 'lead not found at write-time', phone: g.phone, groupId: g.groupId});
          return;
        }
        // Defensive: don't overwrite if row already has a different Group ID.
        const existingGid = String(sheet.getRange(row, gidCol).getValue() || '').trim();
        if (existingGid && existingGid !== g.groupId) {
          result.skipped++;
          return;
        }
        setCellByHeader(sheet, row, 'Group ID (AB)', g.groupId);
        if (g.groupName)  setCellByHeader(sheet, row, 'Group Name (AE)', g.groupName);
        // Round 60.3: forward-fill invite link if n8n didn't supply one.
        {
          let _link = g.inviteLink || '';
          if (!_link) { _link = fetchInviteLinkForGroup(g.groupId); if (_link) Utilities.sleep(800); }
          if (_link) setCellByHeader(sheet, row, 'Group Invite Link (AJ)', _link);
        }
        if (g.newStatus) {
          setCellByHeader(sheet, row, 'Status', g.newStatus);
          setCellByHeader(sheet, row, 'Status Changed At', ts);
        }
        setCellByHeader(sheet, row, 'Changed By', changedBy);
        // Round 107 — express lead now has a WA group; drop the pending-group flag.
        if (tagsColBL) {
          try {
            const _cur = String(sheet.getRange(row, tagsColBL).getValue() || '').trim();
            if (_cur) {
              const _kept = _cur.split(',').map(function(t){ return t.trim(); })
                .filter(function(t){ return t && t !== 'pending_group_creation'; });
              if (_kept.join(',') !== _cur) sheet.getRange(row, tagsColBL).setValue(_kept.join(','));
            }
          } catch (_e) {}
        }
        result.linked++;
        existingGids.add(g.groupId);

      } else if (g.kind === 'create_orphan') {
        if (!g.phone || !g.name || !g.status) {
          result.errors.push({reason: 'orphan needs phone+name+status', payload: g});
          return;
        }
        // Server-side dup gate (race-safe — row may have appeared since Preview).
        const matches = findAllMatchesByPhone(sheet, g.phone);
        const ACTIVE = ['New Lead','Pending Invitation','Pending Site Visit','Site Visit Confirmed','Pending QT','Quotation Sent','Follow Up','Pending I.Date','I.Date Confirmed','Job In Progress'];
        const activeMatch = matches.find(function(m) { return ACTIVE.indexOf(m.status) !== -1; });
        if (activeMatch) {
          // Convert to link_existing on the fly.
          const row = activeMatch.rowNum;
          const existingGid = String(sheet.getRange(row, gidCol).getValue() || '').trim();
          if (!existingGid) {
            setCellByHeader(sheet, row, 'Group ID (AB)', g.groupId);
            if (g.groupName)  setCellByHeader(sheet, row, 'Group Name (AE)', g.groupName);
            // Round 60.3: forward-fill invite link.
            {
              let _link = g.inviteLink || '';
              if (!_link) { _link = fetchInviteLinkForGroup(g.groupId); if (_link) Utilities.sleep(800); }
              if (_link) setCellByHeader(sheet, row, 'Group Invite Link (AJ)', _link);
            }
            setCellByHeader(sheet, row, 'Changed By', changedBy);
            result.linked++;
          } else {
            result.skipped++;
          }
          existingGids.add(g.groupId);
          return;
        }
        // Truly orphan — append new row, mirror handleCreateLead's column set.
        const newRow = sheet.getLastRow() + 1;
        setCellByHeader(sheet, newRow, 'Timestamp', ts);
        setCellByHeader(sheet, newRow, 'Phone', g.phone);
        setCellByHeader(sheet, newRow, 'Name', g.name);
        setCellByHeader(sheet, newRow, 'Status', g.status);
        setCellByHeader(sheet, newRow, 'Status Changed At', ts);
        setCellByHeader(sheet, newRow, 'Changed By', changedBy);
        setCellByHeader(sheet, newRow, 'Date Lead In', todayStr);
        setCellByHeader(sheet, newRow, 'Source', 'Bulk Link (Pre-CRM)');
        setCellByHeader(sheet, newRow, 'Group ID (AB)', g.groupId);
        if (g.groupName)  setCellByHeader(sheet, newRow, 'Group Name (AE)', g.groupName);
        // Round 60.3: forward-fill invite link.
        {
          let _link = g.inviteLink || '';
          if (!_link) { _link = fetchInviteLinkForGroup(g.groupId); if (_link) Utilities.sleep(800); }
          if (_link) setCellByHeader(sheet, newRow, 'Group Invite Link (AJ)', _link);
        }
        result.created++;
        existingGids.add(g.groupId);

      } else {
        result.errors.push({reason: 'unknown kind: ' + g.kind, payload: g});
      }
    } catch (e) {
      result.errors.push({reason: String(e.message || e), payload: g});
    }
  });

  return jsonResponse(result);
}

// ================================================================
// Round 45 — Cancel an existing appointment (SVC -> PSV)
// Body: {phone, secret, changedBy}
// Effect: clears Cal Event ID + slot/date + pending fields, flips Status to
// 'Pending Site Visit'. Calendar-event deletion + WA messages happen in the
// n8n LG - Cancel Appointment workflow that calls this handler.
// ================================================================

function handleCancelAppointment(body) {
  const phone = String(body.phone || '').trim();
  if (!phone) return jsonResponse({status: 'error', message: 'phone required'});

  const sheet = getSheet();
  const row = findRowByPhone(sheet, phone);
  if (!row) return jsonResponse({status: 'error', message: 'lead not found', phone: phone});

  // Round 79.2 — capture prev status for the FU cadence reset.
  let prevStatus = '';
  try {
    const sc = getHeaders(sheet).colByName['Status'];
    if (sc) prevStatus = String(sheet.getRange(row, sc).getValue() || '').trim();
  } catch (_) {}

  const ts = new Date().toISOString();
  try { setCellByHeader(sheet, row, 'Status',                    'Pending Site Visit'); } catch (_) {}
  try { setCellByHeader(sheet, row, 'Cal Event ID (AH)',         ''); } catch (_) {}
  try { setCellByHeader(sheet, row, 'Slot Chosen',               ''); } catch (_) {}
  try { setCellByHeader(sheet, row, 'Date Appt Confirmed',       ''); } catch (_) {}
  try { setCellByHeader(sheet, row, 'Pending Date (AF)',         ''); } catch (_) {}
  try { setCellByHeader(sheet, row, 'Pending Slot (AG)',         ''); } catch (_) {}
  try { setCellByHeader(sheet, row, 'Pending Confirmation (AI)', ''); } catch (_) {}
  try { setCellByHeader(sheet, row, 'Status Changed At',         ts); } catch (_) {}
  try { setCellByHeader(sheet, row, 'Changed By',                body.changedBy || 'Kanban_CancelAppt'); } catch (_) {}

  const fuReset = _resetFuCadenceIfPhaseChanged(sheet, row, prevStatus, 'Pending Site Visit');

  return jsonResponse({status: 'ok', row: row, newStatus: 'Pending Site Visit', fuReset: fuReset});
}

// ================================================================
// Task 2 — Edit lead details from kanban modal
// Body: {action, secret, phone, name?, location?, fullAddress?, problemType?, slabSize?, source?, newGroupName?, changedBy?}
// Phone is the lookup key (immutable). Only fields present in body are written.
// ================================================================

function handleUpdateLeadDetails(body) {
  const phone = String(body.phone || '').trim();
  if (!phone) return jsonResponse({status: 'error', message: 'phone required'});

  const sheet = getSheet();
  const row = findRowByPhone(sheet, phone);
  if (!row) return jsonResponse({status: 'error', message: 'lead not found', phone: phone});

  const mapping = {
    'name':         'Name',
    'location':     'Location',
    'fullAddress':  'Full Address',
    'problemType':  'Problem Type',
    'slabSize':     'Slab Size (sqft)',
    'source':       'Source',
    'newGroupName': 'Group Name (AE)'
  };

  const updated = [];
  Object.keys(mapping).forEach(function(bodyKey) {
    const v = body[bodyKey];
    if (v === undefined || v === null) return;
    const header = mapping[bodyKey];
    try {
      setCellByHeader(sheet, row, header, String(v));
      updated.push(header);
    } catch (_e) {}
  });

  try { setCellByHeader(sheet, row, 'Status Changed At', new Date().toISOString()); } catch (_e) {}
  try { setCellByHeader(sheet, row, 'Changed By', body.changedBy || 'Kanban_Edit'); } catch (_e) {}

  return jsonResponse({status: 'ok', row: row, updated: updated});
}

// ================================================================
// Round 60.3 — Whapi invite-link helper (reused by backfill + bulk-link)
// ================================================================
// Returns a full WhatsApp group invite URL, or '' on any failure.
// Handles: 429 with 1× backoff (8s), invite_code → full-URL construction,
// network errors. Never throws.

function fetchInviteLinkForGroup(groupId) {
  // Round 114 (Whapi footprint reduction): NEVER call /groups/{id}/invite.
  // WhatsApp group-API calls accelerate bans — the bot is now send-only
  // (text + PDF). Invite links are shared manually. Returns '' so all
  // callers (handleBulkLinkGroups / handleBulkInviteLinks / link forward-fill)
  // simply skip writing an invite link.
  return '';
  if (!groupId) return '';
  let resp, code = 0, text = '';
  let retried = false;
  while (true) {
    try {
      resp = UrlFetchApp.fetch(
        'https://gate.whapi.cloud/groups/' + encodeURIComponent(groupId) + '/invite',
        { method: 'get', headers: { 'Authorization': 'Bearer ' + WHAPI_TOKEN }, muteHttpExceptions: true }
      );
    } catch (e) { return ''; }
    code = resp.getResponseCode();
    text = resp.getContentText();
    if (code !== 429 || retried) break;
    Utilities.sleep(8000);
    retried = true;
  }
  if (code !== 200) return '';
  try {
    const body = JSON.parse(text);
    if (body.link) return String(body.link);
    if (body.invite_link) return String(body.invite_link);
    if (body.url) return String(body.url);
    if (body.invite_code) return 'https://chat.whatsapp.com/' + String(body.invite_code).trim();
  } catch (_) {}
  return '';
}

// ================================================================
// Round 60 — backfill Group Invite Link via Whapi (run ONCE manually)
// ================================================================
// Walks rows with Group ID but no Group Invite Link, fetches via the helper,
// writes back. Idempotent (skips already-populated rows). Also runs from a
// weekly trigger as a safety net for any group that slips through.

function backfillInviteLinks() {
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(function(h){ return String(h || '').trim(); });
  const phoneIdx       = headers.indexOf('Phone');
  const nameIdx        = headers.indexOf('Name');
  const statusIdx      = headers.indexOf('Status');
  const groupIdIdx     = headers.indexOf('Group ID (AB)');
  const inviteLinkIdx  = headers.indexOf('Group Invite Link (AJ)');

  if (groupIdIdx === -1 || inviteLinkIdx === -1) {
    Logger.log('backfillInviteLinks: missing required headers (Group ID (AB) or Group Invite Link (AJ))');
    return;
  }

  const todo = [];
  for (let i = 1; i < data.length; i++) {
    const groupId = String(data[i][groupIdIdx] || '').trim();
    const invite  = String(data[i][inviteLinkIdx] || '').trim();
    if (groupId && !invite) {
      todo.push({
        row: i + 1,
        groupId: groupId,
        name: String(data[i][nameIdx] || ''),
        status: String(data[i][statusIdx] || '')
      });
    }
  }
  Logger.log('backfillInviteLinks: ' + todo.length + ' row(s) need backfill');
  if (!todo.length) return;

  let okCount = 0, failCount = 0;
  const failures = [];

  for (let j = 0; j < todo.length; j++) {
    const c = todo[j];
    const link = fetchInviteLinkForGroup(c.groupId);
    if (link) {
      sheet.getRange(c.row, inviteLinkIdx + 1).setValue(link);
      okCount++;
      Logger.log('OK row ' + c.row + ' [' + c.status + '] ' + c.name + ' → ' + link);
    } else {
      failures.push({ row: c.row, name: c.name, status: c.status, groupId: c.groupId, error: 'helper returned empty (likely 403/network/parse fail — check group admin status)' });
      failCount++;
    }
    // 1500ms steady-state pause = 40 req/min, comfortably under Whapi limits.
    Utilities.sleep(1500);
  }

  Logger.log('---');
  Logger.log('backfillInviteLinks DONE: ' + okCount + ' ok, ' + failCount + ' failed');
  if (failures.length) Logger.log('Failures: ' + JSON.stringify(failures, null, 2));
}

// ================================================================
// Round 76 — Kanban login gate + roles
// ================================================================
// A "Users" tab is the single source of truth for both the kanban
// login check and (Phase 2/3) the WA bot's phone<->name mapping.
// Columns: Username | PIN | Name | Role | Phone | AssignName
//   Role       = 'admin' (sees all) | 'supervisor' (filtered view)
//   AssignName = exact string used in the lead 'Assigned To' column so
//                the kanban filter matches; blank for admin.
// This is a practical gate (validates credentials, role-filters the
// view) — NOT crypto-grade; the raw gviz URL is still readable.
// ================================================================

const USERS_SHEET_NAME = 'Users';

// Run ONCE from the Apps Script editor. Idempotent: re-running only adds
// missing pieces. Seeds an admin row + 2 example supervisor placeholders.
function bootstrapUsersSheet() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  let sheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(USERS_SHEET_NAME);
    sheet.getRange(1, 1, 1, 6).setValues([['Username', 'PIN', 'Name', 'Role', 'Phone', 'AssignName']]);
    sheet.setFrozenRows(1);
    // PIN + Phone as plain text so leading zeros / long numbers survive.
    sheet.getRange('B:B').setNumberFormat('@');
    sheet.getRange('E:E').setNumberFormat('@');
    Logger.log('bootstrapUsersSheet: created Users tab');
  }
  // Seed rows only if the sheet has no data rows yet.
  if (sheet.getLastRow() < 2) {
    sheet.getRange(2, 1, 3, 6).setValues([
      ['admin',   '9999', 'Admin',    'admin',      '60183639321', ''],
      ['osment',  '1234', 'Osment',   'supervisor', '',            'Osment'],
      ['william', '5678', 'William',  'supervisor', '',            'William'],
    ]);
    Logger.log('bootstrapUsersSheet: seeded admin + 2 example supervisor rows (edit PINs/phones/AssignName)');
  } else {
    Logger.log('bootstrapUsersSheet: rows already present, nothing to seed');
  }
}

// body: {action:'login', username, pin, secret}
// Returns {status:'ok', name, role, assignName, phone} on match,
//         {status:'error', message:'invalid'} otherwise.
// Never returns any other user's row.
function handleLogin(body) {
  const username = String(body.username || '').trim().toLowerCase();
  const pin = String(body.pin || '').trim();
  if (!username || !pin) {
    return jsonResponse({status: 'error', message: 'username and pin required'});
  }
  const sheet = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(USERS_SHEET_NAME);
  if (!sheet) {
    return jsonResponse({status: 'error', message: 'Users tab missing — run bootstrapUsersSheet() once from the editor'});
  }
  const data = sheet.getDataRange().getValues();
  // header: 0=Username 1=PIN 2=Name 3=Role 4=Phone 5=AssignName
  for (let i = 1; i < data.length; i++) {
    const u = String(data[i][0] || '').trim().toLowerCase();
    if (u !== username) continue;
    const rowPin = String(data[i][1] || '').trim();
    if (rowPin !== pin) {
      return jsonResponse({status: 'error', message: 'invalid'});
    }
    return jsonResponse({
      status: 'ok',
      name: String(data[i][2] || '').trim(),
      role: String(data[i][3] || '').trim().toLowerCase(),
      phone: String(data[i][4] || '').trim(),
      assignName: String(data[i][5] || '').trim(),
    });
  }
  return jsonResponse({status: 'error', message: 'invalid'});
}

// ================================================================
// Round 80 — Admin Manage-Staff panel: create + list users
// ================================================================
// Admin-only is enforced client-side by the session gate; the server-side
// gate is the shared secret (checked centrally in doPost — same as every
// other mutation). PINs are stored as-is, matching handleLogin's plaintext
// comparison.

// body: {action:'createUser', username, pin, name, role, phone, assignName, secret}
// Appends a row to the Users tab. Username must be unique (case-insensitive).
function handleCreateUser(body) {
  const username   = String(body.username || '').trim();
  const pin        = String(body.pin || '').trim();
  const name       = String(body.name || '').trim();
  const role       = String(body.role || '').trim().toLowerCase();
  const phone      = String(body.phone || '').replace(/\D/g, '');
  const assignName = String(body.assignName || '').trim();
  if (!username || !pin || !name || !role) {
    return jsonResponse({status: 'error', message: 'username, pin, name, role required'});
  }
  if (['admin', 'supervisor', 'quality_supervisor'].indexOf(role) === -1) {
    return jsonResponse({status: 'error', message: "role must be 'admin', 'supervisor' or 'quality_supervisor'"});
  }
  const sheet = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(USERS_SHEET_NAME);
  if (!sheet) {
    return jsonResponse({status: 'error', message: 'Users tab missing — run bootstrapUsersSheet() once from the editor'});
  }
  const data = sheet.getDataRange().getValues();
  const uLc = username.toLowerCase();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim().toLowerCase() === uLc) {
      return jsonResponse({status: 'error', code: 'username_taken', message: 'username already exists'});
    }
  }
  // Users header order: Username | PIN | Name | Role | Phone | AssignName
  sheet.appendRow([username, pin, name, role, phone, assignName]);
  return jsonResponse({status: 'ok', username: username, name: name, role: role});
}

// body: {action:'listUsers', secret}
// Returns the roster WITHOUT pins. Powers the admin panel AND the kanban
// assignee picker, so a newly-created rep is immediately assignable.
function handleListUsers(body) {
  const sheet = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(USERS_SHEET_NAME);
  if (!sheet) return jsonResponse({status: 'error', message: 'Users tab missing'});
  const data = sheet.getDataRange().getValues();
  const users = [];
  for (let i = 1; i < data.length; i++) {
    const username = String(data[i][0] || '').trim();
    if (!username) continue;
    users.push({
      username:   username,
      name:       String(data[i][2] || '').trim(),
      role:       String(data[i][3] || '').trim().toLowerCase(),
      phone:      String(data[i][4] || '').trim(),
      assignName: String(data[i][5] || '').trim()
    });
  }
  return jsonResponse({status: 'ok', users: users});
}

// ================================================================
// Round 76 Phase 2 — Internal-staff job queries + daily WA reminder
// ================================================================
// handleStaffJobs is the web endpoint Phase 3's WA text-command flow
// will also call. The daily reminder runs entirely here via a
// time-driven trigger (no n8n) — reusing the Whapi send pattern from
// handleSendReschedule and the Users tab from Phase 1.

// Statuses we DON'T remind about / surface (archived + final).
const STAFF_DONE_STATUSES = [
  'Completed', 'Job Complete', 'Receipt Sent',
  'Lost', 'Cold Lead', 'Rejected', 'Out of Area', 'Human Handoff'
];

// Round 98 — AssignName (Users tab col F) of the rep who owns every
// JB/Johor job card. His daily reminder + '-pending' return the JB
// lists (built by _filterJbJobs) instead of the generic supervisor set.
const JB_OWNER_ASSIGN = 'Osment';

// Pure filter over already-read leads data.
//   data: sheet.getDataRange().getValues() (row 0 = headers)
//   h:    getHeaders(sheet) → {headers, colByName}
// Returns {assigned:[card...], repair:[card...]} where each card is
//   {name, phone, status, notes, groupLink, groupName}.
// A card can appear in BOTH lists (assigned to me AND repair-tagged).
function _filterStaffJobs(data, h, assignName) {
  const cName   = h.colByName['Name'];
  const cPhone  = h.colByName['Phone'];
  const cStatus = h.colByName['Status'];
  const cAssign = h.colByName['Assigned To'];
  const cTags   = h.colByName['Tags'];
  const cNotes  = h.colByName['Notes'];
  const cLink   = h.colByName['Group Invite Link (AJ)'];
  const cGName  = h.colByName['Group Name (AE)'];
  const cQtDate = h.colByName['Date QT Issued'];  // Round 79
  const cLoc    = h.colByName['Location'];          // Round 91 (KL detection)
  const cAddr   = h.colByName['Full Address'];      // Round 91
  const cChg    = h.colByName['Status Changed At']; // Round 91 (days in phase)
  const want = String(assignName || '').trim();

  const assigned = [];
  const repair = [];
  const qtFollowups = [];  // Round 79: Quotation Sent + ≥3 days call list
  const idateKL = [];      // Round 91: Pending I.Date, KL only (QC reminder)
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = cStatus ? String(row[cStatus - 1] || '').trim() : '';
    const card = {
      name:      cName  ? String(row[cName  - 1] || '').trim() : '',
      phone:     cPhone ? String(row[cPhone - 1] || '').trim() : '',
      status:    status,
      notes:     cNotes ? String(row[cNotes - 1] || '').trim() : '',
      groupLink: cLink  ? String(row[cLink  - 1] || '').trim() : '',
      groupName: cGName ? String(row[cGName - 1] || '').trim() : ''
    };
    const tags = cTags ? String(row[cTags - 1] || '').toLowerCase() : '';
    // Round 91 — repair queue surfaces repair-tagged cards in ANY status,
    // INCLUDING Job Complete / Completed (a finished job still pending repair).
    if (tags.indexOf('repair') !== -1) repair.push(card);

    // Round 91 — Pending I.Date, KL only (address has no JB/Johor marker).
    if (status === 'Pending I.Date') {
      const loc  = cLoc  ? String(row[cLoc  - 1] || '') : '';
      const addr = cAddr ? String(row[cAddr - 1] || '') : '';
      if (!_isJbAddress(loc, addr)) {
        idateKL.push(Object.assign({}, card, {
          daysInPhase: cChg ? _daysSinceMyt(row[cChg - 1]) : -1
        }));
      }
    }

    if (STAFF_DONE_STATUSES.indexOf(status) !== -1) continue;  // assigned/qtFollowups skip archived/final
    const isMine = !!(want && cAssign && String(row[cAssign - 1] || '').trim() === want);
    if (isMine) assigned.push(card);
    // Round 79 — QT follow-up: my QS card aged ≥3 days since QT issued.
    if (isMine && status === 'Quotation Sent' && cQtDate) {
      const days = _daysSinceMyt(row[cQtDate - 1]);
      if (days >= 3) qtFollowups.push(Object.assign({}, card, {daysSinceQt: days}));
    }
  }
  return {assigned: assigned, repair: repair, qtFollowups: qtFollowups, idateKL: idateKL};
}

// Round 98 — collect ALL JB/Johor cards (by address, any Assigned To)
// sitting in the four phases Osment chases, grouped for the 3-section
// reminder. Returns {svcqt, idate, wip}:
//   svcqt = SVC-Confirmed with an expired/missing appt date  +  Pending QT
//   idate = Pending I.Date
//   wip   = Job In Progress
function _filterJbJobs(data, h) {
  const cName   = h.colByName['Name'];
  const cPhone  = h.colByName['Phone'];
  const cStatus = h.colByName['Status'];
  const cNotes  = h.colByName['Notes'];
  const cLink   = h.colByName['Group Invite Link (AJ)'];
  const cLoc    = h.colByName['Location'];
  const cAddr   = h.colByName['Full Address'];
  const cAppt   = h.colByName['Date Appt Confirmed'];
  const cChg    = h.colByName['Status Changed At'];
  const todayStr = _mytDateStr();

  const svcqt = [], idate = [], wip = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = cStatus ? String(row[cStatus - 1] || '').trim() : '';
    if (status !== 'Site Visit Confirmed' && status !== 'Pending QT' &&
        status !== 'Pending I.Date' && status !== 'Job In Progress') continue;

    const loc  = cLoc  ? String(row[cLoc  - 1] || '') : '';
    const addr = cAddr ? String(row[cAddr - 1] || '') : '';
    if (!_isJbAddress(loc, addr)) continue;

    const card = {
      name:      cName  ? String(row[cName  - 1] || '').trim() : '',
      phone:     cPhone ? String(row[cPhone - 1] || '').trim() : '',
      status:    status,
      notes:     cNotes ? String(row[cNotes - 1] || '').trim() : '',
      groupLink: cLink  ? String(row[cLink  - 1] || '').trim() : ''
    };

    if (status === 'Site Visit Confirmed') {
      // Expired SVC only: skip cards whose appointment is today or later.
      const apptStr = cAppt ? _normalizeDateStr(row[cAppt - 1]) : '';
      if (apptStr && apptStr >= todayStr) continue;
      card.apptDate = apptStr;
      svcqt.push(card);
    } else if (status === 'Pending QT') {
      card.daysInPhase = cChg ? _daysSinceMyt(row[cChg - 1]) : -1;
      svcqt.push(card);
    } else if (status === 'Pending I.Date') {
      card.daysInPhase = cChg ? _daysSinceMyt(row[cChg - 1]) : -1;
      idate.push(card);
    } else { // Job In Progress
      card.daysInPhase = cChg ? _daysSinceMyt(row[cChg - 1]) : -1;
      wip.push(card);
    }
  }
  return {svcqt: svcqt, idate: idate, wip: wip};
}

// Round 98 — 3-section JB reminder (mirrors _buildReminderMessage style).
// Empty sections are omitted; returns '' when there is nothing pending
// (the daily loop then skips the send; the command path substitutes an
// "all clear" line).
function _buildJbReminderMessage(name, jb) {
  const total = jb.svcqt.length + jb.idate.length + jb.wip.length;
  if (!total) return '';

  const lines = [];
  lines.push('🔔 *Good morning ' + (name || 'there') + '*');
  lines.push('_JB job cards today_');

  if (jb.svcqt.length) {
    lines.push('', '', '🚩 *SVC EXPIRED / PENDING QT — ' + jb.svcqt.length + '*', '');
    jb.svcqt.forEach(function(c, i) {
      let line = (i + 1) + '. *' + (c.name || '(no name)') + '*';
      if (c.status === 'Site Visit Confirmed') {
        line += ' — ' + (c.apptDate ? 'appt was ' + c.apptDate : 'no appt date recorded');
      } else {
        line += ' — Pending QT' + (c.daysInPhase >= 0 ? ', ' + c.daysInPhase + 'd in phase' : '');
      }
      lines.push(line);
      if (c.phone)     lines.push('    📞 ' + c.phone);
      if (c.groupLink) lines.push('    🔗 ' + c.groupLink);
      if (c.notes)     lines.push('    📝 ' + _snippet(c.notes, 140));
      if (i < jb.svcqt.length - 1) lines.push('');
    });
  }

  if (jb.idate.length) {
    lines.push('', '', '📅 *PENDING INSTALLATION DATE — ' + jb.idate.length + '*', '');
    jb.idate.forEach(function(c, i) {
      lines.push((i + 1) + '. *' + (c.name || '(no name)') + '*' +
        (c.daysInPhase >= 0 ? ' — ' + c.daysInPhase + 'd waiting' : ''));
      if (c.phone)     lines.push('    📞 ' + c.phone);
      if (c.groupLink) lines.push('    🔗 ' + c.groupLink);
      if (i < jb.idate.length - 1) lines.push('');
    });
  }

  if (jb.wip.length) {
    lines.push('', '', '🛠 *JOB IN PROGRESS — ' + jb.wip.length + '*', '');
    jb.wip.forEach(function(c, i) {
      lines.push((i + 1) + '. *' + (c.name || '(no name)') + '*' +
        (c.daysInPhase >= 0 ? ' — ' + c.daysInPhase + 'd in progress' : ''));
      if (c.phone)     lines.push('    📞 ' + c.phone);
      if (c.groupLink) lines.push('    🔗 ' + c.groupLink);
      if (i < jb.wip.length - 1) lines.push('');
    });
  }

  return lines.join('\n');
}

// Round 91 — KL vs JB by address text (mirror of the n8n Gen-Seq _isJbWord).
// JB when 'JB' or 'JOHOR' appears as a word in Location or Full Address.
function _isJbAddress(location, fullAddress) {
  const re = /(?:^|[^A-Z])(JB|JOHOR)(?:[^A-Z]|$)/i;
  return re.test(String(location || '')) || re.test(String(fullAddress || ''));
}

// body: {action:'staffJobs', phone OR name, secret}
// Resolves the Users row (by phone last-8 or exact name), then returns
// that person's assigned + repair cards. Used by Phase 3 WA commands.
function handleStaffJobs(body) {
  const phone = String(body.phone || '').replace(/\D/g, '');
  const name  = String(body.name || '').trim().toLowerCase();
  if (!phone && !name) {
    return jsonResponse({status: 'error', message: 'phone or name required'});
  }
  const usersSheet = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(USERS_SHEET_NAME);
  if (!usersSheet) return jsonResponse({status: 'error', message: 'Users tab missing'});

  const u = usersSheet.getDataRange().getValues();
  // header: 0=Username 1=PIN 2=Name 3=Role 4=Phone 5=AssignName
  const last8 = phone.length >= 8 ? phone.slice(-8) : phone;
  let urow = null;
  for (let i = 1; i < u.length; i++) {
    const uPhone = String(u[i][4] || '').replace(/\D/g, '');
    const uName  = String(u[i][2] || '').trim().toLowerCase();
    if (phone && uPhone && (uPhone === phone || (uPhone.length >= 8 && uPhone.endsWith(last8)))) { urow = u[i]; break; }
    if (name && uName && uName === name) { urow = u[i]; break; }
  }
  if (!urow) return jsonResponse({status: 'error', message: 'not_recognised'});

  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  const h = getHeaders(sheet);
  const jobs = _filterStaffJobs(data, h, String(urow[5] || '').trim());
  return jsonResponse({
    status: 'ok',
    name: String(urow[2] || '').trim(),
    role: String(urow[3] || '').trim().toLowerCase(),
    assigned: jobs.assigned,
    repair: jobs.repair
  });
}

// body: {action:'staffCommand', phone, command, secret}
// WA text-command handler (Phase 3). Resolves the sender via the Users
// tab, queries their jobs, and sends the WhatsApp reply itself (no n8n
// reply node needed). command ∈ '-myjobs' | '-pending' (else → help).
function handleStaffCommand(body) {
  const phone = String(body.phone || '').replace(/\D/g, '');
  const command = String(body.command || '').trim().toLowerCase();
  if (!phone) return jsonResponse({status: 'error', message: 'phone required'});

  const usersSheet = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(USERS_SHEET_NAME);
  if (!usersSheet) return jsonResponse({status: 'error', message: 'Users tab missing'});
  const u = usersSheet.getDataRange().getValues();
  const last8 = phone.length >= 8 ? phone.slice(-8) : phone;
  let urow = null;
  for (let i = 1; i < u.length; i++) {
    const uPhone = String(u[i][4] || '').replace(/\D/g, '');
    if (uPhone && (uPhone === phone || (uPhone.length >= 8 && uPhone.endsWith(last8)))) { urow = u[i]; break; }
  }
  if (!urow) {
    _sendWhapiText(phone, "Sorry, this number isn't recognised as Leak Guard staff.");
    return jsonResponse({status: 'ok', recognised: false});
  }

  const name = String(urow[2] || '').trim();
  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  const h = getHeaders(sheet);
  const jobs = _filterStaffJobs(data, h, String(urow[5] || '').trim());

  let msg;
  if (command === '-myjobs') {
    msg = _buildCommandMessage('📋 Your assigned jobs', jobs.assigned, 'You have no assigned jobs right now. 👍');
  } else if (command === '-pending') {
    // Round 98 — JB owner (Osment) gets the 3-section JB list; everyone
    // else keeps the repair queue.
    if (String(urow[5] || '').trim().toLowerCase() === JB_OWNER_ASSIGN.toLowerCase()) {
      msg = _buildJbReminderMessage(name, _filterJbJobs(data, h)) ||
        '✅ No pending JB job cards right now. 👍';
    } else {
      msg = _buildCommandMessage('🔧 Pending repair queue', jobs.repair, 'No pending repair jobs right now. 👍');
    }
  } else if (command === '-appt' || command === '-appointments' || command === '-myappt') {
    // Round 80 — on-demand list of this rep's upcoming Site-Visit-Confirmed appointments.
    const appts = _filterFutureAppointments(data, h, String(urow[5] || '').trim());
    msg = _buildApptCommandMessage(name, appts);
  } else {
    msg = 'Hi ' + (name || 'there') + '! Commands:\n' +
      '• *-myjobs* — your assigned jobs\n' +
      '• *-pending* — pending repair queue\n' +
      '• *-appt* — your upcoming site-visit appointments';
  }
  _sendWhapiText(phone, msg);
  return jsonResponse({status: 'ok', recognised: true, command: command});
}

// Build a command reply: "title (n)" + card lines, or an empty-state line.
function _buildCommandMessage(title, cards, emptyMsg) {
  if (!cards.length) return title + ' (0)\n\n' + emptyMsg;
  const lines = [title + ' (' + cards.length + ')', ''];
  cards.forEach(function(c) { _appendCardLines(lines, c); });
  return lines.join('\n');
}

// MYT YYYY-MM-DD (gotcha #3 idiom — getUTC* on a +8h-shifted timestamp).
function _mytDateStr() {
  const m = new Date(Date.now() + 8 * 60 * 60 * 1000);
  return m.getUTCFullYear() + '-' +
    String(m.getUTCMonth() + 1).padStart(2, '0') + '-' +
    String(m.getUTCDate()).padStart(2, '0');
}

// Round 79 — integer days from a YYYY-MM-DD MYT date (or Date cell) to
// today (MYT). Returns -1 if the input isn't a parseable YMD. Reuses
// _normalizeDateStr so a Date cell or a 'YYYY-MM-DD' string both work.
function _daysSinceMyt(v) {
  const s = _normalizeDateStr(v);
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return -1;
  const past = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  const t = new Date(Date.now() + 8 * 60 * 60 * 1000);
  const today = Date.UTC(t.getUTCFullYear(), t.getUTCMonth(), t.getUTCDate());
  return Math.floor((today - past) / 86400000);
}

// Trigger target — installed to fire every 30 min; self-gates to the
// 8 AM MYT hour and sends at most once per MYT day.
function sendSupervisorDailyReminders() {
  const mytHour = new Date(Date.now() + 8 * 60 * 60 * 1000).getUTCHours();
  if (mytHour !== 8) return;  // only the 8 AM MYT hour
  const props = PropertiesService.getScriptProperties();
  const today = _mytDateStr();
  if (props.getProperty('lastReminderDate') === today) return;  // already sent today
  const result = _doSupervisorReminders();
  props.setProperty('lastReminderDate', today);
  Logger.log('sendSupervisorDailyReminders: ' + JSON.stringify(result));
}

// Manual test from the editor — bypasses the hour + daily guards so it
// always sends right now.
function testSupervisorReminders() {
  Logger.log('testSupervisorReminders: ' + JSON.stringify(_doSupervisorReminders()));
}

// Core: DM each supervisor (Users tab, role=supervisor, has phone) their
// assigned + repair cards. Skips supervisors with nothing to show.
function _doSupervisorReminders() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!usersSheet) return {error: 'Users tab missing'};
  const u = usersSheet.getDataRange().getValues();

  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  const h = getHeaders(sheet);

  let sent = 0, skipped = 0;
  for (let i = 1; i < u.length; i++) {
    const _role = String(u[i][3] || '').trim().toLowerCase();
    if (_role !== 'supervisor' && _role !== 'quality_supervisor') continue;
    const phone = String(u[i][4] || '').replace(/\D/g, '');
    if (!phone) { skipped++; continue; }

    // Round 98 — JB owner (Osment): send the 3-section JB list instead of
    // the generic supervisor reminder. Skip if nothing is pending.
    if (String(u[i][5] || '').trim().toLowerCase() === JB_OWNER_ASSIGN.toLowerCase()) {
      const jbMsg = _buildJbReminderMessage(String(u[i][2] || '').trim(), _filterJbJobs(data, h));
      if (!jbMsg) { skipped++; continue; }
      _sendWhapiText(phone, jbMsg);
      sent++;
      Utilities.sleep(600);
      continue;
    }

    const jobs = _filterStaffJobs(data, h, String(u[i][5] || '').trim());
    const isQc = (_role === 'quality_supervisor');
    const idateCount = (isQc && jobs.idateKL) ? jobs.idateKL.length : 0;
    if (!jobs.assigned.length && !jobs.repair.length &&
        (!jobs.qtFollowups || !jobs.qtFollowups.length) && !idateCount) { skipped++; continue; }
    _sendWhapiText(phone, _buildReminderMessage(String(u[i][2] || '').trim(), jobs, _role));
    sent++;
    Utilities.sleep(600);  // gentle pacing between sends
  }
  return {sent: sent, skipped: skipped};
}

// Round 79.1 — formatted layout: WhatsApp *bold* section titles,
// numbered items, double-blank-line section gaps, customer name bolded.
function _buildReminderMessage(name, jobs, role) {
  const lines = [];
  lines.push('🔔 *Good morning ' + (name || 'there') + '*');
  lines.push('_Your jobs today_');

  // Round 91 — quality_supervisor only: KL installation dates still pending.
  if (role === 'quality_supervisor' && jobs.idateKL && jobs.idateKL.length) {
    lines.push('', '', '📅 *INSTALLATION DATE PENDING (KL) — ' + jobs.idateKL.length + '*', '_Lock in the install date_', '');
    jobs.idateKL.forEach(function(c, i) {
      lines.push((i + 1) + '. *' + (c.name || '(no name)') + '*' + (c.daysInPhase >= 0 ? ' — ' + c.daysInPhase + 'd waiting' : ''));
      if (c.phone)     lines.push('    📞 ' + c.phone);
      if (c.groupLink) lines.push('    🔗 ' + c.groupLink);
      if (i < jobs.idateKL.length - 1) lines.push('');
    });
  }

  if (jobs.assigned.length) {
    lines.push('', '', '📋 *ASSIGNED — ' + jobs.assigned.length + '*', '');
    jobs.assigned.forEach(function(c, i) {
      lines.push((i + 1) + '. *' + (c.name || '(no name)') + '* — ' + c.status);
      if (c.notes)     lines.push('    📝 ' + _snippet(c.notes, 140));
      if (c.groupLink) lines.push('    🔗 ' + c.groupLink);
      if (i < jobs.assigned.length - 1) lines.push('');
    });
  }

  // Round 79 — QT follow-up: Quotation Sent + ≥3 days since QT issued.
  if (jobs.qtFollowups && jobs.qtFollowups.length) {
    lines.push('', '', '📞 *QT FOLLOW-UP — 3+ days — ' + jobs.qtFollowups.length + '*', '');
    jobs.qtFollowups.forEach(function(c, i) {
      lines.push((i + 1) + '. *' + (c.name || '(no name)') + '* — sent ' + c.daysSinceQt + ' days ago');
      if (c.phone)     lines.push('    📞 ' + c.phone);
      if (c.groupLink) lines.push('    🔗 ' + c.groupLink);
      if (c.notes)     lines.push('    📝 ' + _snippet(c.notes, 140));
      if (i < jobs.qtFollowups.length - 1) lines.push('');
    });
  }

  if (jobs.repair.length) {
    lines.push('', '', '🔧 *REPAIR QUEUE — ' + jobs.repair.length + '*', '');
    jobs.repair.forEach(function(c, i) {
      lines.push((i + 1) + '. *' + (c.name || '(no name)') + '* — ' + c.status);
      if (c.notes)     lines.push('    📝 ' + _snippet(c.notes, 140));
      if (c.groupLink) lines.push('    🔗 ' + c.groupLink);
      if (i < jobs.repair.length - 1) lines.push('');
    });
  }
  return lines.join('\n');
}

function _appendCardLines(lines, c) {
  lines.push('• ' + (c.name || '(no name)') + ' — ' + c.status);
  if (c.notes)     lines.push('  📝 ' + _snippet(c.notes, 140));
  if (c.groupLink) lines.push('  🔗 ' + c.groupLink);
}

function _snippet(s, max) {
  s = String(s || '').replace(/\s+/g, ' ').trim();
  return s.length > max ? s.slice(0, max - 1) + '…' : s;
}

function _sendWhapiText(to, body) {
  try {
    UrlFetchApp.fetch(N8N_WAGROUP_URL, {
      method: 'post',
      contentType: 'application/json',
      headers: {'Authorization': 'Bearer ' + WHAPI_TOKEN},
      payload: JSON.stringify({to: to, body: body}),
      muteHttpExceptions: true
    });
  } catch (e) {
    Logger.log('_sendWhapiText error to ' + to + ': ' + e.toString());
  }
}

// Run ONCE from the editor — installs the time trigger that drives
// sendSupervisorDailyReminders (which self-gates to 8 AM MYT). Idempotent:
// removes any existing trigger for that function first.
function bootstrapDailyReminderTrigger() {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sendSupervisorDailyReminders') {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  ScriptApp.newTrigger('sendSupervisorDailyReminders')
    .timeBased()
    .everyMinutes(30)
    .create();
  Logger.log('bootstrapDailyReminderTrigger: removed ' + removed + ' old trigger(s), installed 30-min trigger (self-gates to 8 AM MYT)');
}

// ================================================================
// Round 78 — Next-day appointment reminder (7 PM MYT)
// ================================================================
// Personal WA DM to each rep listing tomorrow's Site-Visit-Confirmed
// jobs assigned to them, sorted by appointment time. Mirrors the
// Phase 2 daily-reminder pattern (hour gate + once-per-day guard +
// 30-min trigger). Reuses _sendWhapiText / _snippet / _mytDateStr.

// Sheets cells for Date Appt Confirmed may come back as either a
// 'YYYY-MM-DD' string (n8n writes string) or a Date object (manual
// edits) — normalise either to 'YYYY-MM-DD' using its local Y/M/D.
function _normalizeDateStr(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return v.getFullYear() + '-' +
      String(v.getMonth() + 1).padStart(2, '0') + '-' +
      String(v.getDate()).padStart(2, '0');
  }
  return String(v || '').trim().slice(0, 10);
}

// Slot Chosen looks like 'Wednesday, 3 June 2026, 9:00 AM - 10:00 AM'.
// Last comma-piece = the time range we want to show in the reminder.
function _extractSlotTime(slot) {
  const parts = String(slot || '').split(',');
  return parts[parts.length - 1].trim();
}

// Minutes since midnight for the FIRST time in the string ('9:00 AM').
// Used to sort tomorrow's appointments chronologically.
function _slotTimeKey(t) {
  const m = String(t || '').match(/(\d{1,2}):(\d{2})\s*(AM|PM)/i);
  if (!m) return 9999;
  let h = parseInt(m[1], 10);
  const min = parseInt(m[2], 10);
  const ampm = m[3].toUpperCase();
  if (ampm === 'PM' && h !== 12) h += 12;
  if (ampm === 'AM' && h === 12) h = 0;
  return h * 60 + min;
}

function _formatHumanDate(yyyyMmDd) {
  const m = String(yyyyMmDd || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return yyyyMmDd;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  const days = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
  const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  return days[d.getDay()] + ', ' + d.getDate() + ' ' + months[d.getMonth()] + ' ' + d.getFullYear();
}

// Pure filter: tomorrow's Site-Visit-Confirmed leads assigned to this
// rep, sorted by appointment time.
function _filterNextDayAppointments(data, h, assignName, tomorrowMyt) {
  const want = String(assignName || '').trim();
  if (!want) return [];
  const cName    = h.colByName['Name'];
  const cPhone   = h.colByName['Phone'];
  const cStatus  = h.colByName['Status'];
  const cAssign  = h.colByName['Assigned To'];
  const cDateApt = h.colByName['Date Appt Confirmed'];
  const cSlot    = h.colByName['Slot Chosen'];
  const cAddr    = h.colByName['Full Address'];
  const cLoc     = h.colByName['Location'];
  const cNotes   = h.colByName['Notes'];
  const cLink    = h.colByName['Group Invite Link (AJ)'];
  const cGName   = h.colByName['Group Name (AE)'];

  const items = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = cStatus ? String(row[cStatus - 1] || '').trim() : '';
    if (status !== 'Site Visit Confirmed') continue;
    const dateApt = cDateApt ? _normalizeDateStr(row[cDateApt - 1]) : '';
    if (dateApt !== tomorrowMyt) continue;
    const assigned = cAssign ? String(row[cAssign - 1] || '').trim() : '';
    if (assigned !== want) continue;
    const slot = cSlot ? String(row[cSlot - 1] || '').trim() : '';
    items.push({
      time:      _extractSlotTime(slot),
      slot:      slot,
      name:      cName  ? String(row[cName  - 1] || '').trim() : '',
      phone:     cPhone ? String(row[cPhone - 1] || '').trim() : '',
      address:   cAddr  ? String(row[cAddr  - 1] || '').trim() : '',
      location:  cLoc   ? String(row[cLoc   - 1] || '').trim() : '',
      notes:     cNotes ? String(row[cNotes - 1] || '').trim() : '',
      groupLink: cLink  ? String(row[cLink  - 1] || '').trim() : '',
      groupName: cGName ? String(row[cGName - 1] || '').trim() : ''
    });
  }
  items.sort(function(a, b) { return _slotTimeKey(a.time) - _slotTimeKey(b.time); });
  return items;
}

// Round 79.1 — formatted layout: WhatsApp *bold* header, numbered items,
// blank line between items, 4-space indented sub-details.
function _buildNextDayMessage(repName, tomorrowMyt, items) {
  const dt = _formatHumanDate(tomorrowMyt);
  const lines = [];
  lines.push('📅 *Your visits tomorrow*');
  lines.push('_' + dt + '_  —  ' + items.length + (items.length === 1 ? ' appointment' : ' appointments'));
  lines.push('', '');
  items.forEach(function(it, i) {
    lines.push((i + 1) + '. *' + (it.time || it.slot || 'time ?') + ' — ' + (it.name || '(no name)') + '*');
    if (it.address)       lines.push('    📍 ' + it.address);
    else if (it.location) lines.push('    📍 ' + it.location);
    if (it.phone)         lines.push('    📞 ' + it.phone);
    if (it.notes)         lines.push('    📝 ' + _snippet(it.notes, 140));
    if (it.groupLink)     lines.push('    🔗 ' + it.groupLink);
    if (i < items.length - 1) lines.push('');
  });
  return lines.join('\n');
}

// ================================================================
// Round 80 — On-demand upcoming-appointments command (-appt)
// ================================================================
// Like _filterNextDayAppointments but returns ALL future Site-Visit-Confirmed
// appointments for this rep (today onward, MYT), each carrying its date, sorted
// by (date, time). Reuses _normalizeDateStr / _extractSlotTime / _slotTimeKey.
function _filterFutureAppointments(data, h, assignName) {
  const want = String(assignName || '').trim();
  if (!want) return [];
  const cName    = h.colByName['Name'];
  const cPhone   = h.colByName['Phone'];
  const cStatus  = h.colByName['Status'];
  const cAssign  = h.colByName['Assigned To'];
  const cDateApt = h.colByName['Date Appt Confirmed'];
  const cSlot    = h.colByName['Slot Chosen'];
  const cAddr    = h.colByName['Full Address'];
  const cLoc     = h.colByName['Location'];
  const cNotes   = h.colByName['Notes'];
  const cLink    = h.colByName['Group Invite Link (AJ)'];
  const cGName   = h.colByName['Group Name (AE)'];
  const today = _mytDateStr();

  const items = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = cStatus ? String(row[cStatus - 1] || '').trim() : '';
    if (status !== 'Site Visit Confirmed') continue;
    const assigned = cAssign ? String(row[cAssign - 1] || '').trim() : '';
    if (assigned !== want) continue;
    const dateApt = cDateApt ? _normalizeDateStr(row[cDateApt - 1]) : '';
    if (!dateApt || dateApt < today) continue;   // future (incl. today) only
    const slot = cSlot ? String(row[cSlot - 1] || '').trim() : '';
    items.push({
      date:      dateApt,
      time:      _extractSlotTime(slot),
      slot:      slot,
      name:      cName  ? String(row[cName  - 1] || '').trim() : '',
      phone:     cPhone ? String(row[cPhone - 1] || '').trim() : '',
      address:   cAddr  ? String(row[cAddr  - 1] || '').trim() : '',
      location:  cLoc   ? String(row[cLoc   - 1] || '').trim() : '',
      notes:     cNotes ? String(row[cNotes - 1] || '').trim() : '',
      groupLink: cLink  ? String(row[cLink  - 1] || '').trim() : '',
      groupName: cGName ? String(row[cGName - 1] || '').trim() : ''
    });
  }
  // Sort by date (YYYY-MM-DD sorts lexically) then by start time.
  items.sort(function(a, b) {
    if (a.date !== b.date) return a.date < b.date ? -1 : 1;
    return _slotTimeKey(a.time) - _slotTimeKey(b.time);
  });
  return items;
}

// WA reply for -appt: upcoming appointments grouped under a date header.
function _buildApptCommandMessage(repName, items) {
  if (!items.length) {
    return '📅 *Your upcoming appointments* (0)\n\nNo upcoming site-visit appointments. 👍';
  }
  const lines = ['📅 *Your upcoming appointments* (' + items.length + ')'];
  let curDate = '';
  items.forEach(function(it) {
    if (it.date !== curDate) {
      curDate = it.date;
      lines.push('', '*' + _formatHumanDate(it.date) + '*');
    }
    lines.push('• ' + (it.time || 'time ?') + ' — ' + (it.name || '(no name)'));
    if (it.address)       lines.push('    📍 ' + it.address);
    else if (it.location) lines.push('    📍 ' + it.location);
    if (it.phone)         lines.push('    📞 ' + it.phone);
    if (it.notes)         lines.push('    📝 ' + _snippet(it.notes, 140));
    if (it.groupLink)     lines.push('    🔗 ' + it.groupLink);
  });
  return lines.join('\n');
}

// Core: DM each supervisor their next-day Site-Visit-Confirmed jobs.
// Skips reps with nothing tomorrow (no spammy empty DMs).
function _doNextDayReminders() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!usersSheet) return {error: 'Users tab missing'};
  const u = usersSheet.getDataRange().getValues();

  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();
  const h = getHeaders(sheet);

  // Tomorrow in MYT (gotcha #3 idiom: +8h shift, then getUTC*).
  const t = new Date(Date.now() + 8 * 60 * 60 * 1000 + 24 * 60 * 60 * 1000);
  const tomorrowMyt = t.getUTCFullYear() + '-' +
    String(t.getUTCMonth() + 1).padStart(2, '0') + '-' +
    String(t.getUTCDate()).padStart(2, '0');

  let sent = 0, skipped = 0;
  for (let i = 1; i < u.length; i++) {
    const _role = String(u[i][3] || '').trim().toLowerCase();
    if (_role !== 'supervisor' && _role !== 'quality_supervisor') continue;
    const phone = String(u[i][4] || '').replace(/\D/g, '');
    if (!phone) { skipped++; continue; }
    const items = _filterNextDayAppointments(data, h, String(u[i][5] || '').trim(), tomorrowMyt);
    if (!items.length) { skipped++; continue; }
    _sendWhapiText(phone, _buildNextDayMessage(String(u[i][2] || '').trim(), tomorrowMyt, items));
    sent++;
    Utilities.sleep(600);
  }
  return {sent: sent, skipped: skipped, tomorrowMyt: tomorrowMyt};
}

// Trigger target — installed to fire every 30 min; self-gates to the
// 7 PM MYT hour and sends at most once per MYT day.
function sendNextDayAppointmentReminders() {
  const mytHour = new Date(Date.now() + 8 * 60 * 60 * 1000).getUTCHours();
  if (mytHour !== 19) return;  // 7 PM MYT only
  const props = PropertiesService.getScriptProperties();
  const today = _mytDateStr();
  if (props.getProperty('lastNextDayReminderDate') === today) return;
  const result = _doNextDayReminders();
  props.setProperty('lastNextDayReminderDate', today);
  Logger.log('sendNextDayAppointmentReminders: ' + JSON.stringify(result));
}

// Manual test — bypasses the hour + daily guards so it always sends now.
function testNextDayAppointmentReminders() {
  Logger.log('testNextDayAppointmentReminders: ' + JSON.stringify(_doNextDayReminders()));
}

// Run ONCE from the editor — installs the 30-min time trigger that
// drives sendNextDayAppointmentReminders (which self-gates to 7 PM MYT).
function bootstrapNextDayReminderTrigger() {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sendNextDayAppointmentReminders') {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  ScriptApp.newTrigger('sendNextDayAppointmentReminders')
    .timeBased()
    .everyMinutes(30)
    .create();
  Logger.log('bootstrapNextDayReminderTrigger: removed ' + removed + ' old trigger(s), installed 30-min trigger (self-gates to 7 PM MYT)');
}

// ================================================================
// Quick test (run from Apps Script editor manually)
// ================================================================

function testPing() {
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({secret: SHARED_SECRET, action: 'ping'})
    }
  };
  const r = doPost(fakeEvent);
  Logger.log(r.getContent());
}

function testFindRow() {
  const sheet = getSheet();
  const rowNum = findRowByPhone(sheet, '60183639951');
  Logger.log('Row found: ' + rowNum);
}

function testSetPending() {
  // Manual test from editor — sets a pending slot for the test group
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        secret: SHARED_SECRET,
        action: 'setPending',
        groupName: 'SV-0426-018 Annie - Ampang',
        pendingDate: '2026-05-13',
        pendingSlot: '4',
        pendingCreatedAt: new Date().toISOString()
      })
    }
  };
  const r = doPost(fakeEvent);
  Logger.log(r.getContent());
}

// ================================================================
// Round 85 — Admin Phase-Scan: stuck-card + follow-up compliance
// ================================================================
// Admin must keep cards moving through four phase checks. One rule engine
// feeds both the kanban "Phase Scan" board (action 'adminScan') and the
// daily 9 AM MYT WA digest to every Users-tab admin.
//
//   1. Pending QT          — stuck > 48h  (basis: time in phase)
//   2. Quotation Sent      — no admin follow-up msg in 72h (basis: last
//                            admin msg, reset by entering the phase)
//   3. Pending I.Date      — stuck > 24h  (QC must give install date)
//   4. Pending Downpayment / Pending Balance — no payment reminder in 24h,
//                            incl. weekends (basis: last admin msg)
//
// 'Last Admin Msg At' is written by handleUpdateLastAdminMsg (n8n Parse &
// Route fires it for every staff message in a linked group). Cards without
// it fall back to Status Changed At, so day-one has no false flood.

const ADMIN_SCAN_RULES = [
  { key: 'svcExpired', phases: ['Site Visit Confirmed'], maxHours: 0, basis: 'appt', icon: '📆', label: 'SVC — APPOINTMENT DATE PASSED',       action: 'Visit done? Move the card forward (estimation / Pending QT) or rebook' },
  { key: 'pendingQt',  phases: ['Pending QT'],         maxHours: 48, basis: 'phase', icon: '⏳', label: 'PENDING QT — stuck 2+ days',          action: 'Move out: send estimation, or back to PSV/SVC if revisit needed' },
  { key: 'qsFollowup', phases: ['Quotation Sent'],     maxHours: 72, basis: 'msg',   icon: '💬', label: 'QUOTATION SENT — follow-up due (3d+)', action: 'Send manual follow-up (discount / check-in) in the group' },
  { key: 'pendingIdate', phases: ['Pending I.Date'],   maxHours: 24, basis: 'phase', icon: '📅', label: 'PENDING I.DATE — 24h+ without date',   action: 'Chase QC for the installation date' },
  { key: 'payment',    phases: ['Pending Downpayment', 'Pending Balance'], maxHours: 24, basis: 'msg', icon: '💰', label: 'PAYMENT REMINDER DUE (24h+)', action: 'Send payment reminder into the group today' },
];

// Sheets may hand back ISO strings or Date objects — normalize to epoch ms.
function _scanToMs(v) {
  if (!v) return 0;
  if (v instanceof Date) return v.getTime();
  const t = Date.parse(String(v));
  return isNaN(t) ? 0 : t;
}

// epoch ms → 'MM-DD HH:MM' in MYT (gotcha #3 idiom: +8h shift, getUTC*).
function _mytStamp(ms) {
  if (!ms) return '?';
  const m = new Date(ms + 8 * 60 * 60 * 1000);
  return String(m.getUTCMonth() + 1).padStart(2, '0') + '-' +
    String(m.getUTCDate()).padStart(2, '0') + ' ' +
    String(m.getUTCHours()).padStart(2, '0') + ':' +
    String(m.getUTCMinutes()).padStart(2, '0');
}

// Outage recovery — READ-ONLY. After a Whapi stop, the bot's outbound
// WhatsApp silently failed (no retry). n8n writes the Sheet first, THEN
// sends WA, so a phase move / QT issue is still recorded even though the
// group message was dropped. This scans for cards touched in the last
// `hoursBack` hours (default 6) and groups them by the message that was
// most likely missed, so each can be re-sent manually.
//
// Run from the editor: scanOutageGaps(6) → View execution log.
// Sends nothing, writes nothing. Returns the same report as JSON.
function scanOutageGaps(hoursBack) {
  const hrs = Number(hoursBack) > 0 ? Number(hoursBack) : 6;
  const cutoff = Date.now() - hrs * 60 * 60 * 1000;

  const sheet = getSheet();
  const h = getHeaders(sheet);
  const data = sheet.getDataRange().getValues();
  const col = function(name) { return h.colByName[name] ? h.colByName[name] - 1 : -1; };
  const cStatus = col('Status'), cChg = col('Status Changed At'), cQt = col('Date QT Issued'),
        cName = col('Name'), cGName = col('Group Name (AE)'), cLink = col('Group Invite Link (AJ)');

  const appt = [], qt = [], other = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = cStatus >= 0 ? String(row[cStatus] || '').trim() : '';
    const changedMs = cChg >= 0 ? _scanToMs(row[cChg]) : 0;
    const qtMs      = cQt  >= 0 ? _scanToMs(row[cQt])  : 0;
    const recentMove = changedMs && changedMs >= cutoff;
    const qtRecent   = qtMs && qtMs >= cutoff;
    if (!recentMove && !qtRecent) continue;

    const rec = {
      svId:      cGName >= 0 ? String(row[cGName] || '').trim() : '',
      name:      cName  >= 0 ? String(row[cName]  || '').trim() : '',
      status:    status,
      changedAt: _mytStamp(recentMove ? changedMs : qtMs),
      groupLink: cLink  >= 0 ? String(row[cLink]  || '').trim() : ''
    };
    if (status === 'Site Visit Confirmed')                 appt.push(rec);
    else if (status === 'Quotation Sent' || qtRecent)      qt.push(rec);
    else                                                   other.push(rec);
  }

  const lines = [];
  lines.push('🔎 OUTAGE GAP SCAN — last ' + hrs + 'h (cutoff ' + _mytStamp(cutoff) + ' MYT)');
  const section = function(title, hint, arr) {
    lines.push('', title + ' — ' + arr.length);
    if (hint) lines.push('  (' + hint + ')');
    arr.forEach(function(r) {
      lines.push('  • ' + (r.svId || '(no group)') + '  ' + (r.name || '(no name)') +
        ' — ' + r.status + ' @ ' + r.changedAt +
        (r.groupLink ? '  🔗 ' + r.groupLink : ''));
    });
  };
  section('📆 APPT CONFIRMATIONS', 'verify the group got the slot/date confirmation (Dana\'s class)', appt);
  section('🧾 QT SENDS', 'verify the quote/PDF reached the group', qt);
  section('🔁 OTHER PHASE MOVES', 'verify group rename + any phase notification', other);
  const report = lines.join('\n');
  Logger.log(report);
  return { hoursBack: hrs, cutoffMyt: _mytStamp(cutoff), appt: appt, qt: qt, other: other, report: report };
}

// Round 100 — read-only diagnostic: explain why a card is (not) in the caller
// call list. The call queue (_callerQueues) includes a card ONLY when all four
// gates pass: Status === 'Quotation Sent', a Caller is assigned, Call Outcome
// is not accepted/rejected, and Next Call Date is empty or due (<= today MYT).
// QT-MMYY-NNN / SE-MMYY-NNN codes and Group Name (AE) have NO bearing on the
// queue — a QT PDF renames the group independently of the Status shift.
// Pass any substring of the customer's Name, Phone, or Group Name (AE)
// (e.g. 'mandee' or '0626-047'). Sends nothing, writes nothing.
function whyNotInCallList(query) {
  const q = String(query || '').trim().toLowerCase();
  if (!q) { Logger.log('whyNotInCallList: pass a name / phone / QT-SV code, e.g. whyNotInCallList("mandee")'); return []; }

  const sheet = getSheet();
  const h = getHeaders(sheet);
  const data = sheet.getDataRange().getValues();
  const col = function(name) { return h.colByName[name] ? h.colByName[name] - 1 : -1; };
  const cStatus = col('Status'), cCaller = col('Caller'), cOutcome = col('Call Outcome'),
        cNext = col('Next Call Date'), cName = col('Name'), cPhone = col('Phone'),
        cGName = col('Group Name (AE)'), cQuote = col('Quotation (RM)');
  const today = _mytDateStr();

  const lines = ['🔎 WHY-NOT-IN-CALL-LIST — query "' + query + '" (today ' + today + ' MYT)'];
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const name   = cName  >= 0 ? String(row[cName]  || '').trim() : '';
    const phone  = cPhone >= 0 ? String(row[cPhone] || '').trim() : '';
    const gname  = cGName >= 0 ? String(row[cGName] || '').trim() : '';
    if ((name + ' ' + phone + ' ' + gname).toLowerCase().indexOf(q) === -1) continue;

    const status  = cStatus  >= 0 ? String(row[cStatus]  || '').trim() : '';
    const caller  = cCaller  >= 0 ? String(row[cCaller]  || '').trim() : '';
    const outcome = cOutcome >= 0 ? String(row[cOutcome] || '').trim() : '';
    const nextDate = cNext   >= 0 ? _normalizeDateStr(row[cNext]) : '';
    const quote   = cQuote   >= 0 ? (Number(row[cQuote]) || 0) : 0;

    const g1 = status === 'Quotation Sent';
    const g2 = !!caller;
    const g3 = outcome !== 'accepted' && outcome !== 'rejected';
    const g4 = !nextDate || nextDate <= today;
    const inList = g1 && g2 && g3 && g4;

    let reason = '';
    if (!g1)      reason = 'Status is "' + (status || '(blank)') + '", not "Quotation Sent" — the queue only holds Quotation Sent cards.';
    else if (!g2) reason = 'No Caller assigned — run backfillCallers() to assign Alvin/Ken to QS cards.';
    else if (!g3) reason = 'Call Outcome is "' + outcome + '" — already closed, intentionally dropped from the queue.';
    else if (!g4) reason = 'Next Call Date ' + nextDate + ' is in the future — appears on/after that date.';

    const rec = { row: i + 1, name: name, phone: phone, groupName: gname, status: status,
      caller: caller, callOutcome: outcome, nextCallDate: nextDate, quotationRm: quote,
      inCallList: inList, reason: reason || 'all gates pass' };
    out.push(rec);

    lines.push('',
      '▸ ' + (gname || '(no group)') + '  ' + (name || '(no name)') + '  ' + (phone || '(no phone)') + '  [row ' + (i + 1) + ']',
      '   ' + (g1 ? '✅' : '❌') + ' Status = "Quotation Sent"     (actual: "' + (status || '(blank)') + '")',
      '   ' + (g2 ? '✅' : '❌') + ' Caller assigned               (actual: "' + (caller || '(blank)') + '")',
      '   ' + (g3 ? '✅' : '❌') + ' Outcome not accepted/rejected (actual: "' + (outcome || '(blank)') + '")',
      '   ' + (g4 ? '✅' : '❌') + ' Next Call Date due/empty      (actual: "' + (nextDate || '(blank)') + '", today ' + today + ')',
      '   ' + (inList ? '➡️ IN the call list ✅' : '➡️ NOT in the call list ❌ — ' + reason));
  }

  if (!out.length) lines.push('', '⚠️ No card matched "' + query + '" (searched Name, Phone, Group Name (AE)).');
  const report = lines.join('\n');
  Logger.log(report);
  return out;
}

// Core engine: one sheet read, returns per-rule {rule, total, violations[]}.
function _adminScanViolations() {
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const data = sheet.getDataRange().getValues();
  const col = function(name) { return h.colByName[name] ? h.colByName[name] - 1 : -1; };
  const cStatus = col('Status'), cChangedAt = col('Status Changed At'),
        cMsgAt = col('Last Admin Msg At'), cMsg = col('Last Admin Msg'),
        cName = col('Name'), cPhone = col('Phone'), cAssign = col('Assigned To'),
        cLink = col('Group Invite Link (AJ)'), cAppt = col('Date Appt Confirmed');
  const now = Date.now();
  const todayStr = _mytDateStr();

  const out = ADMIN_SCAN_RULES.map(function(r) { return { key: r.key, icon: r.icon, label: r.label, action: r.action, total: 0, violations: [] }; });

  for (let i = 1; i < data.length; i++) {
    const status = String(data[i][cStatus] || '').trim();
    for (let r = 0; r < ADMIN_SCAN_RULES.length; r++) {
      const rule = ADMIN_SCAN_RULES[r];
      if (rule.phases.indexOf(status) === -1) continue;
      out[r].total++;
      const phaseAt = _scanToMs(cChangedAt >= 0 ? data[i][cChangedAt] : 0);
      const msgAt   = _scanToMs(cMsgAt >= 0 ? data[i][cMsgAt] : 0);
      // Round 87 — 'appt' basis (SVC): flag when the appointment date has
      // already passed (or no date is recorded at all) while the card is
      // still sitting in Site Visit Confirmed.
      if (rule.basis === 'appt') {
        const apptStr = cAppt >= 0 ? _normalizeDateStr(data[i][cAppt]) : '';
        if (apptStr && apptStr >= todayStr) continue;  // appointment today/future — fine
        const apptMs = apptStr ? Date.parse(apptStr + 'T00:00:00+08:00') : 0;
        out[r].violations.push({
          phase: status,
          name: cName >= 0 ? String(data[i][cName] || '').trim() : '',
          phone: cPhone >= 0 ? String(data[i][cPhone] || '').trim() : '',
          assignedTo: cAssign >= 0 ? String(data[i][cAssign] || '').trim() : '',
          groupLink: cLink >= 0 ? String(data[i][cLink] || '').trim() : '',
          ageHours: Math.round((now - (apptMs || phaseAt || now)) / 3600000),
          apptDate: apptStr,
          lastAdminMsg: cMsg >= 0 ? _snippet(String(data[i][cMsg] || ''), 90) : '',
          lastAdminMsgAgoH: msgAt ? Math.round((now - msgAt) / 3600000) : null,
        });
        continue;
      }
      // 'phase' rules: only moving the card resets the clock.
      // 'msg' rules: entering the phase OR an admin msg resets it.
      const reference = rule.basis === 'msg' ? Math.max(phaseAt, msgAt) : phaseAt;
      if (!reference) continue; // no usable timestamp — skip rather than false-flag
      const ageHours = (now - reference) / 3600000;
      if (ageHours <= rule.maxHours) continue;
      out[r].violations.push({
        phase: status,
        name: cName >= 0 ? String(data[i][cName] || '').trim() : '',
        phone: cPhone >= 0 ? String(data[i][cPhone] || '').trim() : '',
        assignedTo: cAssign >= 0 ? String(data[i][cAssign] || '').trim() : '',
        groupLink: cLink >= 0 ? String(data[i][cLink] || '').trim() : '',
        ageHours: Math.round(ageHours),
        lastAdminMsg: cMsg >= 0 ? _snippet(String(data[i][cMsg] || ''), 90) : '',
        lastAdminMsgAgoH: msgAt ? Math.round((now - msgAt) / 3600000) : null,
      });
    }
  }
  // Oldest first within each rule
  out.forEach(function(r) { r.violations.sort(function(a, b) { return b.ageHours - a.ageHours; }); });
  return out;
}

// doPost action 'adminScan' — feeds the kanban Phase Scan board.
function handleAdminScan(body) {
  return jsonResponse({ status: 'ok', generatedAt: new Date().toISOString(), rules: _adminScanViolations() });
}

// Human "3 days" / "1 day 4h" / "18h" from hours.
function _scanAge(hours) {
  if (hours >= 48) return Math.floor(hours / 24) + ' days';
  if (hours >= 24) return '1 day ' + (hours - 24) + 'h';
  return hours + 'h';
}

function _buildAdminScanMessage(rules) {
  const totalV = rules.reduce(function(s, r) { return s + r.violations.length; }, 0);
  if (!totalV) return '';
  const lines = [];
  lines.push('📋 *PHASE SCAN — ' + _mytDateStr() + '*');
  lines.push('_' + totalV + ' card' + (totalV > 1 ? 's' : '') + ' need action_');
  rules.forEach(function(r) {
    if (!r.violations.length) return;
    lines.push('', '', r.icon + ' *' + r.label + ' — ' + r.violations.length + '/' + r.total + '*');
    lines.push('_' + r.action + '_', '');
    r.violations.forEach(function(v, i) {
      let line = (i + 1) + '. *' + (v.name || '(no name)') + '*';
      if (r.key === 'svcExpired') {
        line += ' — ' + (v.apptDate ? 'appt was ' + v.apptDate : 'no appt date recorded');
      } else if (r.key === 'qsFollowup' || r.key === 'payment') {
        line += ' — last admin msg ' + (v.lastAdminMsgAgoH === null ? 'never' : _scanAge(v.lastAdminMsgAgoH) + ' ago');
      } else {
        line += ' — ' + _scanAge(v.ageHours) + ' in phase';
      }
      if (v.assignedTo) line += ' (' + v.assignedTo + ')';
      lines.push(line);
      if (v.phone)     lines.push('    📞 ' + v.phone);
      if (v.groupLink) lines.push('    🔗 ' + v.groupLink);
      if (i < r.violations.length - 1) lines.push('');
    });
  });
  return lines.join('\n');
}

// Trigger target — installed every 30 min; self-gates to the 9 AM MYT hour
// and sends at most once per MYT day (pattern of sendSupervisorDailyReminders).
function sendAdminScanDigest() {
  const mytHour = new Date(Date.now() + 8 * 60 * 60 * 1000).getUTCHours();
  if (mytHour !== 9) return;
  const props = PropertiesService.getScriptProperties();
  const today = _mytDateStr();
  if (props.getProperty('lastAdminScanDate') === today) return;
  const result = _doAdminScanDigest();
  props.setProperty('lastAdminScanDate', today);
  Logger.log('sendAdminScanDigest: ' + JSON.stringify(result));
}

// Manual test from the editor — bypasses hour + daily guards.
function testAdminScanDigest() {
  Logger.log('testAdminScanDigest: ' + JSON.stringify(_doAdminScanDigest()));
}

// DM the scan to every Users-tab admin with a phone. Skips when clean.
function _doAdminScanDigest() {
  const msg = _buildAdminScanMessage(_adminScanViolations());
  if (!msg) return { sent: 0, reason: 'all phases clean' };
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!usersSheet) return { error: 'Users tab missing' };
  const u = usersSheet.getDataRange().getValues();
  let sent = 0;
  for (let i = 1; i < u.length; i++) {
    if (String(u[i][3] || '').trim().toLowerCase() !== 'admin') continue;
    const phone = String(u[i][4] || '').replace(/\D/g, '');
    if (!phone) continue;
    _sendWhapiText(phone, msg);
    sent++;
    Utilities.sleep(600);
  }
  return { sent: sent };
}

// One-time: install the 30-min trigger (self-gated to 9 AM MYT). Idempotent.
function setupAdminScanTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendAdminScanDigest') {
      Logger.log('setupAdminScanTrigger: trigger already installed');
      return;
    }
  }
  ScriptApp.newTrigger('sendAdminScanDigest').timeBased().everyMinutes(30).create();
  Logger.log('setupAdminScanTrigger: installed (every 30 min, self-gated to 9 AM MYT)');
}

// ================================================================
// Round 150 — Ops phase-scan → Telegram ("Team Ops Bot")
// ----------------------------------------------------------------
// ADDITIVE. Pushes the SAME daily phase-scan (_adminScanViolations +
// _buildAdminScanMessage) to the ops Telegram bot, alongside the existing
// 9 AM WhatsApp admin digest. Nothing existing is modified.
//
// Script Properties (Project Settings → Script Properties — NOT in this repo):
//   TELEGRAM_OPS_BOT_TOKEN = BotFather token for the Team Ops Bot
//   TELEGRAM_OPS_CHAT_IDS  = comma-separated Telegram chat ids to DM
//                            (each person must /start the bot once first)
//
// One-time from the editor:
//   1) set the two Script Properties above
//   2) testAdminScanTelegram()       → sends you the scan now (or "all clean")
//   3) setupOpsScanTelegramTrigger()  → installs the daily 9 AM MYT push
// ================================================================
function _opsTgToken_() {
  return String(PropertiesService.getScriptProperties().getProperty('TELEGRAM_OPS_BOT_TOKEN') || '').trim();
}
function _opsTgChatIds_() {
  const raw = String(PropertiesService.getScriptProperties().getProperty('TELEGRAM_OPS_CHAT_IDS') || '').trim();
  return raw ? raw.split(/[,\s]+/).filter(String) : [];
}
// WhatsApp *bold* / _italic_ markers → plain text (reliable on Telegram, no parse errors).
function _tgPlain(s) { return String(s || '').replace(/\*/g, '').replace(/_/g, ''); }

function _sendOpsTelegram(chatId, text) {
  const token = _opsTgToken_();
  if (!token) return { ok: false, error: 'TELEGRAM_OPS_BOT_TOKEN not set' };
  try {
    const resp = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
      method: 'post', contentType: 'application/json',
      payload: JSON.stringify({ chat_id: String(chatId), text: text, disable_web_page_preview: true }),
      muteHttpExceptions: true
    });
    const j = JSON.parse(resp.getContentText() || '{}');
    return { ok: !!j.ok, error: j.ok ? null : (j.description || 'send failed') };
  } catch (e) { return { ok: false, error: String(e) }; }
}

// Build the phase-scan and DM every ops Telegram subscriber. Skips when clean.
function sendAdminScanTelegram() {
  const msg = _buildAdminScanMessage(_adminScanViolations());
  if (!msg) return { sent: 0, reason: 'all phases clean' };
  const text = _tgPlain(msg);
  const ids = _opsTgChatIds_();
  if (!ids.length) return { sent: 0, reason: 'no TELEGRAM_OPS_CHAT_IDS set' };
  let sent = 0; const errors = [];
  ids.forEach(function(id) {
    const r = _sendOpsTelegram(id, text);
    if (r.ok) sent++; else errors.push(id + ': ' + r.error);
    Utilities.sleep(300);
  });
  return { sent: sent, total: ids.length, errors: errors };
}

// Manual test from the editor — always sends something, even if phases are clean.
function testAdminScanTelegram() {
  const ids = _opsTgChatIds_();
  const msg = _buildAdminScanMessage(_adminScanViolations());
  const text = msg ? _tgPlain(msg) : ('OK Phase scan test - all phases clean right now (' + _mytDateStr() + ').');
  const out = ids.map(function(id) { return { id: id, r: _sendOpsTelegram(id, text) }; });
  Logger.log('testAdminScanTelegram: ' + JSON.stringify(out));
  return out;
}

// Trigger target — installed every 30 min; self-gates to 9 AM MYT, once/day.
function sendOpsScanTelegramDaily() {
  const mytHour = new Date(Date.now() + 8 * 60 * 60 * 1000).getUTCHours();
  if (mytHour !== 9) return;
  const props = PropertiesService.getScriptProperties();
  const today = _mytDateStr();
  if (props.getProperty('lastOpsScanTgDate') === today) return;
  const r = sendAdminScanTelegram();
  props.setProperty('lastOpsScanTgDate', today);
  Logger.log('sendOpsScanTelegramDaily: ' + JSON.stringify(r));
}

// One-time: install the 30-min trigger (self-gated to 9 AM MYT). Idempotent.
function setupOpsScanTelegramTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendOpsScanTelegramDaily') {
      Logger.log('setupOpsScanTelegramTrigger: already installed');
      return;
    }
  }
  ScriptApp.newTrigger('sendOpsScanTelegramDaily').timeBased().everyMinutes(30).create();
  Logger.log('setupOpsScanTelegramTrigger: installed (every 30 min, self-gated to 9 AM MYT)');
}

// ================================================================
// Round 86 — Sales report: scoreboard + weekly meeting agenda
// ================================================================
// One handler feeds the kanban "Sales Report" modal:
//  - people[]:      per-salesperson scoreboard for the date range
//                   (visits = estimations submitted; conversion from the
//                   estimated leads' CURRENT status)
//  - appointments[]: appointments confirmed in range per Assigned To
//                   (captures visits that produced no estimate)
//  - meeting[]:     per-salesperson agenda — every ACTIVE card in
//                   Pending QT / Quotation Sent with days-in-phase,
//                   last admin/customer msgs, notes, links (for the
//                   weekly director 1-on-1; independent of date range)

// Round 91 — I.Date → Downpayment → Job In Progress → Pending Balance.
const SALES_FUNNEL = ['New Lead','Pending Invitation','Pending Site Visit',
  'Site Visit Confirmed','Pending QT','Quotation Sent','Pending I.Date',
  'I.Date Confirmed','Pending Downpayment','Job In Progress','Pending Balance',
  'Job Complete','Receipt Sent','Completed'];
const SALES_LOST = ['Rejected', 'Lost', 'Cold Lead', 'Out of Area'];

// ================================================================
// Round 110 — Ad Analysis Report: job cards accumulated per Ad ID,
// bucketed by funnel phase. Read-only aggregate (mirrors salesReport).
// body: {from?, to?, secret} — optional Date-Lead-In range; default all-time.
// ================================================================
function handleAdReport(body) {
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const data = sheet.getDataRange().getValues();
  const col = function(n) { return h.colByName[n] ? h.colByName[n] - 1 : -1; };
  const cAd = col('Ad ID'), cStatus = col('Status'), cLeadIn = col('Date Lead In');

  const from = String(body.from || '').trim();
  const to = String(body.to || '').trim();
  const wonIdx = SALES_FUNNEL.indexOf('Pending Downpayment');

  const ads = {};   // adId -> aggregate
  let noAdCount = 0, scanned = 0;
  for (let i = 1; i < data.length; i++) {
    // Optional date filter by Date Lead In (YYYY-MM-DD).
    if ((from || to) && cLeadIn >= 0) {
      const d = _normalizeDateStr(data[i][cLeadIn]);
      if (!d) continue;
      if (from && d < from) continue;
      if (to && d > to) continue;
    }
    const adRaw = cAd >= 0 ? String(data[i][cAd] || '').trim() : '';
    const adId = adRaw.replace(/\.0+$/, '');  // strip Sheets number artifact
    if (!adId) { noAdCount++; continue; }
    scanned++;
    const status = cStatus >= 0 ? String(data[i][cStatus] || '').trim() : '';
    if (!ads[adId]) ads[adId] = { adId: adId, total: 0, psv: 0, svc: 0, qt: 0, won: 0, lost: 0 };
    const a = ads[adId];
    a.total++;
    const fi = SALES_FUNNEL.indexOf(status);
    if (status === 'Pending Site Visit') a.psv++;
    else if (status === 'Site Visit Confirmed') a.svc++;
    else if (status === 'Quotation Sent') a.qt++;
    if (fi >= wonIdx && wonIdx >= 0) a.won++;
    else if (SALES_LOST.indexOf(status) !== -1) a.lost++;
  }

  const list = Object.keys(ads).map(function(k) {
    const a = ads[k];
    a.conv = a.total ? Math.round(100 * a.won / a.total) : 0;
    return a;
  }).sort(function(x, y) { return y.total - x.total || y.won - x.won; });

  const totals = list.reduce(function(t, a) {
    t.total += a.total; t.psv += a.psv; t.svc += a.svc; t.qt += a.qt; t.won += a.won; t.lost += a.lost;
    return t;
  }, { total: 0, psv: 0, svc: 0, qt: 0, won: 0, lost: 0 });
  totals.conv = totals.total ? Math.round(100 * totals.won / totals.total) : 0;

  return jsonResponse({ status: 'ok', ads: list, totals: totals, noAdCount: noAdCount,
    adCount: list.length, from: from, to: to });
}

// Round 87.1 — team labels and person names that are the SAME person merge
// in all reports (scoreboard, appointments, meeting agenda attribution).
const SALES_ALIASES = {
  'team a':  'William',
  'team kl': 'William',
  'team b':  'Wong',
  'team jb': 'Osment',
};

// "William (KL)" -> "William"; team aliases resolved; case-insensitive merge key.
function _normPerson(name) {
  const n = String(name || '').replace(/\s*\(.*\)\s*$/, '').trim();
  return SALES_ALIASES[n.toLowerCase()] || n;
}
function _personKey(name) { return _normPerson(name).toLowerCase(); }
function _last8(phone) {
  const p = String(phone || '').replace(/\D/g, '');
  return p.length >= 8 ? p.slice(-8) : p;
}

function handleSalesReport(body) {
  // Range: MYT-inclusive YYYY-MM-DD strings; default last 30 days.
  const todayStr = _mytDateStr();
  let from = String(body.from || '').trim();
  let to = String(body.to || '').trim() || todayStr;
  if (!from) {
    const d = new Date(Date.now() + 8 * 3600 * 1000);
    d.setUTCDate(d.getUTCDate() - 30);
    from = d.toISOString().slice(0, 10);
  }
  const fromMs = Date.parse(from + 'T00:00:00+08:00');
  const toMs = Date.parse(to + 'T23:59:59+08:00');

  // ── Lead sheet index (phone last8 -> lead info) ──
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const data = sheet.getDataRange().getValues();
  const col = function(name) { return h.colByName[name] ? h.colByName[name] - 1 : -1; };
  const cPhone = col('Phone'), cName = col('Name'), cStatus = col('Status'),
        cAssign = col('Assigned To'), cChangedAt = col('Status Changed At'),
        cLoc = col('Location'), cProblem = col('Problem Type'),
        cNotes = col('Notes'), cFu = col('Follow Up Count (AK)'),
        cMsg = col('Last Admin Msg'), cMsgAt = col('Last Admin Msg At'),
        cCust = col('Last Customer Msg (AM)'), cLink = col('Group Invite Link (AJ)'),
        cPdf = col('Quotation PDF URL'), cApptDate = col('Date Appt Confirmed'),
        cQuoteRm = col('Quotation (RM)'), cTotSqft = col('Total Sqft'),
        cQtIssued = col('Date QT Issued');
  const leadByPhone = {};
  for (let i = 1; i < data.length; i++) {
    const k = _last8(data[i][cPhone]);
    if (k) leadByPhone[k] = data[i];
  }

  // ── Estimations in range, latest SE per unique lead ──
  const est = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName('Estimations');
  const people = {};   // key -> aggregate
  const estPhones = {}; // Round 104 — last8 of every estimation (any date) for hybrid de-dupe
  let dataSinceMs = 0;
  if (est) {
    const eh = getHeaders(est);
    const ed = est.getDataRange().getValues();
    const ec = function(name) { return eh.colByName[name] ? eh.colByName[name] - 1 : -1; };
    const eSe = ec('SE No'), ePhone = ec('Phone'), eName = ec('Name'), eTs = ec('Timestamp'),
          eBy = ec('Submitted By'), eTotal = ec('Grand Total'), eSqft = ec('Total Sqft');
    // latest SE per (person, lead)
    const latest = {};  // personKey|last8 -> {ts, row}
    for (let i = 1; i < ed.length; i++) {
      const ephk = _last8(ed[i][ePhone]);
      if (ephk) estPhones[ephk] = 1;  // Round 104 — any-date estimation phones
      const ts = _scanToMs(ed[i][eTs]);
      if (!ts) continue;
      if (!dataSinceMs || ts < dataSinceMs) dataSinceMs = ts;
      if (ts < fromMs || ts > toMs) continue;
      const pk = _personKey(ed[i][eBy]) || 'unassigned';
      if (!people[pk]) people[pk] = { person: _normPerson(ed[i][eBy]) || 'Unassigned', visits: 0, leadKeys: {}, quotedRm: 0, won: 0, wonRm: 0, lost: 0, open: 0, drill: [] };
      people[pk].visits++;
      const lk = pk + '|' + _last8(ed[i][ePhone]);
      if (!latest[lk] || ts > latest[lk].ts) latest[lk] = { ts: ts, row: ed[i], pk: pk };
    }
    Object.keys(latest).forEach(function(lk) {
      const L = latest[lk];
      const p = people[L.pk];
      const phoneKey = _last8(L.row[ePhone]);
      p.leadKeys[phoneKey] = 1;
      const rm = Number(L.row[eTotal]) || 0;
      p.quotedRm += rm;
      const lead = leadByPhone[phoneKey];
      const status = lead ? String(lead[cStatus] || '').trim() : '(lead not found)';
      const fi = SALES_FUNNEL.indexOf(status);
      let bucket = 'open';
      if (fi >= SALES_FUNNEL.indexOf('Pending Downpayment')) bucket = 'won';
      else if (SALES_LOST.indexOf(status) !== -1) bucket = 'lost';
      if (bucket === 'won') { p.won++; p.wonRm += rm; }
      else if (bucket === 'lost') p.lost++;
      else p.open++;
      p.drill.push({
        name: String(L.row[eName] || '').trim(),
        phone: String(L.row[ePhone] || '').trim(),
        seNo: String(L.row[eSe] || '').trim(),
        rm: rm,
        sqft: Number(L.row[eSqft]) || 0,
        status: status,
        bucket: bucket,
        daysAgo: Math.floor((Date.now() - L.ts) / 86400000),
      });
    });
  }
  // Round 104 — Hybrid credit: quoted/won leads with NO estimation row (quotes
  // made directly in AutoCount, bypassing the Estimation Builder) are credited
  // to their Assigned To (team->person via SALES_ALIASES), using the lead's
  // Quotation (RM). Range-filtered by Date QT Issued (fallback Status Changed
  // At). 'visits' is left untouched (it means estimations submitted).
  {
    const qsI = SALES_FUNNEL.indexOf('Quotation Sent');
    const dpI = SALES_FUNNEL.indexOf('Pending Downpayment');
    for (let i = 1; i < data.length; i++) {
      const status = String(data[i][cStatus] || '').trim();
      const fi = SALES_FUNNEL.indexOf(status);
      if (fi < qsI) continue;                       // not yet quoted (skips lost/pre-quote)
      const ph = _last8(data[i][cPhone]);
      if (!ph || estPhones[ph]) continue;           // has an estimation -> already credited
      let saleMs = cQtIssued >= 0 ? _scanToMs(data[i][cQtIssued]) : 0;
      if (!saleMs && cChangedAt >= 0) saleMs = _scanToMs(data[i][cChangedAt]);
      if (!saleMs || saleMs < fromMs || saleMs > toMs) continue;
      const pk = _personKey(data[i][cAssign]) || 'unassigned';
      if (!people[pk]) people[pk] = { person: _normPerson(data[i][cAssign]) || 'Unassigned', visits: 0, leadKeys: {}, quotedRm: 0, won: 0, wonRm: 0, lost: 0, open: 0, drill: [] };
      const p = people[pk];
      if (p.leadKeys[ph]) continue;                 // de-dupe
      p.leadKeys[ph] = 1;
      const rm = cQuoteRm >= 0 ? (Number(data[i][cQuoteRm]) || 0) : 0;
      p.quotedRm += rm;
      const won = fi >= dpI;
      if (won) { p.won++; p.wonRm += rm; } else { p.open++; }
      p.drill.push({
        name: String(data[i][cName] || '').trim(),
        phone: String(data[i][cPhone] || '').trim(),
        seNo: '(AutoCount QT)',
        rm: rm,
        sqft: cTotSqft >= 0 ? (Number(data[i][cTotSqft]) || 0) : 0,
        status: status,
        bucket: won ? 'won' : 'open',
        daysAgo: Math.floor((Date.now() - saleMs) / 86400000),
      });
    }
  }

  const peopleOut = Object.keys(people).map(function(pk) {
    const p = people[pk];
    p.leads = Object.keys(p.leadKeys).length;
    delete p.leadKeys;
    p.drill.sort(function(a, b) { return b.rm - a.rm; });
    return p;
  }).sort(function(a, b) { return b.wonRm - a.wonRm || b.quotedRm - a.quotedRm; });

  // ── Appointments confirmed in range, per Assigned To ──
  const appts = {};
  if (cApptDate >= 0) {
    for (let i = 1; i < data.length; i++) {
      const ds = _normalizeDateStr(data[i][cApptDate]);
      if (!ds || ds < from || ds > to) continue;
      const pk = _personKey(data[i][cAssign]) || 'unassigned';
      if (!appts[pk]) appts[pk] = { person: _normPerson(data[i][cAssign]) || 'Unassigned', count: 0 };
      appts[pk].count++;
    }
  }

  // ── Meeting agenda: ACTIVE Pending QT + Quotation Sent cards per person ──
  // Attribution: latest SE's Submitted By (any date), else Assigned To.
  const seByPhone = {};  // last8 -> {ts, by, seNo, rm, sqft}
  if (est) {
    const eh = getHeaders(est);
    const ed = est.getDataRange().getValues();
    const ec = function(name) { return eh.colByName[name] ? eh.colByName[name] - 1 : -1; };
    const eSe = ec('SE No'), ePhone = ec('Phone'), eTs = ec('Timestamp'),
          eBy = ec('Submitted By'), eTotal = ec('Grand Total'), eSqft = ec('Total Sqft');
    for (let i = 1; i < ed.length; i++) {
      const k = _last8(ed[i][ePhone]);
      const ts = _scanToMs(ed[i][eTs]);
      if (!k || !ts) continue;
      if (!seByPhone[k] || ts > seByPhone[k].ts) {
        seByPhone[k] = { ts: ts, by: String(ed[i][eBy] || '').trim(), seNo: String(ed[i][eSe] || '').trim(), rm: Number(ed[i][eTotal]) || 0, sqft: Number(ed[i][eSqft]) || 0 };
      }
    }
  }
  const meeting = {};
  const pipeline = {};  // Round 88 — cards that moved PAST Quotation Sent
  const now = Date.now();
  const qsIdx = SALES_FUNNEL.indexOf('Quotation Sent');
  for (let i = 1; i < data.length; i++) {
    const status = String(data[i][cStatus] || '').trim();
    const fIdx = SALES_FUNNEL.indexOf(status);
    let bucket = '';
    let apptDate = '';
    if (fIdx > qsIdx) {
      bucket = 'pipeline';  // confirmed sale — anywhere after Quotation Sent
    } else if (status === 'Site Visit Confirmed') {
      // Round 87.2 — SVC joins the agenda only when the visit date has
      // already passed (or none recorded): visit done but card never moved.
      apptDate = cApptDate >= 0 ? _normalizeDateStr(data[i][cApptDate]) : '';
      if (apptDate && apptDate >= todayStr) continue;
      bucket = 'meeting';
    } else if (status === 'Pending QT' || status === 'Quotation Sent') {
      bucket = 'meeting';
    } else {
      continue;
    }
    const phoneKey = _last8(data[i][cPhone]);
    const se = seByPhone[phoneKey];
    const personRaw = (se && se.by) || String(data[i][cAssign] || '').trim();
    const pk = _personKey(personRaw) || 'unassigned';
    const phaseAt = _scanToMs(cChangedAt >= 0 ? data[i][cChangedAt] : 0);
    const msgAt = _scanToMs(cMsgAt >= 0 ? data[i][cMsgAt] : 0);
    // Round 88 — value/sqft: latest SE first, lead columns as fallback.
    const rmVal = se && se.rm ? se.rm : (cQuoteRm >= 0 ? (Number(data[i][cQuoteRm]) || 0) : 0);
    const sqftVal = se && se.sqft ? se.sqft : (cTotSqft >= 0 ? (Number(data[i][cTotSqft]) || 0) : 0);
    if (bucket === 'pipeline') {
      if (!pipeline[pk]) pipeline[pk] = { person: _normPerson(personRaw) || 'Unassigned', cards: [] };
      pipeline[pk].cards.push({
        name: cName >= 0 ? String(data[i][cName] || '').trim() : '',
        phone: String(data[i][cPhone] || '').trim(),
        status: status,
        daysInPhase: phaseAt ? Math.floor((now - phaseAt) / 86400000) : null,
        rm: rmVal,
        sqft: sqftVal,
      });
      continue;
    }
    if (!meeting[pk]) meeting[pk] = { person: _normPerson(personRaw) || 'Unassigned', cards: [] };
    meeting[pk].cards.push({
      name: cName >= 0 ? String(data[i][cName] || '').trim() : '',
      phone: String(data[i][cPhone] || '').trim(),
      status: status,
      apptDate: apptDate,
      daysInPhase: phaseAt ? Math.floor((now - phaseAt) / 86400000) : null,
      location: cLoc >= 0 ? String(data[i][cLoc] || '').trim() : '',
      problem: cProblem >= 0 ? String(data[i][cProblem] || '').trim() : '',
      seNo: se ? se.seNo : '',
      rm: rmVal,
      sqft: sqftVal,
      lastAdminMsg: cMsg >= 0 ? _snippet(String(data[i][cMsg] || ''), 120) : '',
      lastAdminMsgAgoH: msgAt ? Math.round((now - msgAt) / 3600000) : null,
      lastCustomerMsg: cCust >= 0 ? _snippet(String(data[i][cCust] || ''), 120) : '',
      fuCount: cFu >= 0 ? (Number(data[i][cFu]) || 0) : 0,
      notes: cNotes >= 0 ? _snippet(String(data[i][cNotes] || ''), 200) : '',
      groupLink: cLink >= 0 ? String(data[i][cLink] || '').trim() : '',
      pdfUrl: cPdf >= 0 ? String(data[i][cPdf] || '').trim() : '',
    });
  }
  const meetingOut = Object.keys(meeting).map(function(pk) {
    const m = meeting[pk];
    // Round 87.2 — expired-visit SVC opens the meeting, then Pending QT,
    // then Quotation Sent; oldest-in-phase first within each.
    const _order = { 'Site Visit Confirmed': 0, 'Pending QT': 1, 'Quotation Sent': 2 };
    m.cards.sort(function(a, b) {
      if (a.status !== b.status) return (_order[a.status] || 0) - (_order[b.status] || 0);
      return (b.daysInPhase || 0) - (a.daysInPhase || 0);
    });
    return m;
  }).sort(function(a, b) { return b.cards.length - a.cards.length; });

  // Round 88 — pipeline sorted by funnel order then days-in-phase.
  const pipelineOut = Object.keys(pipeline).map(function(pk) {
    const m = pipeline[pk];
    m.cards.sort(function(a, b) {
      const fa = SALES_FUNNEL.indexOf(a.status), fb = SALES_FUNNEL.indexOf(b.status);
      if (fa !== fb) return fa - fb;
      return (b.daysInPhase || 0) - (a.daysInPhase || 0);
    });
    return m;
  }).sort(function(a, b) { return b.cards.length - a.cards.length; });

  return jsonResponse({
    status: 'ok', from: from, to: to,
    dataSince: dataSinceMs ? new Date(dataSinceMs).toISOString().slice(0, 10) : '',
    people: peopleOut,
    appointments: Object.keys(appts).map(function(k) { return appts[k]; }).sort(function(a, b) { return b.count - a.count; }),
    meeting: meetingOut,
    pipeline: pipelineOut,
  });
}

// One-time: append the 'Last Admin Msg At' column to the lead sheet.
function bootstrapLastAdminMsgAtColumn() {
  const sheet = getSheet();
  const h = getHeaders(sheet);
  if (h.colByName['Last Admin Msg At']) {
    Logger.log('bootstrapLastAdminMsgAtColumn: column already present, nothing to do');
    return;
  }
  const lastCol = sheet.getLastColumn();
  sheet.getRange(1, lastCol + 1).setValue('Last Admin Msg At');
  Logger.log('bootstrapLastAdminMsgAtColumn: added Last Admin Msg At');
}

// ================================================================
// Round 90 — caller (telesales) follow-up: queue, reminders, logging, report
// ================================================================

const CALLS_SHEET = 'Calls';
const CALLS_HEADERS = ['Timestamp', 'Phone', 'Name', 'Caller', 'Outcome', 'Next Call Date', 'Note'];
// Public mini-page the caller opens from the reminder DM.
const CALLER_PAGE_URL = 'https://leakguard.my/caller.html';

// Round 91 — phones of all Users-tab admins (role 'admin', has phone).
function _adminPhones() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!usersSheet) return [];
  const u = usersSheet.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < u.length; i++) {
    if (String(u[i][3] || '').trim().toLowerCase() !== 'admin') continue;
    const p = String(u[i][4] || '').replace(/\D/g, '');
    if (p) out.push(p);
  }
  return out;
}

// Resolve a caller name -> WhatsApp phone via the Users tab (matches Name
// or AssignName, case-insensitive). Returns '' if missing.
function _callerPhone(name) {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  const usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!usersSheet) return '';
  const u = usersSheet.getDataRange().getValues();
  const want = String(name || '').trim().toLowerCase();
  for (let i = 1; i < u.length; i++) {
    const nm = String(u[i][2] || '').trim().toLowerCase();
    const an = String(u[i][5] || '').trim().toLowerCase();
    if (nm === want || an === want) return String(u[i][4] || '').replace(/\D/g, '');
  }
  return '';
}

// Build each caller's open call list: cards they own that are due
// (Next Call Date <= today) and not yet accepted/rejected.
// Returns { Alvin: [...], Ken: [...] } keyed by caller name.
function _callerQueues() {
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const data = sheet.getDataRange().getValues();
  const col = function(n) { return h.colByName[n] ? h.colByName[n] - 1 : -1; };
  const cStatus = col('Status'), cCaller = col('Caller'), cNext = col('Next Call Date'),
        cOutcome = col('Call Outcome'), cName = col('Name'), cPhone = col('Phone'),
        cQuote = col('Quotation (RM)'), cChanged = col('Status Changed At'),
        cLink = col('Group Invite Link (AJ)'), cCount = col('Call Count'),
        cNote = col('Last Call Note');
  const today = _mytDateStr();
  const out = {};
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][cStatus] || '').trim() !== 'Quotation Sent') continue;
    const caller = cCaller >= 0 ? String(data[i][cCaller] || '').trim() : '';
    if (!caller) continue;
    const outcome = cOutcome >= 0 ? String(data[i][cOutcome] || '').trim() : '';
    if (outcome === 'accepted' || outcome === 'rejected') continue;
    const nextDate = cNext >= 0 ? _normalizeDateStr(data[i][cNext]) : '';
    if (nextDate && nextDate > today) continue; // not due yet
    (out[caller] = out[caller] || []).push({
      name: cName >= 0 ? String(data[i][cName] || '').trim() : '',
      phone: cPhone >= 0 ? String(data[i][cPhone] || '').trim() : '',
      quotationRm: cQuote >= 0 ? (Number(data[i][cQuote]) || 0) : 0,
      daysSinceQs: cChanged >= 0 ? _daysSinceMyt(data[i][cChanged]) : -1,
      lastOutcome: outcome,
      nextCallDate: nextDate,
      callCount: cCount >= 0 ? (Number(data[i][cCount]) || 0) : 0,
      lastNote: cNote >= 0 ? String(data[i][cNote] || '').trim() : '',
      groupLink: cLink >= 0 ? String(data[i][cLink] || '').trim() : '',
    });
  }
  // oldest-waiting first
  Object.keys(out).forEach(function(k) { out[k].sort(function(a, b) { return (b.daysSinceQs || 0) - (a.daysSinceQs || 0); }); });
  return out;
}

// callerJobs action — mini-page due list for one caller, each job carrying
// its internal-note history (from the append-only Calls sheet) so the caller
// has context before calling the same client again.
function handleCallerJobs(body) {
  const caller = String(body.caller || '').trim();
  if (!caller) return jsonResponse({status: 'error', message: 'caller required'});
  _ensureCallersAssigned();  // round 101 — adopt any QS card missing a caller before listing
  const queues = _callerQueues();
  let key = caller;
  Object.keys(queues).forEach(function(k) { if (k.toLowerCase() === caller.toLowerCase()) key = k; });
  const jobs = queues[key] || [];

  // Build phone(last8) -> [{date, note}] from the Calls sheet (one read).
  const hist = {};
  const calls = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(CALLS_SHEET);
  if (calls && jobs.length) {
    const cd = calls.getDataRange().getValues();
    const ch = getHeaders(calls);
    const cTs = ch.colByName['Timestamp'] - 1, cPhone = ch.colByName['Phone'] - 1, cNote = ch.colByName['Note'] - 1;
    for (let i = 1; i < cd.length; i++) {
      const note = String(cd[i][cNote] || '').trim();
      if (!note) continue;
      const k = _last8(cd[i][cPhone]);
      (hist[k] = hist[k] || []).push({ date: _normalizeDateStr(cd[i][cTs]), note: note });
    }
  }
  jobs.forEach(function(j) {
    const list = hist[_last8(j.phone)] || [];
    list.reverse(); // newest first
    j.noteHistory = list.slice(0, 50);  // round 142 — full history; caller page shows 3, expands to all
  });
  return jsonResponse({status: 'ok', caller: key, jobs: jobs});
}

// logCall action — caller records an outcome.
// body: {caller, phone, outcome:'follow_up'|'accepted'|'rejected',
//        targetPhase? (accepted), nextDate? (follow_up),
//        note? (internal, kept as history), groupMsg? (follow_up, sent to WA group)}
function handleLogCall(body) {
  const caller = String(body.caller || '').trim();
  const phone = String(body.phone || '').trim();
  const outcome = String(body.outcome || '').trim();
  if (!phone || ['follow_up', 'accepted', 'rejected'].indexOf(outcome) === -1) {
    return jsonResponse({status: 'error', message: 'phone + valid outcome required'});
  }
  const nextDate = _normalizeDateStr(body.nextDate || '');
  if (outcome === 'follow_up' && !/^\d{4}-\d{2}-\d{2}$/.test(nextDate)) {
    return jsonResponse({status: 'error', message: 'follow_up needs a nextDate (YYYY-MM-DD)'});
  }
  const sheet = getSheet();
  const row = findRowByPhone(sheet, phone);
  if (!row) return jsonResponse({status: 'error', message: 'lead not found'});
  const h = getHeaders(sheet);
  const name = (function(){ try { return String(sheet.getRange(row, h.colByName['Name']).getValue() || '').trim(); } catch (_e) { return ''; } })();
  // Round 90.1 — two distinct fields: internal note (private, kept as
  // history) vs groupMsg (customer-facing, posted to the WA group).
  const note = String(body.note || '').slice(0, 500);
  const groupMsg = String(body.groupMsg || '').slice(0, 1000);

  // Append to Calls sheet (append-only history → report + note history).
  // The 'Note' column holds the INTERNAL note only.
  const calls = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(CALLS_SHEET);
  if (calls) {
    calls.appendRow([new Date().toISOString(), phone, name, caller, outcome,
      outcome === 'follow_up' ? nextDate : '', note]);
  }

  // Update the lead row's current call state
  try { setCellByHeader(sheet, row, 'Call Outcome', outcome); } catch (_e) {}
  try { setCellByHeader(sheet, row, 'Last Call At', new Date().toISOString()); } catch (_e) {}
  if (note) { try { setCellByHeader(sheet, row, 'Last Call Note', note); } catch (_e) {} }
  try {
    if (h.colByName['Call Count']) {
      const cur = Number(sheet.getRange(row, h.colByName['Call Count']).getValue() || 0);
      sheet.getRange(row, h.colByName['Call Count']).setValue(cur + 1);
    }
  } catch (_e) {}

  let groupMsgSent = false;
  if (outcome === 'follow_up') {
    try { setCellByHeader(sheet, row, 'Next Call Date', nextDate); } catch (_e) {}
    // Round 90.1 — post the optional customer message into the WA group now.
    if (groupMsg && h.colByName['Group ID (AB)']) {
      const groupId = String(sheet.getRange(row, h.colByName['Group ID (AB)']).getValue() || '').trim();
      if (groupId) { _sendWhapiText(groupId, groupMsg); groupMsgSent = true; }
    }
  } else {
    try { setCellByHeader(sheet, row, 'Next Call Date', ''); } catch (_e) {}
    // Round 90.1 — accepted moves to the caller-chosen phase (default
    // Pending Downpayment); rejected → Rejected.
    let newStatus;
    if (outcome === 'accepted') {
      const tp = String(body.targetPhase || '').trim();
      newStatus = ACCEPT_PHASES.indexOf(tp) !== -1 ? tp : 'Pending Downpayment';
    } else {
      newStatus = 'Rejected';
    }
    let prevStatus = '';
    try { prevStatus = String(sheet.getRange(row, h.colByName['Status']).getValue() || '').trim(); } catch (_e) {}
    try { setCellByHeader(sheet, row, 'Status', newStatus); } catch (_e) {}
    try { setCellByHeader(sheet, row, 'Status Changed At', new Date().toISOString()); } catch (_e) {}
    try { setCellByHeader(sheet, row, 'Changed By', 'Caller:' + caller); } catch (_e) {}
    _resetFuCadenceIfPhaseChanged(sheet, row, prevStatus, newStatus);
    return jsonResponse({status: 'ok', outcome: outcome, newStatus: newStatus});
  }
  return jsonResponse({status: 'ok', outcome: outcome, groupMsgSent: groupMsgSent});
}

// ================================================================
// Round 134 — Phase Scan page (phase_scan.html): per-card note history +
// follow-up snooze. Reuses the append-only Calls sheet — NO new columns.
//   • scan_note     row = a plain traceable note.
//   • scan_followup row = carries a future Next Call Date; the scan hides the
//     card until that date, then it reappears. Kept separate from the caller
//     queue (which reads the lead-row 'Next Call Date'), so the two never
//     interfere.
// ================================================================
function _callsSheet_() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  let s = ss.getSheetByName(CALLS_SHEET);
  if (!s) { s = ss.insertSheet(CALLS_SHEET); s.appendRow(CALLS_HEADERS); }
  return s;
}

// action 'phaseScanState' — one Calls-sheet read → per-phone note history +
// current follow-up snooze. Returns { map: { <last8>: {notes:[{date,by,note}],
// snoozeUntil:'YYYY-MM-DD'} } }. snoozeUntil = Next Call Date of the most
// recent 'scan_followup' row for that phone (client hides the card if it's in
// the future).
function handlePhaseScanState(body) {
  const s = _callsSheet_();
  const map = {};
  const d = s.getDataRange().getValues();
  if (d.length > 1) {
    const h = getHeaders(s);
    const cTs = h.colByName['Timestamp'] - 1, cPhone = h.colByName['Phone'] - 1,
          cBy = h.colByName['Caller'] - 1, cOut = h.colByName['Outcome'] - 1,
          cNext = h.colByName['Next Call Date'] - 1, cNote = h.colByName['Note'] - 1;
    for (let i = 1; i < d.length; i++) {
      const k = _last8(d[i][cPhone]); if (!k) continue;
      const rec = map[k] || (map[k] = { notes: [], snoozeUntil: '', _fuTs: 0 });
      const note = String(d[i][cNote] || '').trim();
      if (note) rec.notes.push({ ts: String(d[i][cTs] || ''), date: _normalizeDateStr(d[i][cTs]), by: String(d[i][cBy] || '').trim(), note: note });
      if (String(d[i][cOut] || '').trim() === 'scan_followup') {
        const tms = _scanToMs(d[i][cTs]);
        if (tms >= rec._fuTs) { rec._fuTs = tms; rec.snoozeUntil = _normalizeDateStr(d[i][cNext]); }
      }
    }
  }
  Object.keys(map).forEach(function(k) {
    map[k].notes.sort(function(a, b) { return a.ts < b.ts ? 1 : -1; });       // newest first
    map[k].notes = map[k].notes.slice(0, 6).map(function(n) { return { date: n.date, by: n.by, note: n.note }; });
    delete map[k]._fuTs;
  });
  return jsonResponse({ status: 'ok', map: map });
}

// action 'logScanNote' — append a note and/or set a follow-up snooze from the
// Phase Scan page. body: {phone, by?, note?, followUpDate? (YYYY-MM-DD, hides
// the card until then), groupMsg? (optional WA message to the customer group)}
function handleLogScanNote(body) {
  const phone = String(body.phone || '').trim();
  if (!phone) return jsonResponse({ status: 'error', message: 'phone required' });
  const by = String(body.by || 'Scan').trim();
  const note = String(body.note || '').slice(0, 500);
  const fu = _normalizeDateStr(body.followUpDate || '');
  const groupMsg = String(body.groupMsg || '').slice(0, 1000);
  if (!note && !fu && !groupMsg) return jsonResponse({ status: 'error', message: 'nothing to log' });
  if (body.followUpDate && !/^\d{4}-\d{2}-\d{2}$/.test(fu)) {
    return jsonResponse({ status: 'error', message: 'followUpDate must be YYYY-MM-DD' });
  }

  const sheet = getSheet();
  const row = findRowByPhone(sheet, phone);
  let name = '';
  if (row) { try { name = String(sheet.getRange(row, getHeaders(sheet).colByName['Name']).getValue() || '').trim(); } catch (_e) {} }

  _callsSheet_().appendRow([ new Date().toISOString(), phone, name, by, fu ? 'scan_followup' : 'scan_note', fu || '', note ]);

  let groupMsgSent = false;
  if (groupMsg && row) {
    try {
      const gid = String(sheet.getRange(row, getHeaders(sheet).colByName['Group ID (AB)']).getValue() || '').trim();
      if (gid) { _sendWhapiText(gid, groupMsg); groupMsgSent = true; }
    } catch (_e) {}
  }
  return jsonResponse({ status: 'ok', outcome: fu ? 'scan_followup' : 'scan_note', followUpDate: fu, groupMsgSent: groupMsgSent });
}

// ================================================================
// Round 139 — Booking Chase activity tracking (booking_chase.html).
// The chase page logs two caller actions so we can monitor daily effort:
//   • chase_call — the caller tapped "📞 Call" on a card.
//   • chase_book — the caller tapped "📅 Book KL/JB" (opened the booking page).
// Both are appended to the same append-only Calls sheet (NO new columns); the
// team member is the 'by' param (page opened as ?by=<name>, same as caller.html).
// ================================================================

// action 'logChaseAct' — append one chase activity row.
// body: { phone, by?, kind: 'call'|'book', team? ('KL'|'JB'), note? }
function handleLogChaseAct(body) {
  const phone = String(body.phone || '').trim();
  if (!phone) return jsonResponse({ status: 'error', message: 'phone required' });
  const kind = String(body.kind || '').trim().toLowerCase();
  if (kind !== 'call' && kind !== 'book') return jsonResponse({ status: 'error', message: 'kind must be call or book' });
  const by = String(body.by || 'Chase').trim();
  const team = String(body.team || '').trim().toUpperCase();
  let note = String(body.note || '').slice(0, 200);
  if (kind === 'book' && !note) note = 'Booking page opened' + (team ? ' (' + team + ')' : '');

  const sheet = getSheet();
  const row = findRowByPhone(sheet, phone);
  let name = '';
  if (row) { try { name = String(sheet.getRange(row, getHeaders(sheet).colByName['Name']).getValue() || '').trim(); } catch (_e) {} }

  _callsSheet_().appendRow([ new Date().toISOString(), phone, name, by, 'chase_' + kind, '', note ]);
  return jsonResponse({ status: 'ok', kind: kind });
}

// action 'chaseReport' — daily performance monitor for the Booking Chase page.
// body: { date?: 'YYYY-MM-DD' (MYT, default today), days?: N (1..31, default 1) }
// Reads the Calls sheet for chase_call / chase_book rows over the last `days`
// (ending at `date`), grouped by MYT day and by person. Each chase_book is
// cross-checked against the lead sheet — if that phone now has a
// 'Date Appt Confirmed', the booking is counted as confirmed (landed).
function handleChaseReport(body) {
  const todayStr = _mytDateStr();
  const to = /^\d{4}-\d{2}-\d{2}$/.test(String(body.date || '')) ? String(body.date).trim() : todayStr;
  let days = parseInt(body.days, 10); if (isNaN(days) || days < 1) days = 1; if (days > 31) days = 31;
  const fromD = new Date(to + 'T00:00:00+08:00'); fromD.setUTCDate(fromD.getUTCDate() - (days - 1));
  const from = fromD.toISOString().slice(0, 10);

  // phone(last8) -> booked? — one lead-sheet pass (Date Appt Confirmed present).
  const booked = {};
  try {
    const lead = getSheet();
    const ld = lead.getDataRange().getValues();
    const lh = getHeaders(lead);
    const lPhone = (lh.colByName['Phone'] || 0) - 1;
    const lAppt = (lh.colByName['Date Appt Confirmed'] || 0) - 1;
    if (lPhone >= 0 && lAppt >= 0) {
      for (let i = 1; i < ld.length; i++) {
        if (String(ld[i][lAppt] || '').trim()) booked[_last8(ld[i][lPhone])] = 1;
      }
    }
  } catch (_e) {}

  // Bookings are counted by DISTINCT customer (phone), not raw events: a staff
  // who books the same client twice in a day (re-submit / reschedule) = 1
  // booking. _bp/_cp are per-phone seen-sets used to dedupe books/confirmed.
  const dayMap = {};   // 'YYYY-MM-DD' -> { date, calls, books, confirmed, byPerson:{}, items:[] }
  const ensureDay = function(ds) {
    if (!dayMap[ds]) dayMap[ds] = { date: ds, calls: 0, books: 0, confirmed: 0, byPerson: {}, items: [], _bp: {}, _cp: {} };
    return dayMap[ds];
  };
  const ensurePerson = function(day, name) {
    const k = name || 'Unknown';
    if (!day.byPerson[k]) day.byPerson[k] = { name: k, calls: 0, books: 0, confirmed: 0, _bp: {}, _cp: {} };
    return day.byPerson[k];
  };

  const calls = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(CALLS_SHEET);
  if (calls) {
    const cd = calls.getDataRange().getValues();
    const ch = getHeaders(calls);
    const cTs = ch.colByName['Timestamp'] - 1, cPhone = ch.colByName['Phone'] - 1,
          cName = ch.colByName['Name'] - 1, cBy = ch.colByName['Caller'] - 1,
          cOut = ch.colByName['Outcome'] - 1, cNote = ch.colByName['Note'] - 1;
    for (let i = 1; i < cd.length; i++) {
      const o = String(cd[i][cOut] || '').trim();
      if (o !== 'chase_call' && o !== 'chase_book' && o !== 'express_book') continue;
      const ds = _mytDateOf(cd[i][cTs]);   // MYT calendar day (Timestamp is stored UTC)
      if (!ds || ds < from || ds > to) continue;
      const day = ensureDay(ds);
      const person = ensurePerson(day, String(cd[i][cBy] || '').trim());
      const isBook = (o === 'chase_book' || o === 'express_book');
      const conf = isBook && !!booked[_last8(cd[i][cPhone])];
      let dup = false;
      if (isBook) {
        const ph = _last8(cd[i][cPhone]);
        dup = !!day._bp[ph];                                   // same client already booked today
        if (!day._bp[ph])    { day._bp[ph] = 1;    day.books++;    if (conf) day.confirmed++; }
        if (!person._bp[ph]) { person._bp[ph] = 1; person.books++; if (conf) person.confirmed++; }
      } else { day.calls++; person.calls++; }
      day.items.push({
        ts: String(cd[i][cTs] || ''),
        time: _mytTimeStr(cd[i][cTs]),
        by: String(cd[i][cBy] || '').trim() || 'Unknown',
        kind: isBook ? 'book' : 'call',
        src: o === 'express_book' ? 'express' : 'chase',
        name: String(cd[i][cName] || '').trim(),
        phone: String(cd[i][cPhone] || '').trim(),
        note: String(cd[i][cNote] || '').trim(),
        confirmed: conf,
        dup: dup                                                // duplicate booking of same client that day — not counted
      });
    }
  }

  const daysOut = Object.keys(dayMap).sort().reverse().map(function(ds) {
    const d = dayMap[ds];
    d.items.sort(function(a, b) { return a.ts < b.ts ? 1 : -1; });   // newest first
    d.byPersonList = Object.keys(d.byPerson).map(function(k) { const p = d.byPerson[k]; delete p._bp; delete p._cp; return p; })
      .sort(function(a, b) { return b.books - a.books || b.calls - a.calls; });
    delete d.byPerson; delete d._bp; delete d._cp;
    return d;
  });
  const totals = daysOut.reduce(function(t, d) { t.calls += d.calls; t.books += d.books; t.confirmed += d.confirmed; return t; },
    { calls: 0, books: 0, confirmed: 0 });

  return jsonResponse({ status: 'ok', from: from, to: to, days: daysOut, totals: totals });
}

// MYT calendar day 'YYYY-MM-DD' from an ISO/Date cell (Timestamp is stored UTC).
function _mytDateOf(v) {
  const ms = _scanToMs(v); if (!ms) return '';
  const d = new Date(ms + 8 * 3600 * 1000);
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}

// MYT HH:MM from an ISO/Date cell (for report detail rows).
function _mytTimeStr(v) {
  let ms = _scanToMs(v); if (!ms) { const p = Date.parse(String(v || '')); ms = isNaN(p) ? 0 : p; }
  if (!ms) return '';
  const d = new Date(ms + 8 * 3600 * 1000);
  const hh = ('0' + d.getUTCHours()).slice(-2), mm = ('0' + d.getUTCMinutes()).slice(-2);
  return hh + ':' + mm;
}

// ── Reminders: 3x/day (8am, 3pm, 7pm MYT) per caller ──
function _doCallerReminders() {
  _ensureCallersAssigned();  // round 101 — adopt any QS card missing a caller before reminding
  const queues = _callerQueues();
  let sent = 0, skipped = 0;
  CALLERS.forEach(function(caller) {
    const jobs = queues[caller] || [];
    if (!jobs.length) { skipped++; return; }
    const phone = _callerPhone(caller);
    if (!phone) { skipped++; Logger.log('caller reminder: no phone for ' + caller); return; }
    _sendWhapiText(phone, _buildCallerMessage(caller, jobs));
    sent++;
    Utilities.sleep(600);
  });
  return { sent: sent, skipped: skipped };
}

function _buildCallerMessage(caller, jobs) {
  const lines = [];
  lines.push('📞 *Call list — ' + caller + '*');
  lines.push('_' + jobs.length + ' customer' + (jobs.length > 1 ? 's' : '') + ' to follow up_', '');
  jobs.forEach(function(c, i) {
    lines.push((i + 1) + '. *' + (c.name || '(no name)') + '*' + (c.quotationRm ? ' — RM' + Math.round(c.quotationRm) : ''));
    if (c.phone) lines.push('    📞 ' + c.phone);
    const bits = [];
    if (c.daysSinceQs >= 0) bits.push(c.daysSinceQs + 'd since QT');
    if (c.callCount) bits.push(c.callCount + ' call' + (c.callCount > 1 ? 's' : '') + ' so far');
    if (c.lastOutcome === 'follow_up') bits.push('follow-up due');
    if (bits.length) lines.push('    ⏱ ' + bits.join(' · '));
    if (c.lastNote) lines.push('    📝 last note: ' + _snippet(c.lastNote, 120));
    if (c.groupLink) lines.push('    🔗 ' + c.groupLink);
    if (i < jobs.length - 1) lines.push('');
  });
  lines.push('', 'Log outcomes here:', CALLER_PAGE_URL + '?caller=' + encodeURIComponent(caller));
  return lines.join('\n');
}

// Trigger target — 30-min trigger, self-gates to the 8am/3pm/7pm MYT hours,
// once per slot per day (guard property remembers date_hour).
function sendCallerReminders() {
  const mytHour = new Date(Date.now() + 8 * 60 * 60 * 1000).getUTCHours();
  if (mytHour !== 8 && mytHour !== 15 && mytHour !== 19) return;
  const props = PropertiesService.getScriptProperties();
  const slot = _mytDateStr() + '_' + mytHour;
  if (props.getProperty('lastCallerReminder') === slot) return;
  const result = _doCallerReminders();
  props.setProperty('lastCallerReminder', slot);
  Logger.log('sendCallerReminders[' + slot + ']: ' + JSON.stringify(result));
}

// Manual test from the editor — bypasses the hour + slot guards.
function testCallerReminders() {
  Logger.log('testCallerReminders: ' + JSON.stringify(_doCallerReminders()));
}

function setupCallerReminderTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendCallerReminders') {
      Logger.log('setupCallerReminderTrigger: already installed');
      return;
    }
  }
  ScriptApp.newTrigger('sendCallerReminders').timeBased().everyMinutes(30).create();
  Logger.log('setupCallerReminderTrigger: installed (every 30 min, self-gated to 8am/3pm/7pm MYT)');
}

// callerReport action — per-caller performance from the Calls sheet.
function handleCallerReport(body) {
  const todayStr = _mytDateStr();
  let from = String(body.from || '').trim();
  let to = String(body.to || '').trim() || todayStr;
  if (!from) { const d = new Date(Date.now() + 8 * 3600 * 1000); d.setUTCDate(d.getUTCDate() - 30); from = d.toISOString().slice(0, 10); }

  const calls = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(CALLS_SHEET);
  const agg = {};
  const ensure = function(name) {
    const k = name || 'Unknown';
    if (!agg[k]) agg[k] = { caller: k, calls: 0, cards: {}, accepted: 0, rejected: 0, followUps: 0, openQueue: 0 };
    return agg[k];
  };
  if (calls) {
    const cd = calls.getDataRange().getValues();
    const ch = getHeaders(calls);
    const cTs = ch.colByName['Timestamp'] - 1, cPhone = ch.colByName['Phone'] - 1,
          cCaller = ch.colByName['Caller'] - 1, cOutcome = ch.colByName['Outcome'] - 1;
    for (let i = 1; i < cd.length; i++) {
      const ds = _normalizeDateStr(cd[i][cTs]);
      if (!ds || ds < from || ds > to) continue;
      const a = ensure(String(cd[i][cCaller] || '').trim());
      a.calls++;
      a.cards[_last8(cd[i][cPhone])] = 1;
      const o = String(cd[i][cOutcome] || '').trim();
      if (o === 'accepted') a.accepted++;
      else if (o === 'rejected') a.rejected++;
      else if (o === 'follow_up') a.followUps++;
    }
  }
  // current open-queue size per caller
  const queues = _callerQueues();
  Object.keys(queues).forEach(function(k) { ensure(k).openQueue = queues[k].length; });

  const people = Object.keys(agg).map(function(k) {
    const a = agg[k];
    const cardsCalled = Object.keys(a.cards).length;
    const decided = a.accepted + a.rejected;
    return {
      caller: a.caller, calls: a.calls, cardsCalled: cardsCalled,
      accepted: a.accepted, rejected: a.rejected, followUps: a.followUps, openQueue: a.openQueue,
      closingRate: decided ? Math.round(100 * a.accepted / decided) : 0,
      closingRateAll: cardsCalled ? Math.round(100 * a.accepted / cardsCalled) : 0,
    };
  }).sort(function(a, b) { return b.accepted - a.accepted || b.calls - a.calls; });

  return jsonResponse({status: 'ok', from: from, to: to, people: people });
}

// ================================================================
// Round 141 — Caller admin review (admin_caller.html). One call returns every
// caller's current open queue (each job with its note history) PLUS their
// performance stats over [from,to], so a supervisor can sit with a caller and
// go through their job cards while seeing the scoreboard. Reuses _callerQueues
// (due jobs) + the Calls sheet (history + outcome tallies).
// body: { from?: 'YYYY-MM-DD', to?: 'YYYY-MM-DD' (default: last 30 days) }
// ================================================================
function handleCallerAdmin(body) {
  _ensureCallersAssigned();
  const todayStr = _mytDateStr();
  let from = String(body.from || '').trim();
  const to = String(body.to || '').trim() || todayStr;
  if (!from) { const d = new Date(Date.now() + 8 * 3600 * 1000); d.setUTCDate(d.getUTCDate() - 30); from = d.toISOString().slice(0, 10); }

  const queues = _callerQueues();   // { caller: [ due jobs ] }

  // One Calls-sheet read → note history (per phone) + per-caller outcome tallies.
  const hist = {};
  const agg = {};
  const ensure = function(name) {
    const k = name || 'Unknown';
    if (!agg[k]) agg[k] = { calls: 0, cards: {}, accepted: 0, rejected: 0, followUps: 0 };
    return agg[k];
  };
  const calls = SpreadsheetApp.openById(LIVE_SHEET_ID).getSheetByName(CALLS_SHEET);
  if (calls) {
    const cd = calls.getDataRange().getValues();
    const ch = getHeaders(calls);
    const cTs = ch.colByName['Timestamp'] - 1, cPhone = ch.colByName['Phone'] - 1,
          cCaller = ch.colByName['Caller'] - 1, cOut = ch.colByName['Outcome'] - 1,
          cNote = ch.colByName['Note'] - 1;
    for (let i = 1; i < cd.length; i++) {
      const note = String(cd[i][cNote] || '').trim();
      if (note) { const k = _last8(cd[i][cPhone]); (hist[k] = hist[k] || []).push({ date: _normalizeDateStr(cd[i][cTs]), note: note, by: String(cd[i][cCaller] || '').trim() }); }
      const ds = _normalizeDateStr(cd[i][cTs]);
      if (!ds || ds < from || ds > to) continue;
      const o = String(cd[i][cOut] || '').trim();
      if (o !== 'accepted' && o !== 'rejected' && o !== 'follow_up') continue;  // telesales outcomes only
      const a = ensure(String(cd[i][cCaller] || '').trim());
      a.calls++; a.cards[_last8(cd[i][cPhone])] = 1;
      if (o === 'accepted') a.accepted++; else if (o === 'rejected') a.rejected++; else a.followUps++;
    }
  }

  Object.keys(queues).forEach(function(c) {
    queues[c].forEach(function(j) { const l = (hist[_last8(j.phone)] || []).slice().reverse(); j.noteHistory = l.slice(0, 8); });
  });

  // Caller roster = configured callers ∪ queue owners ∪ anyone with activity.
  const names = {};
  CALLERS.forEach(function(n) { names[n] = 1; });
  Object.keys(queues).forEach(function(n) { names[n] = 1; });
  Object.keys(agg).forEach(function(n) { if (n && n !== 'Unknown') names[n] = 1; });

  const callers = Object.keys(names).sort().map(function(name) {
    const a = agg[name] || { calls: 0, cards: {}, accepted: 0, rejected: 0, followUps: 0 };
    const jobs = queues[name] || [];
    const cardsCalled = Object.keys(a.cards).length;
    const decided = a.accepted + a.rejected;
    return {
      caller: name,
      stats: {
        calls: a.calls, cardsCalled: cardsCalled,
        accepted: a.accepted, rejected: a.rejected, followUps: a.followUps,
        openQueue: jobs.length,
        closingRate: decided ? Math.round(100 * a.accepted / decided) : 0
      },
      jobs: jobs
    };
  });

  return jsonResponse({ status: 'ok', from: from, to: to, callers: callers });
}

// ── One-time bootstraps (run from the editor) ──
function bootstrapCallerColumns() {
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const wanted = ['Caller', 'Next Call Date', 'Call Outcome', 'Call Count', 'Last Call At', 'Last Call Note']
    .filter(function(n) { return !h.colByName[n]; });
  if (!wanted.length) { Logger.log('bootstrapCallerColumns: all present'); return; }
  const lastCol = sheet.getLastColumn();
  sheet.getRange(1, lastCol + 1, 1, wanted.length).setValues([wanted]);
  Logger.log('bootstrapCallerColumns: added ' + wanted.join(', '));
}

function bootstrapCallsSheet() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  let sheet = ss.getSheetByName(CALLS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(CALLS_SHEET);
    sheet.getRange(1, 1, 1, CALLS_HEADERS.length).setValues([CALLS_HEADERS]);
    sheet.setFrozenRows(1);
    Logger.log('bootstrapCallsSheet: created Calls tab');
  } else {
    Logger.log('bootstrapCallsSheet: already present');
  }
}

// Seed Alvin/Ken into the Users tab (role 'caller', blank phone) so the
// admin can fill their WhatsApp numbers via Manage Staff. Skips existing.
function bootstrapCallerUsers() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  const sheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) { Logger.log('bootstrapCallerUsers: Users tab missing — run bootstrapUsersSheet() first'); return; }
  const data = sheet.getDataRange().getValues();
  const have = {};
  for (let i = 1; i < data.length; i++) {
    have[String(data[i][2] || '').trim().toLowerCase()] = 1;
    have[String(data[i][5] || '').trim().toLowerCase()] = 1;
  }
  CALLERS.forEach(function(name) {
    if (have[name.toLowerCase()]) return;
    sheet.appendRow([name.toLowerCase(), '0000', name, 'caller', '', name]);
    Logger.log('bootstrapCallerUsers: seeded ' + name + ' (set phone + PIN in Manage Staff)');
  });
}

// One-time: assign callers (round-robin) to existing Quotation Sent cards
// with no caller yet. Next Call Date = max(today, StatusChangedAt + 2 days).
function backfillCallers() {
  const n = _ensureCallersAssigned();
  if (n < 0) { Logger.log('backfillCallers: run bootstrapCallerColumns() first'); return; }
  Logger.log('backfillCallers: assigned ' + n + ' card(s)');
}

// Round 101 — self-healing core: adopt every Quotation Sent card with a blank
// Caller (same rule + Next Call Date math as backfillCallers, but silent and
// returns the count). Called from backfillCallers() AND from the two queue
// consume points (_doCallerReminders, handleCallerJobs) so a QS card never
// stays invisible to callers regardless of how it reached QS or whether a
// deploy lagged the Round-90 auto-assign hook. Returns -1 if columns missing.
function _ensureCallersAssigned() {
  const sheet = getSheet();
  const h = getHeaders(sheet);
  if (!h.colByName['Caller']) return -1;
  const data = sheet.getDataRange().getValues();
  const col = function(n) { return h.colByName[n] ? h.colByName[n] - 1 : -1; };
  const cStatus = col('Status'), cCaller = col('Caller'), cChanged = col('Status Changed At');
  const todayStr = _mytDateStr();
  let assigned = 0;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][cStatus] || '').trim() !== 'Quotation Sent') continue;
    if (cCaller >= 0 && String(data[i][cCaller] || '').trim()) continue;
    const row = i + 1;
    const caller = _nextCaller();
    // due = entry + 2 days, but never before today
    const entry = cChanged >= 0 ? _normalizeDateStr(data[i][cChanged]) : '';
    let due = todayStr;
    if (/^\d{4}-\d{2}-\d{2}$/.test(entry)) {
      const d = new Date(Date.parse(entry + 'T00:00:00+08:00') + CALL_DELAY_DAYS * 86400000);
      const dd = new Date(d.getTime() + 8 * 3600 * 1000);
      const ds = dd.getUTCFullYear() + '-' + String(dd.getUTCMonth() + 1).padStart(2, '0') + '-' + String(dd.getUTCDate()).padStart(2, '0');
      due = ds > todayStr ? ds : todayStr;
    }
    try { setCellByHeader(sheet, row, 'Caller', caller); } catch (_e) {}
    try { setCellByHeader(sheet, row, 'Next Call Date', due); } catch (_e) {}
    try { setCellByHeader(sheet, row, 'Call Outcome', ''); } catch (_e) {}
    try { setCellByHeader(sheet, row, 'Call Count', 0); } catch (_e) {}
    assigned++;
  }
  return assigned;
}
