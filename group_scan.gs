// ================================================================
// WA Group Daily-Scan INGEST  — Round 151  (ADVICE ONLY)
// ----------------------------------------------------------------
// ChatHero reads the last 24h of each SV-/QT- client job group once or
// twice a day (customer numbers filtered to our sheet), writes a short
// AI summary per group, and POSTs the batch here. We correlate each item
// to its kanban card, store it for the manual-scan panel/history, and DM
// the ops Telegram subscribers a digest.
//
// HARD RULE: this NEVER writes to the CRM board (no status/tag/assignee
// changes). Staff read the group and act manually. Purely advisory.
//
// Flow:
//   ChatHero daily job ─┐
//   "Scan now" button ──┼─► POST groupScanIngest ─► correlate ─► store
//                        │                                      └─► Telegram digest
//   (manual button later triggers ChatHero's on-demand webhook, whose
//    result lands back on this same ingest.)
//
// AUTH: router already requires secret:'ABC'. This endpoint ALSO requires
//   token == Script Property GROUP_SCAN_TOKEN (the real gate, since 'ABC'
//   ships in client HTML). If GROUP_SCAN_TOKEN is unset it falls back to
//   the shared secret alone, so it works before you set the token.
//
// PAYLOAD (from ChatHero):
//   { action:'groupScanIngest', secret:'ABC', token:'<GROUP_SCAN_TOKEN>',
//     source:'daily'|'manual', scanId?:'<their id>',
//     items:[ { group:'QT-1126-048', phone:'60xxxxxxxxx',
//               summary:'Customer accepted quote, asked payment details',
//               unanswered:true, timestamp:'2026-12-02T06:42:00Z' }, ... ] }
//
// SETUP (one-time, Apps Script editor):
//   1) Script Properties → GROUP_SCAN_TOKEN = <a long random string>
//      (give the SAME string to ChatHero as the webhook auth)
//   2) setupGroupScansSheet()   → creates the "Group Scans" history tab
//   3) testGroupScanIngest()    → feeds a fake batch, sends a test digest
//   (web-app actions need a "New version" redeploy; editor tests run saved code.)
// ================================================================

const GROUP_SCANS_SHEET = 'Group Scans';

function _grpScanToken_() {
  return String(PropertiesService.getScriptProperties().getProperty('GROUP_SCAN_TOKEN') || '').trim();
}

// last 8 digits of a phone, tolerant of "60123...", "+60", trailing ".0", spaces.
function _grpLast8_(p) {
  let s = String(p == null ? '' : p);
  if (s.slice(-2) === '.0') s = s.slice(0, -2);
  s = s.replace(/\D/g, '');
  return s.slice(-8);
}

// Build a phone(last8) → {name,status,group,link} map from the leads sheet ONCE
// (so a 50-item batch doesn't re-scan 6k rows 50 times).
function _grpScanLeadIndex_() {
  const sheet = getSheet();
  const h = getHeaders(sheet);
  const vals = sheet.getDataRange().getValues();
  const col = function(n) { return h.colByName[n] ? h.colByName[n] - 1 : -1; };
  const ci = {
    phone:  col('Phone'),
    name:   col('Name'),
    status: col('Status'),
    group:  col('Group Name (AE)'),
    link:   col('Group Invite Link (AJ)')
  };
  const idx = {};
  for (let r = 1; r < vals.length; r++) {
    const k = ci.phone >= 0 ? _grpLast8_(vals[r][ci.phone]) : '';
    if (!k || (k in idx)) continue;
    idx[k] = {
      name:   ci.name   >= 0 ? String(vals[r][ci.name]   || '').trim() : '',
      status: ci.status >= 0 ? String(vals[r][ci.status] || '').trim() : '',
      group:  ci.group  >= 0 ? String(vals[r][ci.group]  || '').trim() : '',
      link:   ci.link   >= 0 ? String(vals[r][ci.link]   || '').trim() : ''
    };
  }
  return idx;
}

function _grpScansSheet_() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  let sh = ss.getSheetByName(GROUP_SCANS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(GROUP_SCANS_SHEET);
    sh.getRange(1, 1, 1, 11).setValues([[
      'Scan ID', 'Ingested At (MYT)', 'Source', 'Group', 'Phone', 'Name',
      'Status', 'Summary', 'Unanswered', 'Customer Msg At', 'Invite Link'
    ]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('E:E').setNumberFormat('@');  // phones as text
  }
  return sh;
}

// "2:42pm" from an ISO/any date string, in MYT. Blank if unparseable.
function _grpTimeMyt_(ts) {
  if (!ts) return '';
  const d = new Date(ts);
  if (isNaN(d.getTime())) return String(ts);
  return Utilities.formatDate(d, 'Asia/Kuala_Lumpur', 'd MMM h:mma').replace('AM', 'am').replace('PM', 'pm');
}

function _truthy_(v) {
  const s = String(v == null ? '' : v).trim().toLowerCase();
  return v === true || s === 'true' || s === 'y' || s === 'yes' || s === '1' || s === '✓';
}

// ---- The ingest endpoint ----
function handleGroupScanIngest(body) {
  // Secondary gate (real protection). Only enforced if the property is set.
  const wantTok = _grpScanToken_();
  if (wantTok && String(body.token || '').trim() !== wantTok) {
    return jsonResponse({ status: 'error', message: 'bad token' });
  }

  const items = Array.isArray(body.items) ? body.items : [];
  const source = String(body.source || 'daily').trim();
  const scanId = String(body.scanId || '').trim() || (source + '-' + _mytDateStr() + '-' + Date.now());
  if (!items.length) return jsonResponse({ status: 'ok', ingested: 0, reason: 'no items' });

  const idx = _grpScanLeadIndex_();
  const nowMyt = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyy-MM-dd HH:mm');

  const rows = [];
  const enriched = [];
  items.forEach(function(it) {
    const phone = String(it.phone || '').trim();
    const ld = idx[_grpLast8_(phone)] || null;
    const group = String(it.group || (ld && ld.group) || '').trim();
    const e = {
      group: group,
      phone: phone,
      name: ld ? ld.name : '',
      status: ld ? ld.status : '(not in CRM)',
      summary: String(it.summary || '').trim(),
      unanswered: _truthy_(it.unanswered),
      at: String(it.timestamp || '').trim(),
      link: ld ? ld.link : '',
      known: !!ld
    };
    enriched.push(e);
    rows.push([scanId, nowMyt, source, e.group, "'" + phone, e.name,
      e.status, e.summary, e.unanswered ? 'YES' : '', _grpTimeMyt_(e.at), e.link]);
  });

  // Store history (powers the manual-scan panel + dedup).
  try { _grpScansSheet_().getRange(_grpScansSheet_().getLastRow() + 1, 1, rows.length, 11).setValues(rows); }
  catch (err) { Logger.log('groupScanIngest store error: ' + err); }

  // Telegram digest — unanswered first.
  const tg = _broadcastOpsTelegram(_buildGroupScanDigest(enriched, source, scanId));
  return jsonResponse({
    status: 'ok', ingested: enriched.length, scanId: scanId,
    unanswered: enriched.filter(function(e) { return e.unanswered; }).length,
    matched: enriched.filter(function(e) { return e.known; }).length,
    sent: tg.sent, errors: tg.errors
  });
}

function _buildGroupScanDigest(items, source, scanId) {
  const sorted = items.slice().sort(function(a, b) { return (b.unanswered ? 1 : 0) - (a.unanswered ? 1 : 0); });
  const nUn = items.filter(function(e) { return e.unanswered; }).length;
  const head = [
    '🔎 WA group scan — ' + (source === 'manual' ? 'manual' : 'daily') + ' (' + _mytDateStr() + ')',
    items.length + ' group(s) · ' + nUn + ' awaiting reply',
    ''
  ];
  const blocks = sorted.map(function(e) {
    const icon = e.unanswered ? '⚠' : '•';
    const ln = [icon + ' ' + (e.group || e.name || e.phone || '(group)') +
      (e.name ? ' · ' + e.name : '') + ' (' + (e.status || '?') + ')'];
    if (e.summary) ln.push('   ' + e.summary);
    ln.push('   ' + (e.unanswered ? '⏳ NOT answered yet' : '✅ team replied') + (e.at ? ' · ' + _grpTimeMyt_(e.at) : ''));
    if (e.phone) ln.push('   📞 ' + e.phone);
    if (e.link)  ln.push('   🔗 ' + e.link);
    return ln.join('\n');
  });
  return head.concat(blocks).join('\n') +
    '\n\n(Advice only — review each group and act manually. scan ' + scanId + ')';
}

// Return the most-recent scan's items (for the manual-scan panel to render).
// body: { action:'groupScanLatest', secret:'ABC' }
function handleGroupScanLatest(body) {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  const sh = ss.getSheetByName(GROUP_SCANS_SHEET);
  if (!sh || sh.getLastRow() < 2) return jsonResponse({ status: 'ok', scanId: '', items: [] });
  const vals = sh.getDataRange().getValues();
  const lastId = String(vals[vals.length - 1][0]);
  const items = [];
  let ingestedAt = '';
  for (let r = vals.length - 1; r >= 1; r--) {
    if (String(vals[r][0]) !== lastId) break;
    ingestedAt = String(vals[r][1]);
    items.unshift({
      group: String(vals[r][3] || ''), phone: String(vals[r][4] || '').replace(/^'/, ''),
      name: String(vals[r][5] || ''), status: String(vals[r][6] || ''),
      summary: String(vals[r][7] || ''), unanswered: String(vals[r][8] || '') === 'YES',
      at: String(vals[r][9] || ''), link: String(vals[r][10] || '')
    });
  }
  return jsonResponse({ status: 'ok', scanId: lastId, ingestedAt: ingestedAt, count: items.length, items: items });
}

// ---- One-time setup + test (run from the editor) ----
function setupGroupScansSheet() {
  _grpScansSheet_();
  Logger.log('setupGroupScansSheet: "' + GROUP_SCANS_SHEET + '" ready.');
  return { ok: true };
}

function testGroupScanIngest() {
  const sample = {
    token: _grpScanToken_(),  // matches whatever is set (or blank → falls back)
    source: 'manual',
    items: [
      { group: 'QT-1126-048', phone: '60123456789', summary: 'Customer accepted quotation, asked for payment details', unanswered: true,  timestamp: new Date().toISOString() },
      { group: 'SV-1126-148', phone: '60198887777', summary: 'Asked to move site visit to Fri 3pm — team already replied',   unanswered: false, timestamp: new Date().toISOString() }
    ]
  };
  Logger.log('testGroupScanIngest: ' + JSON.stringify(handleGroupScanIngest(sample)));
}
