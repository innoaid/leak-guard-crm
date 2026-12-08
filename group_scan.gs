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
//               groupUrl:'https://chat.whatsapp.com/XXXX',  // optional — stored into the sheet if that lead has none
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

// ChatHero "scan now" trigger (server-side ONLY). The URL is not secret, but the
// token IS — it reuses Script Property GROUP_SCAN_TOKEN, so it must never be put
// in a browser button. The kanban button calls our 'groupScanNow' action; this
// relays to ChatHero. wait=false → ChatHero runs async and POSTs results back to
// groupScanIngest (same as a scheduled scan). group:'all' is capped 3×/day (MYT).
const GROUP_SCAN_NOW_URL = 'https://studio.chatshero.dev/api/workflows/webhooks/leak-guard-sv-qt-group-scan?workspace_id=c8f50a4b-abe0-4b72-ab22-18b0e946959e&wait=false';

// #2 — backfill BLANK Group Name (AE) / Group Invite Link (AJ) cells from the
// scan payload (reference data only; this NEVER changes status/tags/phase).
// Set to false to make the scan purely read-only again.
const GROUP_SCAN_WRITE_REF = true;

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

// All job-codes (SV-/QT-/SVJB-MMYY-NNN) in a group name, normalised + deduped.
// "QT-1226-008 kelly gan" → ["QT-1226-008"]. Combined/re-quoted groups carry
// several, e.g. "QT-1226-002/1126-155" → ["QT-1226-002","QT-1126-155"] (a bare
// MMYY-NNN inherits the group's leading prefix). The job-code is the reliable
// correlation key — Chathero's "phone" is the last sender (often staff).
function _grpCodes_(name) {
  const s = String(name || '').toUpperCase();
  const pm = s.match(/(SVJB|SVC|SV|QTC|QT)/);
  const lead = pm ? pm[1] : '';
  const out = [], seen = {};
  const re = /(?:(SVJB|SVC|SV|QTC|QT)[-\s]?)?(\d{4})[-\s]?(\d{2,3})\b/g;
  let m;
  while ((m = re.exec(s))) {
    const pre = m[1] || lead;
    if (!pre) continue;
    const code = pre + '-' + m[2] + '-' + m[3];
    if (!seen[code]) { seen[code] = 1; out.push(code); }
  }
  return out;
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
    link:   col('Group Invite Link (AJ)'),
    tags:   col('Tags')
  };
  const byPhone = {}, byCode = {};
  for (let r = 1; r < vals.length; r++) {
    const rec = {
      row:    r + 1,
      phone:  ci.phone  >= 0 ? String(vals[r][ci.phone]  || '').trim() : '',
      name:   ci.name   >= 0 ? String(vals[r][ci.name]   || '').trim() : '',
      status: ci.status >= 0 ? String(vals[r][ci.status] || '').trim() : '',
      group:  ci.group  >= 0 ? String(vals[r][ci.group]  || '').trim() : '',
      link:   ci.link   >= 0 ? String(vals[r][ci.link]   || '').trim() : '',
      tags:   ci.tags   >= 0 ? String(vals[r][ci.tags]   || '').trim() : ''
    };
    const pk = _grpLast8_(rec.phone);
    if (pk && !(pk in byPhone)) byPhone[pk] = rec;   // first row wins
    _grpCodes_(rec.group).forEach(function(ck) {     // index under every job-code
      if (!(ck in byCode)) byCode[ck] = rec;
    });
  }
  return { byPhone: byPhone, byCode: byCode, sheet: sheet,
    colGroup: ci.group >= 0 ? ci.group + 1 : -1,
    colLink:  ci.link  >= 0 ? ci.link  + 1 : -1 };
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

// Does this group's summary signal a REPAIR CALLBACK (a leak that came back)?
//  (a) explicit recurrence / leak-back language → at ANY phase, or
//  (b) any leak/water mention on a POST-INSTALL card (job already done).
// The caller also checks the card isn't already tagged 'repair' before flagging.
const _GRP_REPAIR_POST = { 'Pending Balance': 1, 'Job Complete': 1, 'Completed': 1, 'Receipt Sent': 1 };
function _grpRepairSignal_(summary, status) {
  const s = String(summary || '').toLowerCase();
  if (!s) return false;
  const RECUR = ['leak back', 'leaking back', 'leak again', 'leaking again', 'leaks again',
    'come back', 'comes back', 'coming back', 'still leak', 'still wet', 'still damp',
    'below the membrane', 'below membrane', 'water go below', 'water goes below',
    'water going below', 'water seep', 'recur', 'leak return', 'leak recurr',
    'bocor balik', 'bocor lagi', 'bocor semula'];
  for (var i = 0; i < RECUR.length; i++) { if (s.indexOf(RECUR[i]) >= 0) return true; }
  if (_GRP_REPAIR_POST[status]) {
    const LEAK = ['leak', 'bocor', 'water', 'membrane', 'seep', 'damp', ' wet'];
    for (var j = 0; j < LEAK.length; j++) { if (s.indexOf(LEAK[j]) >= 0) return true; }
  }
  return false;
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

  const li = _grpScanLeadIndex_();
  const nowMyt = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyy-MM-dd HH:mm');

  const rows = [];
  const enriched = [];
  const writes = [];   // #2 — backfill BLANK Group Name / Invite Link only (ref data; never phase/tags)
  const needUrl = [], needSeen = {};   // group names of matched cards still MISSING an invite link
                                       // → ChatHero fetches links only for these on the next scan
  items.forEach(function(it) {
    const phone = String(it.phone || '').trim();
    const rawGroup = String(it.group || '').trim();
    const rawUrl = String(it.groupUrl || it.group_url || it.url || '').trim();
    // Correlate by the group's job-code FIRST (reliable). Only if the group
    // name has NO code do we fall back to the sender's phone — because that
    // phone is often staff, not the customer, and would mis-tag the phase.
    const ld = (function() {
      const cks = _grpCodes_(rawGroup);
      for (var i = 0; i < cks.length; i++) { if (li.byCode[cks[i]]) return li.byCode[cks[i]]; }
      if (cks.length) return null;        // group has code(s) but none is a card → not in CRM
      const pk = _grpLast8_(phone);       // only phone-match when there's no code at all
      return (pk && li.byPhone[pk]) || null;
    })();
    // Capture the WA group URL / name into the CRM sheet when we have a card and
    // that cell is BLANK. Reference data only — never touches status/tags/phase.
    if (ld && GROUP_SCAN_WRITE_REF) {
      if (rawUrl   && li.colLink  > 0 && !ld.link)  { writes.push([ld.row, li.colLink,  rawUrl]);   ld.link  = rawUrl; }
      if (rawGroup && li.colGroup > 0 && !ld.group) { writes.push([ld.row, li.colGroup, rawGroup]); ld.group = rawGroup; }
    }
    // Still no invite link for this card (none stored, none sent this scan)? Ask
    // ChatHero to fetch it next time. Only matched cards — a group not in the CRM
    // has no row to store a link in, so requesting its URL would waste points.
    if (ld && !ld.link) {
      const gname = rawGroup || ld.group || '';
      if (gname && !needSeen[gname]) { needSeen[gname] = 1; needUrl.push(gname); }
    }
    const summary = String(it.summary || '').trim();
    const taggedRepair = !!(ld && String(ld.tags || '').toLowerCase().indexOf('repair') >= 0);
    // Prefer an explicit repair/leak-recurrence signal from ChatHero if they send
    // one (future-proof: issueType/repair field), else detect from the summary text.
    const chRepair = _truthy_(it.repair) || _truthy_(it.leakBack) ||
      /repair|recurr|leak\s*back/i.test(String(it.issueType || it.issue || it.type || ''));
    const e = {
      group: rawGroup || (ld && ld.group) || '',
      phone: (ld && ld.phone) || phone,
      name: ld ? ld.name : '',
      status: ld ? ld.status : '(not in CRM)',
      summary: summary,
      unanswered: _truthy_(it.unanswered),
      at: String(it.timestamp || '').trim(),
      link: (ld && ld.link) || rawUrl || '',
      known: !!ld,
      // Repair callback = a leak-back signal on a KNOWN card that is NOT already
      // tagged 'repair'. Surfaced even when staff already replied, so the job
      // actually gets tagged in the CRM (advice only — we never auto-tag).
      repair: !!(ld && !taggedRepair && (chRepair || _grpRepairSignal_(summary, ld.status)))
    };
    enriched.push(e);
    rows.push([scanId, nowMyt, source, e.group, "'" + phone, e.name,
      e.status, e.summary, e.unanswered ? 'YES' : '', _grpTimeMyt_(e.at), e.link]);
  });

  // #2 — apply the reference-column backfills (one cell each; blank-fill only).
  let refStored = 0;
  writes.forEach(function(w) {
    try { li.sheet.getRange(w[0], w[1]).setValue(w[2]); refStored++; }
    catch (err) { Logger.log('groupScan backfill error r' + w[0] + 'c' + w[1] + ': ' + err); }
  });

  // Store history (powers the manual-scan panel + dedup).
  try { _grpScansSheet_().getRange(_grpScansSheet_().getLastRow() + 1, 1, rows.length, 11).setValues(rows); }
  catch (err) { Logger.log('groupScanIngest store error: ' + err); }

  _grpTouch_();   // record that a scan arrived (powers the no-scan watchdog)

  // Telegram digest — grouped by phase.
  const tg = _broadcastOpsTelegramEach(_buildGroupScanMessages(enriched, source, scanId));
  return jsonResponse({
    status: 'ok', ingested: enriched.length, scanId: scanId,
    unanswered: enriched.filter(function(e) { return e.unanswered; }).length,
    matched: enriched.filter(function(e) { return e.known; }).length,
    refStored: refStored,
    needUrl: needUrl,   // [] when we already have every matched group's link
    sent: tg.sent, errors: tg.errors
  });
}


// Human "waited" string from a message time to now: "47m", "5h", "5h12m".
function _grpWaited_(at) {
  if (!at) return '';
  const d = new Date(at); if (isNaN(d.getTime())) return '';
  let m = Math.round((Date.now() - d.getTime()) / 60000);
  if (m < 0) m = 0;
  if (m < 60) return m + 'm';
  const h = Math.floor(m / 60), r = m % 60;
  return r ? (h + 'h' + r + 'm') : (h + 'h');
}

// Pipeline order for the per-phase sections in the digest.
const GRP_PHASE_ORDER = [
  'New Lead', 'Pending Site Visit', 'Site Visit Confirmed', 'Pending QT',
  'Quotation Sent', 'Pending I.Date', 'I.Date Confirmed', 'Pending Downpayment',
  'Job In Progress', 'Pending Balance', 'Job Complete', 'Receipt Sent', 'Completed'
];
function _grpPhaseRank_(label) {
  if (label === '(not in CRM)') return 999;
  const i = GRP_PHASE_ORDER.indexOf(label);
  return i < 0 ? 900 : i;   // unknown phases after known, before not-in-CRM
}

// Build the digest as an ARRAY of Telegram messages: a short lead line, then
// ONE message per phase (groups separated by a blank line), then a replied +
// footer message. One message per phase keeps each bubble self-contained and
// never splits a phase across the 4096-char cap.
function _buildGroupScanMessages(items, source, scanId) {
  const un  = items.filter(function(e) { return e.unanswered; });
  const ans = items.filter(function(e) { return !e.unanswered; });
  const byTime = function(a, b) {
    return (a.at ? new Date(a.at).getTime() : Infinity) - (b.at ? new Date(b.at).getTime() : Infinity);
  };
  const rep = items.filter(function(e) { return e.repair; });
  const oldestItem = un.slice().sort(byTime)[0];
  const oldest = oldestItem ? _grpWaited_(oldestItem.at) : '';
  const messages = [];

  // Lead message — scan context + totals.
  messages.push(
    '🔎 WA group scan · ' + (source === 'manual' ? 'manual' : 'daily') + ' · ' + _mytDateStr() + '\n' +
    items.length + ' group(s) · ' + un.length + ' awaiting reply' +
    (rep.length ? ' · ' + rep.length + ' repair callback' + (rep.length > 1 ? 's' : '') : '') +
    (oldest ? ' · oldest ' + oldest : '')
  );

  // Repair-callback section FIRST (highest priority): leak-back signals on cards
  // not yet tagged 'repair'. Shown regardless of replied/unanswered so the job
  // actually gets tagged in the CRM. Advice only — staff tag it manually.
  if (rep.length) {
    const rblocks = rep.map(function(e) {
      const ln = ['⚠ ' + (e.group || e.name || e.phone || '(group)') + (e.status ? ' · ' + e.status : '')];
      if (e.summary) ln.push('   ' + e.summary);
      const tail = [];
      if (e.phone) tail.push('📞' + e.phone);
      if (e.link)  tail.push('🔗' + e.link);
      if (tail.length) ln.push('   ' + tail.join('  '));
      return ln.join('\n');
    });
    messages.push('🔧 Repair callback? — tag the card as Repair (' + rep.length + ')\n\n' +
      rblocks.join('\n\n'));
  }

  // Bucket unanswered by phase; order sections by pipeline rank.
  const buckets = {};
  un.forEach(function(e) {
    const label = e.known ? (e.status || 'Other') : '(not in CRM)';
    (buckets[label] = buckets[label] || []).push(e);
  });
  const labels = Object.keys(buckets).sort(function(a, b) {
    const d = _grpPhaseRank_(a) - _grpPhaseRank_(b);
    return d !== 0 ? d : (a < b ? -1 : a > b ? 1 : 0);
  });

  // One message per phase; groups separated by a blank line for readability.
  labels.forEach(function(label) {
    const list = buckets[label].slice().sort(byTime);
    const blocks = list.map(function(e) {
      const w = _grpWaited_(e.at);
      const ln = ['⚠ ' + (e.group || e.name || e.phone || '(group)') + (w ? ' · ' + w : '')];
      if (e.summary) ln.push('   ' + e.summary);
      const tail = [];
      if (e.phone) tail.push('📞' + e.phone);
      if (e.link)  tail.push('🔗' + e.link);
      if (tail.length) ln.push('   ' + tail.join('  '));
      return ln.join('\n');
    });
    messages.push('━ ' + label + ' (' + list.length + ') ━\n\n' + blocks.join('\n\n'));
  });

  // Footer message — replied summary + advisory note.
  const foot = [];
  if (ans.length) {
    foot.push('✅ Replied (' + ans.length + '): ' +
      ans.map(function(e) { return e.group || e.name || e.phone; }).filter(String).join(', '));
    foot.push('');
  }
  foot.push('(Advice only — review the group and act. scan ' + scanId + ')');
  messages.push(foot.join('\n'));

  return messages;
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

// ---- "Scan now" — relay the kanban button to ChatHero's trigger (server-side) ----
// body: { action:'groupScanNow', secret:'ABC', group?:'all'|'<exact group name>' }
// The token lives only here (Script Property), never in the browser. ChatHero runs
// the scan async (wait=false) and POSTs the result back to groupScanIngest, which
// fires the Telegram digest — so this just reports that the scan was triggered.
//   group 'all'  → scans every active group, capped 3×/day MYT (4th → status 'limit')
//   group '<name>' → scans one group, does NOT count toward the daily cap
function handleGroupScanNow(body) {
  const tok = _grpScanToken_();
  if (!tok) return jsonResponse({ status: 'error', message: 'GROUP_SCAN_TOKEN not set' });
  const group = String((body && body.group) || 'all').trim() || 'all';
  let resp, code, text;
  try {
    resp = UrlFetchApp.fetch(GROUP_SCAN_NOW_URL, {
      method: 'post', contentType: 'application/json',
      payload: JSON.stringify({ group: group, token: tok }),
      muteHttpExceptions: true
    });
    code = resp.getResponseCode();
    text = resp.getContentText() || '';
  } catch (err) {
    return jsonResponse({ status: 'error', message: 'trigger failed: ' + err });
  }
  let j = {};
  try { j = JSON.parse(text); } catch (e) {}
  // ChatHero signals the 3/day cap with status 'limit'.
  if (String(j.status || '').toLowerCase() === 'limit' || code === 429) {
    return jsonResponse({ status: 'limit', scope: group, message: 'Daily scan-now limit reached (3/day). Next scheduled scan still runs.' });
  }
  if (code >= 200 && code < 300) {
    return jsonResponse({ status: 'ok', triggered: true, scope: group,
      message: 'Scan started — results arrive on Telegram shortly.' });
  }
  return jsonResponse({ status: 'error', code: code, message: 'ChatHero returned ' + code + (text ? ': ' + text.slice(0, 200) : '') });
}

// ---- No-scan watchdog: alert once/day if a whole day passes with NO scan ----
// (so a silently-stopped Chathero schedule can't go unnoticed). Schedule-agnostic:
// it only fires when ~a full day has gone by with zero ingests, so it won't
// false-alarm whatever time of day Chathero actually runs the scan.
function _grpTouch_() {
  try { PropertiesService.getScriptProperties().setProperty('lastGroupScanIso', new Date().toISOString()); } catch (e) {}
}
function groupScanWatchdog() {
  const nowUtc = new Date();
  const mytHour = new Date(nowUtc.getTime() + 8 * 3600 * 1000).getUTCHours();
  if (mytHour !== 23) return;                                        // act in the 23:xx MYT window
  const props = PropertiesService.getScriptProperties();
  const today = _mytDateStr();
  if (props.getProperty('lastGrpWatchdogDate') === today) return;    // once per day
  props.setProperty('lastGrpWatchdogDate', today);
  const lastIso = props.getProperty('lastGroupScanIso');
  const ageH = lastIso ? (nowUtc.getTime() - new Date(lastIso).getTime()) / 3600000 : 9999;
  if (ageH >= 20) {
    _broadcastOpsTelegram('⚠ No WA group scan arrived today (' + today + '). Last scan ' +
      (lastIso ? Math.round(ageH) + 'h ago' : 'never') + '. Check Chathero\'s schedule.');
  }
}
function setupGroupScanWatchdogTrigger() {
  const trs = ScriptApp.getProjectTriggers();
  for (var i = 0; i < trs.length; i++) {
    if (trs[i].getHandlerFunction() === 'groupScanWatchdog') { Logger.log('watchdog already installed'); return { ok: true, created: false }; }
  }
  ScriptApp.newTrigger('groupScanWatchdog').timeBased().everyMinutes(30).create();
  Logger.log('groupScanWatchdog installed (every 30 min, self-gated to 23:xx MYT, once/day)');
  return { ok: true, created: true };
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
