// ================================================================
// Ops → Telegram ("Team Ops Bot")  — Round 150
// ----------------------------------------------------------------
// Pushes the daily phase-scan (and, later, other ops alerts) to the ops
// Telegram bot. ADDITIVE — reuses _adminScanViolations + _buildAdminScanMessage
// + _mytDateStr + LIVE_SHEET_ID from kanban_code.gs. Nothing existing modified.
//
// Subscribers live in a Google Sheet tab ("Telegram Subscribers") — NOT hard-
// coded — so staff can be added/removed any time (and self-registration can
// append rows later). The bot TOKEN stays in Script Properties (a secret).
//
// SETUP (one-time, from the Apps Script editor — pick each in the function
// dropdown and press Run):
//   1) Project Settings → Script Properties → add
//        TELEGRAM_OPS_BOT_TOKEN = <BotFather token for the Team Ops Bot>
//   2) setupTelegramSubscribersSheet()  → creates the "Telegram Subscribers" tab.
//        Then add a row per staff:  Chat ID | Name | Role | Active
//        (Active = Y. Each person must /start the bot once; id from @userinfobot.)
//   3) testOpsTelegram()                → sends every active subscriber a hello.
//   4) testAdminScanTelegram()          → sends the live phase-scan now.
//   5) setupOpsScanTelegramTrigger()    → daily 9 AM MYT push.
// ================================================================

const TG_SUBS_SHEET = 'Telegram Subscribers';

function _opsTgToken_() {
  return String(PropertiesService.getScriptProperties().getProperty('TELEGRAM_OPS_BOT_TOKEN') || '').trim();
}

// Active subscribers from the "Telegram Subscribers" tab.
// Columns: A Chat ID | B Name | C Role | D Active   (Active truthy = Y/yes/true/1/✓)
// role (optional): keep only subscribers whose Role matches (case-insensitive);
// omit/blank = everyone active. (Role is for later per-alert routing, e.g. only
// the warranty crew gets leaking-back.)
function _opsTgSubscribers_(role) {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  const sh = ss.getSheetByName(TG_SUBS_SHEET);
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  const want = String(role || '').trim().toLowerCase();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][0] == null ? '' : data[i][0]).replace(/[^0-9-]/g, '');
    if (!id) continue;
    const active = String(data[i][3] == null ? '' : data[i][3]).trim().toLowerCase();
    if (!(active === 'y' || active === 'yes' || active === 'true' || active === '1' || active === '✓')) continue;
    const r = String(data[i][2] || '').trim().toLowerCase();
    if (want && r !== want) continue;
    out.push({ chatId: id, name: String(data[i][1] || '').trim(), role: r });
  }
  return out;
}
function _opsTgChatIds_(role) { return _opsTgSubscribers_(role).map(function(s) { return s.chatId; }); }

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

// Split text into <=max-char pieces (Telegram caps a message at 4096 chars; we
// stay under with a margin). Splits on BLOCK boundaries, not raw lines: a block
// is a column-0 line plus any following indented (leading-whitespace) lines, so
// a header is never torn from its own detail lines (e.g. a scan item's summary
// and phone/link stay with its "⚠ group" header). A single over-long block is
// hard-split as a last resort.
function _tgChunks(text, max) {
  max = max || 3900;
  const lines = String(text || '').split('\n');
  const blocks = [];
  lines.forEach(function(ln) {
    if (blocks.length && /^\s/.test(ln)) { blocks[blocks.length - 1] += '\n' + ln; }
    else { blocks.push(ln); }
  });
  const chunks = []; let cur = '';
  blocks.forEach(function(bl) {
    if (bl.length > max) {
      if (cur) { chunks.push(cur); cur = ''; }
      for (let i = 0; i < bl.length; i += max) chunks.push(bl.slice(i, i + max));
      return;
    }
    const next = cur ? (cur + '\n' + bl) : bl;
    if (next.length > max) { chunks.push(cur); cur = bl; } else { cur = next; }
  });
  if (cur) chunks.push(cur);
  return chunks.length ? chunks : [''];
}

// Broadcast a plain-text message to all active subscribers (optionally one role).
// Long messages are sent as several parts (Telegram's 4096-char cap).
function _broadcastOpsTelegram(text, role) {
  const ids = _opsTgChatIds_(role);
  if (!ids.length) return { sent: 0, reason: 'no active subscribers' + (role ? ' for role ' + role : '') };
  const chunks = _tgChunks(text);
  let sent = 0; const errors = [];
  ids.forEach(function(id) {
    let okAll = true;
    for (let c = 0; c < chunks.length; c++) {
      const r = _sendOpsTelegram(id, chunks[c]);
      if (!r.ok) { okAll = false; errors.push(id + ' [part ' + (c + 1) + '/' + chunks.length + ']: ' + r.error); }
      Utilities.sleep(350);
    }
    if (okAll) sent++;
  });
  return { sent: sent, total: ids.length, parts: chunks.length, errors: errors };
}

// Broadcast a LIST of messages as SEPARATE Telegram messages (one bubble each) to
// all active subscribers. Used by the group-scan digest to send one message per
// phase. Each message is still chunked if it somehow exceeds the cap.
function _broadcastOpsTelegramEach(messages, role) {
  const ids = _opsTgChatIds_(role);
  if (!ids.length) return { sent: 0, reason: 'no active subscribers' + (role ? ' for role ' + role : '') };
  const msgs = (Array.isArray(messages) ? messages : [messages])
    .map(function(m) { return String(m == null ? '' : m); })
    .filter(function(m) { return m.trim(); });
  let okUsers = 0, partCount = 0; const errors = [];
  ids.forEach(function(id) {
    let okAll = true;
    for (let i = 0; i < msgs.length; i++) {
      const chunks = _tgChunks(msgs[i]);
      for (let c = 0; c < chunks.length; c++) {
        const r = _sendOpsTelegram(id, chunks[c]);
        partCount++;
        if (!r.ok) { okAll = false; errors.push(id + ' [msg ' + (i + 1) + '/' + msgs.length + ' part ' + (c + 1) + ']: ' + r.error); }
        Utilities.sleep(350);
      }
    }
    if (okAll) okUsers++;
  });
  return { sent: okUsers, total: ids.length, messages: msgs.length, parts: partCount, errors: errors };
}

// ---- #1 Phase-scan digest → Telegram (reuses the existing scan) ----
function sendAdminScanTelegram() {
  const msg = _buildAdminScanMessage(_adminScanViolations());
  if (!msg) return { sent: 0, reason: 'all phases clean' };
  return _broadcastOpsTelegram(_tgPlain(msg));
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

// ---- One-time setup helpers (run from the editor) ----
function setupTelegramSubscribersSheet() {
  const ss = SpreadsheetApp.openById(LIVE_SHEET_ID);
  let sh = ss.getSheetByName(TG_SUBS_SHEET);
  if (sh) { Logger.log('setupTelegramSubscribersSheet: tab already exists'); return { ok: true, created: false }; }
  sh = ss.insertSheet(TG_SUBS_SHEET);
  sh.getRange(1, 1, 1, 4).setValues([['Chat ID', 'Name', 'Role', 'Active']]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A:A').setNumberFormat('@');  // keep long chat ids as text, not 6.3E9
  Logger.log('setupTelegramSubscribersSheet: created "' + TG_SUBS_SHEET + '". Add rows: Chat ID | Name | Role | Active(Y)');
  return { ok: true, created: true };
}

function testOpsTelegram() {
  const out = _broadcastOpsTelegram('✅ Team Ops Bot connected — test from the CRM (' + _mytDateStr() + ').');
  Logger.log('testOpsTelegram: ' + JSON.stringify(out));
  return out;
}

function testAdminScanTelegram() {
  const msg = _buildAdminScanMessage(_adminScanViolations());
  const text = msg ? _tgPlain(msg) : ('Phase scan test — all phases clean right now (' + _mytDateStr() + ').');
  const out = _broadcastOpsTelegram(text);
  Logger.log('testAdminScanTelegram: ' + JSON.stringify(out));
  return out;
}

function setupOpsScanTelegramTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendOpsScanTelegramDaily') {
      Logger.log('setupOpsScanTelegramTrigger: already installed');
      return { ok: true, created: false };
    }
  }
  ScriptApp.newTrigger('sendOpsScanTelegramDaily').timeBased().everyMinutes(30).create();
  Logger.log('setupOpsScanTelegramTrigger: installed (every 30 min, self-gated to 9 AM MYT)');
  return { ok: true, created: true };
}

// ================================================================
// #2 — WA job-group ADVISOR (advice only; writes NOTHING to the CRM)
// ----------------------------------------------------------------
// ChatHero forwards a group message here (doPost action 'tgAdvise', via a
// keyword automation). We look up the job's phase, keyword-classify the
// message, and — only for jobs at "Site Visit Confirmed" and beyond (or any
// repair-tagged job) — DM the ops subscribers an advice. Staff review the
// group and act manually. No tags, no status changes, no writes.
//
// Keyword nets are rough first drafts (EN + Malay/Manglish) — edit freely.
// body: { action:'tgAdvise', secret:'ABC', phone, text, group? , from? }
// ================================================================
const TG_ADVISE_PHASES = ['Site Visit Confirmed', 'Pending QT', 'Quotation Sent',
  'Pending I.Date', 'I.Date Confirmed', 'Pending Downpayment', 'Job In Progress',
  'Pending Balance', 'Job Complete', 'Receipt Sent', 'Completed'];

// Checked in priority order (leak-back first = highest stakes). First hit wins.
const TG_INTENTS = [
  { key: 'leak_back', icon: '⚠', words: ['leak', 'leaking', 'bocor', 'basah', 'rembes', 'meleleh', 'seep', 'sama tempat', 'leak again', 'still leak', 'air lagi', 'masuk air', 'lagi bocor'],
    advice: 'Possible LEAKING-BACK (warranty callback). Review the group — if confirmed, log a repair (apply the repair tag).' },
  { key: 'payment', icon: '💰', words: ['bank in', 'bank-in', 'transferred', 'payment made', 'dah bayar', 'sudah bayar', 'dh bayar', 'paid', 'slip', 'resit', 'deposit'],
    advice: 'Possible PAYMENT. Check the slip in the group — if good, advance the phase.' },
  { key: 'accept', icon: '✅', words: ['ok proceed', 'okay proceed', 'proceed', 'go ahead', 'confirm', 'setuju', 'deal', 'agree', 'lets do', "let's do", 'boleh proceed', 'nak proceed'],
    advice: 'Customer may have ACCEPTED the quote. Consider moving the card to the next phase.' },
  { key: 'install_date', icon: '📅', words: ['install date', 'installation date', 'when install', 'bila pasang', 'pasang', 'available date', 'schedule install', 'fix date', 'book date', 'bila boleh'],
    advice: 'Install-date discussion. Consider setting the installation date / advancing the card.' },
  { key: 'arrival', icon: '🕒', words: ['what time', 'jam berapa', 'pukul berapa', 'team arrive', 'team coming', 'sampai', 'reach', 'eta'],
    advice: 'Customer asking the team ARRIVAL TIME. Reply with the ETA in the group.' },
  { key: 'quotation', icon: '📝', words: ['quotation', 'quote', 'price', 'harga', 'how much', 'berapa', 'cost', 'pricing'],
    advice: 'Customer asking about the QUOTATION. Consider sending the quote.' },
];

function _tgClassifyIntent(text) {
  const t = ' ' + String(text || '').toLowerCase() + ' ';
  for (let i = 0; i < TG_INTENTS.length; i++) {
    const it = TG_INTENTS[i];
    for (let w = 0; w < it.words.length; w++) { if (t.indexOf(it.words[w]) >= 0) return it; }
  }
  return null;
}

// Only capture job groups whose name starts with QT or SV (incl. SVJB).
// Covers "QT-1126-048", "SV-1126-148", "SVJB-1126-003". Edit the prefixes here.
const TG_GROUP_PREFIXES = ['QT', 'SV'];
function _tgGroupInScope(name) {
  const g = String(name || '').trim().toUpperCase();
  for (let i = 0; i < TG_GROUP_PREFIXES.length; i++) { if (g.indexOf(TG_GROUP_PREFIXES[i]) === 0) return true; }
  return false;
}

function handleTgAdvise(body) {
  const phone = _normMyPhone(body.phone || '');
  const text = String(body.text || '').trim();
  const group = String(body.group || '').trim();
  if (!phone || !text) return jsonResponse({ status: 'ok', advised: false, reason: 'phone+text required' });
  const intent = _tgClassifyIntent(text);
  if (!intent) return jsonResponse({ status: 'ok', advised: false, reason: 'no actionable intent' });

  const sheet = getSheet();
  const row = findRowByPhone(sheet, phone);
  if (!row) return jsonResponse({ status: 'ok', advised: false, reason: 'lead not found' });
  const h = getHeaders(sheet);
  const get = function(n) { return h.colByName[n] ? String(sheet.getRange(row, h.colByName[n]).getValue() || '').trim() : ''; };
  // QT/SV group filter — use the forwarded group name, else the lead's stored Group Name (AE).
  const groupName = group || get('Group Name (AE)');
  if (!_tgGroupInScope(groupName)) {
    return jsonResponse({ status: 'ok', advised: false, reason: 'group not QT/SV: ' + groupName });
  }
  const status = get('Status');
  const tagList = get('Tags').toLowerCase().split(',').map(function(s) { return s.trim(); });
  const isRepairTag = tagList.indexOf('repair') >= 0;
  if (TG_ADVISE_PHASES.indexOf(status) < 0 && !isRepairTag) {
    return jsonResponse({ status: 'ok', advised: false, reason: 'phase out of scope: ' + status });
  }

  const name = get('Name');
  const link = get('Group Invite Link (AJ)');
  const lines = [
    intent.icon + ' ADVICE — ' + (groupName || name || phone),
    (name ? name + ' · ' : '') + 'phase: ' + (status || '?'),
    '',
    '💬 "' + text.slice(0, 200) + '"',
    '➡ ' + intent.advice
  ];
  if (phone) lines.push('📞 ' + phone);
  if (link)  lines.push('🔗 ' + link);
  lines.push('', '(Advice only — review the group and act manually.)');
  const out = _broadcastOpsTelegram(lines.join('\n'));
  return jsonResponse({ status: 'ok', advised: true, intent: intent.key, phase: status, sent: out.sent, errors: out.errors });
}

// Editor test (no web-app redeploy needed — runs saved code).
// Edit the sample phone/text, pick testTgAdvise, Run.
function testTgAdvise() {
  const phone = '60123456789';            // ← put a REAL in-scope job's phone
  const text  = 'bos, sama tempat bocor balik';  // ← sample customer message
  Logger.log('testTgAdvise: ' + JSON.stringify(handleTgAdvise({ phone: phone, text: text, group: 'TEST GROUP' })));
}
