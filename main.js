/*******************************************************************
 * BASECAMP → GOOGLE SHEETS SYNC
 *
 * Google Apps Script, bound to a Google Sheet (Extensions → Apps Script).
 * Pulls your Basecamp 3/4 to-dos (assigned to you, or where you are
 * @mentioned) into the sheet via the official Basecamp API + OAuth 2.0,
 * colour-codes them by due date, and keeps them in sync automatically.
 *
 * Setup, configuration and troubleshooting: see README.md
 *******************************************************************/

// ============================================================
// 0. FIXED CONFIG (safe to edit — none of this is a secret)
// ============================================================
const SHEET_NAME_DEFAULT = null;          // null = use the first sheet (gid=0)
const SYNC_LOG_SHEET_NAME = 'Sync Log';
const MENTION_FIRST_RUN_DAYS = 2;            // used when there is no (valid) checkpoint
const MENTION_OVERLAP_MS = 10 * 60 * 1000;   // each scan re-checks the last 10 minutes
const SYNC_LOG_COLUMNS = 6;       // Timestamp, Action, Task ID, Project, Result, Error Message
const SYNC_LOG_MAX_ROWS = 5000;   // keep only the newest rows so the log can never fill the workbook
const TIMEZONE = 'Asia/Kolkata';          // India (Mumbai) — used for all dates, due-date calculations, and the Activity Time column
const BASECAMP_USER_AGENT = 'GoogleSheetsBasecampSync (set-your-email@example.com)';

// Visible columns (do not change without updating the sheet header)
const COL = {
  ASSIGNED_DATE: 1,   // A
  DUE_DATE: 2,        // B
  PROJECT_NAME: 3,    // C
  BASECAMP_URL_RAW: 4,// D  — raw Basecamp task/comment URL (visible, plain link text)
  WORK_TITLE: 5,      // E
  WEBSITE_LINK: 6,    // F
  ASSIGNEE_NAME: 7,   // G  ("Added By")
  MY_STATUS: 8,       // H  — manual dropdown (Done / Pending / Working). Script only READS this, never writes it.
  ACTIVITY_TIME: 9,   // I  — date+time of original assignment, OR of the latest @mention/comment that brought this row to the bottom
  BASECAMP_TODO_ID: 10,   // J (hidden helper)
  BASECAMP_PROJECT_ID: 11,// K (hidden helper)
  STATUS: 12,             // L (hidden helper)
  LAST_UPDATED: 13,       // M (hidden helper)
  LAST_SYNCED: 14,        // N (hidden helper)
  TASK_ID: 15             // O  — clickable HYPERLINK ("Open Task")
};
// Total number of sheet columns this script manages (the widest column index).
// Use this — NOT any single column constant — whenever reading a whole row.
const COL_COUNT = Math.max.apply(null, Object.keys(COL).map(function (k) { return COL[k]; }));
const HEADER_ROW = 1;
const MY_STATUS_VALUES = ['Done', 'Pending', 'Working', 'Replied', 'DONE By Assigner'];
const AUTO_STATUS_LABEL = 'DONE By Assigner'; // written automatically when Basecamp itself marks the task complete

// Colours
const COLOR = {
  NEW_OR_FAR: '#D9EAF7',     // >7 days / brand new / no due date
  DUE_7: '#FCE5CD',          // 5-7 days
  DUE_4: '#F9CB9C',          // 3-4 days
  DUE_2: '#E06666',          // 1-2 days
  DUE_TODAY: '#CC0000',      // due today
  OVERDUE: '#990000',        // overdue
  COMPLETED: '#96fe0e',      // manual "Done" — bright green
  COMPLETED_BY_ASSIGNER: '#274E13', // Basecamp itself marked it complete — forest/dark green
  WORKING: '#e3ea1d',        // manual "Working" status
  REPLIED: '#1155CC'         // manual "Replied" status — dark cornflower blue 2 (white text)
};
const FONT = {
  DEFAULT: '#000000',
  WHITE: '#FFFFFF',          // used on overdue/due-today red backgrounds for readability
  RED: '#CC0000'             // used on the yellow "Working" background once it's overdue
};

// Domains that are never treated as a client "website" when scanning
// task/project descriptions for a website URL.
const EXCLUDED_WEBSITE_DOMAINS = [
  'basecamp.com', '3.basecamp.com', 'basecampapi.com', 'launchpad.37signals.com',
  'docs.google.com', 'drive.google.com', 'sheets.google.com', 'calendar.google.com',
  'slides.google.com', 'forms.google.com', 'mail.google.com', 'goo.gl', 'g.page',
  'zoom.us', 'slack.com', 'dropbox.com', 'wetransfer.com', 'trello.com'
];

// ============================================================
// 1. MENU
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Basecamp Sync')
    .addItem('Sync Now', 'syncNow')
    .addItem('Refresh Colours', 'refreshColoursOnly')
    .addItem('Jump to Latest Activity', 'jumpToLatestActivity')
    .addSeparator()
    .addItem('Setup Basecamp (Step 1: Authorize)', 'setupBasecamp')
    .addItem('Find My Basecamp User ID', 'findMyBasecampUserId')
    .addItem('Find a Person\'s ID by Name (for TL/mentions)', 'findPersonIdByName')
    .addItem('Test Basecamp Connection', 'testBasecampConnection')
    .addItem('One-Time: Insert Activity Time Column', 'migrateAddActivityTimeColumn')
    .addItem('Fix Task Link Columns (D = URL, O = Open Task)', 'fixTaskLinkColumns')
    .addItem('Show Configuration Status', 'showConfigStatus')
    .addItem('Diagnose Mention Scan', 'diagnoseMentionScan')
    .addItem('Re-scan Mentions Since a Date...', 'rescanMentionsSince')
    .addItem('Clean Up Sync Log (delete and recreate)', 'resetSyncLog')
    .addSeparator()
    .addItem('Create Hourly Auto-Sync Trigger', 'createAutoSyncTrigger')
    .addItem('Create 5-Minute Auto-Sync Trigger', 'create5MinuteAutoSyncTrigger')
    .addItem('Remove Auto-Sync Triggers', 'removeAutoSyncTriggers')
    .addToUi();

  // Every time the sheet is opened (or the browser tab is refreshed, which
  // re-fires this same trigger), jump straight to whichever row has the
  // most recent "Activity Time" — the newest assignment or @mention.
  try {
    jumpToLatestActivity_();
  } catch (e) {
    // Never let this block the menu from loading.
  }
}

// Parses Activity Time text such as "27/10/2026 17:34" or "27/10/2026 05:34 PM"
// into a comparable timestamp. AM/PM and seconds are OPTIONAL on purpose:
// Google Sheets converts the text we write into a real date-time and then
// DISPLAYS it in 24-hour form without AM/PM, so a parser that demands AM/PM
// finds nothing and the jump silently does nothing.
function parseActivityTimeText_(text) {
  if (!text) return null;
  const m = String(text).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/i);
  if (!m) return null;
  const dd = m[1], mm = m[2], yyyy = m[3], hhRaw = m[4], min = m[5], ampm = m[6];
  let hh = parseInt(hhRaw, 10);
  if (ampm) {
    if (/pm/i.test(ampm) && hh !== 12) hh += 12;
    if (/am/i.test(ampm) && hh === 12) hh = 0;
  }
  const d = new Date(Number(yyyy), Number(mm) - 1, Number(dd), hh, Number(min));
  return isNaN(d.getTime()) ? null : d.getTime();
}

// Public wrapper so the custom menu can call it (Apps Script menus cannot call
// functions whose names end with an underscore).
function jumpToLatestActivity() {
  jumpToLatestActivity_();
}

// Finds the row with the latest Activity Time (column I) and selects the full
// row, which scrolls it into view. Runs from onOpen, so it fires every time
// the sheet is opened or the browser tab is refreshed.
function jumpToLatestActivity_() {
  const sheet = getMainSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < HEADER_ROW + 1) return;

  const range = sheet.getRange(HEADER_ROW + 1, COL.ACTIVITY_TIME, lastRow - HEADER_ROW, 1);
  const rawValues = range.getValues();          // real Date objects when Sheets parsed the text
  const shownValues = range.getDisplayValues(); // what you see on screen

  let latestRow = -1;
  let latestTime = -Infinity;

  for (let i = 0; i < rawValues.length; i++) {
    const raw = rawValues[i][0];
    let t = null;
    if (raw instanceof Date && !isNaN(raw.getTime())) {
      t = raw.getTime();
    } else {
      t = parseActivityTimeText_(shownValues[i][0] || raw);
    }
    if (t !== null && t >= latestTime) { // ">=" so the lower row wins a tie
      latestTime = t;
      latestRow = HEADER_ROW + 1 + i;
    }
  }

  if (latestRow === -1) return; // no valid Activity Time values yet

  SpreadsheetApp.setActiveSheet(sheet);
  sheet.setActiveRange(sheet.getRange(latestRow, 1, 1, sheet.getLastColumn()));
  SpreadsheetApp.flush();
}

// ============================================================
// 2. CONFIG / PROPERTIES HELPERS
// ============================================================
function getProps_() {
  return PropertiesService.getScriptProperties();
}

function getConfig_() {
  const p = getProps_().getProperties();
  return {
    clientId: p.BASECAMP_CLIENT_ID || '',
    clientSecret: p.BASECAMP_CLIENT_SECRET || '',
    accountId: p.BASECAMP_ACCOUNT_ID || '',
    accessToken: p.BASECAMP_ACCESS_TOKEN || '',
    refreshToken: p.BASECAMP_REFRESH_TOKEN || '',
    tokenExpiresAt: p.BASECAMP_TOKEN_EXPIRES_AT || '',
    myPersonId: p.MY_BASECAMP_PERSON_ID || '',
    sheetName: p.SHEET_NAME || SHEET_NAME_DEFAULT,
    extractWebsiteFromProjectName: (p.EXTRACT_WEBSITE_FROM_PROJECT_NAME || 'true') === 'true',
    redirectUri: p.BASECAMP_REDIRECT_URI || '',
    mySgid: p.MY_ATTACHABLE_SGID || '',
    watchedTlIds: (p.WATCHED_TL_PERSON_IDS || '').split(',').map(s => s.trim()).filter(Boolean),
    mentionScanBudgetMs: Number(p.MENTION_SCAN_TIME_BUDGET_SECONDS || 240) * 1000,
    reconcileBudgetMs: Number(p.RECONCILE_TIME_BUDGET_SECONDS || 90) * 1000,
    reconcileMaxRows: Number(p.RECONCILE_MAX_ROWS || 25)
  };
}

// The OAuth redirect URI MUST be a fixed value that both setupBasecamp()
// and doGet() agree on, and MUST exactly match what's registered at
// launchpad.37signals.com/integrations.
//
// Do NOT rely on ScriptApp.getService().getUrl() for this: if this project
// has more than one Web App deployment (e.g. you created a "New deployment"
// after editing code, instead of pushing a "New version" onto the SAME
// deployment), getUrl() can resolve to a different deployment ID than the
// one you actually registered with Basecamp, causing OAuth to look "stuck"
// or callback into the wrong context.
//
// Fix: deploy ONE Web App, copy its exact /exec URL, save it as the
// BASECAMP_REDIRECT_URI script property AND as the Redirect URI on
// Basecamp's integration settings. From then on, whenever you change the
// code, update that SAME deployment via Deploy → Manage deployments →
// pencil icon → Version: "New version" → Deploy — this keeps the /exec
// URL identical while picking up your new code. Do not click
// "New deployment" for routine code changes; that mints a new URL.
function getRedirectUri_() {
  const c = getConfig_();
  if (c.redirectUri) return c.redirectUri;
  // Fallback only — prone to the mismatch described above. Prefer setting
  // BASECAMP_REDIRECT_URI explicitly.
  return ScriptApp.getService().getUrl();
}

// Run this ONCE from the menu. It inserts a new visible "Activity Time"
// column at I (shifting the hidden helper columns from I:N to J:O), safely
// preserving all existing data — Google Sheets shifts formulas, values, and
// formatting automatically on insertColumnBefore. Safe to run more than
// once: it checks whether the column is already there first.
function migrateAddActivityTimeColumn() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getMainSheet_();
  const currentColI = String(sheet.getRange(HEADER_ROW, 9).getValue() || '');
  if (currentColI.indexOf('Activity Time') !== -1) {
    ui.alert('Already migrated — column I is already "Activity Time". No changes made.');
    return;
  }
  sheet.insertColumnBefore(9);
  sheet.getRange(HEADER_ROW, 9).setValue('Activity Time');
  ui.alert('Migration complete',
    'Column I is now "Activity Time". Your Basecamp Todo ID / Project ID / Status / etc. columns have shifted one to ' +
    'the right (J onward) — Google Sheets moved that data automatically, nothing was lost. Run "Sync Now" to start ' +
    'filling in Activity Time going forward.',
    ui.ButtonSet.OK);
}

// Bring columns D and O into the intended layout, whatever state they are in:
//   D = the raw Basecamp URL as plain text (full, readable, includes the
//       "#__recording_..." part when someone re-mentioned you)
//   O = the clickable "Open Task" link pointing at that same URL
// It reads whichever of D / O currently holds a URL (plain text OR inside a
// HYPERLINK formula), keeps the more specific one (the one with
// "#__recording_"), and rewrites both. Safe to run any number of times, and it
// also runs automatically at the start of every sync.
function fixTaskLinkColumns() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getMainSheet_();
  sheet.getRange(HEADER_ROW, COL.BASECAMP_URL_RAW).setValue('Basecamp Task URL (raw)');
  sheet.getRange(HEADER_ROW, COL.TASK_ID).setValue('Task ID');
  const changed = normalizeTaskLinkColumns_(sheet);
  sheet.autoResizeColumn(COL.BASECAMP_URL_RAW);
  ui.alert('Task link columns fixed',
    (changed ? 'Corrected rows where D / O were mixed up. ' : 'Nothing needed correcting. ') +
    'Column D now shows the full raw URL and column O holds the "Open Task" link.',
    ui.ButtonSet.OK);
}

function extractUrlFromCell_(value, formula) {
  const re = /https?:\/\/[^\s"'<>]+/i;
  const f = String(formula || '');
  if (f) {
    const m = f.match(re);
    if (m) return m[0];
  }
  const v = String(value || '').trim();
  return /^https?:\/\//i.test(v) ? v : '';
}

// Returns true if it changed anything. Rows without a Basecamp Todo ID
// (your own manual rows) are left exactly as they are.
function normalizeTaskLinkColumns_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= HEADER_ROW) return false;
  const n = lastRow - HEADER_ROW;

  const dRange = sheet.getRange(HEADER_ROW + 1, COL.BASECAMP_URL_RAW, n, 1);
  const oRange = sheet.getRange(HEADER_ROW + 1, COL.TASK_ID, n, 1);
  const dVals = dRange.getValues(), dForm = dRange.getFormulas();
  const oVals = oRange.getValues(), oForm = oRange.getFormulas();
  const ids = sheet.getRange(HEADER_ROW + 1, COL.BASECAMP_TODO_ID, n, 1).getValues();

  const hasAnchor = function (u) { return u.indexOf('#__recording_') !== -1; };
  const newD = [], newO = [];
  let changed = false;

  for (let i = 0; i < n; i++) {
    const keepD = dForm[i][0] || dVals[i][0];
    const keepO = oForm[i][0] || oVals[i][0];
    if (!isTodoId_(ids[i][0])) { newD.push([keepD]); newO.push([keepO]); continue; }

    const urlD = extractUrlFromCell_(dVals[i][0], dForm[i][0]);
    const urlO = extractUrlFromCell_(oVals[i][0], oForm[i][0]);
    let url = urlD || urlO;
    if (urlD && urlO && urlD !== urlO) url = hasAnchor(urlO) && !hasAnchor(urlD) ? urlO : urlD;
    if (!url) { newD.push([keepD]); newO.push([keepO]); continue; }

    const wantO = '=HYPERLINK("' + url + '","Open Task")';
    if (String(dVals[i][0]) !== url || dForm[i][0] || oForm[i][0] !== wantO) changed = true;
    newD.push([url]);
    newO.push([wantO]);
  }

  if (changed) {
    dRange.setValues(newD);
    oRange.setValues(newO);
    sheet.autoResizeColumn(COL.BASECAMP_URL_RAW);
  }
  return changed;
}

// One line for Show Configuration Status: when the mention scan last finished.
// If this is old, the scan is not completing (too slow, or rows keep failing),
// so new @mentions are picked up late or not at all.
function lastScanStatsLine_() {
  const raw = getProps_().getProperty('MENTION_SCAN_LAST_STATS');
  if (!raw) return 'Last mention scan: none recorded yet';
  try {
    const st = JSON.parse(raw);
    return 'Last mention scan (' + Utilities.formatDate(new Date(st.at), TIMEZONE, 'dd/MM/yyyy HH:mm') + '): ' + mentionStatsText_(st);
  } catch (e) {
    return 'Last mention scan: unreadable';
  }
}

function mentionCheckpointLine_() {
  const cp = getProps_().getProperty('MENTION_SCAN_LAST_UPDATED_AT');
  if (!cp) return 'Mention scan last completed: not yet';
  const t = new Date(cp);
  const ageMin = Math.round((Date.now() - t.getTime()) / 60000);
  return 'Mention scan last completed: ' + Utilities.formatDate(t, TIMEZONE, 'dd/MM/yyyy HH:mm') + ' (' + ageMin + ' min ago)' +
    (ageMin > 30 ? '  WARNING: older than 30 min, the scan is not finishing. Look for "Time budget reached" or "HELD" in the Sync Log.' : '');
}

function showConfigStatus() {
  const c = getConfig_();
  const mask = v => v ? ('set (' + String(v).slice(0, 4) + '…)') : 'NOT SET';
  const msg = [
    'BASECAMP_CLIENT_ID: ' + mask(c.clientId),
    'BASECAMP_CLIENT_SECRET: ' + (c.clientSecret ? 'set' : 'NOT SET'),
    'BASECAMP_ACCOUNT_ID: ' + (c.accountId || 'NOT SET'),
    'BASECAMP_ACCESS_TOKEN: ' + (c.accessToken ? 'set' : 'NOT SET'),
    'BASECAMP_REFRESH_TOKEN: ' + (c.refreshToken ? 'set' : 'NOT SET'),
    'MY_BASECAMP_PERSON_ID: ' + (c.myPersonId || 'NOT SET'),
    'MY_ATTACHABLE_SGID: ' + (c.mySgid ? 'set' : 'NOT SET (re-run Find My Basecamp User ID — mention detection needs this)'),
    'SHEET_NAME override: ' + (c.sheetName || '(using first sheet)'),
    mentionCheckpointLine_(),
    lastScanStatsLine_(),
    '',
    'BASECAMP_REDIRECT_URI (pinned): ' + (c.redirectUri || 'NOT SET — falling back to getUrl(), see below'),
    'ScriptApp.getService().getUrl() right now: ' + (ScriptApp.getService().getUrl() || '(null — not deployed as Web App)'),
    (c.redirectUri && ScriptApp.getService().getUrl() && c.redirectUri !== ScriptApp.getService().getUrl())
      ? '⚠ MISMATCH — these two URLs differ. Basecamp must be registered with the pinned one above.'
      : ''
  ].join('\n');
  SpreadsheetApp.getUi().alert('Basecamp Sync — Configuration Status', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

// ============================================================
// 3. OAUTH — AUTHORIZATION
// ============================================================
// Basecamp OAuth lives at 37signals Launchpad:
//   Authorize: https://launchpad.37signals.com/authorization/new
//   Token:     https://launchpad.37signals.com/authorization/token
// This Apps Script project must be deployed as a Web App so its
// /exec URL can serve as the OAuth redirect_uri (doGet below
// captures the "code" parameter). See the setup guide.

function setupBasecamp() {
  const ui = SpreadsheetApp.getUi();
  const c = getConfig_();
  if (!c.clientId || !c.clientSecret) {
    ui.alert('Missing credentials',
      'Before authorizing, set BASECAMP_CLIENT_ID and BASECAMP_CLIENT_SECRET in ' +
      'Project Settings → Script Properties. See the setup guide for how to register ' +
      'an integration at launchpad.37signals.com/integrations.',
      ui.ButtonSet.OK);
    return;
  }

  const redirectUri = getRedirectUri_();
  if (!redirectUri) {
    ui.alert('Web app not deployed',
      'Deploy this project as a Web App first (Deploy → New deployment → Web app), ' +
      'then save that exact /exec URL as the BASECAMP_REDIRECT_URI script property, ' +
      'set the same URL as the Redirect URI on launchpad.37signals.com/integrations, ' +
      'and run Setup Basecamp again.',
      ui.ButtonSet.OK);
    return;
  }
  if (!getConfig_().redirectUri) {
    ui.alert('BASECAMP_REDIRECT_URI not pinned',
      'You have not set the BASECAMP_REDIRECT_URI script property, so this is falling back to ' +
      'ScriptApp.getService().getUrl(), which can silently point at the wrong deployment if this ' +
      'project has more than one Web App deployment. Strongly recommended: set ' +
      'BASECAMP_REDIRECT_URI to the exact /exec URL below and re-run this.',
      ui.ButtonSet.OK);
  }

  const authUrl = 'https://launchpad.37signals.com/authorization/new'
    + '?type=web_server'
    + '&client_id=' + encodeURIComponent(c.clientId)
    + '&redirect_uri=' + encodeURIComponent(redirectUri);

  const html = HtmlService.createHtmlOutput(
    '<p>Your Web App redirect URI is:</p><p><code>' + redirectUri + '</code></p>' +
    '<p>Make sure that exact URL is saved as the Redirect URI for your integration at ' +
    '<a href="https://launchpad.37signals.com/integrations" target="_blank">launchpad.37signals.com/integrations</a>.</p>' +
    '<p><a href="' + authUrl + '" target="_blank"><b>Click here to authorize with Basecamp</b></a></p>' +
    '<p>After you approve access, you will land on a confirmation page. Then come back here — you are done.</p>'
  ).setWidth(480).setHeight(260);
  ui.showModalDialog(html, 'Authorize Basecamp');
}

// Handles the OAuth redirect from Basecamp (the Web App's /exec URL).
function doGet(e) {
  const code = e && e.parameter && e.parameter.code;
  if (!code) {
    return HtmlService.createHtmlOutput('<p>No authorization code received. Close this tab and try Setup Basecamp again.</p>');
  }
  try {
    const c = getConfig_();
    const redirectUri = getRedirectUri_();
    const resp = UrlFetchApp.fetch('https://launchpad.37signals.com/authorization/token', {
      method: 'post',
      payload: {
        type: 'web_server',
        client_id: c.clientId,
        client_secret: c.clientSecret,
        redirect_uri: redirectUri,
        code: code
      },
      muteHttpExceptions: true
    });
    const status = resp.getResponseCode();
    const body = JSON.parse(resp.getContentText());
    if (status !== 200 || !body.access_token) {
      return HtmlService.createHtmlOutput('<p>Token exchange failed (HTTP ' + status + '). Check Client ID/Secret and try again.</p>');
    }
    storeTokens_(body.access_token, body.refresh_token);
    autoDetectAccountId_(body.access_token);
    return HtmlService.createHtmlOutput('<p><b>Basecamp authorization complete.</b> You can close this tab and return to your Google Sheet.</p>');
  } catch (err) {
    return HtmlService.createHtmlOutput('<p>Error during authorization: ' + err.message + '</p>');
  }
}

function storeTokens_(accessToken, refreshToken) {
  const props = getProps_();
  // Basecamp access tokens currently last ~2 weeks. We store an expiry
  // estimate slightly conservative (13 days) so we refresh before expiry.
  const expiresAt = new Date().getTime() + 13 * 24 * 60 * 60 * 1000;
  const toSet = {
    BASECAMP_ACCESS_TOKEN: accessToken,
    BASECAMP_TOKEN_EXPIRES_AT: String(expiresAt)
  };
  if (refreshToken) toSet.BASECAMP_REFRESH_TOKEN = refreshToken;
  props.setProperties(toSet, false);
}

function autoDetectAccountId_(accessToken) {
  const resp = UrlFetchApp.fetch('https://launchpad.37signals.com/authorization.json', {
    headers: { Authorization: 'Bearer ' + accessToken, 'User-Agent': BASECAMP_USER_AGENT },
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) return;
  const data = JSON.parse(resp.getContentText());
  const accounts = data.accounts || [];
  const bc3 = accounts.find(a => a.product === 'bc3');
  if (bc3) {
    getProps_().setProperty('BASECAMP_ACCOUNT_ID', String(bc3.id));
  }
}

// Refreshes the access token using the stored refresh token.
// Returns a valid access token string, or throws if refresh fails.
function getValidAccessToken_() {
  const c = getConfig_();
  const now = new Date().getTime();
  const expiresAt = Number(c.tokenExpiresAt || 0);
  if (c.accessToken && expiresAt && now < expiresAt) {
    return c.accessToken;
  }
  if (!c.refreshToken) {
    if (c.accessToken) return c.accessToken; // best effort, may be expired
    throw new Error('Not authorized with Basecamp yet. Run "Setup Basecamp" from the menu.');
  }
  const resp = UrlFetchApp.fetch('https://launchpad.37signals.com/authorization/token', {
    method: 'post',
    payload: {
      type: 'refresh',
      refresh_token: c.refreshToken,
      client_id: c.clientId,
      client_secret: c.clientSecret
    },
    muteHttpExceptions: true
  });
  const status = resp.getResponseCode();
  const body = JSON.parse(resp.getContentText());
  if (status !== 200 || !body.access_token) {
    throw new Error('Failed to refresh Basecamp access token (HTTP ' + status + '). Re-run Setup Basecamp.');
  }
  storeTokens_(body.access_token, body.refresh_token || c.refreshToken);
  return body.access_token;
}

// ============================================================
// 4. BASECAMP API HELPERS
// ============================================================
function bcRequest_(path) {
  const c = getConfig_();
  if (!c.accountId) throw new Error('BASECAMP_ACCOUNT_ID is not set.');
  const token = getValidAccessToken_();
  const url = 'https://3.basecampapi.com/' + c.accountId + path;
  return bcFetchWithRetry_(url, token);
}

function bcFetchWithRetry_(url, token) {
  const maxAttempts = 5;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    const resp = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + token, 'User-Agent': BASECAMP_USER_AGENT },
      muteHttpExceptions: true
    });
    const status = resp.getResponseCode();
    if (status === 200) {
      return { json: JSON.parse(resp.getContentText() || 'null'), headers: resp.getAllHeaders() };
    }
    if (status === 429) {
      const retryAfter = Number(resp.getAllHeaders()['Retry-After'] || 5);
      Utilities.sleep((retryAfter + 1) * 1000);
      continue;
    }
    if (status === 401) {
      throw new Error('Basecamp returned 401 Unauthorized. Your token may be invalid — re-run Setup Basecamp.');
    }
    throw new Error('Basecamp API error ' + status + ' for ' + url + ': ' + resp.getContentText());
  }
  throw new Error('Basecamp API rate-limited too many times for ' + url);
}

// Generic Link-header paginator, kept for future extension (e.g. listing
// all projects). The "My Assignments" endpoints used below are NOT
// paginated per Basecamp's documentation, so this is not needed for the
// core sync, but is provided so the script scales if extended later.
function bcFetchAllPages_(path) {
  const c = getConfig_();
  const token = getValidAccessToken_();
  let url = 'https://3.basecampapi.com/' + c.accountId + path;
  let results = [];
  let guard = 0;
  while (url && guard < 200) {
    guard++;
    const { json, headers } = bcFetchWithRetry_(url, token);
    results = results.concat(json);
    url = null;
    const link = headers['Link'] || headers['link'];
    if (link) {
      const match = link.split(',').map(s => s.trim()).find(s => s.endsWith('rel="next"'));
      if (match) {
        const m = match.match(/<([^>]+)>/);
        if (m) url = m[1];
      }
    }
  }
  return results;
}

// ============================================================
// 5. FIND MY PERSON ID / TEST CONNECTION
// ============================================================
function findMyBasecampUserId() {
  const ui = SpreadsheetApp.getUi();
  try {
    const { json } = bcRequest_('/my/profile.json');
    getProps_().setProperty('MY_BASECAMP_PERSON_ID', String(json.id));
    let sgidMsg = '';
    if (json.attachable_sgid) {
      getProps_().setProperty('MY_ATTACHABLE_SGID', json.attachable_sgid);
      sgidMsg = '\nMention-detection ID also saved (MY_ATTACHABLE_SGID).';
    } else {
      sgidMsg = '\nWarning: attachable_sgid not returned — mention detection (WATCHED_TL_PERSON_IDS) will not work until this is available.';
    }
    ui.alert('Basecamp User ID Found',
      'Name: ' + json.name + '\nPerson ID: ' + json.id +
      '\n\nThis has been saved as MY_BASECAMP_PERSON_ID automatically.' + sgidMsg,
      ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('Could not fetch profile', err.message, ui.ButtonSet.OK);
  }
}

// Looks up a colleague's Basecamp person ID by (partial) name — use this to
// find your TL's ID for WATCHED_TL_PERSON_IDS.
function findPersonIdByName() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Find a Person\'s Basecamp ID',
    'Enter (part of) their name, e.g. Jane:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const query = resp.getResponseText().trim().toLowerCase();
  if (!query) return;
  try {
    const people = bcFetchAllPages_('/people.json');
    const matches = people.filter(p => p.name && p.name.toLowerCase().indexOf(query) !== -1);
    if (matches.length === 0) {
      ui.alert('No matches found for "' + query + '".');
      return;
    }
    const list = matches.map(p => p.name + '  —  ID: ' + p.id).join('\n');
    ui.alert('Matches',
      list + '\n\nCopy the ID(s) you want into the WATCHED_TL_PERSON_IDS script property ' +
      '(comma-separated if watching more than one person).',
      ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('Error', err.message, ui.ButtonSet.OK);
  }
}

function testBasecampConnection() {
  const ui = SpreadsheetApp.getUi();
  try {
    const { json } = bcRequest_('/my/profile.json');
    ui.alert('Connection OK', 'Connected as ' + json.name + ' (ID ' + json.id + ').', ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('Connection failed', err.message, ui.ButtonSet.OK);
  }
}

// ============================================================
// 6. TRIGGERS
// ============================================================
function createAutoSyncTrigger() {
  removeAutoSyncTriggers();
  ScriptApp.newTrigger('syncNow').timeBased().everyHours(1).create();
  SpreadsheetApp.getUi().alert('An hourly trigger for syncNow() has been created.');
}

function create5MinuteAutoSyncTrigger() {
  removeAutoSyncTriggers();
  ScriptApp.newTrigger('syncNow').timeBased().everyMinutes(5).create();
  SpreadsheetApp.getUi().alert('A 5-minute trigger for syncNow() has been created. Since the mention scan is incremental (only checks what changed since the last run), this stays fast.');
}

function removeAutoSyncTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'syncNow') ScriptApp.deleteTrigger(t);
  });
}

// ============================================================
// 7. SHEET HELPERS
// ============================================================
function getMainSheet_() {
  const c = getConfig_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (c.sheetName) {
    const sh = ss.getSheetByName(c.sheetName);
    if (sh) return sh;
  }
  return ss.getSheets()[0];
}

function getOrCreateSyncLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SYNC_LOG_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SYNC_LOG_SHEET_NAME);
    sh.appendRow(['Timestamp', 'Action', 'Basecamp Task ID', 'Project', 'Result', 'Error Message']);
    sh.setFrozenRows(1);
    // A new sheet starts with 26 columns; the log only needs 6. Every unused
    // column multiplies by the number of rows and eats the workbook's cell limit.
    const extra = sh.getMaxColumns() - SYNC_LOG_COLUMNS;
    if (extra > 0) sh.deleteColumns(SYNC_LOG_COLUMNS + 1, extra);
  }
  return sh;
}

// Keeps the Sync Log small. Google Sheets allows only a fixed number of cells
// per workbook (20 million); a log with 26 columns and ~770,000 rows reaches
// that limit, after which EVERY write that needs a new row fails, including the
// task rows. This runs at the start of every sync:
//   1. drops unused columns (this alone frees most of the space),
//   2. keeps only the newest SYNC_LOG_MAX_ROWS rows,
//   3. removes empty trailing rows.
function trimSyncLog_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SYNC_LOG_SHEET_NAME);
  if (!sh) return;
  const maxCols = sh.getMaxColumns();
  if (maxCols > SYNC_LOG_COLUMNS) sh.deleteColumns(SYNC_LOG_COLUMNS + 1, maxCols - SYNC_LOG_COLUMNS);

  const lastRow = sh.getLastRow();
  if (lastRow > SYNC_LOG_MAX_ROWS + 500) {
    sh.deleteRows(2, lastRow - SYNC_LOG_MAX_ROWS - 1); // keeps the header + newest SYNC_LOG_MAX_ROWS rows
  }
  const keepUntil = sh.getLastRow() + 100;
  if (sh.getMaxRows() > keepUntil) sh.deleteRows(keepUntil + 1, sh.getMaxRows() - keepUntil);
}

// Menu: delete the whole Sync Log sheet and start a fresh small one.
// Your task rows are not touched.
function resetSyncLog() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.alert('Clean up Sync Log',
    'This deletes the whole "Sync Log" sheet and creates a fresh, small one. Your task rows are not touched. Continue?',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const old = ss.getSheetByName(SYNC_LOG_SHEET_NAME);
  if (old) ss.deleteSheet(old);
  getOrCreateSyncLogSheet_();
  ui.alert('Sync Log reset', 'A fresh Sync Log was created.', ui.ButtonSet.OK);
}

// Menu: make the next sync look for @mentions from a given date onward. Use it
// after an outage, because mentions that arrived while rows could not be written
// would otherwise never be looked at again.
function rescanMentionsSince() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Re-scan mentions since',
    'Start date as dd/MM/yyyy (for example 15/12/2026). Tasks that are missing are added, tasks whose newest mention is newer than the row are moved to the bottom, and rows that already show that mention are left alone. The result is shown after the next sync.',
    ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const text = resp.getResponseText().trim();
  let d;
  try {
    d = Utilities.parseDate(text, TIMEZONE, 'dd/MM/yyyy');
  } catch (e) {
    ui.alert('Invalid date', 'Please use dd/MM/yyyy, for example 07/12/2026.', ui.ButtonSet.OK);
    return;
  }
  getProps_().setProperty('MENTION_SCAN_LAST_UPDATED_AT', d.toISOString());
  ui.alert('Done', 'The next sync will re-scan mentions since ' + text + '. Run "Sync Now" to do it right away.', ui.ButtonSet.OK);
}

// The spreadsheet's own time zone (File > Settings). Date cells are defined in
// THIS zone, so it is the right one for turning a date cell back into text.
function sheetTz_() {
  try {
    return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || TIMEZONE;
  } catch (e) {
    return TIMEZONE;
  }
}

// A due-date cell comes back from getValues() as a Date object (Sheets converts
// the "dd/MM/yyyy" text we write), so comparing it with a string is always
// "different". Turn it back into dd/MM/yyyy before comparing.
function cellDateToAU_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v, sheetTz_(), 'dd/MM/yyyy');
  return String(v === null || v === undefined ? '' : v).trim();
}

// True when a mention is LATER than the Activity Time the row already shows.
// This makes mention handling idempotent: seeing the same mention again (after
// a re-scan, or a retry) does not move the row again or clear your status.
// Both times are compared as wall-clock text in the same format, to the minute.
function isMentionNewerThanRow_(sheet, row, mentionAtIso) {
  if (!mentionAtIso) return true;
  const mentionMs = parseActivityTimeText_(formatDateTimeAU_(mentionAtIso));
  const rowMs = parseActivityTimeText_(sheet.getRange(row, COL.ACTIVITY_TIME).getDisplayValue());
  if (mentionMs === null || rowMs === null) return true;
  return mentionMs > rowMs;
}

function logSync_(action, taskId, project, result, errorMessage) {
  try {
    const sh = getOrCreateSyncLogSheet_();
    sh.appendRow([new Date(), action, taskId || '', project || '', result, errorMessage || '']);
  } catch (e) {
    // If logging itself fails, do not crash the sync.
  }
}

// A real Basecamp to-do ID is a long whole number (9+ digits). Anything else that
// sits in the "Basecamp Todo ID" column (a date, a project ID, text left over
// from an old manual row) is NOT one. Treating such cells as IDs made the script
// ask Basecamp about "todos/Tue Sep 29 2026..." hundreds of times per run.
function isTodoId_(v) {
  if (v === null || v === undefined || v === '' || v instanceof Date) return false;
  return /^\d{9,}$/.test(String(v).trim());
}

// Builds a map of Basecamp Todo ID -> spreadsheet row number, for
// dedupe/update matching. Rows without a Todo ID in column J are
// treated as manual/unrelated rows and are never touched.
function buildExistingRowIndex_(sheet) {
  const lastRow = sheet.getLastRow();
  const index = {};
  if (lastRow < HEADER_ROW + 1) return index;
  const ids = sheet.getRange(HEADER_ROW + 1, COL.BASECAMP_TODO_ID, lastRow - HEADER_ROW, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    const id = ids[i][0];
    if (isTodoId_(id)) index[String(id).trim()] = HEADER_ROW + 1 + i;
  }
  return index;
}

// ============================================================
// 8. WEBSITE / PROJECT NAME EXTRACTION
// ============================================================
const DOMAIN_LIKE_REGEX = /^(https?:\/\/)?(www\.)?([a-z0-9-]+(\.[a-z0-9-]+)+)\/?$/i;
const URL_IN_TEXT_REGEX = /https?:\/\/[^\s"'<>)]+/gi;

// "Smilestudioballarat.com.au" (bucket/project name) -> "Smilestudioballarat"
function deriveProjectDisplayName_(bucketName) {
  if (!bucketName) return '';
  const trimmed = bucketName.trim();
  if (DOMAIN_LIKE_REGEX.test(trimmed)) {
    return trimmed.split('.')[0];
  }
  return trimmed;
}

function stripHtml_(html) {
  if (!html) return '';
  return html
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/\s+/g, ' ')
    .trim();
}

function isExcludedDomain_(hostname) {
  hostname = hostname.toLowerCase();
  return EXCLUDED_WEBSITE_DOMAINS.some(d => hostname === d || hostname.endsWith('.' + d));
}

// Looks for a plausible client website URL in free text (task/project
// description). Returns the first non-excluded external URL found, or
// '' if none. Never invents a URL.
function findWebsiteUrlInText_(text) {
  if (!text) return '';
  const matches = text.match(URL_IN_TEXT_REGEX) || [];
  for (const raw of matches) {
    try {
      const url = raw.replace(/[).,;]+$/, ''); // trim trailing punctuation
      const host = url.replace(/^https?:\/\//i, '').split('/')[0];
      if (!isExcludedDomain_(host)) return url;
    } catch (e) { /* skip malformed */ }
  }
  return '';
}

// Combines description text + project-name-as-domain heuristic.
function resolveWebsiteLink_(descriptionText, bucketName, allowProjectNameFallback) {
  const fromText = findWebsiteUrlInText_(descriptionText);
  if (fromText) return fromText;
  if (allowProjectNameFallback && bucketName && DOMAIN_LIKE_REGEX.test(bucketName.trim())) {
    const domain = bucketName.trim().replace(/^https?:\/\//i, '').replace(/^www\./i, '');
    return 'https://' + domain + '/';
  }
  return '';
}

// ============================================================
// 9. DATE / COLOUR LOGIC
// ============================================================
function formatDateAU_(dateOrString) {
  if (!dateOrString) return '';
  const d = (dateOrString instanceof Date) ? dateOrString : new Date(dateOrString + 'T00:00:00');
  return Utilities.formatDate(d, TIMEZONE, 'dd/MM/yyyy');
}

// Full date + time (Basecamp timestamps come as ISO datetimes, e.g.
// "2026-09-15T10:02:14.000+05:30") — used for the Activity Time column so
// you can see exactly when a task was assigned or when someone tagged you.
function formatDateTimeAU_(isoDateTimeString) {
  if (!isoDateTimeString) return '';
  const d = new Date(isoDateTimeString);
  if (isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, TIMEZONE, 'dd/MM/yyyy hh:mm a');
}

function daysRemaining_(dueDateStr) {
  if (!dueDateStr) return null;
  const todayStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
  const today = new Date(todayStr + 'T00:00:00');
  const due = new Date(dueDateStr + 'T00:00:00');
  return Math.round((due - today) / (1000 * 60 * 60 * 24));
}

function computeRowColor_(isCompleted, dueDateStr) {
  if (isCompleted) return COLOR.COMPLETED;
  const days = daysRemaining_(dueDateStr);
  if (days === null) return COLOR.NEW_OR_FAR;
  if (days < 0) return COLOR.OVERDUE;
  if (days === 0) return COLOR.DUE_TODAY;
  if (days <= 2) return COLOR.DUE_2;
  if (days <= 4) return COLOR.DUE_4;
  if (days <= 7) return COLOR.DUE_7;
  return COLOR.NEW_OR_FAR;
}

function computeStatusLabel_(isCompleted, dueDateStr) {
  if (isCompleted) return 'Completed';
  const days = daysRemaining_(dueDateStr);
  if (days === null) return 'Active';
  if (days < 0) return 'Overdue';
  if (days === 0) return 'Due Today';
  return 'Active';
}

// Combines the manual "My Status" dropdown (column H: Done / Pending /
// Working / DONE By Assigner / blank) with Basecamp's own completion + due
// date to decide the row's background AND font colour. Rules (highest
// priority first):
//   1. Basecamp itself says the to-do is complete (or the dropdown already
//      reads "DONE By Assigner") -> forest/dark green, white text. This is
//      distinct from a manual "Done" so you can tell who closed it.
//   2. My Status = Done (set by you) -> light green, regardless of due date.
//   3. My Status = Working -> yellow background; if the due date has passed
//      while still "Working", the TEXT turns red (background stays yellow).
//      My Status = Replied -> dark cornflower blue (#1155CC) with white text.
//   4. Otherwise -> the normal due-date colour ladder; if that row is
//      overdue or due today, the TEXT turns white for readability against
//      the dark red background.
function computeRowVisuals_(myStatus, isCompletedApi, dueDateStr) {
  const status = String(myStatus || '').trim().toLowerCase();
  const days = daysRemaining_(dueDateStr);
  const isOverdueOrDueToday = days !== null && days <= 0;

  if (isCompletedApi || status === AUTO_STATUS_LABEL.toLowerCase()) {
    return { background: COLOR.COMPLETED_BY_ASSIGNER, font: FONT.WHITE };
  }
  if (status === 'done') {
    return { background: COLOR.COMPLETED, font: FONT.DEFAULT };
  }
  if (status === 'working') {
    return { background: COLOR.WORKING, font: isOverdueOrDueToday ? FONT.RED : FONT.DEFAULT };
  }
  if (status === 'replied') {
    // You answered the assigner in Basecamp: dark blue row, white text,
    // whatever the due date is (columns A:G only, like every other status).
    return { background: COLOR.REPLIED, font: FONT.WHITE };
  }
  const background = computeRowColor_(false, dueDateStr);
  const font = isOverdueOrDueToday ? FONT.WHITE : FONT.DEFAULT;
  return { background, font };
}

// ============================================================
// 10. CORE SYNC
// ============================================================
function syncNow() {
  const ui = getUiOrNull_();
  const startedMs = Date.now();
  const lock = LockService.getScriptLock();
  const gotLock = lock.tryLock(5000);
  if (!gotLock) {
    logSync_('SYNC', '', '', 'SKIPPED', 'Another sync was already running — skipped this run to avoid overlapping writes.');
    return;
  }

  try {
    try {
      trimSyncLog_(); // keep the log small (also unblocks a workbook stuck at the cell limit)
    } catch (err) {
      // never block a sync because of log housekeeping
    }
    const c = getConfig_();
    if (!c.myPersonId) {
      safeAlert_(ui, 'Missing MY_BASECAMP_PERSON_ID', 'Run "Find My Basecamp User ID" first.');
      return;
    }

    const sheet = getMainSheet_();
    ensureHeaders_(sheet);
    try {
      normalizeTaskLinkColumns_(sheet); // D = raw URL, O = Open Task; keeps anchored links
    } catch (err) {
      logSync_('NORMALIZE_LINKS', '', '', 'WARN', err.message);
    }
    const rowIndex = buildExistingRowIndex_(sheet);

    let assignments, freshMentionIds;
    try {
      const result = fetchAllRelevantAssignments_(c);
      assignments = result.items;
      freshMentionIds = result.freshMentionIds;
    } catch (err) {
      logSync_('SYNC', '', '', 'FAILED', err.message);
      safeAlert_(ui, 'Sync failed', 'Could not reach Basecamp. Existing sheet data was left untouched.\n\n' + err.message);
      return;
    }

    let created = 0, updated = 0, failed = 0;
    c.mentionOutcome = { created: 0, moved: 0, alreadyCurrent: 0 };

    assignments.forEach(item => {
      try {
        upsertAssignmentRow_(sheet, rowIndex, item, c, freshMentionIds);
        if (rowIndex[String(item.id)] && rowIndex.__isNew) created++; else updated++;
      } catch (err) {
        failed++;
        logSync_('SYNC_ITEM', item.id, item.bucket && item.bucket.name, 'FAILED', err.message);
      }
    });

    logSync_('SYNC', '', '', 'OK', 'Processed ' + assignments.length + ' assignment(s), ' + failed + ' failure(s), ' +
      Math.round((Date.now() - startedMs) / 1000) + 's so far (a run must stay under 360s). Mention scan: ' +
      mentionStatsText_(c.mentionStats) + '. Mention rows: ' + mentionOutcomeText_(c.mentionOutcome));

    if (c.mentionStats) {
      getProps_().setProperty('MENTION_SCAN_LAST_STATS', JSON.stringify(Object.assign({ at: new Date().toISOString() }, c.mentionStats)));
    }
    // Move the mention checkpoint forward only if every row was written.
    if (failed === 0) {
      if (c.pendingMentionCheckpoint) getProps_().setProperty('MENTION_SCAN_LAST_UPDATED_AT', c.pendingMentionCheckpoint);
    } else {
      logSync_('MENTION_SCAN', '', '', 'HELD', failed + ' row(s) failed, so the mention checkpoint was not moved; the next sync retries.');
    }

    // Rows that came in via a COMMENT mention (not a direct assignment, and
    // not a description mention) have no way to be re-checked unless a NEW
    // comment/tag happens on them again — a plain "mark as complete" click
    // in Basecamp doesn't create a new comment, so it would otherwise never
    // be noticed. This sweep re-verifies completion/due-date/title directly
    // against Basecamp for whichever rows weren't already touched above,
    // oldest-checked first, under its own time budget.
    try {
      const processedTodoIds = new Set(assignments.map(item => String(item.id)));
      reconcileStaleRows_(sheet, processedTodoIds, c.reconcileBudgetMs, c.reconcileMaxRows);
    } catch (err) {
      logSync_('RECONCILE', '', '', 'FAILED', err.message);
    }

    // Tasks completed in Basecamp during this run move to the bottom.
    try {
      moveNewlyCompletedRowsToBottom_(sheet);
    } catch (err) {
      logSync_('COMPLETED_MOVE', '', '', 'FAILED', err.message);
    }

    // Recompute colour/status for EVERY row from its stored Due Date, not
    // just the ones this particular sync touched. Without this, a row that
    // came from the mention-scan (which only re-checks recently-changed
    // Basecamp activity) would keep whatever colour it got at creation
    // forever, even after its due date passes.
    refreshColoursOnly();

    safeAlert_(ui, 'Sync complete', 'Processed ' + assignments.length + ' Basecamp assignment(s).\nMentions: ' +
      mentionOutcomeText_(c.mentionOutcome) + '\nFailures: ' + failed +
      '\n\nSee the "Sync Log" sheet for details.');
  } finally {
    lock.releaseLock();
  }
}

// Returns the UI object when run interactively (menu click), or null when
// run from a time-driven trigger — SpreadsheetApp.getUi() throws in that
// context, which would otherwise silently break the 5-minute/hourly sync.
function getUiOrNull_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null;
  }
}

function safeAlert_(ui, title, message) {
  if (ui) {
    ui.alert(title, message, ui.ButtonSet.OK);
  } else if (title !== 'Sync complete') { // the routine "complete" message is not worth a log row every 5 minutes
    logSync_('ALERT', '', '', title, message);
  }
}

function ensureHeaders_(sheet) {
  const headers = ['Assigned Date', 'Due Date', 'Project Name', 'Basecamp Task URL (raw)', 'Work Title',
    'Website Link', 'Added By', 'My Status', 'Activity Time', 'Basecamp Todo ID', 'Basecamp Project ID', 'Status',
    'Last Updated', 'Last Synced', 'Task ID'];
  const existing = sheet.getRange(HEADER_ROW, 1, 1, headers.length).getValues()[0];
  const isEmpty = existing.every(v => v === '' || v === null);
  if (isEmpty) {
    sheet.getRange(HEADER_ROW, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    // "My Status" (H) stays visible — it's a manual dropdown, not a helper column.
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(MY_STATUS_VALUES, true).setAllowInvalid(false).build();
    sheet.getRange(2, COL.MY_STATUS, 998, 1).setDataValidation(rule);
    // Hide the true helper columns (Basecamp Todo ID onward)
    sheet.hideColumns(COL.BASECAMP_TODO_ID, COL.LAST_SYNCED - COL.BASECAMP_TODO_ID + 1);
  }
}

// Fetches active + recently-completed assignments for the current user
// via Basecamp's "My Assignments" endpoints (not paginated).
function fetchMyAssignments_() {
  const active = bcRequest_('/my/assignments.json').json || {};
  const priorities = active.priorities || [];
  const nonPriorities = active.non_priorities || [];
  let completed = [];
  try {
    completed = bcRequest_('/my/assignments/completed.json').json || [];
  } catch (e) {
    // Non-fatal: if this endpoint is unavailable, active assignments still sync.
    logSync_('FETCH_COMPLETED', '', '', 'WARN', e.message);
  }

  const all = [].concat(priorities, nonPriorities, completed);
  // De-dupe by id (an item could theoretically appear in more than one list)
  const seen = {};
  const result = [];
  all.forEach(item => {
    if (item && item.type === 'Todo' || item && item.type === 'todo' || item) {
      if (!seen[item.id]) {
        seen[item.id] = true;
        result.push(item);
      }
    }
  });
  return result;
}

// ============================================================
// 8b. ACCOUNT-WIDE MENTION SCAN
// ============================================================
// Catches tasks where ANYONE @mentions you on ANY to-do, regardless of who
// it's assigned to (a team lead, a client contact, anyone) — not just a fixed
// "TL" list. Uses Basecamp's cross-project /projects/recordings.json feed
// (documented in bc3-api's recordings.md), sorted newest-first, so each run
// only has to look at what changed since the last successful scan — this is
// what makes a 5-minute refresh practical instead of re-walking the whole
// account every time.
//
// Two feeds are scanned:
//   - type=Comment  -> catches a mention added inside a comment on a to-do.
//                      The comment's own app_url already points straight at
//                      that comment (…/todos/123#__recording_456), which is
//                      exactly the "jump straight to it" link behaviour.
//   - type=Todo     -> catches a mention placed directly in a to-do's own
//                      description (not a comment).
// Both are matched by your attachable_sgid (MY_ATTACHABLE_SGID) — the same
// ID Basecamp embeds in a real @mention, so this cannot false-positive on
// someone merely typing your name.
// A mention chip in Basecamp rich text looks like <bc-attachment sgid="...">. The sgid is
// a SIGNED id; the part that never changes is the person it points to
// ("gid://bc3/Person/<id>") hidden inside the base64 text. Comparing the whole
// string with the one saved at setup breaks as soon as Basecamp issues the same
// person's sgid in a different form (different signature/expiry), and then every
// new @mention is silently ignored. So the person ID is decoded and compared too.
const _sgidPersonCache = {};
function personIdFromSgid_(sgid) {
  const key = String(sgid || '');
  if (Object.prototype.hasOwnProperty.call(_sgidPersonCache, key)) return _sgidPersonCache[key];
  let result = null;
  let text = key.split('--')[0];
  for (let layer = 0; layer < 3 && text; layer++) {
    let decoded = '';
    try {
      decoded = Utilities.newBlob(Utilities.base64Decode(text)).getDataAsString();
    } catch (e) {
      try {
        decoded = Utilities.newBlob(Utilities.base64DecodeWebSafe(text)).getDataAsString();
      } catch (e2) {
        break;
      }
    }
    const m = decoded.match(/Person\/(\d+)/);
    if (m) { result = m[1]; break; }
    const env = decoded.match(/"message"\s*:\s*"([^"]+)"/); // {"_rails":{"message":"<base64>",...}}
    if (env) { text = env[1]; continue; }
    const t = decoded.trim();
    if (/^[A-Za-z0-9+\/=_-]{16,}$/.test(t)) { text = t; continue; }
    break;
  }
  _sgidPersonCache[key] = result;
  return result;
}

// Looks at the rich-text HTML of a comment or description and reports how many
// mention chips it has and whether one of them is you (by exact text or by person ID).
function analyzeMentionMarkup_(html, config) {
  const out = { chips: 0, decoded: 0, byText: false, byPerson: false };
  if (typeof html !== 'string' || !html) return out;
  if (config.mySgid && html.indexOf(config.mySgid) !== -1) out.byText = true;
  const me = config.myPersonId ? String(config.myPersonId).trim() : '';
  const re = /sgid=["']([^"']+)["']/g;
  let m;
  while ((m = re.exec(html)) !== null) {
    out.chips++;
    const pid = personIdFromSgid_(m[1]);
    if (pid) {
      out.decoded++;
      if (me && pid === me) out.byPerson = true;
    }
  }
  return out;
}

function markupSnippet_(html) {
  const i = Math.max(0, html.search(/sgid|mention|bc-attachment/i));
  return html.substring(Math.max(0, i - 80), i + 300).replace(/\s+/g, ' ');
}

function getMentionCheckpoint_() {
  const raw = getProps_().getProperty('MENTION_SCAN_LAST_UPDATED_AT');
  const t = raw ? new Date(raw).getTime() : NaN;
  if (isNaN(t)) return { iso: isoDaysAgo_(MENTION_FIRST_RUN_DAYS), reason: raw ? 'unreadable' : 'not set' };
  if (t > Date.now() + 5 * 60 * 1000) return { iso: isoDaysAgo_(MENTION_FIRST_RUN_DAYS), reason: 'in the future' };
  return { iso: raw, reason: '' };
}

// Short text for the Sync Log / status screen.
function mentionOutcomeText_(o) {
  if (!o) return 'n/a';
  return o.created + ' new row(s), ' + o.moved + ' moved to the bottom, ' + o.alreadyCurrent + ' already up to date';
}

function mentionStatsText_(st) {
  if (!st) return 'no scan yet';
  return 'pages ' + st.pages + ', comments ' + st.comments + ' (mentioning you on to-dos: ' + st.commentMentions +
    (st.mentionsOnNonTodos ? ', on messages/other: ' + st.mentionsOnNonTodos : '') + '), to-dos ' + st.todos +
    ' (description mentions: ' + st.descriptionMentions + '), errors ' + st.errors +
    (st.commentsWithoutContent ? ', comments without content: ' + st.commentsWithoutContent : '') +
    ', chips ' + (st.commentChips || 0) + ' (readable ' + (st.commentChipsDecoded || 0) + '), matched by text ' + (st.matchedByText || 0) +
    ' / by person ID ' + (st.matchedByPerson || 0) +
    ', finished: ' + (st.completed ? 'yes' : 'NO') + (st.note ? ', note: ' + st.note : '');
}

function fetchMentionsAccountWide_(config) {
  const stats = {
    pages: 0, comments: 0, commentMentions: 0, mentionsOnNonTodos: 0, commentsWithoutContent: 0,
    commentChips: 0, commentChipsDecoded: 0, matchedByText: 0, matchedByPerson: 0, sample: '',
    todos: 0, descriptionMentions: 0, errors: 0, completed: false, note: '', checkpoint: ''
  };
  config.mentionStats = stats;

  if (!config.mySgid && !config.myPersonId) {
    stats.errors++;
    stats.note = 'MY_ATTACHABLE_SGID and MY_BASECAMP_PERSON_ID not set';
    logSync_('MENTION_SCAN', '', '', 'FAILED', 'Your Basecamp IDs are not set — run "Find My Basecamp User ID" again.');
    return [];
  }

  const startTime = Date.now();
  const timedOut = () => (Date.now() - startTime) > config.mentionScanBudgetMs;
  const cp = config.checkpointOverrideIso
    ? { iso: config.checkpointOverrideIso, reason: '' }
    : getMentionCheckpoint_();
  const checkpoint = cp.iso;
  stats.checkpoint = checkpoint;
  if (cp.reason) {
    stats.note = 'checkpoint was ' + cp.reason + ', restarted from the last ' + MENTION_FIRST_RUN_DAYS + ' days';
    logSync_('MENTION_SCAN', '', '', 'WARN', stats.note);
  }
  const token = getValidAccessToken_();

  const results = [];
  const seenTodoIds = {};
  let completedFully = true;

  // --- Feed 1: comments, newest first ---
  completedFully = scanRecordingFeed_('Comment', checkpoint, timedOut, (comment) => {
    stats.comments++;
    let content = comment.content;
    if (typeof content !== 'string') {
      // the list item carried no body: ask for the comment itself (capped)
      stats.commentsWithoutContent++;
      if (!comment.url || stats.commentsWithoutContent > 200) return;
      try {
        content = bcFetchWithRetry_(comment.url, token).json.content;
      } catch (e) {
        stats.errors++;
        return;
      }
    }
    if (typeof content !== 'string') return;
    const found = analyzeMentionMarkup_(content, config);
    stats.commentChips += found.chips;
    stats.commentChipsDecoded += found.decoded;
    if (!(found.byText || found.byPerson)) {
      // remember the newest comment that has mention-like markup but is not you (shown by "Diagnose Mention Scan")
      if (!stats.sample && /sgid|mention|bc-attachment/i.test(content)) stats.sample = markupSnippet_(content);
      return;
    }
    if (found.byText) stats.matchedByText++; else stats.matchedByPerson++;
    if (!comment.parent || comment.parent.type !== 'Todo') { stats.mentionsOnNonTodos++; return; }
    stats.commentMentions++;
    if (seenTodoIds[comment.parent.id]) return;

    const todoDetail = fetchTodoDetail_(null, comment.parent.id);
    if (!todoDetail) return;
    seenTodoIds[comment.parent.id] = true;
    results.push(buildMentionItem_(todoDetail, comment.app_url, comment.created_at || comment.updated_at));
  }, stats) && completedFully;

  // --- Feed 2: to-dos themselves, newest first (mention in the description) ---
  // Always use the full to-do detail for completion/due date (the list item is not
  // authoritative), but skip cheaply when the list item's description has no mention.
  completedFully = scanRecordingFeed_('Todo', checkpoint, timedOut, (todo) => {
    stats.todos++;
    if (seenTodoIds[todo.id]) return; // already caught via a comment above
    if (typeof todo.description === 'string') {
      const quick = analyzeMentionMarkup_(todo.description, config);
      if (!(quick.byText || quick.byPerson)) return;
    }
    const todoDetail = fetchTodoDetail_(null, todo.id);
    if (!todoDetail) return;
    const full = analyzeMentionMarkup_(todoDetail.description, config);
    if (!(full.byText || full.byPerson)) return;
    stats.descriptionMentions++;
    seenTodoIds[todo.id] = true;
    results.push(buildMentionItem_(todoDetail, todoDetail.app_url, todoDetail.updated_at));
  }, stats) && completedFully;

  stats.completed = completedFully;
  if (completedFully) {
    // NOT saved yet: syncNow() saves it only after the rows were written. It is
    // set 10 minutes back so a mention that arrives while a scan is running is
    // never skipped (seeing a mention twice is harmless).
    if (!config.checkpointOverrideIso) {
      config.pendingMentionCheckpoint = new Date(startTime - MENTION_OVERLAP_MS).toISOString();
    }
  } else {
    logSync_('MENTION_SCAN', '', '', 'HELD', 'Scan did not finish (time budget or feed error), so the checkpoint was not moved: ' + mentionStatsText_(stats));
  }
  return results;
}

// Pages through /projects/recordings.json?type=X&sort=updated_at&direction=desc,
// calling onItem(item) for each, and stops as soon as it reaches an item older
// than the checkpoint. Returns true only if it finished cleanly (reached the
// checkpoint or ran out of pages). On a time-out OR a feed error it returns
// false, so the checkpoint is NOT moved and nothing is silently skipped.
function scanRecordingFeed_(type, checkpointIso, timedOut, onItem, stats) {
  const checkpointTime = new Date(checkpointIso).getTime();
  let url = '/projects/recordings.json?type=' + type + '&sort=updated_at&direction=desc';
  const c = getConfig_();
  const token = getValidAccessToken_();
  let guard = 0;

  while (url && guard < 300) {
    if (timedOut()) { stats.note = (stats.note ? stats.note + '; ' : '') + type + ' feed: time budget reached'; return false; }
    guard++;
    const fullUrl = url.indexOf('http') === 0 ? url : 'https://3.basecampapi.com/' + c.accountId + url;
    let json, headers;
    try {
      ({ json, headers } = bcFetchWithRetry_(fullUrl, token));
    } catch (e) {
      stats.errors++;
      stats.note = (stats.note ? stats.note + '; ' : '') + type + ' feed error: ' + String(e.message).substring(0, 160);
      logSync_('MENTION_SCAN', '', '', 'FAILED', type + ' feed: ' + e.message);
      return false;
    }
    stats.pages++;
    for (const item of json) {
      if (new Date(item.updated_at).getTime() <= checkpointTime) {
        return true; // reached already-scanned territory
      }
      try { onItem(item); } catch (e) {
        stats.errors++;
        logSync_('MENTION_SCAN_ITEM', item.id, '', 'WARN', e.message);
      }
    }
    url = null;
    const link = headers['Link'] || headers['link'];
    if (link) {
      const match = link.split(',').map(s => s.trim()).find(s => s.endsWith('rel="next"'));
      if (match) {
        const m = match.match(/<([^>]+)>/);
        if (m) url = m[1];
      }
    }
  }
  return true; // ran out of pages, nothing older to check
}

// Menu: shows exactly what the mention scan sees, without changing the sheet.
function diagnoseMentionScan() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Diagnose mention scan',
    'Look back how many hours? (default 24). Nothing in the sheet is changed.', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const hours = Math.max(1, Number(resp.getResponseText()) || 24);
  const c = getConfig_();
  c.checkpointOverrideIso = new Date(Date.now() - hours * 3600 * 1000).toISOString();
  let found = [], err = '';
  try {
    found = fetchMentionsAccountWide_(c);
  } catch (e) {
    err = e.message;
  }
  const lines = [
    'Window: last ' + hours + ' hours',
    'MY_ATTACHABLE_SGID: ' + (c.mySgid ? 'set' : 'MISSING') + '   |   Your Basecamp person ID: ' + (c.myPersonId || 'MISSING'),
    'Scan result: ' + mentionStatsText_(c.mentionStats),
    err ? 'Exception: ' + err : '',
    '',
    'Mentions of you found on to-dos: ' + found.length
  ];
  found.slice(0, 12).forEach(function (it) {
    lines.push('  ' + it.id + '  ' + formatDateTimeAU_(it.mentionAt) + '  ' + (it.mentionUrl ? 'comment' : 'description') + '  ' + String(it.content || '').substring(0, 40));
  });
  if (!found.length && c.mentionStats && c.mentionStats.completed && !c.mentionStats.errors) {
    lines.push('', 'No errors, but nothing matched. If you know a mention happened in this window, the mention was probably not a real @mention chip, or it was on a message/document, not a to-do.');
  }
  if (!found.length && c.mentionStats && c.mentionStats.sample) {
    lines.push('', 'Newest comment with mention-like markup that did NOT match you (send this to your developer):', c.mentionStats.sample);
  }
  ui.alert('Mention scan diagnosis', lines.join('\n'), ui.ButtonSet.OK);
}

function buildMentionItem_(todoDetail, linkUrl, mentionAt) {
  return {
    id: todoDetail.id,
    app_url: linkUrl || todoDetail.app_url,
    content: todoDetail.content,
    due_on: todoDetail.due_on,
    bucket: todoDetail.bucket,
    completed: !!todoDetail.completed,
    assignees: todoDetail.assignees || [],
    origin: 'mention',
    mentionAt: mentionAt || null, // exact timestamp of the comment/mention that surfaced this
    // Link straight to the comment that mentioned you (only comments have the
    // "#__recording_..." anchor; a mention in the description has none).
    mentionUrl: (linkUrl && linkUrl.indexOf('#__recording_') !== -1) ? linkUrl : null,
    _detail: todoDetail
  };
}

function isoDaysAgo_(days) {
  const d = new Date();
  d.setDate(d.getDate() - days);
  return d.toISOString();
}

// Combines direct assignments with account-wide "mentioned" tasks, de-duped
// by to-do ID (a direct assignment always wins if a to-do somehow shows up
// in both — that just means you're literally assigned to it too). Also
// returns freshMentionIds: the set of to-do IDs that had a genuinely NEW
// @mention detected THIS run (regardless of which item "won" the merge) —
// used to decide which existing rows should move to the bottom of the sheet.
function fetchAllRelevantAssignments_(config) {
  const direct = fetchMyAssignments_();
  direct.forEach(item => { item.origin = 'direct'; });

  let viaMention = [];
  try {
    viaMention = fetchMentionsAccountWide_(config);
  } catch (e) {
    logSync_('MENTION_SCAN', '', '', 'WARN', e.message);
  }
  const freshMentionIds = new Set(viaMention.map(item => String(item.id)));

  // A direct assignment wins for the row's live fields, but it must still
  // carry the mention's time AND its comment link — otherwise a task that is
  // both assigned to you and re-mentioned would lose the "#__recording_" anchor.
  const merged = {};
  direct.concat(viaMention).forEach(item => {
    const key = String(item.id);
    const existing = merged[key];
    if (!existing) {
      merged[key] = item;
    } else if (item.origin === 'direct') {
      item.mentionAt = existing.mentionAt || item.mentionAt;
      item.mentionUrl = existing.mentionUrl || item.mentionUrl;
      merged[key] = item;
    } else {
      existing.mentionAt = existing.mentionAt || item.mentionAt;
      existing.mentionUrl = existing.mentionUrl || item.mentionUrl;
    }
  });
  return { items: Object.keys(merged).map(k => merged[k]), freshMentionIds };
}

function upsertAssignmentRow_(sheet, rowIndex, item, config, freshMentionIds) {
  const todoId = String(item.id);
  const bucketName = item.bucket ? item.bucket.name : '';
  const bucketId = item.bucket ? item.bucket.id : '';
  const projectDisplayName = deriveProjectDisplayName_(bucketName);
  const workTitle = item.content || '';
  const dueOn = item.due_on || '';
  const isCompleted = !!item.completed;
  const taskUrl = item.mentionUrl || item.app_url || '';
  const originSuffix = item.origin === 'mention' ? ' (Mentioned)' : '';

  let existingRow = rowIndex[todoId];
  const sawMention = !!(freshMentionIds && freshMentionIds.has(todoId));
  // A mention only counts as NEW if it is later than the Activity Time the row
  // already shows. Seeing the same mention twice (re-scan, retry) is harmless.
  const isFreshMention = sawMention && (!existingRow || isMentionNewerThanRow_(sheet, existingRow, item.mentionAt));
  if (sawMention && config.mentionOutcome) {
    if (!existingRow) config.mentionOutcome.created++;
    else if (isFreshMention) config.mentionOutcome.moved++;
    else config.mentionOutcome.alreadyCurrent++;
  }
  let moveFromRow = null;
  let preservedMyStatus = null;

  if (existingRow && isFreshMention) {
    // A NEW @mention/comment came in on a task already in the sheet: the task is
    // re-added at the bottom so recently-tagged tasks are easy to notice.
    // "Working" and "Pending" are carried over. A manual "Done" or "Replied" must
    // NOT stick (you now owe a new reply), so it is cleared and the row goes back
    // to normal due-date colouring. The auto "DONE By Assigner" label is only kept
    // if Basecamp still has the task completed.
    preservedMyStatus = sheet.getRange(existingRow, COL.MY_STATUS).getValue();
    const preservedNorm = String(preservedMyStatus || '').trim().toLowerCase();
    if (preservedNorm === 'done' || preservedNorm === 'replied') {
      preservedMyStatus = '';
    } else if (preservedNorm === AUTO_STATUS_LABEL.toLowerCase()) {
      preservedMyStatus = isCompleted ? AUTO_STATUS_LABEL : '';
    }
    // The old row is deleted only AFTER the new row was written, so a failed
    // write can never make a task vanish from the sheet.
    moveFromRow = existingRow;
    existingRow = null;
  }

  rowIndex.__isNew = !existingRow;

  if (existingRow) {
    updateExistingRow_(sheet, existingRow, {
      dueOn, workTitle, isCompleted, projectDisplayName, originSuffix,
      // an older, already-seen mention must not overwrite the newer comment link
      taskUrl: (sawMention && !isFreshMention) ? '' : taskUrl
    });
    return;
  }

  // Mention-origin items already carry the full to-do detail (fetched
  // during the scan itself) - reuse it instead of calling the API again.
  const detail = item._detail || fetchTodoDetail_(bucketId, item.id);
  const assignedDateStr = detail && detail.created_at ? detail.created_at.substring(0, 10) : '';
  const description = detail ? stripHtml_(detail.description || '') : '';
  const websiteLink = resolveWebsiteLink_(description, bucketName, config.extractWebsiteFromProjectName);
  const addedByName = (detail && detail.creator && detail.creator.name) || '';

  // Activity Time: the moment you were tagged (if this is mention-driven),
  // otherwise the moment the to-do was originally created/assigned.
  const activityTimestamp = item.mentionAt || (detail && detail.created_at) || null;
  const activityTimeStr = activityTimestamp ? formatDateTimeAU_(activityTimestamp) : '';
  const initialMyStatus = (preservedMyStatus !== null && preservedMyStatus !== undefined)
    ? preservedMyStatus
    : (isCompleted ? AUTO_STATUS_LABEL : '');

  const activitySource = item.mentionAt
    ? (item.mentionUrl ? 'comment mention' : 'description mention')
    : 'task created';
  const row = sheet.getLastRow() + 1;
  writeNewRow_(sheet, row, {
    assignedDateStr, dueOn, projectDisplayName, taskUrl, workTitle,
    websiteLink, addedByName, todoId, bucketId, isCompleted, originSuffix,
    activityTimeStr, activitySource, initialMyStatus, isMove: moveFromRow !== null
  });
  rowIndex[todoId] = row;

  if (moveFromRow !== null) {
    sheet.deleteRow(moveFromRow);
    Object.keys(rowIndex).forEach(function (key) {
      if (key !== '__isNew' && rowIndex[key] > moveFromRow) rowIndex[key] = rowIndex[key] - 1;
    });
  }
}

function uniqueNames_(names) {
  const seen = {};
  const out = [];
  (names || []).forEach(n => {
    if (n && !seen[n]) { seen[n] = true; out.push(n); }
  });
  return out.join(', ');
}

// Fetches full to-do detail (needed once, at creation time, for
// created_at and description/notes). Cached per-execution to avoid
// duplicate calls if the same todo appears twice in one sync.
const _todoDetailCache = {};
// To-do IDs whose Basecamp status changed from open to completed during THIS run.
// They are moved to the bottom of the sheet at the end of the sync.
let _newlyCompleted = [];
function fetchTodoDetail_(bucketId, todoId) {
  const key = (bucketId || 'flat') + ':' + todoId;
  if (_todoDetailCache[key]) return _todoDetailCache[key];
  try {
    const path = bucketId ? ('/buckets/' + bucketId + '/todos/' + todoId + '.json') : ('/todos/' + todoId + '.json');
    const { json } = bcRequest_(path);
    _todoDetailCache[key] = json;
    return json;
  } catch (e) {
    if (String(e.message).indexOf('error 404') === -1) { // 404 = deleted/unknown to-do: expected, not worth a log line
      logSync_('FETCH_DETAIL', todoId, '', 'WARN', e.message);
    }
    return null;
  }
}

function writeNewRow_(sheet, row, d) {
  // Brand-new rows never have a manual "My Status" set yet — unless the
  // to-do was already completed in Basecamp before we ever imported it
  // (mark "DONE By Assigner"), or this is a re-mention move that carries
  // over whatever you'd already set manually.
  const initialMyStatus = (typeof d.initialMyStatus === 'string')
    ? d.initialMyStatus
    : (d.isCompleted ? AUTO_STATUS_LABEL : '');
  const visuals = computeRowVisuals_(initialMyStatus, d.isCompleted, d.dueOn);
  const status = computeStatusLabel_(d.isCompleted, d.dueOn) + (d.originSuffix || '');
  const now = new Date();

  sheet.getRange(row, COL.ASSIGNED_DATE).setValue(d.assignedDateStr ? formatDateAU_(d.assignedDateStr) : '');
  sheet.getRange(row, COL.DUE_DATE).setValue(d.dueOn ? formatDateAU_(d.dueOn) : '');
  sheet.getRange(row, COL.PROJECT_NAME).setValue(d.projectDisplayName);
  sheet.getRange(row, COL.TASK_ID).setFormula('=HYPERLINK("' + d.taskUrl + '","Open Task")');
  sheet.getRange(row, COL.WORK_TITLE).setValue(d.workTitle);
  sheet.getRange(row, COL.WEBSITE_LINK).setValue(d.websiteLink);
  sheet.getRange(row, COL.ASSIGNEE_NAME).setValue(d.addedByName); // column G = "Added By" (creator)
  sheet.getRange(row, COL.MY_STATUS).setValue(initialMyStatus);
  sheet.getRange(row, COL.ACTIVITY_TIME).setValue(d.activityTimeStr || '');
  sheet.getRange(row, COL.BASECAMP_TODO_ID).setValue(d.todoId);
  sheet.getRange(row, COL.BASECAMP_PROJECT_ID).setValue(d.bucketId);
  sheet.getRange(row, COL.STATUS).setValue(status);
  sheet.getRange(row, COL.LAST_UPDATED).setValue(now);
  sheet.getRange(row, COL.LAST_SYNCED).setValue(now);
  sheet.getRange(row, COL.BASECAMP_URL_RAW).setValue(d.taskUrl);

  sheet.getRange(row, COL.ASSIGNED_DATE, 1, COL.ASSIGNEE_NAME).setBackground(visuals.background);
  sheet.getRange(row, COL.ASSIGNED_DATE, 1, COL.ASSIGNEE_NAME).setFontColor(visuals.font);
  logSync_(d.isMove ? 'RE-MENTION_MOVE' : 'CREATE', d.todoId, d.projectDisplayName, 'OK',
    'Activity Time ' + (d.activityTimeStr || '-') + ' from ' + (d.activitySource || '?'));
}

function updateExistingRow_(sheet, row, d) {
  const current = sheet.getRange(row, 1, 1, COL_COUNT).getValues()[0];
  const currentDue = current[COL.DUE_DATE - 1];
  const currentTitle = current[COL.WORK_TITLE - 1];

  const newDueFormatted = d.dueOn ? formatDateAU_(d.dueOn) : '';
  let changed = false;

  if (newDueFormatted !== cellDateToAU_(currentDue)) { sheet.getRange(row, COL.DUE_DATE).setValue(newDueFormatted); changed = true; }
  if (d.workTitle !== currentTitle) { sheet.getRange(row, COL.WORK_TITLE).setValue(d.workTitle); changed = true; }
  if (d.projectDisplayName) { sheet.getRange(row, COL.PROJECT_NAME).setValue(d.projectDisplayName); }
  // Task ID link: refresh it too, in case a later mention gives us a more
  // specific (comment-anchored) link than the plain task link we had before.
  // Keep the "#__recording_..." comment link once a row has one. Syncs and the
  // reconcile sweep only know the plain task URL, so without this guard they
  // would overwrite the anchored link on the very next run.
  const currentUrl = String(current[COL.BASECAMP_URL_RAW - 1] || '').trim();
  const urlHasAnchor = function (u) { return u.indexOf('#__recording_') !== -1; };
  let urlToUse = currentUrl;
  if (d.taskUrl) {
    const currentIsUrl = /^https?:\/\//i.test(currentUrl);
    if (!currentIsUrl || urlHasAnchor(d.taskUrl) || !urlHasAnchor(currentUrl)) urlToUse = d.taskUrl;
  }
  if (urlToUse && (urlToUse !== currentUrl || String(current[COL.TASK_ID - 1]) !== 'Open Task')) {
    sheet.getRange(row, COL.BASECAMP_URL_RAW).setValue(urlToUse);
    sheet.getRange(row, COL.TASK_ID).setFormula('=HYPERLINK("' + urlToUse + '","Open Task")');
  }
  // Added By (creator) never changes after a to-do is created, so column G
  // is intentionally left untouched here — only set once, at creation.

  const status = computeStatusLabel_(d.isCompleted, d.dueOn) + (d.originSuffix || '');
  const currentStatus = sheet.getRange(row, COL.STATUS).getValue();
  const wasCompleted = String(currentStatus).indexOf('Completed') === 0;
  if (status !== currentStatus) { sheet.getRange(row, COL.STATUS).setValue(status); changed = true; }
  if (!wasCompleted && d.isCompleted) {
    // Just completed in Basecamp: remember it, the row is moved to the bottom at the end of the sync.
    _newlyCompleted.push({ todoId: String(current[COL.BASECAMP_TODO_ID - 1]), fallbackAt: new Date().toISOString() });
  }

  let myStatus = current[COL.MY_STATUS - 1];
  const myStatusNorm = String(myStatus || '').trim().toLowerCase();
  if (d.isCompleted && myStatusNorm !== AUTO_STATUS_LABEL.toLowerCase()) {
    myStatus = AUTO_STATUS_LABEL;
    sheet.getRange(row, COL.MY_STATUS).setValue(myStatus);
    changed = true;
  } else if (!d.isCompleted && myStatusNorm === AUTO_STATUS_LABEL.toLowerCase()) {
    // Basecamp task was reopened — clear our own auto-set label. A manual
    // "Done"/"Pending"/"Working" you set yourself is never touched here.
    myStatus = '';
    sheet.getRange(row, COL.MY_STATUS).setValue(myStatus);
    changed = true;
  }

  const visuals = computeRowVisuals_(myStatus, d.isCompleted, d.dueOn);
  sheet.getRange(row, COL.ASSIGNED_DATE, 1, COL.ASSIGNEE_NAME).setBackground(visuals.background);
  sheet.getRange(row, COL.ASSIGNED_DATE, 1, COL.ASSIGNEE_NAME).setFontColor(visuals.font);

  sheet.getRange(row, COL.LAST_SYNCED).setValue(new Date());
  if (changed || wasCompleted !== d.isCompleted) {
    sheet.getRange(row, COL.LAST_UPDATED).setValue(new Date());
    logSync_('UPDATE', current[COL.BASECAMP_TODO_ID - 1], d.projectDisplayName, 'OK', '');
  }
}

// Fires automatically whenever any cell is edited. If the edit was to the
// "My Status" dropdown (column H), recolour just that row immediately —
// no need to wait for the next 5-minute sync.
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    if (sheet.getName() === SYNC_LOG_SHEET_NAME) return;
    if (e.range.getColumn() !== COL.MY_STATUS || e.range.getRow() <= HEADER_ROW) return;

    const row = e.range.getRow();
    const rowValues = sheet.getRange(row, 1, 1, COL.STATUS).getValues()[0];
    const todoId = rowValues[COL.BASECAMP_TODO_ID - 1];
    if (!isTodoId_(todoId)) return; // manual/unrelated row — leave it alone

    const dueDateDisplay = rowValues[COL.DUE_DATE - 1];
    const status = rowValues[COL.STATUS - 1];
    const isCompletedApi = String(status).indexOf('Completed') === 0;
    const dueIso = auDateToIso_(dueDateDisplay);
    const myStatus = e.range.getValue();

    const visuals = computeRowVisuals_(myStatus, isCompletedApi, dueIso);
    sheet.getRange(row, COL.ASSIGNED_DATE, 1, COL.ASSIGNEE_NAME).setBackground(visuals.background);
    sheet.getRange(row, COL.ASSIGNED_DATE, 1, COL.ASSIGNEE_NAME).setFontColor(visuals.font);
  } catch (err) {
    // onEdit must never throw back at the user — swallow and log only.
    logSync_('ON_EDIT', '', '', 'WARN', err.message);
  }
}

// When Basecamp says a to-do was completed. Falls back to its last update time.
function completionTimeOf_(todo) {
  if (!todo) return null;
  if (todo.completion && todo.completion.created_at) return todo.completion.created_at;
  return todo.updated_at || null;
}

// Moves one row to the bottom of the sheet (values, formulas, colours and the
// dropdown are copied), sets its Activity Time, and returns the row's new number.
// The copy is written first and the old row removed afterwards, so a failure
// can never lose the task.
function moveRowToBottom_(sheet, row, activityIso) {
  const width = Math.max(sheet.getLastColumn(), COL_COUNT);
  const last = sheet.getLastRow();
  let target = row;
  if (row !== last) {
    const newRow = last + 1;
    if (newRow > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), newRow - sheet.getMaxRows());
    sheet.getRange(row, 1, 1, width).copyTo(sheet.getRange(newRow, 1, 1, width));
    sheet.deleteRow(row);
    target = newRow - 1; // everything below the deleted row shifted up by one
  }
  if (activityIso) sheet.getRange(target, COL.ACTIVITY_TIME).setValue(formatDateTimeAU_(activityIso));
  sheet.getRange(target, COL.LAST_UPDATED).setValue(new Date());
  return target;
}

// Called at the end of a sync: every task that was completed in Basecamp during
// this run is brought to the bottom with its Activity Time set to the completion
// time (the most recently completed ends up lowest, where "Jump to Latest
// Activity" lands). Only the open -> completed change triggers this, so an
// already-completed row is never moved again.
function moveNewlyCompletedRowsToBottom_(sheet) {
  const list = _newlyCompleted;
  _newlyCompleted = [];
  if (!list.length) return 0;

  const items = list.map(function (c) {
    const detail = fetchTodoDetail_(null, c.todoId);
    return { todoId: c.todoId, at: completionTimeOf_(detail) || c.fallbackAt };
  });
  items.sort(function (a, b) { return new Date(a.at).getTime() - new Date(b.at).getTime(); });

  let moved = 0;
  items.forEach(function (it) {
    try {
      const row = buildExistingRowIndex_(sheet)[it.todoId]; // re-read: earlier moves shift row numbers
      if (!row) return;
      moveRowToBottom_(sheet, row, it.at);
      logSync_('COMPLETED_MOVE', it.todoId, '', 'OK', '');
      moved++;
    } catch (err) {
      logSync_('COMPLETED_MOVE', it.todoId, '', 'FAILED', err.message);
    }
  });
  return moved;
}

// Re-verifies completion/due date/title directly against Basecamp for rows
// that this sync's direct-assignment + mention-scan didn't already touch —
// this is what catches "task was marked complete in Basecamp with no new
// comment/tag" for tasks that only ever entered the sheet via a comment
// mention. Oldest-last-checked rows first, so every row gets reconciled
// over time even on a large sheet; bounded by a time budget so it never
// blocks the rest of the sync.
function reconcileStaleRows_(sheet, processedTodoIds, timeBudgetMs, maxRows) {
  const startTime = Date.now();
  const lastRow = sheet.getLastRow();
  if (lastRow < HEADER_ROW + 1) return;

  const numRows = lastRow - HEADER_ROW;
  const data = sheet.getRange(HEADER_ROW + 1, 1, numRows, COL_COUNT).getValues();

  const candidates = [];
  for (let i = 0; i < data.length; i++) {
    const todoId = data[i][COL.BASECAMP_TODO_ID - 1];
    if (!isTodoId_(todoId)) continue;                    // manual/unrelated/junk row
    if (processedTodoIds.has(String(todoId).trim())) continue; // already fresh this run
    const statusText = String(data[i][COL.STATUS - 1] || '');
    if (statusText.indexOf('Completed') === 0) continue; // already known complete
    const lu = data[i][COL.LAST_UPDATED - 1];
    candidates.push({
      rowNum: HEADER_ROW + 1 + i,
      todoId: String(todoId).trim(),
      lastUpdatedMs: (lu instanceof Date && !isNaN(lu.getTime())) ? lu.getTime() : 0
    });
  }
  candidates.sort((a, b) => a.lastUpdatedMs - b.lastUpdatedMs); // never-checked first

  let checked = 0;
  for (const cand of candidates) {
    if (checked >= (maxRows || 25) || Date.now() - startTime > timeBudgetMs) {
      return; // the rest are checked on later syncs
    }
    const detail = fetchTodoDetail_(null, cand.todoId);
    checked++;
    if (!detail) {
      // unknown/deleted to-do: move it to the back of the queue instead of retrying it first every run
      sheet.getRange(cand.rowNum, COL.LAST_UPDATED).setValue(new Date());
      continue;
    }

    const currentRow = sheet.getRange(cand.rowNum, 1, 1, COL_COUNT).getValues()[0];
    const currentStatusText = String(currentRow[COL.STATUS - 1] || '');
    const originSuffix = currentStatusText.indexOf('(Mentioned)') !== -1 ? ' (Mentioned)' : '';
    const bucketName = detail.bucket ? detail.bucket.name : '';

    updateExistingRow_(sheet, cand.rowNum, {
      dueOn: detail.due_on || '',
      workTitle: detail.content || currentRow[COL.WORK_TITLE - 1],
      isCompleted: !!detail.completed,
      projectDisplayName: deriveProjectDisplayName_(bucketName),
      originSuffix,
      taskUrl: detail.app_url || currentRow[COL.BASECAMP_URL_RAW - 1]
    });
  }
}

// ============================================================
// 11. COLOUR-ONLY REFRESH (no API calls — cheap, can run often)
// ============================================================
function refreshColoursOnly() {
  const sheet = getMainSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < HEADER_ROW + 1) return;

  const n = lastRow - HEADER_ROW;
  const first = HEADER_ROW + 1;
  const data = sheet.getRange(first, 1, n, COL.STATUS).getValues();
  const colourRange = sheet.getRange(first, 1, n, COL.ASSIGNEE_NAME);
  const backgrounds = colourRange.getBackgrounds();
  const fonts = colourRange.getFontColors();
  const width = COL.ASSIGNEE_NAME;

  const myStatusOut = [], statusOut = [];
  let myStatusChanged = false, statusChanged = false;

  for (let i = 0; i < n; i++) {
    const row = data[i];
    let myStatus = row[COL.MY_STATUS - 1];
    const status = row[COL.STATUS - 1];
    myStatusOut.push([myStatus]);
    statusOut.push([status]);
    if (!isTodoId_(row[COL.BASECAMP_TODO_ID - 1])) continue; // manual/unrelated row: leave colours and cells alone

    const isCompletedApi = String(status).indexOf('Completed') === 0;
    const dueIso = auDateToIso_(row[COL.DUE_DATE - 1]);

    const myStatusNorm = String(myStatus || '').trim().toLowerCase();
    if (isCompletedApi && myStatusNorm !== AUTO_STATUS_LABEL.toLowerCase()) {
      myStatus = AUTO_STATUS_LABEL;
      myStatusOut[i] = [myStatus];
      myStatusChanged = true;
    } else if (!isCompletedApi && myStatusNorm === AUTO_STATUS_LABEL.toLowerCase()) {
      myStatus = '';
      myStatusOut[i] = [myStatus];
      myStatusChanged = true;
    }

    const visuals = computeRowVisuals_(myStatus, isCompletedApi, dueIso);
    backgrounds[i] = new Array(width).fill(visuals.background);
    fonts[i] = new Array(width).fill(visuals.font);

    if (!isCompletedApi) {
      const originSuffix = String(status).indexOf('(Mentioned)') !== -1 ? ' (Mentioned)' : '';
      const newStatus = computeStatusLabel_(false, dueIso) + originSuffix;
      if (newStatus !== status) {
        statusOut[i] = [newStatus];
        statusChanged = true;
      }
    }
  }

  colourRange.setBackgrounds(backgrounds);
  colourRange.setFontColors(fonts);
  if (myStatusChanged) sheet.getRange(first, COL.MY_STATUS, n, 1).setValues(myStatusOut);
  if (statusChanged) sheet.getRange(first, COL.STATUS, n, 1).setValues(statusOut);
}

function auDateToIso_(auDateStr) {
  if (!auDateStr) return '';
  if (auDateStr instanceof Date) {
    return Utilities.formatDate(auDateStr, sheetTz_(), 'yyyy-MM-dd');
  }
  const parts = String(auDateStr).split('/');
  if (parts.length !== 3) return '';
  return parts[2] + '-' + parts[1] + '-' + parts[0];
}