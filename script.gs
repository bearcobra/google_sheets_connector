/**
 * HubSpot + Salesforce → Google Sheets (Tables) Daily Sync (v2)
 * -------------------------------------------------------------
 * Container-bound Google Apps Script that overwrites two sheets daily at 5:00 PM Pacific
 * with records created on/after START_DATE_ISO. Designed to be modular and extendable.
 *
 * Sheets:
 *  - "HubSpot"    → HubSpot Deals  (createdate, hs_object_id, dealname, amount, deal_currency_code)
 *  - "Salesforce" → Salesforce Opps (CreatedDate, Id, Name, Amount, CurrencyIsoCode)
 *
 * New in v2:
 *  - Source detection: Runs even if only one source (HubSpot or Salesforce) is configured.
 *  - Per-sheet status block in header row (right of headers): last sync time, row count, status, and message.
 *
 * Setup (one-time):
 *  1) In Apps Script: Project Settings → Script Properties, set as applicable:
 *       HUBSPOT_TOKEN        = <HubSpot Private App token with deals.read>
 *       SF_CLIENT_ID         = <Salesforce Connected App Consumer Key>
 *       SF_CLIENT_SECRET     = <Salesforce Connected App Consumer Secret>
 *       SF_REFRESH_TOKEN     = <Refresh token from Authorization Code flow>
 *       SF_INSTANCE_URL      = <e.g., https://yourInstance.my.salesforce.com>
 *  2) Open the spreadsheet you want to bind to, then: Extensions → Apps Script. Paste this file.
 *  3) Run setup() once. It will create missing sheets, write headers, and create the daily trigger.
 *  4) (Optional, if your account supports Tables): Convert each data range to a Table via UI:
 *       - Select header + data → Format → Convert to table. Name them tblHubSpot and tblSalesforce.
 *
 * Notes:
 *  - Trigger timezone: we attempt to set America/Los_Angeles. If not supported in your domain,
 *    set the project timezone manually: Project Settings → Timezone.
 *  - Overwrite behaviour: each run clears data below the headers and writes fresh rows.
 *  - Error handling: basic try/catch with Logger; no notifications are sent.
 */

// =============================
// Config & Constants
// =============================
const CONFIG = {
  START_DATE_ISO: '2025-07-01T00:00:00Z',
  HUBSPOT: {
    BASE: 'https://api.hubapi.com',
    DEALS_SEARCH: '/crm/v3/objects/deals/search',
    PROPERTIES: ['createdate', 'hs_object_id', 'dealname', 'amount', 'deal_currency_code'],
    PAGE_LIMIT: 100
  },
  SALESFORCE: {
    API_VERSION: 'v62.0', // Update if needed
    TOKEN_URL: 'https://login.salesforce.com/services/oauth2/token',
    QUERY_FIELDS: ['Id','Name','Amount','CurrencyIsoCode','CreatedDate']
  },
  SHEETS: {
    HUBSPOT: 'HubSpot',
    SALESFORCE: 'Salesforce'
  },
  TRIGGER: {
    HOUR_24: 17, // 5 PM
    TIMEZONE: 'America/Los_Angeles'
  },
  PROP_KEYS: {
    HUBSPOT_TOKEN: 'HUBSPOT_TOKEN',
    SF_CLIENT_ID: 'SF_CLIENT_ID',
    SF_CLIENT_SECRET: 'SF_CLIENT_SECRET',
    SF_REFRESH_TOKEN: 'SF_REFRESH_TOKEN',
    SF_INSTANCE_URL: 'SF_INSTANCE_URL',
    SF_ACCESS_TOKEN: 'SF_ACCESS_TOKEN',
    SF_ACCESS_SET_AT: 'SF_ACCESS_SET_AT' // epoch ms when stored (best-effort freshness check)
  }
};

// Derived constant
const START_DATE_EPOCH_MS = new Date(CONFIG.START_DATE_ISO).getTime();

// =============================
// Config Detection Helpers
// =============================
function hasProp_(key) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  return v != null && v !== '';
}
function isHubSpotConfigured_() {
  return hasProp_(CONFIG.PROP_KEYS.HUBSPOT_TOKEN);
}
function isSalesforceConfigured_() {
  return hasProp_(CONFIG.PROP_KEYS.SF_CLIENT_ID) &&
         hasProp_(CONFIG.PROP_KEYS.SF_CLIENT_SECRET) &&
         hasProp_(CONFIG.PROP_KEYS.SF_REFRESH_TOKEN) &&
         hasProp_(CONFIG.PROP_KEYS.SF_INSTANCE_URL);
}

// =============================
// Public Entrypoints
// =============================

/** One-time setup: ensure sheets, headers, and time-driven trigger. */
function setup() {
  ensureSheetsAndHeaders_();
  leaveTablesNoteIfMissing_();
  ensureDailyTrigger_();
  Logger.log('Setup complete. Verify Script Properties and that the trigger exists.');
}

/** Main orchestrator: fetch from HubSpot &/or Salesforce, then write/overwrite tables + status. */
function runSync() {
  try {
    const ss = SpreadsheetApp.getActive();
    if (!ss) throw new Error('No active spreadsheet. Make sure this script is container-bound.');

    const haveHS = isHubSpotConfigured_();
    const haveSF = isSalesforceConfigured_();

    if (!haveHS && !haveSF) {
      Logger.log('No data sources configured yet. Set HUBSPOT_TOKEN and/or SF_* properties.');
      return;
    }

    // HubSpot (optional)
    if (haveHS) {
      let ok = true, msg = 'OK', count = 0;
      try {
        const hsRows = fetchHubSpotDealsSince_(START_DATE_EPOCH_MS);
        writeTable_(CONFIG.SHEETS.HUBSPOT, CONFIG.HUBSPOT.PROPERTIES, hsRows);
        count = hsRows.length;
        Logger.log(`HubSpot: wrote ${count} rows.`);
      } catch (hsErr) {
        ok = false; msg = (hsErr && hsErr.message) ? hsErr.message : String(hsErr);
        Logger.log(`HubSpot section error: ${hsErr && hsErr.stack ? hsErr.stack : hsErr}`);
      } finally {
        writeStatusBlock_(CONFIG.SHEETS.HUBSPOT, CONFIG.HUBSPOT.PROPERTIES.length, {
          source: 'HubSpot', ok, count, message: msg
        });
      }
    } else {
      writeStatusBlock_(CONFIG.SHEETS.HUBSPOT, CONFIG.HUBSPOT.PROPERTIES.length, {
        source: 'HubSpot', ok: false, count: 0, message: 'Skipped: HUBSPOT_TOKEN not set'
      });
      Logger.log('Skipping HubSpot: HUBSPOT_TOKEN not set.');
    }

    // Salesforce (optional)
    const sfHeaders = ['CreatedDate','Id','Name','Amount','CurrencyIsoCode'];
    if (haveSF) {
      let ok = true, msg = 'OK', count = 0;
      try {
        const sfRows = fetchSalesforceOppsSince_(CONFIG.START_DATE_ISO);
        writeTable_(CONFIG.SHEETS.SALESFORCE, sfHeaders, sfRows);
        count = sfRows.length;
        Logger.log(`Salesforce: wrote ${count} rows.`);
      } catch (sfErr) {
        ok = false; msg = (sfErr && sfErr.message) ? sfErr.message : String(sfErr);
        Logger.log(`Salesforce section error: ${sfErr && sfErr.stack ? sfErr.stack : sfErr}`);
      } finally {
        writeStatusBlock_(CONFIG.SHEETS.SALESFORCE, sfHeaders.length, {
          source: 'Salesforce', ok, count, message: msg
        });
      }
    } else {
      writeStatusBlock_(CONFIG.SHEETS.SALESFORCE, sfHeaders.length, {
        source: 'Salesforce', ok: false, count: 0, message: 'Skipped: SF_* properties not fully set'
      });
      Logger.log('Skipping Salesforce: SF client/secret/refresh/instance properties not fully set.');
    }

  } catch (err) {
    Logger.log(`runSync error: ${err && err.stack ? err.stack : err}`);
  }
}

// =============================
// Sheets Helpers
// =============================

function ensureSheetsAndHeaders_() {
  const ss = SpreadsheetApp.getActive();
  if (!ss) throw new Error('No active spreadsheet.');

  const hub = ensureSheet_(CONFIG.SHEETS.HUBSPOT);
  const sf = ensureSheet_(CONFIG.SHEETS.SALESFORCE);

  ensureHeaders_(hub, CONFIG.HUBSPOT.PROPERTIES);
  ensureHeaders_(sf, ['CreatedDate','Id','Name','Amount','CurrencyIsoCode']);

  // Initialize/refresh named ranges to at least the header row
  refreshNamedTableRange_(CONFIG.SHEETS.HUBSPOT, CONFIG.HUBSPOT.PROPERTIES);
  refreshNamedTableRange_(CONFIG.SHEETS.SALESFORCE, ['CreatedDate','Id','Name','Amount','CurrencyIsoCode']);
}

function ensureSheet_(name) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  return sh;
}

function ensureHeaders_(sheet, headers) {
  const range = sheet.getRange(1, 1, 1, headers.length);
  const existing = range.getValues()[0];
  let needsWrite = false;
  for (let i = 0; i < headers.length; i++) {
    if (existing[i] !== headers[i]) { needsWrite = true; break; }
  }
  if (needsWrite) {
    range.setValues([headers]);
  }
  sheet.setFrozenRows(1);
}

/** Clear below headers and write fresh rows. */
function writeTable_(sheetName, headers, rows) {
  const sh = ensureSheet_(sheetName);
  ensureHeaders_(sh, headers);

  // Clear old data
  const lastRow = sh.getLastRow();
  if (lastRow > 1) {
    sh.getRange(2, 1, lastRow - 1, headers.length).clearContent();
  }

  if (!rows || !rows.length) return;

  // Normalize widths
  const data = rows.map(r => headers.map(h => r[h]));
  sh.getRange(2, 1, data.length, headers.length).setValues(data);

  // Refresh named table range to cover new data
  refreshNamedTableRange_(sheetName, headers);
}

/**
 * Write a small status block in row 1, starting two columns to the right of the last header.
 * Example columns (per sheet):  [blank]  Last Sync | Rows | Status | Message
 */
function writeStatusBlock_(sheetName, headersLength, status) {
  try {
    const sh = ensureSheet_(sheetName);
    const startCol = headersLength + 2; // leave one blank column between headers and status
    const nowIso = new Date().toISOString();
    const labels = ['Last Sync', 'Rows', 'Status', 'Message'];
    const values = [nowIso, status.count || 0, status.ok ? 'OK' : 'ERROR', status.message || ''];

    // Write labels once (if empty)
    const labelRange = sh.getRange(1, startCol, 1, labels.length);
    const curLabels = labelRange.getValues()[0];
    let needLabels = false;
    for (let i = 0; i < labels.length; i++) {
      if (!curLabels[i]) { needLabels = true; break; }
    }
    if (needLabels) labelRange.setValues([labels]);

    // Write values beneath labels would collide with data; instead, put values in row 1 after labels
    const valueRange = sh.getRange(1, startCol + labels.length, 1, values.length);
    valueRange.setValues([values]);

    // Add a note on A1 with quick summary as well (non-destructive)
    const a1 = sh.getRange(1,1);
    const summary = `${status.source} • ${status.ok ? 'OK' : 'ERROR'} • Rows: ${status.count || 0} • ${nowIso}` + (status.message ? `\n${status.message}` : '');
    a1.setNote(summary);
  } catch (e) {
    Logger.log('writeStatusBlock_ warning: ' + e);
  }
}

/**
 * Leave a friendly note at A1 if the sheet likely isn’t converted to a Table yet.
 * (Until Apps Script exposes a Tables API, we lean on manual conversion.)
 */
function leaveTablesNoteIfMissing_() {
  try {
    const ss = SpreadsheetApp.getActive();
    [CONFIG.SHEETS.HUBSPOT, CONFIG.SHEETS.SALESFORCE].forEach(name => {
      const sh = ss.getSheetByName(name);
      if (!sh) return;
      const note = 'Tip: Convert this range to a Table for structured references. ' +
                   'Select the header + data → Format → Convert to table. Name: ' +
                   (name === CONFIG.SHEETS.HUBSPOT ? 'tblHubSpot' : 'tblSalesforce');
      const a1 = sh.getRange('A1');
      // Append the tip if there is already a status note
      const existing = a1.getNote();
      if (existing && existing.indexOf('Tip: Convert this range') === -1) {
        a1.setNote(existing + '\n\n' + note);
      } else if (!existing) {
        a1.setNote(note);
      }
    });
  } catch (e) {
    Logger.log('leaveTablesNoteIfMissing_ warning: ' + e);
  }
}

/**
 * Create or refresh a named range to emulate a table selection spanning headers+data.
 * Names: tblHubSpot / tblSalesforce
 */
function refreshNamedTableRange_(sheetName, headers) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return;
    const name = sheetName === CONFIG.SHEETS.HUBSPOT ? 'tblHubSpot' : 'tblSalesforce';
    const lastRow = Math.max(sh.getLastRow(), 1);
    const numRows = Math.max(lastRow, 1);
    const numCols = headers.length;
    const range = sh.getRange(1, 1, numRows, numCols);

    // Update or create named range
    const existing = ss.getNamedRanges().find(nr => nr.getName() === name);
    if (existing) {
      existing.setRange(range);
    } else {
      ss.setNamedRange(name, range);
    }
  } catch (e) {
    Logger.log('refreshNamedTableRange_ warning: ' + e);
  }
}

// =============================
// Trigger Helper
// =============================

function ensureDailyTrigger_() {
  // Remove existing triggers for runSync to avoid duplicates
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'runSync') ScriptApp.deleteTrigger(t);
  });

  // Create new 5 PM Pacific trigger
  const builder = ScriptApp.newTrigger('runSync').timeBased().atHour(CONFIG.TRIGGER.HOUR_24).everyDays(1);
  try {
    if (typeof builder.inTimezone === 'function') {
      builder.inTimezone(CONFIG.TRIGGER.TIMEZONE).create();
    } else {
      builder.create();
      Logger.log('Timezone on trigger not set via code; please set project timezone to America/Los_Angeles.');
    }
  } catch (e) {
    try {
      builder.create();
      Logger.log('Created trigger without explicit timezone. Ensure project timezone is America/Los_Angeles.');
    } catch (e2) {
      Logger.log('Failed to create trigger: ' + e2);
    }
  }
}

// =============================
// HubSpot Module
// =============================

function fetchHubSpotDealsSince_(startEpochMs) {
  const token = getProp_(CONFIG.PROP_KEYS.HUBSPOT_TOKEN, false);
  if (!token) {
    Logger.log('HubSpot token not set; returning 0 rows.');
    return [];
  }
  const url = CONFIG.HUBSPOT.BASE + CONFIG.HUBSPOT.DEALS_SEARCH;

  const bodyBase = {
    filterGroups: [{
      filters: [{ propertyName: 'createdate', operator: 'GTE', value: String(startEpochMs) }]
    }],
    properties: CONFIG.HUBSPOT.PROPERTIES,
    limit: CONFIG.HUBSPOT.PAGE_LIMIT,
    sorts: [{ propertyName: 'createdate', direction: 'ASCENDING' }]
  };

  const headers = { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' };

  const rows = [];
  let after = null;
  do {
    const payload = Object.assign({}, bodyBase, after ? { after } : {});
    const resp = fetchJsonWithRetry_(url, {
      method: 'post',
      headers,
      muteHttpExceptions: true,
      contentType: 'application/json',
      payload: JSON.stringify(payload)
    });

    if (resp.status >= 400) throw httpError_('HubSpot search', resp);

    const data = JSON.parse(resp.getContentText());
    const results = data.results || [];
    for (const r of results) {
      const p = r.properties || {};
      rows.push({
        createdate: p.createdate || '',
        hs_object_id: p.hs_object_id || r.id || '',
        dealname: p.dealname || '',
        amount: p.amount ? Number(p.amount) : '',
        deal_currency_code: p.deal_currency_code || ''
      });
    }
    after = data.paging && data.paging.next && data.paging.next.after ? data.paging.next.after : null;
  } while (after);

  return rows;
}

// =============================
// Salesforce Auth & Data Modules
// =============================

function getSalesforceAccessToken_() {
  const props = PropertiesService.getScriptProperties();
  const cached = props.getProperty(CONFIG.PROP_KEYS.SF_ACCESS_TOKEN);
  const setAt = Number(props.getProperty(CONFIG.PROP_KEYS.SF_ACCESS_SET_AT) || 0);
  const now = Date.now();

  // Best-effort: recycle token if set within last 50 minutes
  if (cached && (now - setAt) < (50 * 60 * 1000)) {
    return { access_token: cached, instance_url: getProp_(CONFIG.PROP_KEYS.SF_INSTANCE_URL, true) };
  }

  const clientId = getProp_(CONFIG.PROP_KEYS.SF_CLIENT_ID, true);
  const clientSecret = getProp_(CONFIG.PROP_KEYS.SF_CLIENT_SECRET, true);
  const refreshToken = getProp_(CONFIG.PROP_KEYS.SF_REFRESH_TOKEN, true);

  const resp = fetchJsonWithRetry_(CONFIG.SALESFORCE.TOKEN_URL, {
    method: 'post',
    payload: {
      grant_type: 'refresh_token',
      client_id: clientId,
      client_secret: clientSecret,
      refresh_token: refreshToken
    },
    muteHttpExceptions: true
  });

  if (resp.status >= 400) throw httpError_('Salesforce token', resp);

  const tokenData = JSON.parse(resp.getContentText());
  const accessToken = tokenData.access_token;
  const instanceUrl = tokenData.instance_url || getProp_(CONFIG.PROP_KEYS.SF_INSTANCE_URL, true);

  props.setProperty(CONFIG.PROP_KEYS.SF_ACCESS_TOKEN, accessToken);
  props.setProperty(CONFIG.PROP_KEYS.SF_ACCESS_SET_AT, String(now));
  if (instanceUrl) props.setProperty(CONFIG.PROP_KEYS.SF_INSTANCE_URL, instanceUrl);

  return { access_token: accessToken, instance_url: instanceUrl };
}

function fetchSalesforceOppsSince_(startIso) {
  const { access_token, instance_url } = getSalesforceAccessToken_();
  const fields = CONFIG.SALESFORCE.QUERY_FIELDS.join(',');
  const soql = 'SELECT ' + fields + " FROM Opportunity WHERE CreatedDate >= " + startIso;
  const baseUrl = instance_url + '/services/data/' + CONFIG.SALESFORCE.API_VERSION;
  const queryUrl = baseUrl + '/query?q=' + encodeURIComponent(soql);

  const headers = { 'Authorization': 'Bearer ' + access_token };

  const rows = [];
  let url = queryUrl;
  while (url) {
    let resp = fetchJsonWithRetry_(url, { method: 'get', headers, muteHttpExceptions: true });

    if (resp.status === 401) {
      // Try one silent refresh
      const refreshed = getSalesforceAccessToken_();
      headers['Authorization'] = 'Bearer ' + refreshed.access_token;
      resp = fetchJsonWithRetry_(url, { method: 'get', headers, muteHttpExceptions: true });
    }

    if (resp.status >= 400) throw httpError_('Salesforce query', resp);

    const data = JSON.parse(resp.getContentText());
    const recs = data.records || [];
    for (const r of recs) {
      rows.push({
        CreatedDate: r.CreatedDate || '',
        Id: r.Id || '',
        Name: r.Name || '',
        Amount: r.Amount != null ? Number(r.Amount) : '',
        CurrencyIsoCode: r.CurrencyIsoCode || ''
      });
    }

    if (data.nextRecordsUrl) {
      url = instance_url + data.nextRecordsUrl;
    } else {
      url = null;
    }
  }

  return rows;
}

// =============================
// HTTP Utilities
// =============================

function fetchJsonWithRetry_(url, opts, maxRetries) {
  const retries = maxRetries == null ? 3 : maxRetries;
  const backoffBaseMs = 500; // 0.5s, 1s, 2s...

  for (let attempt = 0; attempt <= retries; attempt++) {
    try {
      const response = UrlFetchApp.fetch(url, normalizeFetchOpts_(opts));
      const status = response.getResponseCode();
      if (status >= 500 || status === 429) throw httpError_('Transient', response);
      return { status, getContentText: () => response.getContentText() };
    } catch (e) {
      const isLast = attempt === retries;
      const resLike = e && e.response ? e.response : null;
      const code = resLike ? resLike.getResponseCode() : null;
      const transient = code === 429 || (code != null && code >= 500);
      if (!transient || isLast) {
        // Bubble up
        if (resLike) {
          return { status: code, getContentText: () => resLike.getContentText() };
        }
        throw e;
      }
      Utilities.sleep(backoffBaseMs * Math.pow(2, attempt));
    }
  }
  throw new Error('Unexpected retry loop exit for ' + url);
}

function normalizeFetchOpts_(opts) {
  const o = Object.assign({
    method: 'get',
    muteHttpExceptions: true,
  }, opts || {});

  // Support object payload → form-encoded by default unless headers specify JSON
  if (o.payload && typeof o.payload === 'object' && !o.contentType && !o.headers) {
    o.payload = o.payload; // UrlFetchApp will form-encode
  }
  return o;
}

function httpError_(label, resp) {
  const body = safeTruncate_(resp.getContentText && resp.getContentText(), 500);
  return new Error(label + ' HTTP ' + resp.status + ' — ' + body);
}

function safeTruncate_(s, n) {
  if (!s) return '';
  return s.length > n ? s.substring(0, n) + '…' : s;
}

// =============================
// Properties Helpers
// =============================

function getProp_(key, required) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  if (required && (v == null || v === '')) {
    throw new Error('Missing Script Property: ' + key);
  }
  return v;
}

// =============================
// (Optional) Manual runners for testing
// =============================

function test_HubSpot() {
  const rows = fetchHubSpotDealsSince_(START_DATE_EPOCH_MS);
  Logger.log('HubSpot rows: ' + rows.length);
}

function test_Salesforce() {
  const rows = fetchSalesforceOppsSince_(CONFIG.START_DATE_ISO);
  Logger.log('Salesforce rows: ' + rows.length);
}
