/**
 * Job Search API - backs the GitHub Pages dashboard.
 * Setup:
 *  1. Sheet > Extensions > Apps Script. Replace Code.gs with this file.
 *  2. Run setupToken() once (authorize when asked). Open View > Logs (or Executions) and copy the token.
 *  3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *  4. Copy the Web app URL. Paste the URL and token into the dashboard when it asks.
 * Every request needs the token, so the public URL returns nothing without it.
 */
const SHEET_ID = '1MbeSoYCNqw82NwU-B0mJ1b2mvpBhfMv0TnyYQnjO7hE';
const STATUSES = ['New', 'Interested', 'Not Interested', 'Applied', 'Interview', 'Offer', 'Rejected', 'Pass', 'Closed'];

function setupToken() {
  const props = PropertiesService.getScriptProperties();
  let t = props.getProperty('API_TOKEN');
  if (!t) {
    t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    props.setProperty('API_TOKEN', t);
  }
  console.log('API token: ' + t);
  return t;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const token = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  if (!token || p.token !== token) return out_({ ok: false, error: 'unauthorized' });
  try {
    if (p.action === 'status') return out_(setField_(p.url, 13, p.status, true));
    if (p.action === 'note') return out_(setField_(p.url, 15, p.note || '', false));
    return out_(Object.assign({ ok: true }, getData_()));
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  }
}

function fmt_(v, tz) { return (v instanceof Date) ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v; }

function getData_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName('Jobs');
  const last = sh.getLastRow();
  let jobs = [];
  if (last > 1) {
    jobs = sh.getRange(2, 1, last - 1, 15).getValues()
      .filter(r => r[2] || r[3])
      .map(r => ({
        found: fmt_(r[0], tz), track: r[1], company: r[2], title: r[3], location: r[4], pay: r[5],
        fit: Number(r[6]) || 0, why: r[7], gaps: r[8], source: r[9], url: r[10],
        posted: fmt_(r[11], tz), status: r[12] || 'New', lastSeen: fmt_(r[13], tz), notes: r[14]
      }));
  }
  const lg = ss.getSheetByName('Run Log');
  const ll = lg.getLastRow();
  let runs = [];
  if (ll > 1) {
    const start = Math.max(2, ll - 7);
    runs = lg.getRange(start, 1, ll - start + 1, 6).getValues().reverse()
      .map(r => ({ time: String(fmt_(r[0], tz)), reviewed: r[2], added: r[3], closed: r[4], notes: r[5] }));
  }
  const cfg = ss.getSheetByName('Config').getRange('B2:B4').getValues();
  return { jobs: jobs, runs: runs, strong: Number(cfg[2][0]) || 8, minFit: Number(cfg[0][0]) || 6,
           sheetUrl: ss.getUrl(), updated: Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss") };
}

function setField_(url, col, value, isStatus) {
  if (!url) throw new Error('missing url');
  if (isStatus && STATUSES.indexOf(value) < 0) throw new Error('invalid status');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Jobs');
    const last = sh.getLastRow();
    if (last < 2) throw new Error('no rows');
    const urls = sh.getRange(2, 11, last - 1, 1).getValues();
    for (let i = 0; i < urls.length; i++) {
      if (urls[i][0] === url) {
        const row = i + 2;
        sh.getRange(row, col).setValue(value);
        if (isStatus && value === 'Applied') {
          const nc = sh.getRange(row, 15);
          const stamp = 'Applied ' + Utilities.formatDate(new Date(), SpreadsheetApp.openById(SHEET_ID).getSpreadsheetTimeZone(), 'yyyy-MM-dd');
          const cur = String(nc.getValue() || '');
          if (cur.indexOf('Applied 20') < 0) nc.setValue(cur ? cur + ' | ' + stamp : stamp);
        }
        return { ok: true, row: row };
      }
    }
    throw new Error('posting not found');
  } finally {
    lock.releaseLock();
  }
}
