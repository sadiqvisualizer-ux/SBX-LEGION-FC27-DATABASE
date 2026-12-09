// SBX Legion FC27 - JSON API for the website
// Paste this whole file into Code.gs in Apps Script (replace everything).

const SHEET_DATA = "DATA"; // saved scores as JSON (cell A1)
const SHEET_MATCHES = "MATCHES"; // readable copy of every match
const SHEET_STANDINGS = "STANDINGS"; // readable league table

// MUST be the same password you type in the website's Admin login.
const ADMIN_PASSWORD = "SBX2026";

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(
    ContentService.MimeType.JSON,
  );
}

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

// The website calls this to load scores
function doGet(e) {
  try {
    const raw = getSheet(SHEET_DATA).getRange("A1").getValue();
    const d = raw ? JSON.parse(raw) : {};
    return out({ r: d.r || {}, p: d.p || {} });
  } catch (err) {
    return out({ r: {}, p: {}, error: String(err) });
  }
}

// The website calls this to save scores
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    if (d.token !== ADMIN_PASSWORD)
      return out({ ok: false, error: "Wrong admin password" });

    const r = d.r || {};
    const p = d.p || {};
    p._o = entryOrder(r, p._o || {});

    getSheet(SHEET_DATA).getRange("A1").setValue(JSON.stringify({ r: r, p: p }));
    writeMatches(d.matches || [], p._o);
    writeStandings(d.matches || []);
    return out({ ok: true, p: p });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Remembers WHEN each result was first entered, so the site can show
// matches and form in the order they were played (entered).
// Keeps existing times, takes times sent by the website, stamps any
// brand-new result with "now", and drops times of cleared results.
function entryOrder(r, sent) {
  let old = {};
  let oldR = {};
  try {
    const raw = getSheet(SHEET_DATA).getRange("A1").getValue();
    const prev = raw ? JSON.parse(raw) : {};
    old = (prev.p && prev.p._o) || {};
    oldR = prev.r || {};
  } catch (err) {}
  const o = {};
  const now = Date.now();
  Object.keys(r).forEach((id) => {
    if (old[id]) o[id] = old[id];
    else if (sent[id]) o[id] = sent[id];
    else if (!oldR[id]) o[id] = now; // new result
  });
  return o;
}

function writeMatches(matches, order) {
  order = order || {};
  const sh = getSheet(SHEET_MATCHES);
  sh.clearContents();
  // Played matches first, in the order they were entered (oldest first),
  // then upcoming matches.
  const played = matches.filter((m) => m.score);
  const upcoming = matches.filter((m) => !m.score);
  played.sort((a, b) => (order[a.id] || 0) - (order[b.id] || 0));
  const rows = played.concat(upcoming).map((m, i) => [
    m.score ? i + 1 : "",
    m.id,
    m.home,
    m.away,
    m.score ? m.score[0] : "",
    m.score ? m.score[1] : "",
    m.score ? "Played" : "Upcoming",
  ]);
  sh.getRange(1, 1, 1, 7).setValues([
    ["Entered #", "Match ID", "Home", "Away", "Home Goals", "Away Goals", "Status"],
  ]);
  if (rows.length) sh.getRange(2, 1, rows.length, 7).setValues(rows);
}

function writeStandings(matches) {
  const t = {};
  const get = (n) =>
    t[n] || (t[n] = { n, p: 0, w: 0, d: 0, l: 0, gf: 0, ga: 0, pts: 0 });
  matches.forEach((m) => {
    get(m.home);
    get(m.away);
  });
  matches.forEach((m) => {
    if (!m.score) return;
    const H = get(m.home),
      A = get(m.away),
      hg = Number(m.score[0]),
      ag = Number(m.score[1]);
    H.p++;
    A.p++;
    H.gf += hg;
    H.ga += ag;
    A.gf += ag;
    A.ga += hg;
    if (hg > ag) {
      H.w++;
      A.l++;
      H.pts += 3;
    } else if (hg < ag) {
      A.w++;
      H.l++;
      A.pts += 3;
    } else {
      H.d++;
      A.d++;
      H.pts++;
      A.pts++;
    }
  });
  const sorted = Object.values(t).sort(
    (a, b) =>
      b.pts - a.pts ||
      b.gf - b.ga - (a.gf - a.ga) ||
      b.gf - a.gf ||
      a.n.localeCompare(b.n),
  );
  const sh = getSheet(SHEET_STANDINGS);
  sh.clearContents();
  sh.getRange(1, 1, 1, 9).setValues([
    ["Rank", "Player", "PL", "W", "D", "L", "GF", "GD", "PTS"],
  ]);
  if (sorted.length) {
    sh.getRange(2, 1, sorted.length, 9).setValues(
      sorted.map((s, i) => [
        i + 1,
        s.n,
        s.p,
        s.w,
        s.d,
        s.l,
        s.gf,
        s.gf - s.ga,
        s.pts,
      ]),
    );
  }
}

// Optional: select this in the Run dropdown and click Run once to approve
// permissions and create the DATA / MATCHES / STANDINGS tabs.
function setup() {
  getSheet(SHEET_DATA);
  getSheet(SHEET_MATCHES);
  getSheet(SHEET_STANDINGS);
}
