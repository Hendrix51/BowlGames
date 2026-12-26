/** Code.gs **/
/** Code.gs (Spreads + Over/Under) **/

/***********************
 * Bowl Pick'em Code.gs
 * Sheets:
 *  - Sheet1 (PICKS_SHEET): timestamp | name | picks_json | ou_json | email
 *  - Results (RESULTS_SHEET): game_id | winner
 *  - OU_Results (OU_RESULTS_SHEET): game_id | total_score
 *  - Message_Board: timestamp | name | message
 ***********************/

const PICKS_SHEET = "Sheet1";
const RESULTS_SHEET = "Results";
const OU_RESULTS_SHEET = "OU_Results";
const PICK_SUBMISSION_CUTOFF_MS = new Date("2026-12-30T19:25:00-05:00").getTime();
const NEXT_ROUND_GAME_IDS = [
  "cfp-quarterfinal-miami-utah-2026-12-30",
  "cfp-quarterfinal-iowa-notre-dame-2027-01-01",
  "cfp-quarterfinal-byu-georgia-2027-01-01",
  "cfp-quarterfinal-texas-wake-forest-2027-01-01"
];

// If a user is missing an O/U guess for a game that has an actual total,
// they get penalized this many points (so blanks don’t “win”).
const MISSING_OU_PENALTY = 1000;

// If true, normalize game IDs to lowercase on read/write to avoid case-mismatch bugs.
const NORMALIZE_GAME_IDS = true;

// Pool window starts Dec. 18, 2026. Keep this aligned with the HTML game lists.
function isCurrentSeasonGameId_(gameId) {
  return /-(2026-12-(1[89]|2\d|3[01])|2027-01-(0[1-9]|[12]\d|3[01]))$/.test(normId_(gameId));
}

function filterCurrentSeasonPicks_(pickObj) {
  const current = {};
  const normalized = normalizePickKeys_(pickObj || {});
  for (const gameId in normalized) {
    if (!Object.prototype.hasOwnProperty.call(normalized, gameId)) continue;
    if (!isCurrentSeasonGameId_(gameId)) continue;
    current[gameId] = normalized[gameId];
  }
  return current;
}

function hideNextRoundPicksUntilLock_(pickObj) {
  const visiblePicks = Object.assign({}, pickObj || {});
  if (Date.now() < PICK_SUBMISSION_CUTOFF_MS) {
    NEXT_ROUND_GAME_IDS.forEach(gameId => delete visiblePicks[normId_(gameId)]);
  }
  return visiblePicks;
}

// Run once from the Apps Script editor to remove prior-season records and
// games before Dec. 18 while preserving eligible picks, emails, and headers.
function clearPriorSeasonEntries() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const picksSheet = ss.getSheetByName(PICKS_SHEET);
  const resultsSheet = ss.getSheetByName(RESULTS_SHEET);
  const ouResultsSheet = ss.getSheetByName(OU_RESULTS_SHEET);

  const removedPicks = picksSheet ? cleanPriorSeasonPicks_(picksSheet) : 0;
  const removedResults = resultsSheet ? cleanPriorSeasonResults_(resultsSheet) : 0;
  const removedOUTotals = ouResultsSheet ? cleanPriorSeasonResults_(ouResultsSheet) : 0;
  const summary = `Cleaned picks to Dec. 18 onward; removed ${removedPicks} rows with no eligible picks, ${removedResults} ineligible spread results, and ${removedOUTotals} ineligible O/U results.`;
  Logger.log(summary);
  return summary;
}

function cleanPriorSeasonPicks_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const values = sheet.getRange(1, 1, lastRow, 5).getValues();
  const output = [values[0]];
  let removed = 0;

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    let picks = {}, ouPicks = {};
    try { picks = JSON.parse(row[2] || "{}"); } catch (_) {}
    try { ouPicks = JSON.parse(row[3] || "{}"); } catch (_) {}
    picks = filterCurrentSeasonPicks_(picks);
    ouPicks = filterCurrentSeasonPicks_(ouPicks);

    if (!Object.keys(picks).length && !Object.keys(ouPicks).length) {
      removed++;
      continue;
    }
    row[2] = JSON.stringify(picks);
    row[3] = JSON.stringify(ouPicks);
    output.push(row);
  }

  sheet.getRange(1, 1, lastRow, 5).clearContent();
  sheet.getRange(1, 1, output.length, 5).setValues(output);
  if (!sheet.getRange(1, 5).getValue()) sheet.getRange(1, 5).setValue("email");
  return removed;
}

function cleanPriorSeasonResults_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const values = sheet.getRange(1, 1, lastRow, 2).getValues();
  const output = [values[0]];
  let removed = 0;

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const gameId = normId_(row[0]);
    const keep = gameId && isCurrentSeasonGameId_(gameId);
    if (keep) output.push(row);
    else removed++;
  }

  sheet.getRange(1, 1, lastRow, 2).clearContent();
  sheet.getRange(1, 1, output.length, 2).setValues(output);
  return removed;
}

/* ------------------------- HTTP Entrypoints ------------------------- */

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const action = String(body.action || "submit_picks").toLowerCase();
    if (action === "post_message") return postBoardMessage_(body);
    if (action === "get_my_picks") return getMyPicks_(body);
    if (Date.now() >= PICK_SUBMISSION_CUTOFF_MS) {
      return jsonResponse({ ok: false, error: "Pick submissions are closed. The picks grid is now unlocked." });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(PICKS_SHEET);
    if (!sheet) return jsonResponse({ ok: false, error: "Picks sheet not found" });

    const name = cleanText_(body.name, 80);
    const email = normalizeEmail_(body.email);
    if (!name) return jsonResponse({ ok: false, error: "Enter your name." });
    if (!isValidEmail_(email)) return jsonResponse({ ok: false, error: "Enter a valid email address." });

    // Email is kept in column E and is never included in public GET responses.
    if (!sheet.getRange(1, 5).getValue()) sheet.getRange(1, 5).setValue("email");

    const saved = getLatestSubmission_(sheet, name);
    if (saved && saved.email && saved.email !== email) {
      return jsonResponse({ ok: false, error: "That name is already registered with a different email address." });
    }

    const incomingPicks = normalizePickKeys_(body.picks || {});
    const incomingOuPicks = normalizePickKeys_(body.ouPicks || {});
    const latestPicks = saved ? saved.picks : {};
    const latestOuPicks = saved ? saved.ouPicks : {};

    // Existing game entries are immutable. Re-submissions may add picks for
    // newly listed games, but cannot change a saved spread or total prediction.
    const changedSpread = hasChangedSavedValues_(latestPicks, incomingPicks, false);
    const changedTotal = hasChangedSavedValues_(latestOuPicks, incomingOuPicks, true);
    if (changedSpread || changedTotal) {
      return jsonResponse({
        ok: false,
        error: "Submitted picks are locked. You can add picks for newly listed games, but cannot change saved picks."
      });
    }

    const mergedPicks = Object.assign({}, latestPicks, incomingPicks);
    const mergedOuPicks = Object.assign({}, latestOuPicks, incomingOuPicks);
    sheet.appendRow([new Date(), name, JSON.stringify(mergedPicks), JSON.stringify(mergedOuPicks), email]);
    return jsonResponse({ ok: true });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function doGet(e) {
  const action = String((e && e.parameter && e.parameter.action) || "").toLowerCase();

  if (action === "leaderboard") return getLeaderboard_();     // spread leaderboard
  if (action === "picks") return getPicksGrid_();             // spread picks grid

  // OU endpoints
  if (action === "ou_leaderboard") return getOULeaderboard_();
  if (action === "ou_grid") return getOUGrid_();
  if (action === "board") return getBoardMessages_();
  if (action === "participants") return getSeasonParticipants_();

  return jsonResponse({
    ok: true,
    message:
      "Endpoint live. Use POST to submit picks. GET actions: " +
      "?action=leaderboard, ?action=picks, ?action=ou_leaderboard, ?action=ou_grid, ?action=board, ?action=participants"
  });
}

function getSeasonParticipants_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PICKS_SHEET);
  if (!sheet) return jsonResponse({ ok: false, error: "Picks sheet not found" });
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return jsonResponse({ ok: true, participants: [] });

  const rows = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  const namesByKey = {};
  for (const row of rows) {
    const name = String(row[1] || "").trim();
    if (!name) continue;

    let picks = {}, ouPicks = {};
    try { picks = JSON.parse(row[2] || "{}"); } catch (_) {}
    try { ouPicks = JSON.parse(row[3] || "{}"); } catch (_) {}
    const hasCurrentEntry = Object.keys(filterCurrentSeasonPicks_(picks)).length ||
      Object.keys(filterCurrentSeasonPicks_(ouPicks)).length;
    if (hasCurrentEntry) namesByKey[name.toLowerCase()] = name;
  }

  const participants = Object.values(namesByKey).sort((a, b) => a.localeCompare(b));
  return jsonResponse({ ok: true, participants });
}

function getLatestSubmission_(sheet, name) {
  const values = sheet.getDataRange().getValues();
  const wantedName = String(name || "").trim().toLowerCase();
  let latest = null;

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][1] || "").trim().toLowerCase() !== wantedName) continue;
    const ts = values[i][0] instanceof Date ? values[i][0].getTime() : new Date(values[i][0]).getTime();
    if (latest && ts < latest.timestamp) continue;
    let picks = {}, ouPicks = {};
    try { picks = JSON.parse(values[i][2] || "{}"); } catch (_) {}
    try { ouPicks = JSON.parse(values[i][3] || "{}"); } catch (_) {}
    latest = {
      timestamp: ts,
      name: String(values[i][1] || "").trim(),
      picks: normalizePickKeys_(picks),
      ouPicks: normalizePickKeys_(ouPicks),
      email: normalizeEmail_(values[i][4] || "")
    };
  }
  return latest;
}

function hasChangedSavedValues_(saved, incoming, numeric) {
  for (const key in incoming) {
    if (!Object.prototype.hasOwnProperty.call(incoming, key) ||
        !Object.prototype.hasOwnProperty.call(saved, key)) continue;
    const oldValue = saved[key];
    const newValue = incoming[key];
    if (numeric && Number.isFinite(Number(oldValue)) && Number.isFinite(Number(newValue))) {
      if (Number(oldValue) !== Number(newValue)) return true;
    } else if (String(oldValue) !== String(newValue)) {
      return true;
    }
  }
  return false;
}

function getMyPicks_(params) {
  const name = cleanText_(params.name, 80);
  const email = normalizeEmail_(params.email);
  if (!name || !isValidEmail_(email)) return jsonResponse({ ok: false, error: "Name and valid email are required." });
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PICKS_SHEET);
  if (!sheet) return jsonResponse({ ok: false, error: "Picks sheet not found" });
  const saved = getLatestSubmission_(sheet, name);
  if (saved && saved.email && saved.email !== email) return jsonResponse({ ok: false, error: "That name is already registered with a different email address." });
  if (!saved || !saved.email) return jsonResponse({ ok: true, found: false, picks: {}, ouPicks: {} });
  return jsonResponse({ ok: true, found: true, picks: saved.picks, ouPicks: saved.ouPicks });
}

function getBoardMessages_() {
  const sheet = getBoardSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return jsonResponse({ ok: true, messages: [] });
  const start = Math.max(2, lastRow - 99);
  const rows = sheet.getRange(start, 1, lastRow - start + 1, 3).getValues();
  const messages = rows.map(row => ({
    timestamp: row[0] instanceof Date ? row[0].toISOString() : String(row[0] || ""),
    name: String(row[1] || ""),
    message: String(row[2] || "")
  }));
  return jsonResponse({ ok: true, messages });
}

function postBoardMessage_(body) {
  const name = cleanText_(body.name, 80);
  const email = normalizeEmail_(body.email);
  const message = cleanText_(body.message, 500);
  if (!name || !isValidEmail_(email) || !message) {
    return jsonResponse({ ok: false, error: "Enter your registered name, email, and a message." });
  }

  const picksSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PICKS_SHEET);
  if (!picksSheet) return jsonResponse({ ok: false, error: "Picks sheet not found" });
  const registration = getLatestSubmission_(picksSheet, name);
  if (!registration || !registration.email || registration.email !== email) {
    return jsonResponse({ ok: false, error: "Submit picks with this name and email before posting." });
  }

  getBoardSheet_().appendRow([new Date(), registration.name, message]);
  return jsonResponse({ ok: true });
}

function getBoardSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Message_Board");
  if (!sheet) {
    sheet = ss.insertSheet("Message_Board");
    sheet.appendRow(["timestamp", "name", "message"]);
  }
  return sheet;
}

function cleanText_(value, maxLength) {
  return String(value == null ? "" : value).trim().slice(0, maxLength);
}

function normalizeEmail_(value) {
  return String(value == null ? "" : value).trim().toLowerCase();
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || ""));
}

/* ---------------- Spread leaderboard/grid ---------------- */

function getLeaderboard_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const picksSh = ss.getSheetByName(PICKS_SHEET);
  const resultsSh = ss.getSheetByName(RESULTS_SHEET);

  if (!picksSh) return jsonResponse({ ok: false, error: "Picks sheet not found" });
  if (!resultsSh) return jsonResponse({ ok: false, error: "Results sheet not found" });

  const picks = picksSh.getDataRange().getValues();
  const results = resultsSh.getDataRange().getValues();

  // Map: game_id -> winner
  const winners = {};
  for (let i = 1; i < results.length; i++) {
    const gidRaw = results[i][0];
    const win = results[i][1];
    if (!gidRaw || !win || !isCurrentSeasonGameId_(gidRaw)) continue;
    const gid = normId_(gidRaw);
    winners[gid] = String(win);
  }

  // Latest picks per user
  const latestTs = {};
  const latestPicksByName = {};

  for (let i = 1; i < picks.length; i++) {
    const tsVal = picks[i][0];
    const name = String(picks[i][1] || "").trim();
    const jsonStr = picks[i][2];
    if (!name || !jsonStr) continue;

    let picksObj;
    try { picksObj = JSON.parse(jsonStr); } catch { continue; }
    picksObj = filterCurrentSeasonPicks_(picksObj);
    if (!Object.keys(picksObj).length) continue;

    const t = tsVal instanceof Date ? tsVal.getTime() : new Date(tsVal).getTime();
    if (!latestTs[name] || t >= latestTs[name]) {
      latestTs[name] = t;
      latestPicksByName[name] = picksObj;
    }
  }

  const rows = Object.entries(latestPicksByName).map(([name, picksObj]) => {
    let wins = 0;
    for (const [gidRaw, pick] of Object.entries(picksObj || {})) {
      const gid = normId_(gidRaw);
      if (winners[gid] && String(pick) === String(winners[gid])) wins += 1;
    }
    return { name, wins };
  }).sort((a, b) => b.wins - a.wins || a.name.localeCompare(b.name));

  return jsonResponse({ ok: true, rows });
}

function getPicksGrid_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const picksSh = ss.getSheetByName(PICKS_SHEET);
  const resultsSh = ss.getSheetByName(RESULTS_SHEET);

  if (!picksSh) return jsonResponse({ ok: false, error: "Picks sheet not found" });
  if (!resultsSh) return jsonResponse({ ok: false, error: "Results sheet not found" });

  const picks = picksSh.getDataRange().getValues();
  const results = resultsSh.getDataRange().getValues();

  const gameIds = [];
  const winners = {};
  for (let i = 1; i < results.length; i++) {
    const gidRaw = results[i][0];
    if (!gidRaw || !isCurrentSeasonGameId_(gidRaw)) continue;
    const gid = normId_(gidRaw);
    gameIds.push(gid);

    const win = results[i][1];
    if (win) winners[gid] = String(win);
  }
  NEXT_ROUND_GAME_IDS.forEach(gid => { if (!gameIds.includes(gid)) gameIds.push(gid); });

  const latestTs = {};
  const userPicks = {};
  for (let i = 1; i < picks.length; i++) {
    const tsVal = picks[i][0];
    const name = String(picks[i][1] || "").trim();
    const jsonStr = picks[i][2];
    if (!name || !jsonStr) continue;

    let picksObj;
    try { picksObj = JSON.parse(jsonStr); } catch { continue; }
    picksObj = normalizePickKeys_(picksObj);

    const t = tsVal instanceof Date ? tsVal.getTime() : new Date(tsVal).getTime();
    if (!latestTs[name] || t >= latestTs[name]) {
      latestTs[name] = t;
      userPicks[name] = picksObj;
    }
  }

  for (const name of Object.keys(userPicks)) {
    userPicks[name] = hideNextRoundPicksUntilLock_(userPicks[name]);
  }

  const users = Object.keys(userPicks)
    .filter(name => Object.keys(userPicks[name] || {}).some(isCurrentSeasonGameId_))
    .sort((a, b) => a.localeCompare(b));

  return jsonResponse({ ok: true, gameIds, winners, users, userPicks });
}

/* ---------------- OU leaderboard/grid ---------------- */

function getOULeaderboard_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const picksSh = ss.getSheetByName(PICKS_SHEET);
  const ouResSh = ss.getSheetByName(OU_RESULTS_SHEET);

  if (!picksSh) return jsonResponse({ ok: false, error: "Picks sheet not found" });
  if (!ouResSh) return jsonResponse({ ok: false, error: "OU_Results sheet not found" });

  const picks = picksSh.getDataRange().getValues();
  const ouRes = ouResSh.getDataRange().getValues();

  // game_id -> actual total score
  const totals = {};
  for (let i = 1; i < ouRes.length; i++) {
    const gidRaw = ouRes[i][0];
    if (!gidRaw || !isCurrentSeasonGameId_(gidRaw)) continue;
    const gid = normId_(gidRaw);

    const total = ouRes[i][1];
    if (total !== "" && total != null && !isNaN(Number(total))) {
      totals[gid] = Number(total);
    }
  }

  // Latest OU picks per user (col D)
  const latestTs = {};
  const latestOuByName = {};
  for (let i = 1; i < picks.length; i++) {
    const tsVal = picks[i][0];
    const name = String(picks[i][1] || "").trim();
    const ouJson = picks[i][3]; // col D
    if (!name || !ouJson) continue;

    let ouObj;
    try { ouObj = JSON.parse(ouJson); } catch { continue; }
    ouObj = filterCurrentSeasonPicks_(ouObj);
    if (!Object.keys(ouObj).length) continue;

    const t = tsVal instanceof Date ? tsVal.getTime() : new Date(tsVal).getTime();
    if (!latestTs[name] || t >= latestTs[name]) {
      latestTs[name] = t;
      latestOuByName[name] = ouObj;
    }
  }

  // Score = sum absolute error for games that have an entered total_score
  // Missing guess => penalty (so blanks don't win)
  const rows = Object.entries(latestOuByName).map(([name, ouObj]) => {
    let totalError = 0;

    for (const gid of Object.keys(totals)) {
      const actual = totals[gid];
      const guessRaw = ouObj ? ouObj[gid] : null;
      const guess = guessRaw === "" || guessRaw == null ? null : Number(guessRaw);

      if (guess == null || isNaN(guess)) {
        totalError += MISSING_OU_PENALTY;
        continue;
      }
      totalError += Math.abs(guess - actual);
    }

    return { name, totalError };
  }).sort((a, b) => a.totalError - b.totalError || a.name.localeCompare(b.name));

  return jsonResponse({ ok: true, rows });
}

function getOUGrid_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const picksSh = ss.getSheetByName(PICKS_SHEET);
  const ouResSh = ss.getSheetByName(OU_RESULTS_SHEET);

  if (!picksSh) return jsonResponse({ ok: false, error: "Picks sheet not found" });
  if (!ouResSh) return jsonResponse({ ok: false, error: "OU_Results sheet not found" });

  const picks = picksSh.getDataRange().getValues();
  const ouRes = ouResSh.getDataRange().getValues();

  const gameIds = [];
  const totals = {};
  for (let i = 1; i < ouRes.length; i++) {
    const gidRaw = ouRes[i][0];
    if (!gidRaw || !isCurrentSeasonGameId_(gidRaw)) continue;
    const gid = normId_(gidRaw);
    gameIds.push(gid);

    const total = ouRes[i][1];
    if (total !== "" && total != null && !isNaN(Number(total))) totals[gid] = Number(total);
  }
  NEXT_ROUND_GAME_IDS.forEach(gid => { if (!gameIds.includes(gid)) gameIds.push(gid); });

  // Latest OU picks per user
  const latestTs = {};
  const userOUPicks = {};
  for (let i = 1; i < picks.length; i++) {
    const tsVal = picks[i][0];
    const name = String(picks[i][1] || "").trim();
    const ouJson = picks[i][3]; // col D
    if (!name || !ouJson) continue;

    let ouObj;
    try { ouObj = JSON.parse(ouJson); } catch { continue; }
    ouObj = filterCurrentSeasonPicks_(ouObj);
    if (!Object.keys(ouObj).length) continue;

    const t = tsVal instanceof Date ? tsVal.getTime() : new Date(tsVal).getTime();
    if (!latestTs[name] || t >= latestTs[name]) {
      latestTs[name] = t;
      userOUPicks[name] = ouObj;
    }
  }

  for (const name of Object.keys(userOUPicks)) {
    userOUPicks[name] = hideNextRoundPicksUntilLock_(userOUPicks[name]);
  }

  const users = Object.keys(userOUPicks)
    .filter(name => Object.keys(userOUPicks[name] || {}).some(isCurrentSeasonGameId_))
    .sort((a, b) => a.localeCompare(b));

  return jsonResponse({ ok: true, gameIds, totals, users, userOUPicks });
}

/* ---------------- Helpers ---------------- */

function normalizePickKeys_(obj) {
  if (!NORMALIZE_GAME_IDS) return obj || {};
  const out = {};
  const o = obj || {};
  for (const k in o) {
    if (!Object.prototype.hasOwnProperty.call(o, k)) continue;
    out[normId_(k)] = o[k];
  }
  return out;
}

function normId_(x) {
  const s = String(x || "").trim();
  return NORMALIZE_GAME_IDS ? s.toLowerCase() : s;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
