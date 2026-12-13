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

// If a user is missing an O/U guess for a game that has an actual total,
// they get penalized this many points (so blanks don’t “win”).
const MISSING_OU_PENALTY = 1000;

// Match ESPN scoreboard events to the site's game IDs. Add future games here
// as well as to the HTML game lists; the date in each ID is the local ET date.
const RESULT_FEED_SCHEDULE_ = [
  ["boca-raton-2026-12-18", "Florida Atlantic", "UConn", false],
  ["gasparilla-2026-12-18", "Cincinnati", "Alabama", false],
  ["cfp-first-round-indiana-byu-2026-12-18", "Indiana", "BYU", true],
  ["cfp-first-round-iowa-tennessee-2026-12-19", "Iowa", "Tennessee", true],
  ["cfp-first-round-boise-texas-2026-12-19", "Boise State", "Texas", true],
  ["cfp-first-round-texas-tech-miami-2026-12-19", "Texas Tech", "Miami", true],
  ["myrtle-beach-2026-12-21", "Middle Tennessee", "App State", false],
  ["potato-2026-12-21", "Western Michigan", "Texas State", false],
  ["puerto-rico-2026-12-22", "Delaware", "Miami (OH)", false],
  ["cure-2026-12-22", "Toledo", "Georgia Southern", false],
  ["independence-2026-12-22", "Arizona State", "Washington", false],
  ["new-orleans-2026-12-23", "Louisiana", "Jacksonville State", false],
  ["armed-forces-2026-12-23", "UTSA", "Air Force", false],
  ["poinsettia-2026-12-23", "Stanford", "Oregon State", false],
  ["frisco-2026-12-23", "New Mexico", "Liberty", false],
  ["new-mexico-2026-12-24", "Tulane", "Wyoming", false],
  ["hawaii-2026-12-24", "San Diego State", "UNLV", false],
  ["pinstripe-2026-12-26", "Northwestern", "Virginia", false],
  ["fenway-2026-12-26", "Pittsburgh", "James Madison", false],
  ["mayo-2026-12-26", "Illinois", "North Carolina", false],
  ["68-ventures-2026-12-26", "Central Michigan", "Marshall", false],
  ["cactus-2026-12-26", "Minnesota", "UCF", false],
  ["military-2026-12-28", "Army", "Virginia Tech", false],
  ["holiday-2026-12-28", "Duke", "Arizona", false],
  ["birmingham-2026-12-29", "East Carolina", "South Carolina", false],
  ["poptarts-2026-12-29", "Oklahoma State", "Clemson", false],
  ["alamo-2026-12-29", "Houston", "Oregon", false],
  ["gator-2026-12-30", "Louisville", "Auburn", false],
  ["music-city-2026-12-30", "Penn State", "Kentucky", false],
  ["reliaquest-2026-12-31", "Nebraska", "Florida", false],
  ["sun-2026-12-31", "SMU", "UCLA", false],
  ["las-vegas-2026-12-31", "Ole Miss", "USC", false],
  ["texas-2026-12-31", "Baylor", "Missouri", false],
  ["citrus-2027-01-02", "Wisconsin", "Oklahoma", false],
  ["first-responder-2027-01-02", "Memphis", "Louisiana Tech", false],
  ["arizona-2027-01-02", "Ohio", "North Dakota State", false],
  ["liberty-2027-01-02", "Iowa State", "LSU", false]
];

const RESULT_FEED_TEAM_ALIASES_ = {
  "Florida Atlantic": ["FAU", "Florida Atlantic Owls"],
  "UConn": ["Connecticut", "UConn Huskies"],
  "App State": ["Appalachian State", "Appalachian State Mountaineers"],
  "Miami (OH)": ["Miami OH", "Miami Ohio", "Miami RedHawks", "Miami (OH) RedHawks"],
  "Miami": ["Miami Hurricanes"],
  "San Diego State": ["SDSU", "San Diego State Aztecs"],
  "North Carolina": ["UNC", "North Carolina Tar Heels"],
  "Louisiana": ["Louisiana-Lafayette", "ULL", "Louisiana Ragin' Cajuns"],
  "Louisiana Tech": ["LA Tech", "Louisiana Tech Bulldogs"],
  "Pittsburgh": ["Pitt", "Pittsburgh Panthers"],
  "North Dakota State": ["NDSU", "North Dakota State Bison"],
  "UCF": ["Central Florida", "UCF Knights"],
  "Ole Miss": ["Mississippi", "Ole Miss Rebels"],
  "USC": ["Southern California", "USC Trojans"],
  "LSU": ["Louisiana State", "LSU Tigers"],
  "Ohio": ["Ohio Bobcats"]
};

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

// Run once from Apps Script to perform an initial sync and install a
// 15-minute trigger. The trigger runs as the account that installs it.
function installResultsFeed() {
  ScriptApp.getProjectTriggers()
    .filter(trigger => trigger.getHandlerFunction() === "syncFinalGameResults")
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger("syncFinalGameResults").timeBased().everyMinutes(15).create();
  return syncFinalGameResults();
}

function syncFinalGameResults() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return "A results sync is already running.";
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const results = ensureFeedSheet_(ss, RESULTS_SHEET, "winner", RESULT_FEED_SCHEDULE_);
    const ouResults = ensureFeedSheet_(ss, OU_RESULTS_SHEET, "total_score", RESULT_FEED_SCHEDULE_);
    const gamesByDate = {};
    RESULT_FEED_SCHEDULE_.forEach(row => {
      const match = row[0].match(/-(\d{4}-\d{2}-\d{2})$/);
      if (!match || !isCurrentSeasonGameId_(row[0])) return;
      (gamesByDate[match[1]] || (gamesByDate[match[1]] = [])).push({
        id: normId_(row[0]), team1: row[1], team2: row[2]
      });
    });

    let winnerUpdates = 0, totalUpdates = 0, unmatchedFinals = 0;
    const errors = [];
    Object.keys(gamesByDate).sort().forEach(date => {
      const compactDate = date.replace(/-/g, "");
      const url = `https://site.api.espn.com/apis/site/v2/sports/football/college-football/scoreboard?dates=${compactDate}&seasontype=3&limit=500`;
      try {
        const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
        if (response.getResponseCode() !== 200) throw new Error(`HTTP ${response.getResponseCode()}`);
        const payload = JSON.parse(response.getContentText());
        const events = payload.events || [];

        events.forEach(event => {
          const competition = event.competitions && event.competitions[0];
          const competitors = competition && competition.competitors || [];
          if (competitors.length < 2) return;
          const game = gamesByDate[date].find(candidate =>
            competitors.some(c => feedTeamMatches_(candidate.team1, c.team)) &&
            competitors.some(c => feedTeamMatches_(candidate.team2, c.team)));
          if (!game) return;

          const completed = Boolean(event.status && event.status.type && event.status.type.completed);
          if (!completed) return;
          const team1 = competitors.find(c => feedTeamMatches_(game.team1, c.team));
          const team2 = competitors.find(c => feedTeamMatches_(game.team2, c.team));
          const score1 = Number(team1 && team1.score);
          const score2 = Number(team2 && team2.score);
          if (!Number.isFinite(score1) || !Number.isFinite(score2) || score1 === score2) {
            unmatchedFinals++;
            Logger.log(`Skipped final event with unusable scores: ${event.name || event.id}`);
            return;
          }

          const winner = score1 > score2 ? game.team1 : game.team2;
          const winnerRow = results.rowById[game.id];
          if (String(results.sheet.getRange(winnerRow, 2).getValue() || "") !== winner) {
            results.sheet.getRange(winnerRow, 2).setValue(winner);
            winnerUpdates++;
          }

          const ouRow = ouResults.rowById[game.id];
          const total = score1 + score2;
          if (Number(ouResults.sheet.getRange(ouRow, 2).getValue()) !== total) {
            ouResults.sheet.getRange(ouRow, 2).setValue(total);
            totalUpdates++;
          }
        });
      } catch (error) {
        errors.push(`${date}: ${error.message}`);
        Logger.log(`Results feed error for ${date}: ${error}`);
      }
    });

    const summary = `Results feed updated ${winnerUpdates} winners and ${totalUpdates} totals; skipped ${unmatchedFinals} final events with unusable scores.` +
      (errors.length ? ` Feed errors: ${errors.join("; ")}` : "");
    Logger.log(summary);
    return summary;
  } finally {
    lock.releaseLock();
  }
}

function ensureFeedSheet_(ss, sheetName, valueHeader, schedule) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);
  if (!sheet.getRange(1, 1).getValue()) sheet.getRange(1, 1, 1, 2).setValues([["game_id", valueHeader]]);

  const lastRow = sheet.getLastRow();
  const ids = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues() : [];
  const rowById = {};
  ids.forEach((row, i) => {
    const id = normId_(row[0]);
    if (id) rowById[id] = i + 2;
  });
  schedule.forEach(game => {
    const id = normId_(game[0]);
    if (rowById[id]) return;
    sheet.appendRow([id, ""]);
    rowById[id] = sheet.getLastRow();
  });
  return { sheet, rowById };
}

function feedTeamMatches_(expectedName, espnTeam) {
  if (!espnTeam) return false;
  const aliases = [expectedName].concat(RESULT_FEED_TEAM_ALIASES_[expectedName] || []);
  const teamFields = [
    espnTeam.shortDisplayName, espnTeam.location, espnTeam.displayName,
    espnTeam.name, espnTeam.abbreviation
  ].filter(Boolean).map(normalizeFeedTeamName_);
  return aliases.some(alias => teamFields.includes(normalizeFeedTeamName_(alias)));
}

function normalizeFeedTeamName_(name) {
  return String(name || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .toLowerCase().replace(/[^a-z0-9]/g, "");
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
