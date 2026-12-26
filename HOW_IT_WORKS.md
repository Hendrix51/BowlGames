# Bowl Pick’em: setup and how it works

## What is in this repository

- `index.html` is the entry form and current-season games list. It collects a participant’s name and email, picks, and total-points predictions.
- `leaderboard.html` displays the spread leaderboard and picks grid.
- `ou.html` displays the total-points grid and leaderboard for all listed games.
- `board.html` is the message board. It is linked from the picks and leaderboard pages.
- `code.gs` is the Google Apps Script backend. It reads and writes the connected spreadsheet.

## Pool details

- Buy-in: **$20**, sent by Venmo to `james-abrams-9`.
- Spread pool payouts: **1st $192, 2nd $80, 3rd $48**.
- Total points pool payouts: **1st $80, 2nd $20**.
- The name field suggests participants with current-season entries from `Sheet1`. A new participant can type a new name; after submitting picks, that name appears in the suggestions.

## What the backend stores

- Picks go in `Sheet1`: timestamp, name, spread picks JSON, O/U picks JSON, and email in column E.
- Emails are not returned by the public leaderboard, picks-grid, or message-board endpoints. Keep the spreadsheet itself shared only with people who should see private entry data.
- A participant must use the same name and email to load their saved picks or post on the message board.
- The backend rejects changes to a pick or total that is already saved. When new games are added to the site, participants can load their saved picks and submit picks for the newly added games.
- Total-points predictions cover every listed bowl and playoff game, not only CFP games.
- Quarterfinal pick submissions close Dec. 30, 2026, at 7:25 PM ET, five minutes before the first quarterfinal kickoff. Those new-round picks remain hidden from the public grids until submissions close. The page hides the submission controls and Apps Script rejects later submissions.
- Message-board posts go in a `Message_Board` sheet, which the script creates on the first board request. Public posts show the participant’s name, time, and message; they do not show email.
- `Results` stores game IDs and winners. `OU_Results` stores game IDs and combined final scores for all listed games.

## Entering game outcomes

- Add each listed game ID to column A of both `Results` and `OU_Results`, keeping the header rows.
- After each game, enter the winning team in `Results` column B. Enter both teams' points added together in `OU_Results` column B.
- The total-points leaderboard includes every listed bowl and playoff game.

## What to do now

The workspace files have been edited, but the website and Apps Script deployment have **not** been published from here. The old spreadsheet rows have **not** been deleted yet.

1. **Update the Apps Script source.** Open the Google Apps Script project connected to the picks spreadsheet. Replace its code with the repository’s `code.gs` and save.
2. **Run the picks cleanup once.** Select `clearPriorSeasonEntries` in the function menu and click **Run**. Authorize it if prompted. It removes prior-season and pre-Dec. 18 game IDs while preserving eligible picks and headers. It does not clear `Message_Board`.
3. **Add the game IDs to the results tabs.** Add all listed IDs to column A in both `Results` and `OU_Results`; keep the headers. Enter each outcome manually after the game.
4. **Deploy the backend update.** Choose **Deploy → Manage deployments**, edit the existing web app deployment, select **New version**, and deploy. Keep the existing `/exec` URL.
5. **Publish the website files.** Push `index.html`, `leaderboard.html`, `ou.html`, and `board.html`. If GitHub Pages is enabled for the repository, it will publish from its configured source.
6. **Check the standings.** After entering outcomes, reload the site to see the updated leaderboards.

## If you want Codex to clear the sheet directly

The Google Drive connector is currently disabled by the ChatGPT workspace policy, so there is no connected Sheets session available here. A ChatGPT workspace owner/admin can check **Workspace settings → Apps → Google Drive**. Google Workspace may also require its administrator to approve the requested OAuth scopes. Enabling the connector is optional if you run the cleanup function yourself.

## Important notes

- Odds and totals on the picks page are a snapshot from CBS Sports. The quarterfinal picks are displayed on the entry page while all listed games remain on the leaderboard pages. Apps Script merges quarterfinal picks into existing entries and prevents changes to already submitted game picks.
- Email is collected but not verified as account ownership. The backend binds a name to the first email saved for it and prevents later pick edits, but email verification would be needed for stronger identity checks.
- The season filter in `code.gs` currently recognizes IDs ending in dates from December 2026 or January 2027. Update `isCurrentSeasonGameId_` for a future season.
