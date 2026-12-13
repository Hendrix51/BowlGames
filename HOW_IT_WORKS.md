# Bowl Pick’em: setup and how it works

## What is in this repository

- `index.html` is the entry form and current-season games list. It collects a participant’s name and email, picks, and total-points predictions.
- `leaderboard.html` displays the spread leaderboard and picks grid.
- `ou.html` displays the College Football Playoff total-points grid and leaderboard.
- `board.html` is the message board. It is linked from the picks and leaderboard pages.
- `code.gs` is the Google Apps Script backend. It reads and writes the connected spreadsheet.

## Pool details

- Buy-in: **$20**, sent by Venmo to `james-abrams-9`.
- Payouts shown on the main page: 1st $150, 2nd $100, 3rd $50, and $60 for closest total points across playoff games.
- The name field suggests participants with current-season entries from `Sheet1`. A new participant can type a new name; after submitting picks, that name appears in the suggestions.

## What the backend stores

- Picks go in `Sheet1`: timestamp, name, spread picks JSON, O/U picks JSON, and email in column E.
- Emails are not returned by the public leaderboard, picks-grid, or message-board endpoints. Keep the spreadsheet itself shared only with people who should see private entry data.
- A participant must use the same name and email to load their saved picks or post on the message board.
- The backend rejects changes to a pick or total that is already saved. When new games are added to the site, participants can load their saved picks and submit picks for the newly added games.
- Message-board posts go in a `Message_Board` sheet, which the script creates on the first board request. Public posts show the participant’s name, time, and message; they do not show email.
- `Results` stores spread game IDs and winners. `OU_Results` stores playoff game IDs and actual totals.

## What to do now

The workspace files have been edited, but the website and Apps Script deployment have **not** been published from here. The old spreadsheet rows have **not** been deleted yet.

1. **Update the Apps Script source.** Open the Google Apps Script project connected to the picks spreadsheet. Replace its code with the repository’s `code.gs` and save.
2. **Run the picks cleanup once.** In the Apps Script editor, select `clearPriorSeasonEntries` in the function menu and click **Run**. Authorize it if Google prompts you. It removes prior-season and pre-Dec. 18 game IDs from `Sheet1`, `Results`, and `OU_Results`, while keeping eligible 2026–27 picks and headers. It also removes participant rows with no eligible picks, including their stored email. The cleanup does not clear `Message_Board`.
3. **Deploy the backend update.** In Apps Script, choose **Deploy → Manage deployments**, edit the existing web app deployment, select **New version**, and deploy. Keep the existing `/exec` URL so the HTML pages continue using it.
4. **Publish the website files.** Commit and push `index.html`, `leaderboard.html`, `ou.html`, and the new `board.html` to the GitHub repository. If GitHub Pages is enabled for the repository, the site will update from that push.
5. **Confirm the new season is clean.** Reload the site and check the leaderboards. The backend now filters scoring and grid data to 2026–27 game IDs; the cleanup removes old data from the spreadsheet itself.

## If you want Codex to clear the sheet directly

The Google Drive connector is currently disabled by the ChatGPT workspace policy, so there is no connected Sheets session available here. A ChatGPT workspace owner/admin can check **Workspace settings → Apps → Google Drive**. Google Workspace may also require its administrator to approve the requested OAuth scopes. Enabling the connector is optional if you run the cleanup function yourself.

## Important notes

- Odds and totals on the picks page are a snapshot from CBS Sports/FanDuel and can change. Update those values in the game objects when you refresh the lines or add games.
- Email is collected but not verified as account ownership. The backend binds a name to the first email saved for it and prevents later pick edits, but email verification would be needed for stronger identity checks.
- The season filter in `code.gs` currently recognizes IDs ending in dates from December 2026 or January 2027. Update `isCurrentSeasonGameId_` for a future season.
