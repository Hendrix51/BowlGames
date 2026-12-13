# Bowl Pick’em: setup and how it works

## What is in this repository

- `index.html` is the entry form and current-season games list. It collects a participant’s name and email, picks, and total-points predictions.
- `leaderboard.html` displays the spread leaderboard and picks grid.
- `ou.html` displays the total-points grid and leaderboard for all listed games.
- `board.html` is the message board. It is linked from the picks and leaderboard pages.
- `code.gs` is the Google Apps Script backend. It reads and writes the connected spreadsheet.

## Pool details

- Buy-in: **$20**, sent by Venmo to `james-abrams-9`.
- Payouts: **TBD**.
- The name field suggests participants with current-season entries from `Sheet1`. A new participant can type a new name; after submitting picks, that name appears in the suggestions.

## What the backend stores

- Picks go in `Sheet1`: timestamp, name, spread picks JSON, O/U picks JSON, and email in column E.
- Emails are not returned by the public leaderboard, picks-grid, or message-board endpoints. Keep the spreadsheet itself shared only with people who should see private entry data.
- A participant must use the same name and email to load their saved picks or post on the message board.
- The backend rejects changes to a pick or total that is already saved. When new games are added to the site, participants can load their saved picks and submit picks for the newly added games.
- Total-points predictions cover every listed bowl and playoff game, not only CFP games.
- Message-board posts go in a `Message_Board` sheet, which the script creates on the first board request. Public posts show the participant’s name, time, and message; they do not show email.
- `Results` stores game IDs and winners. `OU_Results` stores game IDs and combined final scores for all listed games.
- The ESPN score feed updates both results tabs every 15 minutes after you install its trigger. It also adds the current game IDs to the tabs if they are missing.

## What to do now

The workspace files have been edited, but the website and Apps Script deployment have **not** been published from here. The old spreadsheet rows have **not** been deleted yet.

1. **Update the Apps Script source.** Open the Google Apps Script project connected to the picks spreadsheet. Replace its code with the repository’s `code.gs` and save.
2. **Run the picks cleanup once.** Select `clearPriorSeasonEntries` in the function menu and click **Run**. Authorize it if prompted. It removes prior-season and pre-Dec. 18 game IDs while preserving eligible picks and headers. It does not clear `Message_Board`.
3. **Install the score feed.** Select `installResultsFeed` and click **Run**, then authorize the requested access. This performs an initial sync, creates any missing result tabs/rows, and installs a 15-minute trigger. Check the execution log for the sync summary.
4. **Deploy the backend update.** Choose **Deploy → Manage deployments**, edit the existing web app deployment, select **New version**, and deploy. Keep the existing `/exec` URL.
5. **Publish the website files.** Push `index.html`, `leaderboard.html`, `ou.html`, and `board.html`. If GitHub Pages is enabled for the repository, it will publish from its configured source.
6. **Check the standings.** Reload the site after a game finishes. The feed writes the winner to `Results` and the combined score to `OU_Results`.

## If you want Codex to clear the sheet directly

The Google Drive connector is currently disabled by the ChatGPT workspace policy, so there is no connected Sheets session available here. A ChatGPT workspace owner/admin can check **Workspace settings → Apps → Google Drive**. Google Workspace may also require its administrator to approve the requested OAuth scopes. Enabling the connector is optional if you run the cleanup function yourself.

## Important notes

- Odds and totals on the picks page are a snapshot from CBS Sports/FanDuel. Update those values in the game objects when refreshing lines or adding games.
- When adding a game, also add its ID and both team names to `RESULT_FEED_SCHEDULE_` in `code.gs`; the sync function uses that map to match ESPN events and seeds the result tabs.
- The results feed uses ESPN's public scoreboard endpoint, which is not an officially supported API. Review the sheet after games; if ESPN changes the feed, scores may need manual entry until the script is updated.
- Email is collected but not verified as account ownership. The backend binds a name to the first email saved for it and prevents later pick edits, but email verification would be needed for stronger identity checks.
- The season filter in `code.gs` currently recognizes IDs ending in dates from December 2026 or January 2027. Update `isCurrentSeasonGameId_` for a future season.
