# ACQ Compliance Tracker

Shared tracker for an ABA client's 129 recurring ACQ requirements (sections 1–9).

| Page | URL | Password |
|---|---|---|
| Team (assignees) | `https://woptimize.ai/aba-compliance/` | Team password (shared by everyone) |
| Admin | `https://woptimize.ai/aba-compliance/admin/` | Admin password |

- **Admins** set each task's frequency (Monthly, Quarterly, Every 6 months, Annual, As needed, Not applicable), type in its owner, adjust due dates, and add or delete custom tasks.
- **Team members** see every task, filter to their own name, and log completions with a date, their name and an optional note. Next due moves forward one cycle automatically. A completion can be undone for 15 minutes.
- Data lives in a Google Sheet (tabs **Tasks** and **Log**). The website is only the front end; the Sheet's Apps Script checks passwords, so they never appear in this public repo.
- Do not enter patient names or other PHI in notes.

## One-time setup (about 10 minutes)

### 1. Google Sheet + Apps Script
1. Create a new Google Sheet named **ACQ Compliance Tracker**.
2. **Extensions › Apps Script.** Delete the starter code, paste all of [`apps-script/Code.gs`](apps-script/Code.gs), click **Save**.
3. Back in the Sheet, reload the page. A **Compliance Tracker** menu appears.
4. **Compliance Tracker › 1. Set up sheet.** Approve the Google permission prompt (it is your own script). 129 tasks load.
5. **Compliance Tracker › 2. Set passwords.** Admin password 10+ characters; team password 8+; they must differ.

### 2. Publish the script as a web app
1. In Apps Script: **Deploy › New deployment › gear icon › Web app**.
2. **Execute as: Me**. **Who has access: Anyone**. Click **Deploy** and copy the **Web app URL** (ends in `/exec`).
3. Paste it into [`aba-compliance/config.js`](config.js) in place of `PASTE_WEB_APP_URL_HERE` and commit.

"Anyone" only means the URL is reachable; every request still needs a correct password.

### 3. Hosting
Already live: this folder is part of the `woptimize` repo, which GitHub Pages serves at woptimize.ai.

## Changing things later
- **Change passwords:** run **Compliance Tracker › 2. Set passwords** again. Everyone signed in is asked to sign in again.
- **Edit `Code.gs`:** after pasting new code, use **Deploy › Manage deployments › edit (pencil) › Version: New version › Deploy** so the same URL keeps working.
- **Bulk edits:** you can edit the **Tasks** tab directly (keep the `id` column unchanged). Frequency codes: `M` monthly, `Q` quarterly, `S` every 6 months, `A` annual, `N` as needed, `X` not applicable. Dates are `yyyy-mm-dd`.
- **Audit trail:** the **Log** tab keeps every completion, with an `undone` flag when one was reversed.

## Limits to know
- One shared team password means "Completed by" is self-reported, not verified.
- The code in this repo is public. Data in the Sheet is not.
