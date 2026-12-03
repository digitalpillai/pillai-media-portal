# Pillai & Sons — Employee Media Portal

Showroom staff sign in, pick their outlet, the date and a category, and upload photos and
videos from their phone. Managers see daily, weekly and monthly reports per outlet and per
employee, and download them as Excel files.

## How it fits together

| Part | Where it lives | What it does |
|---|---|---|
| **This repository** | github.com/digitalpillai/pillai-media-portal | All the code |
| **Portal pages** (`index.html`, `assets/`) | GitHub Pages → `https://digitalpillai.github.io/pillai-media-portal/` | What staff open on their phone |
| **Drive connector** (`apps-script/`) | Google Apps Script, owned by **harish.mkavitha@gmail.com** | Checks logins, saves files to Drive, builds reports |
| **Photos & videos** | Google Drive of harish.mkavitha@gmail.com → *Pillai Media Uploads* | Sorted as Outlet / Category / Month |
| **Small database** | Google Sheets in the same Drive folder | Logins, outlets, upload log, report totals |

GitHub Pages can only serve fixed pages. It cannot save files or remember logins. That is why
a small Google Apps Script runs next to the Drive, and the portal pages talk to it.

```
Phone ──► GitHub Pages (portal pages) ──► Apps Script (harish.mkavitha@gmail.com) ──► Google Drive + Sheets
```

## Files

```
index.html                 the portal page
assets/css/portal.css      styles
assets/js/config.js        ← the ONLY file you edit: the Apps Script address
assets/js/app.js           portal logic (uploads, reports, Excel export, admin)
assets/img/logo.png        logo
.nojekyll                  tells GitHub Pages to serve files as they are
apps-script/               code to paste into Google Apps Script (not used by GitHub Pages)
  appsscript.json  Code.gs  Config.gs  Setup.gs  Data.gs  Auth.gs
  Upload.gs  Reports.gs  Admin.gs  Migrate.gs
```

---

## Installation

You need about 40 minutes and a laptop with Chrome.

### Part 1 — Put the code on GitHub (10 min)

1. Sign in at **github.com** as **digitalpillai**.
2. Click **+** (top right) ▸ **New repository**.
   - Repository name: `pillai-media-portal`
   - Visibility: **Public**. Free GitHub accounts can only use GitHub Pages with public repositories. The code holds no passwords or secrets: logins live in your Google Sheet, and the security key lives inside Apps Script.
   - Click **Create repository**.
3. On the new repository page, click **uploading an existing file**.
4. Open the unzipped `pillai-media-portal` folder, select **everything inside it** (Ctrl+A), and drag it onto the page. The folders `assets` and `apps-script` are uploaded as folders.
5. Type the message `First version` and click **Commit changes**.
6. Check that the hidden file `.nojekyll` is in the list. If Windows hid it, click **Add file ▸ Create new file**, name it `.nojekyll`, leave it empty and click **Commit**.

### Part 2 — Install the Drive connector in harish.mkavitha@gmail.com (20 min)

Do this part signed in to Chrome as **harish.mkavitha@gmail.com**. That account's Drive will store everything.

1. Go to **script.google.com** ▸ **New project**. Click *Untitled project* and rename it **Pillai Media Portal API**.
2. Click **⚙ Project Settings** (left):
   - tick **Show "appsscript.json" manifest file in editor**
   - set Time zone to **(GMT+05:30) India Standard Time**
3. Click **< > Editor**. Then paste the files from the `apps-script` folder (open each one in Notepad, then Ctrl+A, Ctrl+C):
   - **appsscript.json**: replace everything in it.
   - **Code.gs**: replace everything in it.
   - For each of **Config, Setup, Data, Auth, Upload, Reports, Admin, Migrate**: click **+ ▸ Script**, type the name without ".gs", then replace the sample code with the file's contents.
   - Press **Ctrl+S**. You should see **10 files**.
4. In the function list at the top, choose **setup** and click **▷ Run**.
   - Click **Review permissions** ▸ choose harish.mkavitha@gmail.com.
   - At "Google hasn't verified this app", click **Advanced ▸ Go to Pillai Media Portal API (unsafe)**. This is your own script.
   - Click **Allow**.
   - Wait for *Execution completed*. In the **Execution log**, note the **admin** login ID and the **temporary password**.
5. Click **Deploy ▸ New deployment**. Click ⚙ next to "Select type" and choose **Web app**.
   - Description: `Media portal API`
   - Execute as: **Me (harish.mkavitha@gmail.com)**
   - Who has access: **Anyone**
   - Click **Deploy** (and **Authorize access** if asked).
6. Copy the **Web app URL**. It ends in `/exec`. Opening it in a browser shows `"status":"running"`.

### Part 3 — Connect the portal to the Drive connector (5 min)

1. In GitHub, open the repository ▸ `assets/js/config.js` ▸ click the ✏️ pencil.
2. Replace `https://script.google.com/macros/s/PASTE_YOUR_DEPLOYMENT_ID_HERE/exec` with your Web app URL. Keep the quote marks.
3. Click **Commit changes**.
4. Go to the repository's **Settings ▸ Pages**.
   - Source: **Deploy from a branch**
   - Branch: **main**, folder **/ (root)**
   - Click **Save**.
5. Wait 1–2 minutes and refresh. The page shows **Your site is live at `https://digitalpillai.github.io/pillai-media-portal/`**.

### Part 4 — First sign-in and staff logins (10 min)

1. Open `https://digitalpillai.github.io/pillai-media-portal/`. Sign in with **admin** and the temporary password, then set your own password.
2. **Locations** tab: L01–L35 come from pillaiandsons.in, and L36 is Corporate / Head Office.
   - L07/L08 and L18/L19 are listed twice on the website. Rename one of each pair, or set it to **Closed**.
3. **Logins ▸ + Add employee**: create a test login. Upload 2 photos and 1 video from your phone, then check:
   - **Drive** of harish.mkavitha@gmail.com: *Pillai Media Uploads / outlet / category / month*
   - **Showroom dashboard ▸ Today** shows the files, and **Download Excel** works.
4. **Logins ▸ Add many**: paste one line per person, then click **Create logins** ▸ **Download list (Excel)**. Passwords are shown only once.
   ```
   ravi.tnj, Ravi Kumar, 9876543210, uploader, L24
   priya.kbk, Priya S, 9876500000, manager, L07 L09 L10
   ```
   Roles: **uploader** = upload only · **manager** = upload + reports for own outlets · **admin** = everything.

### Part 5 — Employee Login link on pillaiandsons.in

The updated website (`pillai-website-github.zip`) already links **Contact ▸ Employee Login**
and the footer to `employee-login.html`. Its **Open Employee Portal** button goes to
`https://digitalpillai.github.io/pillai-media-portal/`. Upload those website files to the
`pillai-and-sons` repository as usual.

---

## Reports

- **Showroom dashboard**: photos and videos per outlet, **Day-wise / Week-wise / Month-wise**, with quick ranges, a chart, outlet × period table and a list of outlets with no uploads. **Download Excel** gives four sheets.
- **Employee report**: the same, per employee. Downloads as Excel.
- **All uploads**: every file with an *Open* link to Drive (up to 31 days at a time). Downloads as Excel.

Today's uploads show live. Older days come from a nightly summary (about 1 am), so even year-long month-wise reports open in seconds.

## Changing things later

- **Portal pages** (`index.html`, `assets/…`): edit in GitHub and commit. They are live in about a minute.
- **Drive connector** (`apps-script/…`): paste the new code in the Apps Script editor and save. Then go to **Deploy ▸ Manage deployments ▸ ✏️ ▸ Version: New version ▸ Deploy**. The address stays the same, so `config.js` doesn't change. Never use *New deployment* again, because that creates a different address.
- **Settings** (categories, max file size, how far back dates can go): top of `apps-script/Config.gs`.
- **Lost admin password**: in the Apps Script editor run **resetAdminPassword**. The new temporary password appears in the Execution log.

## Good to know

- **Ownership:** every file belongs to harish.mkavitha@gmail.com. Turn on **2-Step Verification** for that account, and never delete it.
- **Daily limits:** Google's limits for a personal account are 20,000 connections and 90 minutes of night jobs a day. 10 GB of uploads a day uses about 3,500 connections, and the summary takes about a minute.
- **Storage:** 10 GB a day is about 300 GB a month, so 5 TB lasts roughly 16 months.
- **Moving later:** to move the files to digital.marketing@pillaimotors.in later, use `Migrate.gs` (steps in the setup guide, Part M). In that case `assets/js/config.js` gets the new address.
