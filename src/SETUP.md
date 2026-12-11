# Field Tracker: setup guide

A phone-friendly app for maintenance teams. It reads tasks from a Google Sheet. Workers record status, GPS location, notes and a photo, and everything is written back to the sheet. Photos go to a Google Drive folder, and the sheet gets a clickable link plus a small preview image.

Files:
- `Code.gs` is the server side (runs inside Google, no hosting needed)
- `Index.html` is the phone app

Setup takes about 10 minutes.

---

## 1. Create the sheet and add the code

1. Go to sheets.google.com and create a blank spreadsheet, for example "Maintenance Tracker".
2. Open **Extensions > Apps Script**.
3. Delete what's in `Code.gs` and paste in the contents of **Code.gs**.
4. Click **+ (Add a file) > HTML** and name it exactly `Index` (no `.html`). Paste in the contents of **Index.html**.
5. Click **Save** (the disk icon).

## 2. Create the tabs

1. In the Apps Script editor, pick `setupTracker` in the function dropdown and click **Run**.
2. Google asks you to authorise it. Choose your account, then **Advanced > Go to project (unsafe) > Allow**. The warning appears because this is your own unpublished script; it only gets access to this sheet and your Drive.
3. Back in the sheet you'll now have three tabs with sample rows, and a **Field Tracker** menu. A Drive folder called "Field Tracker Photos" is created too.

## 3. Add your teams and tasks

**Workers:** listed at the top of each team tab (see Team trackers below).

**Tasks tab**: fill in the first columns, or let workers add jobs from their phones:

| Column | Example |
|---|---|
| Task ID | T-014 (must be unique; jobs added from phones get the next number automatically) |
| Task | Fix water leak |
| Site name | Green Point Park |
| Site latitude / Site longitude | Leave blank: filled from the worker's phone GPS |
| Team | Team C |

**Site locations come from the phones, not typed in.** When a worker saves an update on a job with no site location, the job's site latitude/longitude (and a "Site map" link) are set from their GPS, as long as the fix is accurate to about 150 m. If a site location is wrong, the worker ticks "Set this job's site location to where I am now" on their next update. Workers can also tap **+ New job here** to log a job at their current spot; it gets a Task ID and their GPS position automatically, and works offline too.

The app fills in the other columns too: Status, Last updated, Updated by, worker GPS, map links, notes, the photo and its "View photo" link.

**Column order on each team tab (v16):** Updated by, Last updated (date), Time, Site address, GPS accuracy (m), Comment, Photo, View photo, Site map ("Open map"), Entry, Task, Status, Task ID, Site name, Notes, Site latitude, Site longitude, Worker map, Worker latitude, Worker longitude, Team, Created from. The app finds columns by name, so you can move them around in the sheet yourself without breaking anything; just don't rename the headers.

**Coming from Smartsheet:** in Smartsheet, use **File > Export > Export to Microsoft Excel**, open that file, and copy the matching columns into the Tasks tab.

**Street addresses:** next to every set of coordinates the sheet also shows the street address, looked up from the GPS position with Google Maps when the entry reaches the sheet (so entries saved offline get one too). It's in "Site address" on the Tasks tab and "Street address" on the Log and Photos tabs. If an address is ever blank (for example Google's daily lookup limit was hit), use **Field Tracker > Fill in street addresses** to fill the gaps.

The **Log** tab is filled automatically, with one row per update (or per photo) as a full history.

## 4. Publish the app

1. In Apps Script, click **Deploy > New deployment**.
2. Click the gear icon and choose **Web app**.
3. Set **Execute as: Me** and **Who has access: Anyone**.
4. Click **Deploy** and copy the **Web app URL**. You can find it later in the sheet under **Field Tracker > Show app link**.

"Anyone" means workers don't need Google accounts. They pick their name (and PIN, if set) the first time.

## 5. Put it on workers' phones

Send the link by WhatsApp or SMS. On the phone:
- Open it in Chrome (Android) or Safari (iPhone) and allow **location** when asked.
- Add it to the home screen: Chrome menu **> Add to Home screen**, or Safari Share **> Add to Home Screen**.

---

## Team trackers

The sheet has one tab per team: **Potholes**, **Catchpits** and **Pond cleaning**. Each tab has two parts:

**At the top, WORKERS ON THIS TRACKER:** the people who work on it, with **Name**, **Access** and an optional **PIN**. Only people listed here can use this tracker, so you can see at a glance who is assigned.
- Someone on two trackers (for example the catchpit contractor who also does ponds) is listed on both tabs. They then get a **Save to** picker in the app (for photos and comments), and pick the team for a new job. Someone on one tracker gets no choice.
- **Access:** **Contractor (own team only)**, or blank, sees only the trackers they're listed on. **Staff (all teams)** on any tab can view and update every tracker's jobs; their photos and new jobs still go to the tracker(s) they're listed on.
- Use the same name (and PIN, if any) on every tab a person is listed on.
- There are 10 worker rows. For more, insert rows inside the workers list (above JOBS AND PHOTOS).

**Below, JOBS AND PHOTOS:**
- **Jobs** (Entry = Job): one row per job with its status, who updated it last, GPS, notes and the latest photo. Add jobs here, or workers add them from their phones with **+ New job here**. Task IDs must be unique across tabs (phones number new jobs automatically).
- **Photos** (Entry = Photo): every photo gets its own row with time, who took it, GPS, street address, map link, "View photo" link and a preview. One-tap photos also note the nearest job.

**A new team:** **Field Tracker > Add a team tracker…** creates a new tab; add its workers at the top.

## Comments from site

Right after each photo, the app asks **Add a comment?** The photo waits on the phone until the worker answers:
- **No comment:** the photo is sent straight away.
- **Add comment:** a box opens (up to 144 characters, with a counter). **Save with comment** sends the photo with the comment, which appears in the photo row's **Comment** column. **Skip** sends it without one.

If the app is closed before they choose, the photo is sent without a comment the next time it opens.

## Working without signal

- **Open the app while you have signal** at the start of the day. The task list is saved on the phone.
- After that, workers can save updates with no signal. GPS still works offline, and the photo, status and note are kept on the phone. A bar shows "N updates waiting to send".
- When signal returns, the updates send automatically (or tap **Sync now**). The sheet records the time the worker pressed Save, not the time it arrived. If a newer update for the same task already reached the sheet, the older one only goes into the Log.
- **Saving mobile data:** under the job list, each worker can set **Send photos** to *Immediately* or *Only on Wi-Fi*. With Wi-Fi only, status updates still send straight away (they're tiny) and photos wait in the phone's queue until it joins Wi-Fi. On Android this is automatic. iPhones can't tell Wi-Fi from mobile data, so there photos wait until the worker taps **Sync now** while on Wi-Fi. **Sync now** always sends everything, whatever the setting. Photos are already shrunk to about 200 KB before they're sent.
- **Opening with no signal at all:** use the installable version at **https://edwardfielies-afk.github.io/field-tracker/** instead of the Google link. Open it once with signal, log in, and add it to the home screen (Chrome menu > **Install app** / **Add to Home screen**; Safari Share > **Add to Home Screen**). After that it opens from the phone with no data, shows the last task list, and sends everything when signal returns. On iPhone, log in again inside the home-screen app the first time, because it keeps its own storage separate from Safari. It writes to the same sheet as the Google link, so both can be used side by side.
- **Updating the installable version:** after changing `Index.html`, run `python3 build_pwa.py` and push the `pwa/` files to the `field-tracker` GitHub repository. Phones pick up the new version the next time they open the app with signal.

## One-tap photos

The big **Take photo** button at the top of the app is a single action: it opens the camera, and the moment the picture is taken it's saved as its own entry with the photo, the GPS position and the time. There's nothing to fill in. Above the button, a live **GPS accuracy** bar shows how precise the location is right now. Green (within 15 m) means good to go, amber (15 to 50 m) means OK but it's worth waiting a moment, and red (worse than 50 m, or no signal) means wait while it calibrates. Each photo uses the most accurate recent fix, and its accuracy is saved in the Photos tab's "GPS accuracy (m)" column. The entries go to the **Photos** tab: when it was taken, who took it, their team, latitude/longitude, a map link, the **nearest job** (if one is within 300 m), a "View photo" link and a preview. This works without signal too, and the photo sends when signal returns. The files are stored in Drive under **Field Tracker Photos / Quick photos**.

**A copy is also saved on the phone, at full quality:**
- **Android (Chrome):** the photo is downloaded automatically as `FieldTracker_<date>_<time>.jpg`. It appears in the Gallery or Google Photos under the **Download** folder. The first time, Chrome may ask to allow downloads for the site; tap Allow.
- **iPhone (Safari):** iPhones don't let a web page save to Photos by itself. After each photo, a **Save last photo to phone** button appears. Tap it, then **Save Image**, and it goes to Photos. That's one extra tap.

## Photos

- One photo per update by default. To allow several, change `MAX_PHOTOS: 1` to, say, `MAX_PHOTOS: 5` at the top of `Code.gs`, then publish a new version (see below).
- Photos are shrunk on the phone (about 1280 px wide, around 200 KB) so they send quickly on mobile data.
- They're stored in Drive under **Field Tracker Photos / [Task ID]**.
- For the in-sheet preview to show, each photo is set to "anyone with the link can view". The links can't be guessed, but anyone you forward one to can open it.

## Making changes later

After editing the code: **Deploy > Manage deployments >** pencil icon **> Version: New version > Deploy**. The link stays the same, so workers don't need a new one.

## Troubleshooting

- **"Missing sheet"**: run Field Tracker > Set up sheets again. It won't delete your data.
- **Location permission denied**: in the phone's browser settings, allow location for `script.google.com`.
- **Preview image doesn't show** (some Google Workspace company accounts block public links): the "View photo" link still works for people signed in to your organisation.


## Team sheets (sharing with contractors)

Google Sheets can only share a whole file, so each team also gets its own spreadsheet in the Trackers folder: **Potholes - Field Tracker**, **Catchpits - Field Tracker** and **Pond cleaning - Field Tracker**. Each one holds only that team's jobs, photos and comments. The workers list and PINs are left out. It updates as soon as anything changes in the main sheet (an upload from a phone or an edit you make), with an hourly catch-up run as a safety net. Anything typed into it is overwritten, so make changes in the main sheet.

To give a contractor access, open their team's file, click **Share**, add their email and set them as **Viewer**. Don't share the main Maintenance Tracker with contractors. Photos already open for anyone with the link, so the previews show for them.

Team files stay view-only automatically. Google's "Request access" screen still lets a contractor ask for Commenter or Editor, and that can't be hidden, but every 10 minutes the script changes anyone with Editor or Commenter on a team file back to Viewer, keeps link sharing view-only, and turns off "Editors can change permissions and share". To run it straight away: **Field Tracker > Make team sheets view-only now**. The main Maintenance Tracker is never changed.

Menu **Field Tracker**: *Set up team sheets* (creates any missing team files and the 5-minute refresh; run it again after adding a team), *Update team sheets now*, *List team sheet links*.

## Time and place stamp on photos

Every photo gets a dark box in its bottom-left corner with the date and time it was taken and the GPS coordinates (with accuracy). When the phone has signal, the street address is added as a third line. With no signal, the stamp still shows the time and coordinates, and the sheet's Site address column fills in when the photo uploads. The copy saved to the phone has the same stamp. The app waits at most 4 seconds for the address, so a slow connection doesn't hold anyone up.

## Newest entries at the top

New jobs, photos and comments are added straight under the header row of each tracker tab, so the latest capture is always first and the oldest is last. The team copy sheets follow the same order. Rows that were in the sheet before this change were oldest first; **Field Tracker > Put newest entries first (once)** flips them. It only flips each tab once, so running it again does nothing.

## Photo storage

The **Storage** tab (last tab of the main tracker) shows how many photos are stored, their total size, the average photo size, and your Google account's used and free space (Drive, Gmail and Google Photos share it). It also estimates how many more photos fit. It refreshes every morning around 6 am, or straight away from **Field Tracker > Check photo storage now** (the first run also installs the daily refresh). Percent used turns amber at 80% and red at 95%. For a full breakdown, open https://one.google.com/storage.
