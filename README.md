# Pilot Logbook: offline app setup

These files make the Logbook Editor an app you can open on your iPhone with no connection.

Files to upload (all of them, in the same folder):
index.html, sw.js, manifest.webmanifest, jszip.min.js, newlogbook.js, importer.js, icon-180.png, icon-192.png, icon-512.png

## 1. Put it on GitHub Pages (once, easiest on a computer)

1. Sign in at github.com and click **New** (repository).
2. Name it `logbook`, set it to **Public**, and click **Create repository**.
   Only the app goes here. Your flight data never leaves your phone.
3. On the new repository page, click **uploading an existing file**. Drag in all 9 files, then click **Commit changes**.
4. Go to **Settings → Pages**. Under "Branch", choose **main** and **/ (root)**, then click **Save**.
5. After about a minute, the page shows your address:
   `https://YOUR-USERNAME.github.io/logbook/`

## 2. Install it on the iPhone

1. Before you switch, export your latest logbook from the old Claude page (File tab → Export .xlsx).
2. Open the address above in **Safari**. Open the File tab and wait until it says "Ready to use offline."
3. Tap **Share → Add to Home Screen → Add**.
4. Open **Logbook** from the home screen and import your latest .xlsx there.
   The home-screen app keeps its own storage, separate from the Safari tab, so import inside the app.

## Everyday use

- Works with no signal. Add and edit flights as usual. They're kept on the phone.
- Export from the File tab. The share sheet opens, so you can choose Save to Files, AirDrop or Mail.
- Export after each trip or so as a backup.

## Bringing in a logbook from another layout

File tab → **Import another logbook** → Choose spreadsheet. It reads .xlsx and .csv files in any column layout.
Check how each of their columns is matched, the aircraft types and the preview, then tap Import.
It opens as a new logbook in this app (it replaces the one open here, so export that first).
Export from the File tab to save it as a .xlsx. The file is read on the phone only.

## Updating the app later

Upload the changed files to the same repository, replacing the old ones. The app picks up the new version the next time it's opened with a connection. It may take a second launch to show it.
