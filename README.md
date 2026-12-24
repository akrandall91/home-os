# Home rounds

A cleaning and shopping app run from NFC tags. Each tag opens a room; every room feeds one cleaning list, one shopping list and one streak.

## Put it online

1. Upload `index.html`, `sw.js`, `manifest.webmanifest` and `icon.png` to the repo.
2. Settings > Pages: deploy from the main branch.

## Connect a Google Sheet

1. In a blank Google Sheet, open Extensions > Apps Script. Replace what is there with `Code.gs` and save.
2. Run `setup` and approve access. It builds the tabs and writes your access key in the Setup tab.
3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Copy the address ending in `/exec`.
4. Paste that address into `SHEET_URL` near the bottom of `index.html` (search for `SHEET_URL`) and upload the file again.
5. In the app: Rooms > Google Sheet > paste the key.

The address can be public. The key cannot: keep it out of this repo.

After changing `Code.gs`: Deploy > Manage deployments > Edit > New version. The address stays the same.

## Tags

- `#kitchen` opens a room. Copy links from the Rooms tab after connecting, so they carry the key.
- `#do-dog` logs breakfast before 2 PM and dinner after, or says when it was already done.
- Any chore has a one-tap link under Edit > More options.

## Reminders

Reload the Sheet, then Home rounds > Turn on email reminders. A list arrives around 8 AM, and a nudge around 7 PM only if something is still open.

## Wall display or smart home

`GET <address>?key=<key>` returns JSON: `streak`, `countedToday`, `due`, `minutes`, `toBuy`, `rooms`, `mustDo` (with times) and `next`. The request is redirected, so the device must follow redirects.
