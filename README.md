# PRO Order

Internal sales-order web app for PRO (replaces the AppSheet app). Data lives in the **PRO Order Entry** Google Sheet.

- `index.html`, `sw.js`, `manifest.json` — the app (GitHub Pages).
- `api/Code.gs` — the Apps Script backend (standalone project "PRO Order API", deployed as a web app).

Flow: Sales submits → Sales Admin confirms → Manager approves → Warehouse tallies + marks delivered → Admin marks "sudah input".
Push reminders go to whoever needs to act; a 30-minute trigger (`reminderTick`) nudges anyone with work waiting.
