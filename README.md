# FirstClub RevOps Console (prototype, synthetic data)

**SYNTHETIC DATA. Not FirstClub's real data.** Built as a bare-bones proof of concept for an interview.

## How it fits together

```
Google Sheet (Data + Targets tabs)
      ↑ reads and writes
Apps Script web app link   (apps-script/Code.gs, pasted inside the sheet)
      ↑ called by
index.html dashboard       (this repo, hosted on Cloudflare Pages)
```

- **Pages:** Overview · ClubHouses (with drill-down) · Categories · Customers · Ops health (heatmaps + editable alert rules) · Targets (write-back + change log) · Weekly report (auto-written WBR, copy to Slack/email).
- **Filters:** city and month apply across pages.
- **Rule:** flags any store with cancellations above 5% or delivery above 30 minutes in the last 7 days.
- **Writes:** "Set a target" saves a monthly GMV target into the sheet's Targets tab.
- If the sheet can't be reached, the page falls back to `snapshot.json` so the demo still works.

## Files

| File | What it is |
|---|---|
| `index.html` | The whole dashboard. `SCRIPT_URL` at the top holds the Apps Script link. |
| `apps-script/Code.gs` | The script to paste into the Google Sheet (Extensions → Apps Script). |
| `snapshot.json` | Saved copy of the fake data, used as a fallback. |
| `vendor/chart.umd.js` | Chart.js 4.4.7 (charts library). |
