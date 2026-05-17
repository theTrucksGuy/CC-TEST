# TRAQ PnL Engine

Truck-wise profitability dashboard built from the monthly `PROFIT & LOSS DASHBOARD.xlsx` export.

## What's inside

| File | Purpose |
|---|---|
| `index.html` | The dashboard. Open directly in a browser. |
| `data.js` | Parsed P&L data as `window.PNL_DATA` — loaded by `index.html` via `<script src>`. |
| `pnl-data.json` | Same data in JSON form (for inspection / other consumers). |
| `parse.js` | Reads the Excel file and regenerates `data.js` + `pnl-data.json`. |
| `inspect.js` | Diagnostic script for peeking at the Excel structure. |
| `PROFIT & LOSS DASHBOARD.xlsx` | The source workbook. |

## Run it

```bash
# Refresh the data after a new monthly Excel is dropped in:
node parse.js

# Open the dashboard:
start index.html        # (Windows)
```

The dashboard works on a plain `file://` open — no dev server needed — because data is loaded via a `<script>` tag, not `fetch`.

## Cloud Sync (Google Sheets)

The dashboard can also pull data **live** from your Google Sheet instead of reparsing the Excel locally.

### One-time setup

1. Open your P&L workbook in Google Sheets.
2. **Extensions → Apps Script**. Replace the boilerplate with the contents of `apps-script/Code.gs`.
3. The `CONFIG` block at the top is pre-filled with your sheet ID + gid. Update `period` for the current month.
4. Save. From the dropdown above the editor, pick `testFetch` and click **Run** — Google will ask for permissions. Approve. Check the log shows truck count + billing totals.
5. **Deploy → New deployment → Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone** (or "Anyone with Google account" if you want auth)
6. Copy the resulting `…/exec` URL.

### Using it

1. Open the dashboard → click **☁ Cloud Sync** (top right).
2. Paste the `/exec` URL → click **⚡ Test connection** to verify, then **⬇ Fetch live data**.
3. The URL is saved in `localStorage` so you only paste it once per browser.

### Troubleshooting

- After editing `CONFIG.period` or any logic in `Code.gs`, you must **redeploy** (new version) OR use the dropdown next to your deployment → "Manage deployments" → edit → "New version" to publish changes.
- If `?action=peek` returns an unexpected layout, the sheet structure has shifted — share the peek output and I'll adjust the column mapping.

## Updating for next month (Excel route)

1. Replace `PROFIT & LOSS DASHBOARD.xlsx` with the new monthly export.
2. If the sheet name is different from `P&L Data`, edit `parse.js` line `const ws = wb.Sheets['P&L Data'];`.
3. Update the period label in `parse.js` (`period: 'April 2026'`).
4. Run `node parse.js` → reload the dashboard.

## What it shows

- **Fleet P&L cascade** — billing → operating expense → operating profit → EMI/paper → net earnings.
- **6 KPI cards** — fleet size, billing, expense, operating profit, net earnings, profitable vs loss-making count.
- **Top 15 / Bottom 15 trucks** — by net earnings, click a bar to drill in.
- **Expense breakdown donut** — where the money goes (diesel, driver, fastag, tyre, etc.).
- **Profit distribution histogram** — trucks grouped by net earnings band.
- **Series performance** — net earnings rolled up by registration series.
- **Revenue vs Expense scatter** — each dot is a truck, green if profitable.
- **Sortable, filterable, searchable ledger** of all 276 trucks.
- **Per-truck drill-down modal** — full P&L line items + expense composition.
- **CSV export** of the entire fleet.

## Key insight from April 2026

Operating profit looks healthy at **₹2.34 Cr (35% margin)** — but after EMI and paper expenses are deducted, **net earnings collapse to ₹1.36 Lakh** across the whole fleet. 137 of 276 trucks are net loss-making this month, and 12 are idle. The fleet is essentially break-even at the bottom line, so the leverage is in those bottom-15 trucks.
