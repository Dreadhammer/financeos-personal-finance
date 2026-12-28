# FinanceOS Personal Finance Dashboard

A separate React + Express application for the Personal Finance Database Google Sheet. It does not connect to or modify the existing Expense Tracker Render service.

## Architecture

- React + Vite + TypeScript frontend.
- Express server handles login, sessions and all calls to Apps Script.
- Google Apps Script remains the calculation/data layer and Google Sheets remains the source of truth.
- Apps Script shared secret is stored only in Render environment variables and is never sent to the browser.
- No database, cron service or background worker is required.

## Local setup

1. Install Node.js 20 or newer.
2. Extract this ZIP and open the extracted folder in VS Code.
3. Run `npm install`.
4. Copy `.env.example` to `.env` and populate the four values below.
5. Run `npm run dev` and open `http://localhost:5173`.

Required environment variables:

- `APPS_SCRIPT_URL`: deployed Apps Script Web App URL ending in `/exec`.
- `PF_API_SECRET`: same value as Apps Script Project Settings > Script Properties > `PF_API_SECRET`.
- `DASHBOARD_PASSWORD`: password used to sign in to FinanceOS.
- `SESSION_SECRET`: random secret of at least 32 characters.

## Apps Script update required

The included `AppsScript-Code.gs` is the current full backend file plus the `goals` read-only API action. Before deploying the dashboard, back up the existing Apps Script `Code.gs`, replace it with this file, confirm the `PF_API_SECRET` script property is set, and deploy a **new version** of the existing Web App deployment. Keep Execute as **Me**. Access must allow the Render server to reach the web app; the shared token is checked by `doPost`.

The API supports `dashboard`, `cashFlow`, `expenses`, `investments`, `netWorthHistory`, `loans`, and `goals`. The `Goals` action reads the `Goals` tab. If the tab is missing, that page will return an API error until the sheet tab is created.

## Render deployment

Create a **new Web Service** connected to the dedicated dashboard repository. Do not change the Expense Tracker service.

- Build command: `npm install --include=dev && npm run build`
- Start command: `npm run start`
- Environment: Node
- Add the four required variables from `.env.example` and set `NODE_ENV=production`.

The dashboard uses an in-memory Express session store. Sessions are cleared when the service restarts or redeploys. This is acceptable for a single private dashboard and avoids introducing a paid database. Use a persistent session store only if multi-instance scaling is later required.

## Current scope

- Overview: net worth, total assets/liabilities, financial asset allocation excluding vehicles/personal-use assets, cash flow and liabilities.
- Cash Flow: actual salary-cycle transaction totals from the Apps Script calculation.
- Investments: mutual fund portfolio, performance, holdings and SIP register.
- Loans: liability register and loan schedule.
- Expenses: consumption, category, budget and top transaction views.
- Net Worth: financial versus personal-use asset separation and historical net-worth chart.
- Financial Goals: reads the Goals tab.

## Important limitations

- The dashboard displays source data returned by the existing Apps Script functions; it does not create live stock quotes or intraday NAVs.
- Existing `getDashboardData()` calls the existing net-worth calculation. Review its side effects before increasing refresh frequency.
- API and UI must be tested against the actual deployed Apps Script URL and live sheet before treating the deployment as production-ready.
- The project build could not be completed in this execution environment because package installation timed out. Run `npm install --include=dev && npm run build` locally or let Render run the configured build before deploying. Do not treat the ZIP as a verified production build until that passes.
