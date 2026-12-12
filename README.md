# 👛 Our Expenses

A household expense tracker for Mas Ammar & Adek Maulia, built on **Google Apps Script** with **Google Sheets** as the database and **Gemini** for the AI features.

- **📝 Input Pengeluaran**: date, name, category, description and amount, saved straight into the sheet (Week & Month are filled by formulas).
- **✨ Catat Cepat**: type "bakso 25rb kemarin adek" and the form fills itself. Works offline with a built-in parser; uses Gemini when a key is set.
- **👛 Tanya Dompet AI**: ask about the filtered spending in a Santai, 🌶️ Pedas or 🧘 Bijak tone.
- **📊 Dashboard**: summary cards, category donut, Mas vs Adek bar chart, searchable transaction table, filters by month, week, name and category.

## Project structure

```
.
├── src/                    # everything here is pushed to Apps Script
│   ├── Code.gs             # server: sheet read/write, validation, Gemini calls
│   ├── Index.html          # web app UI (custom CSS + Chart.js)
│   └── appsscript.json     # manifest: time zone, scopes, web app settings
├── scripts/check.mjs       # syntax check run before every push
├── .github/workflows/      # CI: check on every push, optional auto-deploy
├── .clasp.json             # links this repo to the Apps Script project
└── package.json            # npm scripts wrapping clasp
```

## One-time setup

1. **Install** [Node.js 18+](https://nodejs.org) and [Git](https://git-scm.com).
2. **Turn on the Apps Script API** for your Google account: <https://script.google.com/home/usersettings> → *Google Apps Script API* → **On**.
3. **Clone and install**
   ```bash
   git clone https://github.com/<your-username>/our-expenses.git
   cd our-expenses
   npm install
   npx clasp login          # opens a browser; sign in with the account that owns the script
   ```
4. **Gemini key** (optional, for AI): in the Apps Script editor go to **Project Settings → Script properties** and add
   - `GEMINI_API_KEY`: free key from <https://aistudio.google.com/apikey>
   - `GEMINI_MODEL` (optional): defaults to `gemini-3.5-flash-lite`

   The key lives only in Script properties. It is never in this repo.

## Everyday workflow

| Task | Command |
|---|---|
| Check code for syntax errors | `npm run check` |
| Send local code to Apps Script | `npm run push` |
| Get changes made in the online editor | `npm run pull` |
| Open the project in the browser | `npm run open` |

After `npm run push`, the code in the editor is updated, but the **live web app link keeps the old version** until you deploy:

- **By hand:** Apps Script editor → **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy**.
- **From the terminal:** `DEPLOYMENT_ID=<your id> npm run deploy` (find the ID in *Manage deployments*).

> ⚠️ Pick one place to edit. If you change code in the online editor, run `npm run pull` before editing locally, or `npm run push` will overwrite the online changes.

## Auto-deploy with GitHub Actions (optional)

Every push to `main` runs `scripts/check.mjs`. To also push and deploy automatically:

1. Log in once on your computer with `npx clasp login`. This creates `~/.clasprc.json` (Windows: `C:\Users\<you>\.clasprc.json`).
2. In GitHub: **Settings → Secrets and variables → Actions → New repository secret**
   - `CLASPRC_JSON`: the full contents of `.clasprc.json`
   - `DEPLOYMENT_ID`: your web app deployment ID (optional; without it the code is pushed but not deployed)
3. Push to `main`. Watch it run under the **Actions** tab.

> 🔒 `.clasprc.json` is a login token for your Google account. Store it only as a GitHub secret. `.gitignore` keeps it out of commits.

## Configuration

Edit the `CONFIG` block at the top of `src/Code.gs`:

| Setting | What it does |
|---|---|
| `SPREADSHEET_ID` | The "Our Expenses" spreadsheet |
| `SHEET_NAME` | Fixed tab name; leave `''` to auto-pick the "Pengeluaran" tab with the most entries |
| `USE_MINGGU_5` | `false` = days 22–31 are Minggu 4 (matches the sheet formula) |

Web app access is set in `src/appsscript.json`: it runs **as the person using it**, for **anyone signed in to Google**. In practice only people who can edit the spreadsheet can use it.

## Sheet layout

Columns A–G of the expenses tab: `Tanggal | Week | Month | Nama | Kategori | Keterangan | Nominal (Rp)`.
Name and category dropdowns come from the sheet's data validation on columns D and E, so add new people or categories in the sheet.
