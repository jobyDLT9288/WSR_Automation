# WSR Automation

Flask app that builds a Weekly Status Report PowerPoint slide by slide, with Claude helping on each slide.

## Quick start
**Double-click `Start WSR.bat`.** That's the whole thing — it works from a completely fresh `git clone` with nothing else installed. The only prerequisite is **Python 3.10 or newer** on the machine (get it from [python.org](https://www.python.org/downloads/) and tick *Add python.exe to PATH*; the batch file tells you if it's missing).

### How to launch it, step by step
1. **Get the project onto your computer** — either `git clone` the repo, or download/unzip it — anywhere you like.
2. **Open that folder** (`WSR_Automation`) in File Explorer.
3. **Double-click `Start WSR.bat`** (the file named *Start WSR*, type "Windows Batch File"). A black terminal window opens — that's normal, leave it open.
   - If Windows shows a blue *"Windows protected your PC"* / unrecognized-app warning (SmartScreen, because the file isn't signed), click **More info**, then **Run anyway**. This only happens once per file.
4. **The first time only**, the window asks you a few questions (see the numbered steps below) — answer them, pasting your Claude key when asked. Nothing is sent anywhere except straight to Anthropic/your gateway.
5. Your **browser opens automatically** to `http://127.0.0.1:5000` — the app is now running.
6. To stop the app, close that black terminal window (or press `Ctrl+C` inside it). To use it again later, just double-click the **WSR Automation** Desktop icon it created, or `Start WSR.bat` again — no more questions, it goes straight to opening the browser.

The first time, `Start WSR.bat` sets everything up on its own:
1. Creates the project's private `.venv` environment.
2. Installs everything in `requirements.txt` (needs internet; a minute or so).
3. Asks **once** for how to reach Claude — either an Anthropic key (`sk-ant-...`), or a company gateway address + key + model name. The key is hidden as you type and saved to a private `.env` file next to `app.py` (never uploaded to GitHub).
4. Offers to send one tiny test request so you know straight away if the key/gateway works, and lets you re-enter it if not.
5. Offers to put a **WSR Automation** icon on your Desktop.
6. Starts the app and opens it in your browser at **http://127.0.0.1:5000**.

After that, every start is just the one double-click (on the icon or on `Start WSR.bat` again) — it skips straight to step 6. If a later `git pull` adds a new package to `requirements.txt`, it's installed automatically on the next start.

| To... | Do this |
|---|---|
| Start the app day-to-day | Double-click the **WSR Automation** Desktop icon, or `Start WSR.bat` |
| Change the key / gateway / model | Double-click **`Change WSR settings.bat`**, then restart the app |
| Start from a terminal | `.\.venv\Scripts\python run_app.py` (flags: `--port 8080`, `--no-browser`) |
| Run the auto-reloading dev server instead | `.\.venv\Scripts\python app.py` |
| Full walkthrough, troubleshooting, FAQ | Click **? Help** in the app's top-right corner, or open `/help` |

### Setup by hand (if you'd rather not use the batch file)
```powershell
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
```
Create a `.env` file next to `app.py` — one setting per line, no quotes, no spaces around `=`:
```
ANTHROPIC_API_KEY=your-key
# ANTHROPIC_BASE_URL=https://your-gateway-address   (only if using a company gateway)
# CLAUDE_MODEL=claude-opus-5-5                       (optional; default shown)
```
Run: `.\.venv\Scripts\python app.py` → http://127.0.0.1:5000

## How it works
*(The in-app **Help** page — click **? Help** top-right, or visit `/help` — covers all of this with more detail, screenshots-in-words, and troubleshooting.)*

- Per slide: enter data (or import txt/csv/docx/xlsx/pdf) → add images + descriptions → **Compile with Claude** → refine in the chat → **accept**.
- **Next** swipes to a fresh slide. **Finish** (or the last dot) opens template selection and export.
- Templates: drop approved `.pptx` files in `ppt_templates/` (a plain `default.pptx` is created if empty). Layouts named "Title and Content" are used when present.
- Storage: one report per day in `data/YYYY-MM-DD.json`, images in `uploads/YYYY-MM-DD/`. Reopening the app on the same day resumes that report.
- Comparison: each compile sends Claude the same slide (matched by title, else position) from the most recent earlier day, so it writes change-vs-last-report bullets.
- Only accepted slides are exported.
- Style reference (per slide, optional): upload a picture of a slide whose look you want. Claude reads its layout, colours, bullet style and title alignment, and only that slide is built that way (the template's footer, page number and branding are kept). Layout and bullet style can be changed from the dropdowns. Fonts and illustrations in the picture are not reproduced.

## Two modes
At the start you choose how to work:
- **Semi-automatic**: the slide-by-slide flow above.
- **Template**: refresh a pre-built deck. (1) Pick a template; Claude reads it and lists, slide by slide, what data it holds (saved in `ppt_templates/_analysis/` as `<name>.pptx.analysis.json`, re-done if the template file changes; git-ignored, so it stays on your machine). (2) Upload the period's data (Excel/CSV/Word/PDF/text) plus the reporting period. Exact counts and totals are computed in code and given to Claude. (3) Claude proposes new values for the data-driven text, chart data and table rows; you review old vs new, edit or keep originals, then download. Values are written into the template's own shapes, so fonts, colours, positions and chart styling are unchanged. Items Claude found no data for keep last period's value and are flagged. Existing slides are only removed or added if you ask (see *Customising the deck* below); tables can't grow past the content below them; pictures and speaker notes are untouched.

**Customising the deck (Template mode).** Once a template is analysed, each slide has a **Remove** button (it is left out of the output and isn't sent to Claude). **＋ Add a new slide** takes a heading, a plain-words description of what the slide should show, a chart type (Auto, Bar, Horizontal bar, Stacked, Line, Area, Pie, Doughnut or none) and where it goes. Claude plans queries from the description (which sheet and columns, count/sum/average, filters, per day/week/month); **the program runs them exactly**, then Claude writes the headline and bullets from the computed tables, so the text can't disagree with the chart. New slides copy the template's own header, footer, colours and chart palette. In the review you can edit the text, switch the chart type (no Claude call), see how each number was calculated, and rebuild a slide. A new slide is always built, even if the data is thin: it shows whatever the data does contain, and with no relevant data at all it is a clean outline of the topic (labels only, no numbers, nothing invented). Nothing about missing data is written on a slide; instead the review labels each one "Partial data" or "No data available", explains why, and lists them in its "Please check" box. Page numbers are renumbered. Limits: charts of more than 15 categories aren't drawn (use the top N), and a template needs either title/body layouts or the header/footer shapes a designed deck like the WTA report has.

## Weekly data feed workbook
`Data_Feed_Templates/WSR_Data_Feed_Template.xlsx` is the file to pass around each week (the Template-mode upload step also links to it). Its tabs, in order:

1. **`Index`**: sheet 1 lists every sheet and what it holds (sheet no. | sheet name | what it contains | notes for the generator). The app reads it first, so Claude knows what each sheet is before it works out the numbers, and the upload screen warns if the Index and the real sheets disagree (a sheet nobody described, or a listed sheet that isn't there). Put anything that helps read a sheet in *Notes for the generator* (e.g. which date column is the resolved date); Claude follows those notes.
2. **One sheet per data source**: `Incidents`, `Change Requests`, `Service Requests`, `Vulnerabilities`. Paste the raw export at A1 including its header row (pasting below the one-line hint works too). There are no fixed columns and no summary tables: KPIs, trends, breakdowns and ageing are worked out from the raw rows (the app computes exact per-day and per-week counts of date columns).
3. **`Report_Info`** (period, preparer) and **`Notes`** (change restrictions, KT status, next steps): only what is in no export.
4. **`README`** (last tab): how to fill the file. Never read as data, like the Index.

A new data source = add a sheet, paste the export, add one row to the Index. Empty sheets mean "no data this week". To change the starter sheets, edit `SOURCES` in `make_data_feed_template.py` and run `python make_data_feed_template.py` (close the file in Excel first). Any other workbook in `Data_Feed_Templates/` also appears in the download link.

**Instructions on the slide analysis.** In Template mode, every figure in the analysed template has an optional *Your instruction* box (e.g. "Resolved by WTA = State is Resolved and Assignment Group contains WTA"). The fill step is given the analysis' description of what each figure needs plus your instruction, which it must follow exactly. Instructions are kept when you re-analyse.

`python smoke_test.py` runs an offline check of the routes and PPT export (no API key needed).
