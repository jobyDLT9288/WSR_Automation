# WSR Automation

Flask app that builds a Weekly Status Report PowerPoint slide by slide, with Claude helping on each slide.

## Getting started
Double-click **`Start WSR.bat`**. On a fresh clone it sets everything up (checks Python, creates `.venv`, installs `requirements.txt`, asks once for your Claude key / gateway and tests it, offers a Desktop icon) and then starts the app and opens your browser. Later starts are one double-click; new packages after a `git pull` are installed automatically. `Change WSR settings.bat` re-enters the key. `python run_app.py` does the same from a terminal (`--port`, `--no-browser`); `python app.py` is the auto-reloading development server.

## Setup by hand
```powershell
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
```
Create a `.env` file next to `app.py`:
```
ANTHROPIC_API_KEY=your-key
# CLAUDE_MODEL=claude-opus-5-5   (optional)
```
Run: `.\.venv\Scripts\python app.py` → http://127.0.0.1:5000

## How it works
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
- **Template**: refresh a pre-built deck. (1) Pick a template; Claude reads it and lists, slide by slide, what data it holds (saved in `ppt_templates/_analysis/` as `<name>.pptx.analysis.json`, re-done if the template file changes; git-ignored, so it stays on your machine). (2) Upload the period's data (Excel/CSV/Word/PDF/text) plus the reporting period. Exact counts and totals are computed in code and given to Claude. (3) Claude proposes new values for the data-driven text, chart data and table rows; you review old vs new, edit or keep originals, then download. Values are written into the template's own shapes, so fonts, colours, positions and chart styling are unchanged. Items Claude found no data for keep last period's value and are flagged. Slides are never added or removed; tables can't grow past the content below them; pictures and speaker notes are untouched.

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
