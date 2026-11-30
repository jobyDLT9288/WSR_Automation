# WSR Automation

Flask app that builds a Weekly Status Report PowerPoint slide by slide, with Claude helping on each slide.

## Setup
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
- **Template**: refresh a pre-built deck. (1) Pick a template; Claude reads it and lists, slide by slide, what data it holds (saved next to the template as `<name>.pptx.analysis.json`, re-done if the file changes; git-ignored, so it stays on your machine). (2) Upload the period's data (Excel/CSV/Word/PDF/text) plus the reporting period. Exact counts and totals are computed in code and given to Claude. (3) Claude proposes new values for the data-driven text, chart data and table rows; you review old vs new, edit or keep originals, then download. Values are written into the template's own shapes, so fonts, colours, positions and chart styling are unchanged. Items Claude found no data for keep last period's value and are flagged. Slides are never added or removed; tables can't grow past the content below them; pictures and speaker notes are untouched.

`python smoke_test.py` runs an offline check of the routes and PPT export (no API key needed).
