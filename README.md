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

`python smoke_test.py` runs an offline check of the routes and PPT export (no API key needed).
