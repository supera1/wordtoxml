# Word → Moodle XML Converter (Web App)

A simple, **stateless** web app that lets users upload a Microsoft Word
(`.docx`) document and download a Moodle-ready quiz `.xml` file. Uploaded
files are processed entirely in memory and are never stored on the server.

Each **table** in the Word document represents **one quiz question**:

| Row | Column 1 (label) | Column 2 (content)        |
| --- | ---------------- | ------------------------- |
| 0   | Type             | e.g. `multichoice`        |
| 1   | Question text    | text and/or image         |
| 2   | Choice A         | text and/or image         |
| 3   | Choice B         | text and/or image         |
| 4   | Choice C         | text and/or image         |
| 5   | Choice D         | text and/or image         |
| 6   | Correct answer   | `A`/`B`/`C`/`D` or `1`–`4` |

Embedded images are converted to Base64 and inlined into the XML using
Moodle's `@@PLUGINFILE@@` mechanism.

## Project structure

```
app.py              # Flask web server (upload + convert + download)
converter.py        # Core .docx -> Moodle XML logic (in-memory, reusable)
templates/index.html# Upload UI
requirements.txt    # Python dependencies
Procfile            # Process definition for gunicorn
render.yaml         # One-click config for Render.com
```

## Run locally

```bash
# 1. (Optional) create a virtual environment
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS / Linux
source .venv/bin/activate

# 2. Install dependencies
pip install -r requirements.txt

# 3. Start the app
python app.py
```

Then open http://localhost:5000 in your browser.

## Deploy to Render.com

1. Push this folder to a GitHub repository.
2. On [Render](https://render.com), click **New +** → **Web Service** and
   connect the repo. Render auto-detects `render.yaml`.
   - **Build command:** `pip install -r requirements.txt`
   - **Start command:** `gunicorn app:app`
3. Click **Create Web Service**. Render builds it and gives you a public
   HTTPS URL.

The `SECRET_KEY` environment variable is generated automatically by Render.
No database is required.

## Notes

- Max upload size is **25 MB** (configurable in `app.py`).
- Only `.docx` files are accepted.
- The original command-line script is preserved as `wordtoxml (1).py`.
