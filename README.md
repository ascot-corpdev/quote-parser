# Quote letter parser (browser version)

Builds the D&O Summary of Underlying Coverages workbook from quote / binder letters (PDF).
The Python parser runs inside the browser with Pyodide: letters are read on the user's computer and never uploaded.

## Publish on GitHub Pages
1. GitHub > New repository (e.g. `quote-parser`). Free accounts need it Public; the code is visible, the letters never are.
2. Add file > Upload files > drag in everything from this folder (including the `pyodide` and `wheels` folders) > Commit.
3. Settings > Pages > Source: Deploy from a branch > `main` / `(root)` > Save.
4. After a minute the site is at `https://<your-user>.github.io/quote-parser/`.

## Update the parser
Replace `quote_parser.py` (Add file > Upload files, or edit in the browser) and commit. Users get it on their next page load.

## Run without GitHub
From an Anaconda Prompt in this folder: `python -m http.server 8000`, then open http://localhost:8000.
(Opening index.html directly from disk doesn't work: browsers block the background worker on file://.)

## Contents
- index.html, worker.js: the page and the background worker that runs Python
- quote_parser.py: the parser (same code as the notebook / AWS versions); web_runner.py: glue
- pyodide/: Python 3.13 for the browser (Pyodide 0.29.5) plus cryptography, charset-normalizer, python-dateutil
- wheels/: pdfplumber, pdfminer.six, openpyxl, et_xmlfile
