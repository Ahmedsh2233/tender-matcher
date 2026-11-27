# Tender Matcher

1. Install Python 3.10+, then run `start.bat` (Windows) or `./start.sh` (Mac/Linux).
2. Open http://127.0.0.1:5000
3. **Manuals library**: click "Add manuals" and upload your ZIP(s) / PDFs / DOCX. Nested ZIPs and Chinese
   file names are handled. Indexing runs once and is cached in `data/`.
   - Optional: "Add reference" = tenders you already filled in before; matching rows are suggested from them.
   - Scanned (image-only) PDFs need OCR: install Tesseract + `pip install pytesseract pypdfium2 pillow`.
4. Upload the tender .xlsx, check the detected columns, click **Analyze & match**.
5. Pick the right product card, review/edit answers (evidence shown per row), then **Export Excel**.

Notes: matching is keyword/TF-IDF based (no cloud, nothing leaves your PC). Low-confidence rows are flagged
and can be highlighted in the export. Export keeps cell formatting; images/charts in the tender may be lost.

## Deploy: GitHub + Render
1. Push this folder to a GitHub repo (do NOT commit manuals - `data/` is git-ignored).
2. Render > New > Blueprint > pick the repo (it reads `render.yaml`). Set `APP_PASSWORD` when asked.
3. Open the Render URL, log in (any username + your password), upload manuals/tenders in the page.
Manuals live on the persistent disk (/var/data), so they survive restarts and redeploys.
