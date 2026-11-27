"""
Tender Matcher - upload a tender Excel, match every requirement row against your
manuals (and optional previously-filled reference sheets), review the result,
then export the filled Excel.

Run:  python app.py   ->  http://127.0.0.1:5000
"""
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import tempfile
import threading
import uuid
import zipfile
from pathlib import Path

import numpy as np
from flask import Flask, Response, abort, jsonify, request, send_file
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from sklearn.feature_extraction.text import TfidfVectorizer

BASE = Path(__file__).parent
DATA = Path(os.environ.get("DATA_DIR", BASE / "data"))
MAN, REF, TEN, CACHE = (DATA / n for n in ("manuals", "reference", "tenders", "cache"))
for p in (MAN, REF, TEN, CACHE):
    p.mkdir(parents=True, exist_ok=True)

app = Flask(__name__, static_folder="static", static_url_path="")
app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 ** 3

SUPPORTED = {".pdf", ".docx", ".xlsx", ".txt", ".md"}
OCR_WANTED = os.environ.get("OCR", "1") == "1"


def ocr_ready():
    if not OCR_WANTED:
        return False
    try:
        import pytesseract  # noqa
        import pypdfium2  # noqa
        pytesseract.get_tesseract_version()
        return True
    except Exception:
        return False


# --------------------------------------------------------------------------
# Text extraction
# --------------------------------------------------------------------------
def extract_pdf(path):
    with open(path, "rb") as f:
        head = f.read(1024)
    if b"%PDF" not in head:
        return None, "unreadable"
    try:
        from pypdf import PdfReader
        reader = PdfReader(str(path))
        pages = []
        for pg in reader.pages:
            try:
                pages.append(pg.extract_text() or "")
            except Exception:
                pages.append("")
    except Exception:
        return None, "unreadable"
    low = [i for i, t in enumerate(pages) if len(t.strip()) < 30]
    if low and ocr_ready():
        import pypdfium2
        import pytesseract
        try:
            pdf = pypdfium2.PdfDocument(str(path))
            for i in low:
                try:
                    img = pdf[i].render(scale=2.2).to_pil()
                    pages[i] = pytesseract.image_to_string(img, lang="eng")
                except Exception:
                    pass
        except Exception:
            pass
    if sum(len(t.strip()) for t in pages) < 100:
        return pages, "scanned"
    return pages, "ready"


def extract_docx(path):
    with open(path, "rb") as f:
        if f.read(2) != b"PK":
            return None, "unreadable"
    try:
        import docx
        d = docx.Document(str(path))
    except Exception:
        return None, "unreadable"
    lines = [p.text for p in d.paragraphs if p.text.strip()]
    for t in d.tables:
        for row in t.rows:
            cells = []
            for c in row.cells:
                if c.text.strip() and c.text.strip() not in cells:
                    cells.append(c.text.strip())
            if cells:
                lines.append(" | ".join(cells))
    pages = ["\n".join(lines[i:i + 40]) for i in range(0, len(lines), 40)] or [""]
    return pages, ("ready" if lines else "unreadable")


def extract_xlsx(path):
    try:
        wb = load_workbook(str(path), data_only=True, read_only=True)
    except Exception:
        return None, "unreadable"
    pages = []
    for ws in wb.worksheets:
        lines = []
        for row in ws.iter_rows(values_only=True):
            cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
            if cells:
                lines.append(" | ".join(cells))
        pages.append("\n".join(lines))
    return pages, ("ready" if any(pages) else "unreadable")


def extract_text(path):
    return Path(path).read_text(errors="ignore").split("\f"), "ready"


EXTRACT = {".pdf": extract_pdf, ".docx": extract_docx, ".xlsx": extract_xlsx,
           ".txt": extract_text, ".md": extract_text}


def extract_cached(path):
    st = path.stat()
    key = hashlib.sha1(f"{path}|{st.st_size}|{st.st_mtime_ns}|{ocr_ready()}".encode()).hexdigest()
    cf = CACHE / (key + ".json")
    if cf.exists():
        d = json.loads(cf.read_text(encoding="utf-8"))
        return d["pages"], d["status"]
    pages, status = EXTRACT[path.suffix.lower()](path)
    cf.write_text(json.dumps({"pages": pages, "status": status}), encoding="utf-8")
    return pages, status


# --------------------------------------------------------------------------
# Library index
# --------------------------------------------------------------------------
MODEL_RE = re.compile(r"\b[A-Za-z]{1,6}[- ]?\d{1,3}[A-Za-z]{0,3}(?:-\d{1,3}[A-Za-z]{0,3})?\b")
STATE = {"docs": [], "vec": None, "mat": None, "chunks": [], "chunk_doc": np.array([]),
         "busy": False, "progress": "", "dirty": False, "ref": [], "refmat": None}
LOCK = threading.Lock()


def doc_id(rel):
    return hashlib.sha1(rel.encode("utf-8")).hexdigest()[:10]


def build_chunks(pages):
    out = []
    for pi, text in enumerate(pages):
        lines = [l.strip() for l in text.split("\n")
                 if len(l.strip()) > 1 and not re.search(r"\.{5,}", l)]  # drop table-of-contents lines
        for j in range(len(lines)):
            out.append((pi + 1, j, "\n".join(lines[j:j + 3])))
    return out


def model_tokens(name, pages):
    head = " ".join(pages[:3]) if pages else ""
    toks = set()
    for m in MODEL_RE.findall(name + " " + head):
        n = re.sub(r"[^a-z0-9]", "", m.lower())
        if len(n) >= 3 and re.search(r"\d", n) and re.search(r"[a-z]", n):
            toks.add(n)
    return toks


def reindex():
    if STATE["busy"]:
        STATE["dirty"] = True
        return
    STATE["busy"] = True
    threading.Thread(target=_reindex, daemon=True).start()


def _reindex():
    try:
        while True:
            STATE["dirty"] = False
            docs, chunks, cdoc = [], [], []
            files = sorted(p for p in MAN.rglob("*") if p.is_file())
            for n, p in enumerate(files, 1):
                rel = str(p.relative_to(MAN))
                STATE["progress"] = f"Reading {n}/{len(files)}: {p.name[:50]}"
                ext = p.suffix.lower()
                d = {"id": doc_id(rel), "path": rel, "display": p.stem[:90], "status": "unsupported",
                     "pages": 0, "chunks": 0, "title": "", "models": []}
                if ext in EXTRACT:
                    try:
                        pages, status = extract_cached(p)
                    except Exception:
                        pages, status = None, "unreadable"
                    d["status"] = status
                    if pages:
                        d["pages"] = len(pages)
                        first = next((l.strip() for l in (pages[0] or "").split("\n") if len(l.strip()) > 5), "")
                        d["title"] = first[:80]
                        toks = model_tokens(p.stem, pages)
                        d["models"] = sorted(toks)
                        ch = build_chunks(pages)
                        d["chunks"] = len(ch)
                        di = len(docs)
                        for c in ch:
                            chunks.append((di,) + c)
                            cdoc.append(di)
                docs.append(d)
            # distinctive model tokens only (appear in <= ~1/3 of docs)
            df = {}
            for d in docs:
                for t in d["models"]:
                    df[t] = df.get(t, 0) + 1
            lim = max(1, int(len(docs) * 0.34))
            for d in docs:
                d["models"] = [t for t in d["models"] if df[t] <= lim]
            ref = build_reference()
            vec = mat = refmat = None
            texts = [c[3] for c in chunks]
            if texts:
                STATE["progress"] = "Building search index..."
                vec = TfidfVectorizer(stop_words="english", ngram_range=(1, 2), sublinear_tf=True,
                                      token_pattern=r"(?u)\b\w[\w\.\-/]*\w\b|\b\w\b")
                vec.fit(texts + [r["text"] for r in ref])
                mat = vec.transform(texts)
                if ref:
                    refmat = vec.transform([r["text"] for r in ref])
            with LOCK:
                STATE.update(docs=docs, vec=vec, mat=mat, chunks=chunks,
                             chunk_doc=np.array(cdoc), ref=ref, refmat=refmat)
            if not STATE["dirty"]:
                break
    finally:
        STATE["busy"] = False
        STATE["progress"] = ""


# --------------------------------------------------------------------------
# Tender sheet parsing
# --------------------------------------------------------------------------
REQ_KW = ["specification", "requirement", "description", "parameter", "feature", "item",
          "technical", "specs", "required", "characteristic", "detail"]
ANS_KW = ["offered", "bidder", "response", "complian", "remark", "supplier", "proposed", "comply",
          "vendor", "manufacturer", "quoted", "tenderer", "comment", "available"]
NUMRE = re.compile(r"^[\d\.\)\-\s]+$")


def s(v):
    return "" if v is None else str(v).strip()


def sheet_grid(ws):
    return [[s(c) for c in row] for row in ws.iter_rows(values_only=True)]


def detect_sheet(grid):
    ncols = max((len(r) for r in grid), default=0)
    best, hdr = -1, 0
    for i, row in enumerate(grid[:25]):
        filled = [c for c in row if c]
        if len(filled) < 2:
            continue
        kw = sum(1 for c in filled if any(k in c.lower() for k in REQ_KW + ANS_KW))
        sc = len(filled) + 3 * kw
        if sc > best:
            best, hdr = sc, i
    headers = (grid[hdr] if grid else []) + [""] * ncols
    headers = headers[:ncols]

    def avg_len(ci):
        vals = [r[ci] for r in grid[hdr + 1:hdr + 60] if ci < len(r) and r[ci]]
        return sum(len(v) for v in vals) / len(vals) if vals else 0

    req = None
    cands = [ci for ci, h in enumerate(headers) if h and any(k in h.lower() for k in REQ_KW)]
    if cands:
        req = max(cands, key=avg_len)
    elif ncols:
        req = max(range(ncols), key=avg_len)
    ans = -1
    for ci, h in enumerate(headers):
        if ci != req and h and any(k in h.lower() for k in ANS_KW):
            ans = ci
            break
    return {"header_row": hdr, "req_col": req if req is not None else 0, "ans_col": ans,
            "ncols": ncols, "headers": headers}


def parse_rows(grid, hdr, req, ans, sheet=""):
    out = []
    for r in range(hdr + 1, min(len(grid), hdr + 3000)):
        row = grid[r]
        cells = [(ci, v) for ci, v in enumerate(row) if v and ci != ans]
        parts = [v for ci, v in cells if not NUMRE.match(v)]
        if not parts:
            continue
        text = " — ".join(parts)[:700]
        if len(text) < 3:
            continue
        out.append({"sheet": sheet, "row": r + 1, "text": text,
                    "heading": len(cells) == 1 and cells[0][0] != req,
                    "existing": row[ans] if 0 <= ans < len(row) else ""})
    return out


def build_reference():
    pairs = []
    for p in sorted(REF.rglob("*.xlsx")):
        try:
            wb = load_workbook(str(p), data_only=True)
        except Exception:
            continue
        for ws in wb.worksheets:
            grid = sheet_grid(ws)
            if not grid:
                continue
            det = detect_sheet(grid)
            for r in parse_rows(grid, det["header_row"], det["req_col"], det["ans_col"], ws.title):
                if not r["heading"] and len(r["existing"]) > 1:
                    pairs.append({"text": r["text"], "answer": r["existing"], "file": p.stem,
                                  "sheet": ws.title, "row": r["row"]})
    return pairs


# --------------------------------------------------------------------------
# Matching
# --------------------------------------------------------------------------
TOK = re.compile(r"[a-z0-9][a-z0-9\.\-/]*", re.I)


def best_answer(chunk_text, query):
    q = {t.lower() for t in TOK.findall(query) if len(t) > 2}
    lines = chunk_text.split("\n")
    if not lines:
        return ""
    scores = []
    for l in lines:
        toks = {t.lower() for t in TOK.findall(l)}
        scores.append(len(q & toks) / (1 + 0.15 * len(toks)) + (0.3 if re.search(r"\d", l) else 0))
    i = int(np.argmax(scores))
    ans = lines[i]
    if len(ans) < 60 and i + 1 < len(lines):
        ans += " " + lines[i + 1]
    return ans[:300]


def level(score):
    return "high" if score >= 0.42 else "medium" if score >= 0.25 else "low" if score >= 0.12 else "none"


def run_analysis(rows, doc_sel):
    S = STATE
    if S["vec"] is None:
        raise ValueError("The manuals library is empty or still indexing.")
    active = [r for r in rows if not r["heading"]]
    if not active:
        raise ValueError("No requirement rows found in the selected sheets.")
    qm = S["vec"].transform([r["text"] for r in active])
    sims = (qm @ S["mat"].T).toarray()
    cd = S["chunk_doc"]
    docs = S["docs"]
    tender_norm = re.sub(r"[^a-z0-9]", "", " ".join(r["text"] for r in active).lower())
    cands = []
    for di, d in enumerate(docs):
        idx = np.where(cd == di)[0]
        if len(idx) == 0:
            continue
        best = np.sort(sims[:, idx].max(axis=1))[::-1]
        score = float(best[:max(1, int(len(best) * 0.7))].mean())
        hits = [t for t in d["models"] if t in tender_norm]
        bonus = min(0.2, 0.08 * len(hits))
        cands.append({"id": d["id"], "display": d["display"], "title": d["title"], "path": d["path"],
                      "score": round(score + bonus, 4), "base": round(score, 4), "hits": hits})
    cands.sort(key=lambda c: -c["score"])
    if not cands:
        raise ValueError("No readable manuals in the library.")
    top = cands[0]["score"]
    second = cands[1]["score"] if len(cands) > 1 else 0
    clear = top > 0.15 and top >= 1.15 * second

    chosen = doc_sel or cands[0]["id"]
    if chosen == "all":
        mask = np.ones(len(cd), bool)
    else:
        di = next((i for i, d in enumerate(docs) if d["id"] == chosen), None)
        if di is None:
            raise ValueError("Unknown manual selected.")
        mask = cd == di
    idx = np.where(mask)[0]
    refs = S["ref"]
    refsims = (qm @ S["refmat"].T).toarray() if S["refmat"] is not None else None

    out = []
    ai = 0
    for r in rows:
        item = dict(r)
        if r["heading"]:
            item.update(level="heading", score=0, answer="", evidence=[], ref=None, source="")
            out.append(item)
            continue
        sub = sims[ai, idx]
        order = np.argsort(-sub)[:25]
        ev, seen = [], []
        for o in order:
            ci = idx[o]
            di_, pg, ln, text = S["chunks"][ci]
            if any(p == (di_, pg) and abs(ln - l2) < 3 for p, l2 in seen):
                continue
            seen.append(((di_, pg), ln))
            ev.append({"doc": docs[di_]["display"], "page": pg, "text": text, "score": round(float(sub[o]), 3)})
            if len(ev) == 3:
                break
        score = ev[0]["score"] if ev else 0.0
        lv = level(score)
        ans = best_answer(ev[0]["text"], r["text"]) if ev and lv != "none" else ""
        src = f'{ev[0]["doc"][:60]} — p.{ev[0]["page"]}' if ev and lv != "none" else ""
        ref = None
        if refsims is not None:
            j = int(np.argmax(refsims[ai]))
            rs = float(refsims[ai][j])
            if rs >= 0.5:
                ref = {"answer": refs[j]["answer"], "score": round(rs, 3),
                       "source": f'{refs[j]["file"]} / {refs[j]["sheet"]} row {refs[j]["row"]}',
                       "question": refs[j]["text"][:200]}
                if rs >= 0.6 and rs >= score + 0.05:
                    ans, src, lv = ref["answer"], "Reference: " + ref["source"], "high" if rs >= 0.75 else "medium"
                    score = rs
        item.update(level=lv, score=round(score, 3), answer=ans, evidence=ev, ref=ref, source=src)
        out.append(item)
        ai += 1
    return {"candidates": cands[:8], "clear": clear, "chosen": chosen, "rows": out}


# --------------------------------------------------------------------------
# Uploads
# --------------------------------------------------------------------------
BAD = re.compile(r'[<>:"|?*\x00-\x1f]')


def clean_name(n):
    parts = [p for p in re.split(r"[\\/]+", n) if p and p not in (".", "..")]
    res = []
    for p in parts:
        p = BAD.sub("_", p).strip()
        if len(p) > 110:
            stem, ext = os.path.splitext(p)
            p = stem[:100] + ext
        res.append(p)
    return "/".join(res) or "file"


def fix_zip_name(info):
    if info.flag_bits & 0x800:
        return info.filename
    try:
        return info.filename.encode("cp437").decode("gbk")
    except Exception:
        return info.filename


def ingest_zip(zf, dest, prefix, skipped):
    for info in zf.infolist():
        if info.is_dir():
            continue
        name = clean_name(prefix + fix_zip_name(info))
        ext = os.path.splitext(name)[1].lower()
        if ext == ".zip":
            try:
                ingest_zip(zipfile.ZipFile(io.BytesIO(zf.read(info))), dest, name[:-4] + "/", skipped)
            except Exception:
                skipped.append(name)
        elif ext in SUPPORTED:
            target = dest / name
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info) as src, open(target, "wb") as out:
                shutil.copyfileobj(src, out)
        else:
            skipped.append(name)


@app.before_request
def basic_auth():
    pw = os.environ.get("APP_PASSWORD")
    if not pw:
        return None
    a = request.authorization
    if a and a.password == pw:
        return None
    return Response("Login required", 401, {"WWW-Authenticate": 'Basic realm="Tender Matcher"'})


@app.route("/")
def home():
    return app.send_static_file("index.html")


@app.get("/api/library")
def api_library():
    return jsonify(busy=STATE["busy"], progress=STATE["progress"], ocr=ocr_ready(),
                   docs=STATE["docs"], reference=len(STATE["ref"]))


@app.post("/api/library/upload")
def api_upload():
    kind = request.form.get("kind", "manual")
    dest = REF if kind == "reference" else MAN
    skipped = []
    for f in request.files.getlist("files"):
        name = clean_name(f.filename or "file")
        ext = os.path.splitext(name)[1].lower()
        if ext == ".zip":
            ingest_zip(zipfile.ZipFile(f.stream), dest, "", skipped)
        elif ext in SUPPORTED:
            t = dest / name
            t.parent.mkdir(parents=True, exist_ok=True)
            f.save(t)
        else:
            skipped.append(name)
    reindex()
    return jsonify(ok=True, skipped=skipped)


@app.delete("/api/library/<did>")
def api_delete(did):
    d = next((d for d in STATE["docs"] if d["id"] == did), None)
    if not d:
        abort(404)
    (MAN / d["path"]).unlink(missing_ok=True)
    reindex()
    return jsonify(ok=True)


TENDERS = {}


def to_xlsx(path):
    if path.suffix.lower() == ".xlsx":
        return path
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise ValueError("Please save the tender as .xlsx (old .xls needs LibreOffice to convert).")
    outdir = tempfile.mkdtemp()
    subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", outdir, str(path)],
                   check=True, capture_output=True, timeout=120)
    res = Path(outdir) / (path.stem + ".xlsx")
    new = path.with_suffix(".xlsx")
    shutil.copy(res, new)
    return new


@app.post("/api/tender/parse")
def api_tender_parse():
    f = request.files.get("file")
    if not f:
        return jsonify(error="No file"), 400
    tid = uuid.uuid4().hex[:12]
    ext = os.path.splitext(f.filename)[1].lower() or ".xlsx"
    raw = TEN / f"{tid}{ext}"
    f.save(raw)
    try:
        path = to_xlsx(raw)
        wb = load_workbook(str(path), data_only=True)
    except Exception as e:
        return jsonify(error=str(e) if isinstance(e, ValueError) else "Could not open this Excel file."), 400
    grids, sheets = {}, []
    for ws in wb.worksheets:
        grid = sheet_grid(ws)
        if not any(any(r) for r in grid):
            continue
        grids[ws.title] = grid
        det = detect_sheet(grid)
        rows = parse_rows(grid, det["header_row"], det["req_col"], det["ans_col"], ws.title)
        sheets.append({"name": ws.title, "header_row": det["header_row"] + 1, "req_col": det["req_col"],
                       "ans_col": det["ans_col"], "ncols": det["ncols"], "headers": det["headers"],
                       "nrows": sum(1 for r in rows if not r["heading"])})
    TENDERS[tid] = {"path": str(path), "name": f.filename, "grids": grids}
    return jsonify(id=tid, name=f.filename, sheets=sheets)


@app.get("/api/tender/<tid>/headers")
def api_headers(tid):
    T = TENDERS.get(tid) or abort(404)
    grid = T["grids"].get(request.args.get("sheet"), [])
    r = int(request.args.get("row", 1)) - 1
    ncols = max((len(x) for x in grid), default=0)
    h = (grid[r] if 0 <= r < len(grid) else []) + [""] * ncols
    return jsonify(headers=h[:ncols])


@app.post("/api/tender/<tid>/analyze")
def api_analyze(tid):
    T = TENDERS.get(tid)
    if not T:
        return jsonify(error="Session expired - please upload the tender again."), 410
    body = request.get_json()
    rows = []
    for name, c in body["sheets"].items():
        if not c.get("enabled", True) or name not in T["grids"]:
            continue
        rows += parse_rows(T["grids"][name], int(c["header_row"]) - 1, int(c["req_col"]), int(c["ans_col"]), name)
    try:
        res = run_analysis(rows, body.get("doc"))
    except ValueError as e:
        return jsonify(error=str(e)), 400
    return jsonify(res)


@app.post("/api/tender/<tid>/export")
def api_export(tid):
    T = TENDERS.get(tid)
    if not T:
        return jsonify(error="Session expired - please upload the tender again."), 410
    body = request.get_json()
    wb = load_workbook(T["path"])
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for name, c in body["sheets"].items():
        if name not in wb.sheetnames or not c.get("enabled", True):
            continue
        ws = wb[name]
        hdr = int(c["header_row"])
        col = int(c["ans_col"]) + 1
        if col <= 0:
            col = ws.max_column + 1
            ws.cell(hdr, col, body.get("header_text") or "Offered specification (Runyes)").font = Font(bold=True)
            ws.column_dimensions[get_column_letter(col)].width = 50
        scol = None
        if body.get("source_col"):
            scol = col + 1 if col + 1 > ws.max_column else ws.max_column + 1
            ws.cell(hdr, scol, "Source (manual / page)").font = Font(bold=True)
            ws.column_dimensions[get_column_letter(scol)].width = 40
        for r in c["rows"]:
            if not r.get("include", True) or not r.get("answer"):
                continue
            cell = ws.cell(int(r["row"]), col)
            if cell.value not in (None, "") and not body.get("overwrite"):
                continue
            cell.value = r["answer"]
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if body.get("highlight") and r.get("level") in ("low", "none", "medium"):
                cell.fill = yellow
            if scol:
                sc = ws.cell(int(r["row"]), scol, r.get("source", ""))
                sc.alignment = Alignment(wrap_text=True, vertical="top")
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    stem = os.path.splitext(T["name"])[0]
    return send_file(buf, as_attachment=True, download_name=f"{stem}_filled.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


reindex()  # also runs under gunicorn

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0" if os.environ.get("PORT") else "127.0.0.1", port=port, debug=False)
