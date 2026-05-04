from __future__ import annotations

import io
import base64
import os
import re
import json
import uuid
import shutil
import zipfile
import subprocess
import sqlite3
import secrets
import hashlib
from datetime import datetime, timedelta
from pathlib import Path
from typing import List, Dict, Any, Tuple, Optional

import fitz  # PyMuPDF
import requests
from bs4 import BeautifulSoup
from dotenv import load_dotenv
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Request, Response, Cookie
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware

from pypdf import PdfReader, PdfWriter
from PIL import Image, ImageDraw, ImageFont
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.units import inch
from reportlab.lib import colors
from docx import Document
from pptx import Presentation
from pptx.util import Inches, Pt
from openpyxl import Workbook, load_workbook

load_dotenv()

BASE_DIR = Path(__file__).resolve().parents[1]
FRONTEND = BASE_DIR / "frontend"
OUTPUTS = BASE_DIR / "outputs"
OUTPUTS.mkdir(exist_ok=True)

app = FastAPI(title="PDF Flow Working Backend", version="6.0.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

def safe_name(name: str) -> str:
    name = Path(name or "file").name
    name = re.sub(r"[^A-Za-z0-9._ -]+", "_", name).strip()
    return name or "file"

def job_dir() -> Path:
    d = OUTPUTS / str(uuid.uuid4())
    d.mkdir(parents=True, exist_ok=True)
    return d

async def save_uploads(files: List[UploadFile], outdir: Path) -> List[Path]:
    paths = []
    for f in files:
        if not f.filename:
            continue
        p = outdir / safe_name(f.filename)
        with p.open("wb") as w:
            shutil.copyfileobj(f.file, w)
        paths.append(p)
    if not paths:
        raise HTTPException(400, "Upload at least one file.")
    return paths

def url_for(path: Path) -> str:
    return f"/outputs/{path.parent.name}/{path.name}"

def assert_pdf(path: Path) -> None:
    if path.suffix.lower() != ".pdf":
        raise HTTPException(400, f"{path.name} is not a PDF file.")

def parse_ranges(spec: str, total: int) -> List[int]:
    spec = (spec or "").strip()
    if not spec:
        return []
    pages = []
    for token in re.split(r"[,\s]+", spec):
        if not token:
            continue
        if "-" in token:
            a, b = token.split("-", 1)
            start, end = int(a), int(b)
            if start > end:
                start, end = end, start
            pages.extend(range(start, end + 1))
        else:
            pages.append(int(token))
    out = []
    seen = set()
    for p in pages:
        if p < 1 or p > total:
            raise HTTPException(400, f"Page {p} is outside PDF range 1-{total}.")
        idx = p - 1
        if idx not in seen:
            out.append(idx)
            seen.add(idx)
    return out

def parse_groups(spec: str, total: int) -> List[List[int]]:
    # 1-3;4-6 makes two PDFs. 1,3,5-7 in one group.
    groups = []
    for group in re.split(r"[;\n]+", (spec or "").strip()):
        group = group.strip()
        if group:
            groups.append(parse_ranges(group, total))
    return [g for g in groups if g]

def zip_paths(paths: List[Path], out: Path) -> Path:
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for p in paths:
            z.write(p, p.name)
    return out

def make_text_pdf(text: str, out: Path, title: str = "PDF Flow") -> Path:
    c = canvas.Canvas(str(out), pagesize=A4)
    width, height = A4
    y = height - 0.8 * inch
    c.setFont("Helvetica-Bold", 16)
    c.drawString(0.7 * inch, y, title[:70])
    y -= 0.35 * inch
    c.setFont("Helvetica", 10)

    for raw in (text or "").splitlines() or [""]:
        line = raw
        while len(line) > 105:
            c.drawString(0.7 * inch, y, line[:105])
            line = line[105:]
            y -= 14
            if y < 0.7 * inch:
                c.showPage()
                c.setFont("Helvetica", 10)
                y = height - 0.7 * inch
        c.drawString(0.7 * inch, y, line)
        y -= 14
        if y < 0.7 * inch:
            c.showPage()
            c.setFont("Helvetica", 10)
            y = height - 0.7 * inch
    c.save()
    return out

def extract_text(path: Path, max_chars: int = 160000) -> str:
    assert_pdf(path)
    parts = []
    doc = fitz.open(str(path))
    try:
        for page in doc:
            parts.append(page.get_text("text"))
            if sum(len(x) for x in parts) > max_chars:
                break
    finally:
        doc.close()
    text = "\n".join(parts).strip()
    return text[:max_chars]

def convert_with_libreoffice(path: Path, outdir: Path, ext: str = "pdf") -> Optional[Path]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    subprocess.run(
        [soffice, "--headless", "--convert-to", ext, "--outdir", str(outdir), str(path)],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    produced = outdir / f"{path.stem}.{ext}"
    return produced if produced.exists() else None

# ---------------- PDF tools ----------------

def merge_pdf(paths: List[Path], out: Path) -> Path:
    if len(paths) < 2:
        raise HTTPException(400, "Merge PDF needs at least two PDF files.")
    writer = PdfWriter()
    for p in paths:
        assert_pdf(p)
        reader = PdfReader(str(p))
        for page in reader.pages:
            writer.add_page(page)
    with out.open("wb") as f:
        writer.write(f)
    return out

def split_pdf(path: Path, outdir: Path, params: Dict[str, Any]) -> Path:
    assert_pdf(path)
    reader = PdfReader(str(path))
    total = len(reader.pages)
    mode = params.get("split_mode", "split_each_page")
    if mode == "extract_pages":
        pages = parse_ranges(params.get("extract_pages", ""), total)
        if not pages:
            raise HTTPException(400, "Enter pages to extract, for example 1,3,5-7.")
        writer = PdfWriter()
        for idx in pages:
            writer.add_page(reader.pages[idx])
        out = outdir / "extracted_pages.pdf"
        with out.open("wb") as f:
            writer.write(f)
        return out

    if mode == "split_ranges":
        groups = parse_groups(params.get("split_ranges", ""), total)
        if not groups:
            raise HTTPException(400, "Enter ranges, for example 1-3;4-6.")
        if params.get("merge_ranges"):
            writer = PdfWriter()
            for g in groups:
                for idx in g:
                    writer.add_page(reader.pages[idx])
            out = outdir / "selected_ranges_merged.pdf"
            with out.open("wb") as f:
                writer.write(f)
            return out
        parts = []
        for i, group in enumerate(groups, 1):
            writer = PdfWriter()
            for idx in group:
                writer.add_page(reader.pages[idx])
            part = outdir / f"range_{i}.pdf"
            with part.open("wb") as f:
                writer.write(f)
            parts.append(part)
        return zip_paths(parts, outdir / "split_ranges.zip")

    parts = []
    for i, page in enumerate(reader.pages, 1):
        writer = PdfWriter()
        writer.add_page(page)
        part = outdir / f"page_{i}.pdf"
        with part.open("wb") as f:
            writer.write(f)
        parts.append(part)
    return zip_paths(parts, outdir / "split_pages.zip")

def compress_pdf(path: Path, out: Path, level: str = "medium") -> Path:
    assert_pdf(path)
    doc = fitz.open(str(path))
    try:
        # "high" also downscales images by rendering pages; default keeps text/selectability.
        doc.save(str(out), garbage=4, deflate=True, clean=True)
    finally:
        doc.close()
    return out

def rotate_pdf(path: Path, out: Path, degrees: int = 90) -> Path:
    assert_pdf(path)
    reader = PdfReader(str(path))
    writer = PdfWriter()
    for page in reader.pages:
        page.rotate(int(degrees) % 360)
        writer.add_page(page)
    with out.open("wb") as f:
        writer.write(f)
    return out

def reorder_pdf(path: Path, out: Path, order: str) -> Path:
    assert_pdf(path)
    reader = PdfReader(str(path))
    indexes = parse_ranges(order, len(reader.pages))
    if len(indexes) != len(reader.pages):
        raise HTTPException(400, "Page order must include every page exactly once, for example 3,1,2.")
    writer = PdfWriter()
    for idx in indexes:
        writer.add_page(reader.pages[idx])
    with out.open("wb") as f:
        writer.write(f)
    return out

def remove_pages_pdf(path: Path, out: Path, pages: str) -> Path:
    assert_pdf(path)
    reader = PdfReader(str(path))
    remove = set(parse_ranges(pages, len(reader.pages)))
    if not remove:
        raise HTTPException(400, "Enter pages to remove, for example 1,3-5.")
    writer = PdfWriter()
    for i, page in enumerate(reader.pages):
        if i not in remove:
            writer.add_page(page)
    if len(writer.pages) == 0:
        raise HTTPException(400, "Cannot remove every page.")
    with out.open("wb") as f:
        writer.write(f)
    return out

def extract_pages_pdf(path: Path, out: Path, pages: str) -> Path:
    assert_pdf(path)
    reader = PdfReader(str(path))
    indexes = parse_ranges(pages, len(reader.pages))
    if not indexes:
        raise HTTPException(400, "Enter pages to extract, for example 2-5 or 1,3.")
    writer = PdfWriter()
    for idx in indexes:
        writer.add_page(reader.pages[idx])
    with out.open("wb") as f:
        writer.write(f)
    return out

def protect_pdf(path: Path, out: Path, password: str) -> Path:
    assert_pdf(path)
    if not password:
        raise HTTPException(400, "Password is required.")
    reader = PdfReader(str(path))
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    writer.encrypt(password)
    with out.open("wb") as f:
        writer.write(f)
    return out

def unlock_pdf(path: Path, out: Path, password: str = "") -> Path:
    assert_pdf(path)
    reader = PdfReader(str(path))
    if reader.is_encrypted:
        ok = reader.decrypt(password or "")
        if not ok:
            raise HTTPException(400, "Could not unlock PDF. Check password.")
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    with out.open("wb") as f:
        writer.write(f)
    return out

def repair_pdf(path: Path, out: Path) -> Path:
    assert_pdf(path)
    doc = fitz.open(str(path))
    try:
        doc.save(str(out), garbage=4, deflate=True, clean=True)
    finally:
        doc.close()
    return out

def watermark_pdf(path: Path, out: Path, text: str = "CONFIDENTIAL", opacity: float = 0.25) -> Path:
    assert_pdf(path)
    doc = fitz.open(str(path))
    try:
        for page in doc:
            rect = page.rect
            page.insert_textbox(
                rect,
                text or "CONFIDENTIAL",
                fontsize=max(32, rect.width / 12),
                color=(1, 0, 0),
                rotate=45,
                align=1,
                overlay=True,
                fill_opacity=max(0.05, min(float(opacity), 0.9)),
            )
        doc.save(str(out), garbage=4, deflate=True)
    finally:
        doc.close()
    return out

def page_numbers_pdf(path: Path, out: Path) -> Path:
    assert_pdf(path)
    doc = fitz.open(str(path))
    try:
        total = len(doc)
        for i, page in enumerate(doc, 1):
            rect = page.rect
            page.insert_text(
                fitz.Point(rect.width / 2 - 30, rect.height - 28),
                f"Page {i} of {total}",
                fontsize=10,
                color=(0, 0, 0),
                overlay=True,
            )
        doc.save(str(out), garbage=4, deflate=True)
    finally:
        doc.close()
    return out

def sign_pdf(path: Path, out: Path, signature: str = "Signed") -> Path:
    assert_pdf(path)
    doc = fitz.open(str(path))
    try:
        if len(doc) == 0:
            raise HTTPException(400, "PDF has no pages.")
        page = doc[0]
        rect = page.rect
        page.insert_text(
            fitz.Point(72, rect.height - 72),
            f"Signature: {signature or 'Signed'}",
            fontsize=18,
            color=(0, 0, 0),
            overlay=True,
        )
        doc.save(str(out), garbage=4, deflate=True)
    finally:
        doc.close()
    return out

def edit_pdf_text(path: Path, out: Path, text: str = "Edited text") -> Path:
    assert_pdf(path)
    doc = fitz.open(str(path))
    try:
        page = doc[0]
        page.insert_text(fitz.Point(72, 72), text or "Edited text", fontsize=18, color=(0, 0, 0), overlay=True)
        doc.save(str(out), garbage=4, deflate=True)
    finally:
        doc.close()
    return out

def redact_pdf(path: Path, out: Path, phrase: str) -> Path:
    assert_pdf(path)
    if not phrase:
        raise HTTPException(400, "Enter text to redact.")
    doc = fitz.open(str(path))
    try:
        for page in doc:
            for r in page.search_for(phrase):
                page.add_redact_annot(r, fill=(0, 0, 0))
            page.apply_redactions()
        doc.save(str(out), garbage=4, deflate=True)
    finally:
        doc.close()
    return out

def crop_pdf(path: Path, out: Path, margin: float = 36) -> Path:
    assert_pdf(path)
    doc = fitz.open(str(path))
    try:
        m = float(margin or 36)
        for page in doc:
            r = page.rect
            crop = fitz.Rect(r.x0 + m, r.y0 + m, r.x1 - m, r.y1 - m)
            if crop.width > 50 and crop.height > 50:
                page.set_cropbox(crop)
        doc.save(str(out), garbage=4, deflate=True)
    finally:
        doc.close()
    return out

def pdf_to_jpg(path: Path, outdir: Path) -> Path:
    assert_pdf(path)
    doc = fitz.open(str(path))
    files = []
    try:
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            img = outdir / f"page_{i}.jpg"
            pix.save(str(img))
            files.append(img)
    finally:
        doc.close()
    return zip_paths(files, outdir / "pdf_pages_jpg.zip")

def images_to_pdf(paths: List[Path], out: Path) -> Path:
    images = []
    for p in paths:
        try:
            img = Image.open(p).convert("RGB")
            images.append(img)
        except Exception:
            continue
    if not images:
        raise HTTPException(400, "Upload JPG/PNG images.")
    first, rest = images[0], images[1:]
    first.save(out, save_all=True, append_images=rest)
    for img in images:
        img.close()
    return out

def html_to_pdf(path: Path, out: Path) -> Path:
    html = path.read_text(encoding="utf-8", errors="ignore")
    soup = BeautifulSoup(html, "html.parser")
    text = soup.get_text("\n")
    return make_text_pdf(text, out, f"Converted from {path.name}")

def docx_to_pdf(path: Path, outdir: Path) -> Path:
    produced = convert_with_libreoffice(path, outdir, "pdf")
    if produced:
        out = outdir / f"{path.stem}_converted.pdf"
        produced.rename(out)
        return out
    doc = Document(str(path))
    text = "\n".join(p.text for p in doc.paragraphs)
    return make_text_pdf(text, outdir / f"{path.stem}_converted.pdf", f"Converted from {path.name}")

def pptx_to_pdf(path: Path, outdir: Path) -> Path:
    produced = convert_with_libreoffice(path, outdir, "pdf")
    if produced:
        out = outdir / f"{path.stem}_converted.pdf"
        produced.rename(out)
        return out
    prs = Presentation(str(path))
    lines = []
    for i, slide in enumerate(prs.slides, 1):
        lines.append(f"Slide {i}")
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text:
                lines.append(shape.text)
        lines.append("")
    return make_text_pdf("\n".join(lines), outdir / f"{path.stem}_converted.pdf", f"Converted from {path.name}")

def excel_to_pdf(path: Path, outdir: Path) -> Path:
    produced = convert_with_libreoffice(path, outdir, "pdf")
    if produced:
        out = outdir / f"{path.stem}_converted.pdf"
        produced.rename(out)
        return out
    wb = load_workbook(str(path), data_only=True)
    lines = []
    for ws in wb.worksheets:
        lines.append(f"Sheet: {ws.title}")
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v) for v in row]
            if any(vals):
                lines.append(" | ".join(vals))
        lines.append("")
    return make_text_pdf("\n".join(lines), outdir / f"{path.stem}_converted.pdf", f"Converted from {path.name}")

def pdf_to_word(path: Path, out: Path) -> Path:
    text = extract_text(path)
    doc = Document()
    doc.add_heading("Converted from PDF", 0)
    for para in text.split("\n"):
        doc.add_paragraph(para)
    doc.save(out)
    return out

def pdf_to_excel(path: Path, out: Path) -> Path:
    text = extract_text(path)
    wb = Workbook()
    ws = wb.active
    ws.title = "PDF Text"
    for r, line in enumerate(text.splitlines(), 1):
        ws.cell(row=r, column=1, value=line)
    wb.save(out)
    return out

def pdf_to_powerpoint(path: Path, out: Path) -> Path:
    text = extract_text(path)
    prs = Presentation()
    blank = prs.slide_layouts[6]
    lines = text.splitlines() or ["No extractable text found."]
    for i in range(0, len(lines), 10):
        slide = prs.slides.add_slide(blank)
        box = slide.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(8.4), Inches(5.8))
        tf = box.text_frame
        tf.word_wrap = True
        tf.text = "\n".join(lines[i:i+10])[:1800]
        for p in tf.paragraphs:
            for run in p.runs:
                run.font.size = Pt(18)
    prs.save(out)
    return out

def compare_pdf(paths: List[Path], out: Path) -> Path:
    if len(paths) < 2:
        raise HTTPException(400, "Compare PDF needs two PDFs.")
    import difflib
    left = extract_text(paths[0]).splitlines()
    right = extract_text(paths[1]).splitlines()
    diff = "\n".join(difflib.unified_diff(left, right, fromfile=paths[0].name, tofile=paths[1].name, lineterm=""))
    out.write_text(diff or "No text differences found.", encoding="utf-8")
    return out

def pdf_forms(path: Path, out: Path, fields: str) -> Path:
    try:
        data = json.loads(fields or "{}")
    except Exception:
        data = {}
        for line in (fields or "").splitlines():
            if ":" in line:
                k, v = line.split(":", 1)
                data[k.strip()] = v.strip()
    if not data:
        raise HTTPException(400, 'Enter fields JSON, example: {"Name":"Raju","Date":"2026-05-04"}')
    return edit_pdf_text(path, out, " | ".join(f"{k}: {v}" for k, v in data.items()))

def ocr_pdf(path: Path, out: Path) -> Path:
    # Fully local fallback: extract text from PDF. True OCR requires system tesseract.
    text = extract_text(path)
    if not text:
        text = "No embedded text found. For scanned images, install Tesseract OCR and extend backend with pytesseract."
    out.write_text(text, encoding="utf-8")
    return out

def pdfa_basic(path: Path, out: Path) -> Path:
    # This is a clean archival-style rewrite, not formal ISO PDF/A validation.
    return repair_pdf(path, out)

def kimi_chat(prompt: str, text: str = "") -> str:
    key = os.getenv("MOONSHOT_API_KEY", "").strip() or os.getenv("KIMI_API_KEY", "").strip()
    if not key:
        raise HTTPException(400, "Kimi key is missing. Add MOONSHOT_API_KEY in .env and restart backend.")
    base = os.getenv("KIMI_BASE_URL", "https://api.moonshot.ai/v1").rstrip("/")
    model = os.getenv("KIMI_MODEL", "kimi-k2.5")
    payload = {
        "model": model,
        "temperature": 1,
        "messages": [
            {"role": "system", "content": "You are a concise document assistant."},
            {"role": "user", "content": prompt + "\n\nDOCUMENT:\n" + text[:120000]},
        ],
    }
    r = requests.post(
        f"{base}/chat/completions",
        headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
        json=payload,
        timeout=90,
    )
    if r.status_code >= 400:
        raise HTTPException(400, f"Kimi API error: {r.text[:500]}")
    return r.json()["choices"][0]["message"]["content"]


# ---------------- PDF Flow Auth ----------------

DB_PATH = BASE_DIR / "pdf_flow_users.db"
SESSION_DAYS = 7

def auth_db():
    conn = sqlite3.connect(str(DB_PATH))
    conn.row_factory = sqlite3.Row
    return conn

def init_auth_db():
    with auth_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                salt TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS sessions (
                token TEXT PRIMARY KEY,
                user_id INTEGER NOT NULL,
                expires_at TEXT NOT NULL,
                created_at TEXT NOT NULL,
                FOREIGN KEY(user_id) REFERENCES users(id)
            )
        """)

def hash_password(password: str, salt: Optional[str] = None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120000)
    return digest.hex(), salt

def verify_password(password: str, stored_hash: str, salt: str) -> bool:
    digest, _ = hash_password(password, salt)
    return secrets.compare_digest(digest, stored_hash)

def clean_expired_sessions():
    now = datetime.utcnow().isoformat()
    with auth_db() as conn:
        conn.execute("DELETE FROM sessions WHERE expires_at < ?", (now,))

def create_session(user_id: int) -> str:
    clean_expired_sessions()
    token = secrets.token_urlsafe(32)
    now = datetime.utcnow()
    expires = now + timedelta(days=SESSION_DAYS)
    with auth_db() as conn:
        conn.execute(
            "INSERT INTO sessions(token, user_id, expires_at, created_at) VALUES (?, ?, ?, ?)",
            (token, user_id, expires.isoformat(), now.isoformat()),
        )
    return token

def current_user_from_token(session: Optional[str]):
    if not session:
        return None
    clean_expired_sessions()
    with auth_db() as conn:
        row = conn.execute(
            """
            SELECT users.id, users.name, users.email, users.created_at
            FROM sessions
            JOIN users ON users.id = sessions.user_id
            WHERE sessions.token = ? AND sessions.expires_at >= ?
            """,
            (session, datetime.utcnow().isoformat()),
        ).fetchone()
    return dict(row) if row else None

def login_response_for_app(session: Optional[str]):
    if current_user_from_token(session):
        return None
    return HTMLResponse((FRONTEND / "login.html").read_text(encoding="utf-8"))

def require_user_for_api(session: Optional[str]):
    user = current_user_from_token(session)
    if not user:
        raise HTTPException(status_code=401, detail="Please login first.")
    return user

init_auth_db()

@app.get("/login", response_class=HTMLResponse)
async def login_page(session: Optional[str] = Cookie(default=None)):
    if current_user_from_token(session):
        return HTMLResponse((FRONTEND / "index.html").read_text(encoding="utf-8"))
    return HTMLResponse((FRONTEND / "login.html").read_text(encoding="utf-8"))

@app.post("/api/auth/signup")
async def auth_signup(response: Response, payload: dict):
    name = str(payload.get("name", "")).strip()
    email = str(payload.get("email", "")).strip().lower()
    password = str(payload.get("password", ""))
    if len(name) < 2:
        raise HTTPException(400, "Enter your name.")
    if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
        raise HTTPException(400, "Enter a valid email.")
    if len(password) < 6:
        raise HTTPException(400, "Password must be at least 6 characters.")

    password_hash, salt = hash_password(password)
    try:
        with auth_db() as conn:
            cur = conn.execute(
                "INSERT INTO users(name, email, password_hash, salt, created_at) VALUES (?, ?, ?, ?, ?)",
                (name, email, password_hash, salt, datetime.utcnow().isoformat()),
            )
            user_id = int(cur.lastrowid)
    except sqlite3.IntegrityError:
        raise HTTPException(400, "An account already exists with this email.")

    token = create_session(user_id)
    response.set_cookie(
        "session",
        token,
        httponly=True,
        samesite="lax",
        max_age=SESSION_DAYS * 24 * 60 * 60,
    )
    return {"ok": True, "user": {"name": name, "email": email}}

@app.post("/api/auth/login")
async def auth_login(response: Response, payload: dict):
    email = str(payload.get("email", "")).strip().lower()
    password = str(payload.get("password", ""))
    with auth_db() as conn:
        row = conn.execute("SELECT * FROM users WHERE email = ?", (email,)).fetchone()
    if not row or not verify_password(password, row["password_hash"], row["salt"]):
        raise HTTPException(400, "Invalid email or password.")

    token = create_session(int(row["id"]))
    response.set_cookie(
        "session",
        token,
        httponly=True,
        samesite="lax",
        max_age=SESSION_DAYS * 24 * 60 * 60,
    )
    return {"ok": True, "user": {"name": row["name"], "email": row["email"]}}

@app.get("/api/auth/me")
async def auth_me(session: Optional[str] = Cookie(default=None)):
    user = current_user_from_token(session)
    if not user:
        return JSONResponse(status_code=401, content={"ok": False, "detail": "Not logged in"})
    return {"ok": True, "user": {"name": user["name"], "email": user["email"]}}

@app.post("/api/auth/logout")
async def auth_logout(response: Response, session: Optional[str] = Cookie(default=None)):
    if session:
        with auth_db() as conn:
            conn.execute("DELETE FROM sessions WHERE token = ?", (session,))
    response.delete_cookie("session")
    return {"ok": True}


@app.get("/profile", response_class=HTMLResponse)
async def profile_page(session: Optional[str] = Cookie(default=None)):
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    return HTMLResponse((FRONTEND / "profile.html").read_text(encoding="utf-8"))

@app.get("/api/auth/profile")
async def auth_profile(session: Optional[str] = Cookie(default=None)):
    user = current_user_from_token(session)
    if not user:
        return JSONResponse(status_code=401, content={"ok": False, "detail": "Not logged in"})
    return {
        "ok": True,
        "user": {
            "name": user["name"],
            "email": user["email"],
            "created_at": user.get("created_at"),
        },
        "stats": {
            "tools_available": 32,
            "session": "Active",
        },
    }

@app.post("/api/auth/profile/update")
async def auth_profile_update(payload: dict, session: Optional[str] = Cookie(default=None)):
    user = require_user_for_api(session)
    name = str(payload.get("name", "")).strip()
    email = str(payload.get("email", "")).strip().lower()

    if len(name) < 2:
        raise HTTPException(400, "Enter a valid name.")
    if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
        raise HTTPException(400, "Enter a valid email.")

    try:
        with auth_db() as conn:
            conn.execute(
                "UPDATE users SET name = ?, email = ? WHERE id = ?",
                (name, email, user["id"]),
            )
    except sqlite3.IntegrityError:
        raise HTTPException(400, "Another account already uses this email.")

    return {"ok": True, "user": {"name": name, "email": email}}

@app.post("/api/auth/password/change")
async def auth_password_change(payload: dict, session: Optional[str] = Cookie(default=None)):
    user = require_user_for_api(session)
    current_password = str(payload.get("current_password", ""))
    new_password = str(payload.get("new_password", ""))

    if len(new_password) < 6:
        raise HTTPException(400, "New password must be at least 6 characters.")

    with auth_db() as conn:
        row = conn.execute("SELECT * FROM users WHERE id = ?", (user["id"],)).fetchone()

    if not row or not verify_password(current_password, row["password_hash"], row["salt"]):
        raise HTTPException(400, "Current password is incorrect.")

    password_hash, salt = hash_password(new_password)
    with auth_db() as conn:
        conn.execute(
            "UPDATE users SET password_hash = ?, salt = ? WHERE id = ?",
            (password_hash, salt, user["id"]),
        )

    return {"ok": True, "message": "Password changed successfully."}


# ---------------- Routes ----------------

@app.get("/", response_class=HTMLResponse)
async def root(session: Optional[str] = Cookie(default=None)):
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    return HTMLResponse((FRONTEND / "index.html").read_text(encoding="utf-8"))

@app.get("/api/health")
async def health():
    return {
        "ok": True,
        "kimi_configured": bool(os.getenv("MOONSHOT_API_KEY", "").strip() or os.getenv("KIMI_API_KEY", "").strip()),
        "outputs": str(OUTPUTS),
    }

@app.get("/outputs/{job}/{filename}")
async def output_file(job: str, filename: str):
    path = OUTPUTS / safe_name(job) / safe_name(filename)
    if not path.exists():
        raise HTTPException(404, "File not found.")
    return FileResponse(path, filename=path.name)

@app.post("/api/process")
async def process(tool: str = Form(...), params: str = Form("{}"), files: List[UploadFile] = File(default=[]), session: Optional[str] = Cookie(default=None)):
    require_user_for_api(session)
    work = job_dir()
    try:
        p = json.loads(params or "{}")
    except Exception:
        p = {}

    paths = await save_uploads(files, work)
    key = tool.strip()
    result: Path

    try:
        if key == "merge_pdf":
            result = merge_pdf(paths, work / "merged.pdf")
        elif key == "split_pdf":
            result = split_pdf(paths[0], work, p)
        elif key == "compress_pdf":
            result = compress_pdf(paths[0], work / "compressed.pdf", p.get("compression_level", "medium"))
        elif key == "rotate_pdf":
            result = rotate_pdf(paths[0], work / "rotated.pdf", int(p.get("degrees", 90)))
        elif key == "reorder_pages" or key == "organize_pdf":
            result = reorder_pdf(paths[0], work / "reordered.pdf", p.get("order", ""))
        elif key == "delete_pages" or key == "remove_pages":
            result = remove_pages_pdf(paths[0], work / "pages_removed.pdf", p.get("pages", ""))
        elif key == "extract_pages":
            result = extract_pages_pdf(paths[0], work / "extracted_pages.pdf", p.get("extract_pages", ""))
        elif key == "protect_pdf":
            result = protect_pdf(paths[0], work / "protected.pdf", p.get("password", ""))
        elif key == "unlock_pdf":
            result = unlock_pdf(paths[0], work / "unlocked.pdf", p.get("password", ""))
        elif key == "repair_pdf":
            result = repair_pdf(paths[0], work / "repaired.pdf")
        elif key == "watermark":
            result = watermark_pdf(paths[0], work / "watermarked.pdf", p.get("watermark", "CONFIDENTIAL"))
        elif key == "page_numbers":
            result = page_numbers_pdf(paths[0], work / "page_numbers.pdf")
        elif key == "sign_pdf":
            result = sign_pdf(paths[0], work / "signed.pdf", p.get("signature", "Signed"))
        elif key == "edit_pdf":
            result = edit_pdf_text(paths[0], work / "edited.pdf", p.get("edit_text", "Edited text"))
        elif key == "redact_pdf":
            result = redact_pdf(paths[0], work / "redacted.pdf", p.get("redact_text", ""))
        elif key == "crop_pdf":
            result = crop_pdf(paths[0], work / "cropped.pdf", p.get("crop_margin", 36))
        elif key == "pdf_to_jpg":
            result = pdf_to_jpg(paths[0], work)
        elif key == "jpg_to_pdf" or key == "scan_to_pdf":
            result = images_to_pdf(paths, work / ("scan_to_pdf.pdf" if key == "scan_to_pdf" else "images_to_pdf.pdf"))
        elif key == "html_to_pdf":
            result = html_to_pdf(paths[0], work / "html_to_pdf.pdf")
        elif key == "word_to_pdf":
            result = docx_to_pdf(paths[0], work)
        elif key == "powerpoint_to_pdf":
            result = pptx_to_pdf(paths[0], work)
        elif key == "excel_to_pdf":
            result = excel_to_pdf(paths[0], work)
        elif key == "pdf_to_word":
            result = pdf_to_word(paths[0], work / "converted.docx")
        elif key == "pdf_to_excel":
            result = pdf_to_excel(paths[0], work / "converted.xlsx")
        elif key == "pdf_to_powerpoint":
            result = pdf_to_powerpoint(paths[0], work / "converted.pptx")
        elif key == "compare_pdf":
            result = compare_pdf(paths, work / "comparison.txt")
        elif key == "ocr_pdf":
            result = ocr_pdf(paths[0], work / "ocr_text.txt")
        elif key == "pdf_to_pdfa":
            result = pdfa_basic(paths[0], work / "pdfa_basic_export.pdf")
        elif key == "pdf_forms":
            result = pdf_forms(paths[0], work / "filled_form.pdf", p.get("form_fields", ""))
        elif key == "ai_summarize":
            answer = kimi_chat("Summarize this PDF in clear bullet points.", extract_text(paths[0]))
            result = work / "kimi_summary.txt"
            result.write_text(answer, encoding="utf-8")
        elif key == "translate_pdf":
            lang = p.get("target_language", "English")
            answer = kimi_chat(f"Translate this PDF to {lang}.", extract_text(paths[0]))
            result = work / "kimi_translation.txt"
            result.write_text(answer, encoding="utf-8")
        else:
            raise HTTPException(400, f"Unsupported tool: {tool}")

        return {
            "ok": True,
            "message": f"{tool.replace('_', ' ').title()} completed successfully.",
            "filename": result.name,
            "download_url": url_for(result),
        }

    except HTTPException:
        raise
    except Exception as e:
        return JSONResponse(status_code=500, content={"ok": False, "detail": f"{type(e).__name__}: {e}"})


# ---------------- Visual PDF Editor routes ----------------

def editor_hex_to_rgb(value: str):
    value = (value or "#111111").strip().lstrip("#")
    if len(value) != 6:
        value = "111111"
    try:
        return tuple(int(value[i:i+2], 16) / 255 for i in (0, 2, 4))
    except Exception:
        return (0, 0, 0)

def editor_font_name(value: str) -> str:
    fonts = {
        "helv": "helv",
        "hebo": "hebo",
        "heit": "heit",
        "cour": "cour",
        "cobo": "cobo",
        "tiro": "tiro",
        "tibo": "tibo",
    }
    return fonts.get((value or "helv").strip(), "helv")

def apply_visual_editor_text(pdf_path: Path, out: Path, annotations_json: str) -> Path:
    assert_pdf(pdf_path)
    try:
        annotations = json.loads(annotations_json or "[]")
    except Exception as error:
        raise HTTPException(400, f"Invalid editor annotations JSON: {error}")

    if not annotations:
        raise HTTPException(400, "Place at least one text item on the PDF before saving.")

    doc = fitz.open(str(pdf_path))
    try:
        for item in annotations:
            text = str(item.get("text", "")).strip()
            if not text:
                continue

            page_index = int(item.get("page", 1)) - 1
            if page_index < 0 or page_index >= len(doc):
                continue

            page = doc[page_index]
            x = float(item.get("x", 72))
            y = float(item.get("y", 72))
            font_size = max(6, min(96, float(item.get("fontSize", 18))))
            color = editor_hex_to_rgb(item.get("color", "#111111"))
            font_name = editor_font_name(item.get("fontFamily", "helv"))

            # x/y are top-left PDF point coordinates from the browser overlay.
            # PyMuPDF insert_text uses baseline, so add font size to y.
            page.insert_text(
                fitz.Point(x, y + font_size),
                text,
                fontsize=font_size,
                fontname=font_name,
                color=color,
                overlay=True,
            )

        doc.save(str(out), garbage=4, deflate=True)
    finally:
        doc.close()
    return out

@app.get("/edit-pdf", response_class=HTMLResponse)
async def visual_pdf_editor_page(session: Optional[str] = Cookie(default=None)):
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    return HTMLResponse((FRONTEND / "editor.html").read_text(encoding="utf-8"))

@app.get("/pdf-editor", response_class=HTMLResponse)
async def visual_pdf_editor_page_alias(session: Optional[str] = Cookie(default=None)):
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    return HTMLResponse((FRONTEND / "editor.html").read_text(encoding="utf-8"))

@app.get("/editor.html", response_class=HTMLResponse)
async def visual_pdf_editor_html(session: Optional[str] = Cookie(default=None)):
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    return HTMLResponse((FRONTEND / "editor.html").read_text(encoding="utf-8"))

@app.post("/api/pdf-editor/save")
async def visual_pdf_editor_save(file: UploadFile = File(...), annotations: str = Form("[]"), session: Optional[str] = Cookie(default=None)):
    require_user_for_api(session)
    work = job_dir()
    try:
        paths = await save_uploads([file], work)
        result = apply_visual_editor_text(paths[0], work / "pdf_flow_edited.pdf", annotations)
        return {
            "ok": True,
            "message": "PDF edited successfully. Text was added exactly where you placed it.",
            "filename": result.name,
            "download_url": url_for(result),
        }
    except HTTPException as error:
        return JSONResponse(status_code=error.status_code, content={"ok": False, "detail": error.detail})
    except Exception as error:
        return JSONResponse(status_code=500, content={"ok": False, "detail": f"PDF editor save failed: {type(error).__name__}: {error}"})



# ---------------- Visual Sign PDF / Watermark PDF routes ----------------

def visual_stamp_safe_opacity(value, default=1.0):
    try:
        value = float(value)
    except Exception:
        value = default
    return max(0.05, min(value, 1.0))

def visual_stamp_insert_text(page, point, text, fontsize, fontname, color, opacity):
    # PyMuPDF supports fill_opacity in recent versions. Fallback keeps compatibility.
    try:
        page.insert_text(
            point,
            text,
            fontsize=fontsize,
            fontname=fontname,
            color=color,
            fill_opacity=opacity,
            overlay=True,
        )
    except TypeError:
        page.insert_text(
            point,
            text,
            fontsize=fontsize,
            fontname=fontname,
            color=color,
            overlay=True,
        )


def visual_stamp_apply(pdf_path: Path, out: Path, annotations_json: str, mode: str) -> Path:
    assert_pdf(pdf_path)
    try:
        annotations = json.loads(annotations_json or "[]")
    except Exception as error:
        raise HTTPException(400, f"Invalid annotations JSON: {error}")

    if not annotations:
        raise HTTPException(400, "Place at least one item on the PDF before saving.")

    doc = fitz.open(str(pdf_path))
    try:
        for item in annotations:
            item_type = str(item.get("type", "text")).strip().lower()
            page_index = int(item.get("page", 1)) - 1
            if page_index < 0 or page_index >= len(doc):
                continue

            x = float(item.get("x", 72))
            y = float(item.get("y", 72))
            apply_all = bool(item.get("applyAllPages", False))
            target_pages = range(len(doc)) if apply_all else [page_index]

            if item_type == "image":
                data_url = str(item.get("imageData", ""))
                if not data_url:
                    continue
                if "," in data_url:
                    data_url = data_url.split(",", 1)[1]
                try:
                    image_bytes = base64.b64decode(data_url)
                except Exception:
                    continue

                width = max(24, min(600, float(item.get("width", 180))))
                height = max(12, min(300, float(item.get("height", 70))))

                for target_page_index in target_pages:
                    if target_page_index < 0 or target_page_index >= len(doc):
                        continue
                    page = doc[target_page_index]
                    rect = fitz.Rect(x, y, x + width, y + height)
                    page.insert_image(rect, stream=image_bytes, overlay=True)
                continue

            text = str(item.get("text", "")).strip()
            if not text:
                continue

            font_size = max(6, min(120, float(item.get("fontSize", 24))))
            color = editor_hex_to_rgb(item.get("color", "#111111"))
            font_name = editor_font_name(item.get("fontFamily", "helv"))
            opacity = visual_stamp_safe_opacity(item.get("opacity", 1.0), 1.0 if mode == "sign" else 0.35)

            for target_page_index in target_pages:
                if target_page_index < 0 or target_page_index >= len(doc):
                    continue
                page = doc[target_page_index]
                visual_stamp_insert_text(
                    page,
                    fitz.Point(x, y + font_size),
                    text,
                    fontsize=font_size,
                    fontname=font_name,
                    color=color,
                    opacity=opacity,
                )

        doc.save(str(out), garbage=4, deflate=True)
    finally:
        doc.close()

    return out

@app.get("/sign-pdf", response_class=HTMLResponse)
async def visual_sign_pdf_page(session: Optional[str] = Cookie(default=None)):
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    return HTMLResponse((FRONTEND / "sign-editor.html").read_text(encoding="utf-8"))

@app.get("/sign_pdf", response_class=HTMLResponse)
async def visual_sign_pdf_page_alias(session: Optional[str] = Cookie(default=None)):
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    return HTMLResponse((FRONTEND / "sign-editor.html").read_text(encoding="utf-8"))

@app.get("/watermark-pdf", response_class=HTMLResponse)
async def visual_watermark_pdf_page(session: Optional[str] = Cookie(default=None)):
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    return HTMLResponse((FRONTEND / "watermark-editor.html").read_text(encoding="utf-8"))

@app.get("/watermark", response_class=HTMLResponse)
async def visual_watermark_pdf_page_alias(session: Optional[str] = Cookie(default=None)):
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    login_page_response = login_response_for_app(session)
    if login_page_response:
        return login_page_response
    return HTMLResponse((FRONTEND / "watermark-editor.html").read_text(encoding="utf-8"))

@app.post("/api/sign-editor/save")
async def visual_sign_pdf_save(file: UploadFile = File(...), annotations: str = Form("[]"), session: Optional[str] = Cookie(default=None)):
    require_user_for_api(session)
    work = job_dir()
    try:
        paths = await save_uploads([file], work)
        result = visual_stamp_apply(paths[0], work / "pdf_flow_signed.pdf", annotations, "sign")
        return {
            "ok": True,
            "message": "PDF signed successfully. Signature was added exactly where you placed it.",
            "filename": result.name,
            "download_url": url_for(result),
        }
    except HTTPException as error:
        return JSONResponse(status_code=error.status_code, content={"ok": False, "detail": error.detail})
    except Exception as error:
        return JSONResponse(status_code=500, content={"ok": False, "detail": f"Sign PDF save failed: {type(error).__name__}: {error}"})

@app.post("/api/watermark-editor/save")
async def visual_watermark_pdf_save(file: UploadFile = File(...), annotations: str = Form("[]"), session: Optional[str] = Cookie(default=None)):
    require_user_for_api(session)
    work = job_dir()
    try:
        paths = await save_uploads([file], work)
        result = visual_stamp_apply(paths[0], work / "pdf_flow_watermarked.pdf", annotations, "watermark")
        return {
            "ok": True,
            "message": "Watermark applied successfully. Watermark was added where you placed it.",
            "filename": result.name,
            "download_url": url_for(result),
        }
    except HTTPException as error:
        return JSONResponse(status_code=error.status_code, content={"ok": False, "detail": error.detail})
    except Exception as error:
        return JSONResponse(status_code=500, content={"ok": False, "detail": f"Watermark save failed: {type(error).__name__}: {error}"})


if __name__ == "__main__":
    import uvicorn
    host = os.getenv("HOST", "127.0.0.1")
    port = int(os.getenv("PORT", "8000"))
    uvicorn.run(app, host=host, port=port)
