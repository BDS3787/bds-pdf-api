"""BDS PDF-to-Word API for cPanel Python App / Passenger.
Uses the same pdf2docx + PyMuPDF conversion stack found in the supplied desktop EXE.
"""
from __future__ import annotations

import json
import os
import re
import secrets
import tempfile
import threading
import time
from pathlib import Path
from typing import Optional

import fitz
from flask import Flask, jsonify, request, send_file, url_for
from pdf2docx import Converter
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.utils import secure_filename

app = Flask(__name__)
_max_bytes = os.environ.get("PDF_WORD_MAX_BYTES", "").strip()
# Default 25 MB upload limit to protect small shared-hosting storage; override with PDF_WORD_MAX_BYTES.
app.config["MAX_CONTENT_LENGTH"] = int(_max_bytes) if _max_bytes else 25 * 1024 * 1024
app.config["JSON_AS_ASCII"] = False

ALLOWED_ORIGIN_RE = re.compile(
    r"^https?://(tools\.bdsup\.com|www\.tools\.bdsup\.com|localhost(:\d+)?|127\.0\.0\.1(:\d+)?)$",
    re.IGNORECASE,
)


@app.after_request
def add_cors_headers(response):
    origin = request.headers.get("Origin", "").strip()
    custom = os.environ.get("PDF_WORD_CORS_ORIGIN", "").strip()
    if origin and (ALLOWED_ORIGIN_RE.match(origin) or (custom and origin == custom)):
        response.headers["Access-Control-Allow-Origin"] = origin
        response.headers["Vary"] = "Origin"
        response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
        response.headers["Access-Control-Allow-Headers"] = "Content-Type, X-Cleanup-Secret"
        response.headers["Access-Control-Expose-Headers"] = "Content-Disposition"
    return response

# Set this to a private writable folder OUTSIDE public_html in cPanel.
STORAGE = Path(os.environ.get("PDF_WORD_STORAGE", str(Path(tempfile.gettempdir()) / "bds-pdf-word")))
RETENTION_SECONDS = 10 * 60
TOKEN_RE = re.compile(r"^[A-Za-z0-9_-]{40,64}$")


def ensure_storage() -> None:
    STORAGE.mkdir(mode=0o700, parents=True, exist_ok=True)
    try:
        STORAGE.chmod(0o700)
    except OSError:
        pass


def cleanup_expired() -> int:
    """Remove expired converted outputs and expired metadata; safe to call from cron."""
    ensure_storage()
    now = time.time()
    removed = 0
    for meta_path in STORAGE.glob("*.json"):
        try:
            with meta_path.open("r", encoding="utf-8") as f:
                meta = json.load(f)
            expires = float(meta.get("expires_at", 0))
            token = meta_path.stem
            if not TOKEN_RE.fullmatch(token) or expires > now:
                continue
            output_path = STORAGE / (token + ".docx")
            try:
                output_path.unlink(missing_ok=True)
            except OSError:
                pass
            meta_path.unlink(missing_ok=True)
            removed += 1
        except (OSError, ValueError, TypeError, json.JSONDecodeError):
            # Delete malformed stale metadata only; don't touch any non-token filename.
            try:
                if meta_path.stat().st_mtime < now - RETENTION_SECONDS:
                    meta_path.unlink(missing_ok=True)
            except OSError:
                pass
    # Remove abandoned uploads, partial outputs, and temp metadata older than 10 minutes.
    for pattern in ("upload-*.pdf", "convert-*.docx", "meta-*.tmp"):
        for path in STORAGE.glob(pattern):
            try:
                if path.is_file() and path.stat().st_mtime < now - RETENTION_SECONDS:
                    path.unlink(missing_ok=True)
            except OSError:
                pass
    return removed


def _start_cleanup_worker() -> None:
    """Background daemon thread that purges expired files every 60s."""
    def _loop() -> None:
        while True:
            time.sleep(60)
            try:
                cleanup_expired()
            except Exception:
                pass

    t = threading.Thread(target=_loop, name="bds-cleanup", daemon=True)
    t.start()


_start_cleanup_worker()


def parse_page_range(value: str, page_count: int) -> Optional[list[int]]:
    """Parse user-facing 1-based ranges, return zero-based indexes; blank means all pages."""
    value = (value or "").strip()
    if not value:
        return None
    selected: set[int] = set()
    for part in re.split(r"[,;\s]+", value):
        if not part:
            continue
        match = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        if match:
            start, end = map(int, match.groups())
            if start < 1 or end < start or end > page_count:
                raise ValueError(f"পেজ রেঞ্জ ভুল। এই PDF-এ {page_count}টি পেজ আছে।")
            selected.update(range(start - 1, end))
        elif part.isdigit():
            page = int(part)
            if page < 1 or page > page_count:
                raise ValueError(f"পেজ {page} নেই। এই PDF-এ {page_count}টি পেজ আছে।")
            selected.add(page - 1)
        else:
            raise ValueError("পেজ লিখুন এভাবে: 1-3, 5, 8-10")
    if not selected:
        raise ValueError("কনভার্ট করার জন্য পেজ নির্বাচন করুন।")
    return sorted(selected)


def token_paths(token: str) -> tuple[Path, Path]:
    if not TOKEN_RE.fullmatch(token):
        raise FileNotFoundError
    return STORAGE / (token + ".json"), STORAGE / (token + ".docx")


@app.errorhandler(RequestEntityTooLarge)
def file_too_large(_error):
    return jsonify(error="ফাইলটি hosting-এর upload সীমার চেয়ে বড়। ছোট PDF দিয়ে চেষ্টা করুন।"), 413


@app.get("/")
def health():
    return jsonify(service="BDS PDF to Word", status="ok", retention_seconds=RETENTION_SECONDS)


@app.post("/convert")
def convert_pdf():
    ensure_storage()
    cleanup_expired()
    if "file" not in request.files:
        return jsonify(error="PDF ফাইল নির্বাচন করুন।"), 400
    uploaded = request.files["file"]
    if not uploaded.filename:
        return jsonify(error="PDF ফাইলের নাম পাওয়া যায়নি।"), 400
    original_name = secure_filename(uploaded.filename) or "document.pdf"
    if not original_name.lower().endswith(".pdf"):
        return jsonify(error="শুধু PDF ফাইল গ্রহণ করা হয়।"), 400

    token = secrets.token_urlsafe(32)
    upload_path = STORAGE / ("upload-" + token + ".pdf")
    output_path = STORAGE / ("convert-" + token + ".docx")
    final_path: Optional[Path] = None
    try:
        uploaded.save(upload_path)
        if not upload_path.is_file() or upload_path.stat().st_size == 0:
            return jsonify(error="খালি বা পড়া যাচ্ছে না এমন ফাইল।"), 400

        password = request.form.get("password", "")
        try:
            with fitz.open(str(upload_path)) as pdf:
                if pdf.needs_pass and not pdf.authenticate(password):
                    return jsonify(error="PDF password ভুল, অথবা এই PDF খোলা যাচ্ছে না।"), 400
                page_count = pdf.page_count
                if page_count < 1:
                    return jsonify(error="PDF-এ কোনো পেজ নেই।"), 400
                pages = parse_page_range(request.form.get("pages", ""), page_count)
                # Signal when this is likely an image-only scan; this engine does not OCR scans.
                text_chars = 0
                sample_pages = range(page_count) if pages is None else pages
                for i in sample_pages:
                    text_chars += len(pdf.load_page(i).get_text("text").strip())
                    if text_chars >= 80:
                        break
                scanned = text_chars < 20
        except ValueError as exc:
            return jsonify(error=str(exc)), 400
        except Exception as exc:
            return jsonify(error=f"PDF খোলা যায়নি: {exc}"), 400

        converter = None
        try:
            converter = Converter(str(upload_path), password=password or None)
            converter.convert(str(output_path), pages=pages)
        finally:
            if converter is not None:
                converter.close()

        if not output_path.is_file() or output_path.stat().st_size == 0:
            return jsonify(error="Word ফাইল তৈরি হয়নি। PDF-টি স্ক্যান করা, ক্ষতিগ্রস্ত বা unsupported হতে পারে।"), 422

        final_path = STORAGE / (token + ".docx")
        output_path.replace(final_path)
        now = time.time()
        meta = {
            "token": token,
            "filename": re.sub(r"(?i)\.pdf$", "", original_name) + ".docx",
            "pages": len(pages) if pages is not None else page_count,
            "total_pages": page_count,
            "scanned": scanned,
            "created_at": now,
            "expires_at": now + RETENTION_SECONDS,
            "bytes": final_path.stat().st_size,
        }
        meta_path = STORAGE / (token + ".json")
        temp_meta = STORAGE / ("meta-" + token + ".tmp")
        temp_meta.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
        temp_meta.replace(meta_path)
        return jsonify(
            download_url=url_for("download_docx", token=token),
            filename=meta["filename"],
            pages=meta["pages"],
            total_pages=page_count,
            scanned=scanned,
            expires_in=RETENTION_SECONDS,
            expires_at=int(meta["expires_at"]),
        ), 200
    except Exception as exc:
        if final_path:
            try:
                final_path.unlink(missing_ok=True)
            except OSError:
                pass
        app.logger.exception("PDF to Word conversion failed")
        return jsonify(error="কনভার্সন ব্যর্থ হয়েছে। PDF-টি পরীক্ষা করে আবার চেষ্টা করুন।"), 500
    finally:
        try:
            upload_path.unlink(missing_ok=True)
        except OSError:
            pass
        try:
            output_path.unlink(missing_ok=True)
        except OSError:
            pass


@app.get("/download/<token>")
def download_docx(token: str):
    ensure_storage()
    meta_path, docx_path = token_paths(token)
    try:
        with meta_path.open("r", encoding="utf-8") as f:
            meta = json.load(f)
    except (OSError, ValueError, json.JSONDecodeError):
        return jsonify(error="ডাউনলোড লিংকটি পাওয়া যায়নি বা মেয়াদ শেষ হয়েছে।"), 404
    if float(meta.get("expires_at", 0)) <= time.time():
        try:
            docx_path.unlink(missing_ok=True)
            meta_path.unlink(missing_ok=True)
        except OSError:
            pass
        return jsonify(error="ডাউনলোডের ১০ মিনিটের সময়সীমা শেষ। PDF আবার কনভার্ট করুন।"), 410
    if not docx_path.is_file():
        return jsonify(error="ফাইলটি সার্ভারে আর নেই। PDF আবার কনভার্ট করুন।"), 404
    response = send_file(
        docx_path,
        as_attachment=True,
        download_name=meta.get("filename", "converted.docx"),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        conditional=True,
        max_age=0,
    )
    response.headers["Cache-Control"] = "no-store, private, max-age=0"
    response.headers["X-Content-Type-Options"] = "nosniff"
    return response


@app.post("/cleanup")
def cleanup_endpoint():
    # Optional manual route for hosting cron; protect with a secret if exposed publicly.
    secret = os.environ.get("PDF_WORD_CLEANUP_SECRET", "")
    if not secret or request.headers.get("X-Cleanup-Secret", "") != secret:
        return jsonify(error="Not found"), 404
    return jsonify(removed=cleanup_expired())


if __name__ == "__main__":
    # Local API test only; production should use cPanel Passenger.
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", "8000")), debug=False)

