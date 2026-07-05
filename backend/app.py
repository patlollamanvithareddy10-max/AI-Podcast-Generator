"""
╔══════════════════════════════════════════════════════════════════════════╗
║          AI PODCAST GENERATOR — Production Backend                       ║
║  Stack: Flask · Groq (primary LLM) · Gemini (fallback LLM)              ║
║         ElevenLabs v2 · MongoDB · JWT · bcrypt                           ║
║         pypdf · python-docx · python-pptx · pytesseract (OCR)           ║
║                                                                          ║
║  Start: python backend/app.py                                            ║
║  URL  : http://localhost:5000                                            ║
║  Keys : Set in .env at project root (see .env.example)                   ║
╚══════════════════════════════════════════════════════════════════════════╝
"""

import sys, os, io, re, base64, logging, textwrap, time, uuid

# ── Force UTF-8 on Windows console ────────────────────────────────────────
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

from datetime import datetime, timezone, timedelta
from concurrent.futures import ThreadPoolExecutor
from functools import wraps

from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
from dotenv import load_dotenv
import pypdf
from docx import Document as DocxDocument
from pptx import Presentation
from groq import Groq
from elevenlabs import ElevenLabs
import jwt
import bcrypt
from pymongo.errors import DuplicateKeyError

# ── Load .env from project root (one level above this file) ───────────────
_env_path = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".env"))
load_dotenv(dotenv_path=_env_path, override=True)

# ── OCR — graceful fallback ────────────────────────────────────────────────
try:
    import pytesseract
    from pdf2image import convert_from_bytes
    OCR_AVAILABLE = True
except ImportError:
    OCR_AVAILABLE = False

# ── Google Gemini — optional fallback LLM ─────────────────────────────────
try:
    from google import genai as google_genai
    from google.genai import types as genai_types
    GEMINI_AVAILABLE = True
except ImportError:
    GEMINI_AVAILABLE = False

# ── Logging ───────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  [%(levelname)s]  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("PodcastAI")

# ════════════════════════════════════════════════════════════════════════════
#   ENVIRONMENT VARIABLES
# ════════════════════════════════════════════════════════════════════════════

_FAKE_KEY_PATTERNS = {"placeholder", "your_", "sk_...", "gsk_...", "change_me", "dev-"}

def _is_fake(val: str) -> bool:
    """Return True if the value looks like a placeholder rather than a real key."""
    if not val:
        return True
    v = val.lower()
    return any(p in v for p in _FAKE_KEY_PATTERNS)

def _env(key: str, required: bool = True, default: str = "") -> str:
    val = os.environ.get(key, default).strip()
    if required and _is_fake(val):
        log.warning(
            "⚠️  %s is missing or is a placeholder. "
            "Set a real value in your .env file. "
            "Podcast generation will fail until this is fixed.",
            key,
        )
    return val

GROQ_API_KEY       = _env("GROQ_API_KEY")
ELEVENLABS_API_KEY = _env("ELEVENLABS_API_KEY")
GEMINI_API_KEY     = _env("GEMINI_API_KEY", required=False)
MONGO_URI          = _env("MONGO_URI", required=False)
JWT_SECRET         = _env("JWT_SECRET", required=False, default="dev-secret-CHANGE-IN-PRODUCTION-abc123xyz")
FLASK_SECRET_KEY   = _env("FLASK_SECRET_KEY", required=False, default="dev-flask-secret-CHANGE-IN-PRODUCTION")

# ── Groq client ───────────────────────────────────────────────────────────
groq_client: Groq | None = None
if GROQ_API_KEY and not _is_fake(GROQ_API_KEY):
    try:
        groq_client = Groq(api_key=GROQ_API_KEY)
        log.info("✅  Groq client initialised.")
    except Exception as e:
        log.error("❌  Failed to init Groq client: %s", e)
else:
    log.warning("⚠️  Groq API key not configured. Script generation will fail.")

# ── ElevenLabs client ─────────────────────────────────────────────────────
elevenlabs_client: ElevenLabs | None = None
if ELEVENLABS_API_KEY and not _is_fake(ELEVENLABS_API_KEY):
    try:
        elevenlabs_client = ElevenLabs(api_key=ELEVENLABS_API_KEY)
        log.info("✅  ElevenLabs client initialised.")
    except Exception as e:
        log.error("❌  Failed to init ElevenLabs client: %s", e)
else:
    log.warning("⚠️  ElevenLabs API key not configured. Audio generation will fail.")

# ── Gemini client ─────────────────────────────────────────────────────────
gemini_client = None
gemini_ok = False
if GEMINI_AVAILABLE and GEMINI_API_KEY and not _is_fake(GEMINI_API_KEY):
    try:
        gemini_client = google_genai.Client(api_key=GEMINI_API_KEY)
        gemini_ok = True
        log.info("✅  Gemini fallback LLM initialised (model: gemini-2.0-flash).")
    except Exception as e:
        log.warning("⚠️  Gemini init failed: %s", e)

# ── Model constants ───────────────────────────────────────────────────────
GROQ_MODEL   = "llama-3.3-70b-versatile"
# ElevenLabs voice IDs (free cloned voices — change to your preferred IDs)
VOICE_ALEX   = "nPczCjzI2devNBz1zQrb"   # Brian — warm male
VOICE_JORDAN = "cgSgspJ2msm6clMCkdW9"   # Jessica — bright female

# ════════════════════════════════════════════════════════════════════════════
#   MONGODB (optional — falls back to in-memory)
# ════════════════════════════════════════════════════════════════════════════

db = None
users_col = None
podcasts_col = None
_mem_users: dict = {}
_mem_podcasts: list = []

if MONGO_URI and not _is_fake(MONGO_URI):
    try:
        from pymongo import MongoClient
        from pymongo.server_api import ServerApi
        _client = MongoClient(MONGO_URI, server_api=ServerApi("1"), serverSelectionTimeoutMS=5000)
        _client.admin.command("ping")
        db = _client["podcastai"]
        users_col    = db["users"]
        podcasts_col = db["podcasts"]
        users_col.create_index("email", unique=True)
        podcasts_col.create_index("user_id")
        podcasts_col.create_index("share_id", unique=True, sparse=True)
        log.info("✅  MongoDB connected.")
    except Exception as e:
        log.warning("⚠️  MongoDB unavailable (%s). Using in-memory storage.", e)
        db = None
else:
    log.info("ℹ️   MONGO_URI not set — using in-memory storage (data lost on restart).")

# ════════════════════════════════════════════════════════════════════════════
#   FLASK APP
# ════════════════════════════════════════════════════════════════════════════

app = Flask(__name__, static_folder="../frontend", template_folder="../frontend")
app.secret_key = FLASK_SECRET_KEY
CORS(app, supports_credentials=True, resources={r"/api/*": {"origins": "*"}})

ALLOWED_EXTENSIONS = {"pdf", "txt", "docx", "doc", "ppt", "pptx", "md", "markdown"}

def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS

# ════════════════════════════════════════════════════════════════════════════
#   AUTH HELPERS
# ════════════════════════════════════════════════════════════════════════════

def hash_password(password: str) -> str:
    return bcrypt.hashpw(password.encode("utf-8"), bcrypt.gensalt()).decode("utf-8")

def verify_password(password: str, hashed: str) -> bool:
    return bcrypt.checkpw(password.encode("utf-8"), hashed.encode("utf-8"))

def create_token(user_id: str, email: str, name: str) -> str:
    now = datetime.now(timezone.utc)
    payload = {
        "sub": user_id,
        "email": email,
        "name": name,
        "iat": int(now.timestamp()),
        "exp": int((now + timedelta(days=30)).timestamp()),
    }
    return jwt.encode(payload, JWT_SECRET, algorithm="HS256")

def decode_token(token: str) -> dict:
    return jwt.decode(token, JWT_SECRET, algorithms=["HS256"])

def require_auth(f):
    """Decorator: extract and verify JWT from Authorization header."""
    @wraps(f)
    def decorated(*args, **kwargs):
        auth = request.headers.get("Authorization", "")
        if not auth.startswith("Bearer "):
            return jsonify({"error": "Authentication required."}), 401
        token = auth.split(" ", 1)[1]
        try:
            payload = decode_token(token)
            request.user = payload
        except jwt.ExpiredSignatureError:
            return jsonify({"error": "Session expired. Please sign in again."}), 401
        except jwt.InvalidTokenError:
            return jsonify({"error": "Invalid token."}), 401
        return f(*args, **kwargs)
    return decorated

# ════════════════════════════════════════════════════════════════════════════
#   DB HELPERS (abstract Mongo vs in-memory)
# ════════════════════════════════════════════════════════════════════════════

def db_find_user(email: str):
    if db is not None:
        return users_col.find_one({"email": email})
    return _mem_users.get(email)

def db_create_user(email: str, name: str, password: str) -> str:
    uid = str(uuid.uuid4())
    user = {
        "_id": uid,
        "email": email,
        "name": name,
        "password": hash_password(password),
        "created_at": datetime.utcnow().isoformat(),
    }
    if db is not None:
        try:
            users_col.insert_one(user)
        except DuplicateKeyError:
            raise ValueError("An account with this email already exists.")
    else:
        if email in _mem_users:
            raise ValueError("An account with this email already exists.")
        _mem_users[email] = user
    return uid

def db_get_user_podcasts(user_id: str) -> list:
    if db is not None:
        return list(
            podcasts_col.find({"user_id": user_id}, {"_id": 0})
            .sort("created_at", -1)
            .limit(100)
        )
    return [p for p in _mem_podcasts if p.get("user_id") == user_id]

def db_save_podcast(entry: dict):
    if db is not None:
        podcasts_col.insert_one(entry)
    else:
        _mem_podcasts.insert(0, entry)

def db_delete_podcast(podcast_id: str, user_id: str):
    global _mem_podcasts
    if db is not None:
        podcasts_col.delete_one({"podcast_id": podcast_id, "user_id": user_id})
    else:
        _mem_podcasts = [
            p for p in _mem_podcasts
            if not (p["podcast_id"] == podcast_id and p["user_id"] == user_id)
        ]

def db_find_by_share_id(share_id: str):
    if db is not None:
        return podcasts_col.find_one({"share_id": share_id}, {"_id": 0})
    return next((p for p in _mem_podcasts if p.get("share_id") == share_id), None)

def db_rename_podcast(podcast_id: str, user_id: str, new_title: str):
    if db is not None:
        podcasts_col.update_one(
            {"podcast_id": podcast_id, "user_id": user_id},
            {"$set": {"title": new_title}},
        )
    else:
        for p in _mem_podcasts:
            if p["podcast_id"] == podcast_id and p["user_id"] == user_id:
                p["title"] = new_title
                break

# ════════════════════════════════════════════════════════════════════════════
#   AUTH ROUTES
# ════════════════════════════════════════════════════════════════════════════

@app.route("/api/auth/signup", methods=["POST"])
def signup():
    data     = request.get_json() or {}
    name     = (data.get("name") or "").strip()
    email    = (data.get("email") or "").strip().lower()
    password = (data.get("password") or "")

    if not name or not email or not password:
        return jsonify({"error": "Name, email and password are required."}), 400
    if len(password) < 8:
        return jsonify({"error": "Password must be at least 8 characters."}), 400
    if db_find_user(email):
        return jsonify({"error": "An account with this email already exists."}), 409

    try:
        uid = db_create_user(email, name, password)
    except ValueError as e:
        return jsonify({"error": str(e)}), 409
    except Exception as e:
        log.exception("Signup error: %s", e)
        return jsonify({"error": "Failed to create account. Please try again."}), 500

    token = create_token(uid, email, name)
    return jsonify({"token": token, "user": {"id": uid, "email": email, "name": name}}), 201


@app.route("/api/auth/login", methods=["POST"])
def login():
    data     = request.get_json() or {}
    email    = (data.get("email") or "").strip().lower()
    password = (data.get("password") or "")

    user = db_find_user(email)
    if not user or not verify_password(password, user["password"]):
        return jsonify({"error": "Invalid email or password."}), 401

    uid   = str(user["_id"])
    token = create_token(uid, email, user["name"])
    return jsonify({"token": token, "user": {"id": uid, "email": email, "name": user["name"]}}), 200


@app.route("/api/auth/me", methods=["GET"])
@require_auth
def me():
    return jsonify({
        "user": {
            "id":    request.user["sub"],
            "email": request.user["email"],
            "name":  request.user["name"],
        }
    }), 200

# ════════════════════════════════════════════════════════════════════════════
#   PODCAST HISTORY ROUTES
# ════════════════════════════════════════════════════════════════════════════

@app.route("/api/podcasts", methods=["GET"])
@require_auth
def get_podcasts():
    items = db_get_user_podcasts(request.user["sub"])
    result = [
        {
            "podcast_id":     p.get("podcast_id"),
            "title":          p.get("title") or p.get("filename", "Untitled"),
            "filename":       p.get("filename"),
            "created_at":     p.get("created_at"),
            "share_id":       p.get("share_id"),
            "script_preview": (p.get("script") or "")[:200],
        }
        for p in items
    ]
    return jsonify({"podcasts": result}), 200


@app.route("/api/podcasts/<podcast_id>", methods=["GET"])
@require_auth
def get_podcast(podcast_id):
    items = db_get_user_podcasts(request.user["sub"])
    p = next((x for x in items if x.get("podcast_id") == podcast_id), None)
    if not p:
        return jsonify({"error": "Not found."}), 404
    return jsonify({"podcast": {k: v for k, v in p.items() if k != "_id"}}), 200


@app.route("/api/podcasts/<podcast_id>", methods=["DELETE"])
@require_auth
def delete_podcast(podcast_id):
    db_delete_podcast(podcast_id, request.user["sub"])
    return jsonify({"ok": True}), 200


@app.route("/api/podcasts/<podcast_id>/rename", methods=["PATCH"])
@require_auth
def rename_podcast(podcast_id):
    data      = request.get_json() or {}
    new_title = (data.get("title") or "").strip()
    if not new_title:
        return jsonify({"error": "Title is required."}), 400
    db_rename_podcast(podcast_id, request.user["sub"], new_title)
    return jsonify({"ok": True}), 200


@app.route("/api/share/<share_id>", methods=["GET"])
def get_shared(share_id):
    """Public endpoint — no auth required."""
    p = db_find_by_share_id(share_id)
    if not p:
        return jsonify({"error": "Shared podcast not found."}), 404
    return jsonify({
        "title":      p.get("title") or p.get("filename", "Podcast"),
        "script":     p.get("script", ""),
        "audio":      p.get("audio", ""),
        "filename":   p.get("filename", ""),
        "created_at": p.get("created_at", ""),
    }), 200

# ════════════════════════════════════════════════════════════════════════════
#   TEXT EXTRACTION
# ════════════════════════════════════════════════════════════════════════════

def extract_text(file_bytes: bytes, filename: str) -> str:
    ext = filename.rsplit(".", 1)[-1].lower()
    log.info("Extracting text from .%s (%.1f KB)…", ext, len(file_bytes) / 1024)

    if ext == "pdf":
        text = _extract_pdf(file_bytes)

    elif ext in ("docx", "doc"):
        try:
            doc  = DocxDocument(io.BytesIO(file_bytes))
            parts = []
            for para in doc.paragraphs:
                t = para.text.strip()
                if t:
                    parts.append(t)
            text = "\n".join(parts)
            if not text.strip():
                raise ValueError(
                    "No text could be extracted from this Word document. "
                    "If it is a .doc (old binary format), please save it as .docx first."
                )
        except Exception as e:
            if "No text" in str(e):
                raise
            raise ValueError(
                f"Could not read the Word document: {e}. "
                "If it is a .doc (old binary format), please convert it to .docx."
            )

    elif ext in ("ppt", "pptx"):
        try:
            prs   = Presentation(io.BytesIO(file_bytes))
            lines = []
            for slide_num, slide in enumerate(prs.slides, 1):
                lines.append(f"\n[Slide {slide_num}]")
                for shape in slide.shapes:
                    if shape.has_text_frame:
                        for para in shape.text_frame.paragraphs:
                            t = para.text.strip()
                            if t:
                                lines.append(t)
            text = "\n".join(lines)
        except Exception as e:
            raise ValueError(f"Could not read the PowerPoint file: {e}")

    elif ext == "txt":
        for enc in ("utf-8", "utf-16", "latin-1"):
            try:
                text = file_bytes.decode(enc)
                break
            except (UnicodeDecodeError, ValueError):
                continue
        else:
            text = file_bytes.decode("latin-1", errors="replace")

    elif ext in ("md", "markdown"):
        for enc in ("utf-8", "latin-1"):
            try:
                text = file_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            text = file_bytes.decode("latin-1", errors="replace")
        # Strip Markdown syntax for cleaner LLM processing
        text = re.sub(r"#{1,6}\s+", "", text)          # headings
        text = re.sub(r"\*{1,2}([^*]+)\*{1,2}", r"\1", text)  # bold/italic
        text = re.sub(r"`{1,3}[^`]*`{1,3}", "", text)  # code
        text = re.sub(r"!\[.*?\]\(.*?\)", "", text)     # images
        text = re.sub(r"\[([^\]]+)\]\([^\)]+\)", r"\1", text)  # links

    else:
        raise ValueError(f"Unsupported file type: .{ext}")

    cleaned = _clean_text(text)
    log.info("Extracted %d chars / ~%d words.", len(cleaned), len(cleaned.split()))

    if len(cleaned.strip()) < 50:
        raise ValueError(
            "No meaningful text could be extracted from this file. "
            "If it is a scanned PDF, install Tesseract OCR. "
            "If it is a binary .doc file, convert it to .docx."
        )
    return cleaned


def _extract_pdf(file_bytes: bytes) -> str:
    reader      = pypdf.PdfReader(io.BytesIO(file_bytes))
    total_pages = len(reader.pages)
    log.info("PDF: %d page(s).", total_pages)

    pages_text, empty_pages = [], 0
    for page in reader.pages:
        page_text = page.extract_text() or ""
        if not page_text.strip():
            empty_pages += 1
        else:
            pages_text.append(page_text)

    # If more than half of pages are empty — likely scanned
    if total_pages > 0 and empty_pages / total_pages > 0.5:
        if not OCR_AVAILABLE:
            raise ValueError(
                "This PDF appears to be scanned (image-only). "
                "Install tesseract-ocr and pdf2image to enable OCR: "
                "  Windows: choco install tesseract; pip install pdf2image pytesseract"
                "  macOS: brew install tesseract poppler"
                "  Linux: sudo apt-get install -y tesseract-ocr poppler-utils"
            )
        return _ocr_pdf(file_bytes, total_pages)

    return "\n".join(pages_text)


def _ocr_pdf(file_bytes: bytes, total_pages: int) -> str:
    dpi = 150 if total_pages > 30 else 200
    log.info("OCR: %d pages @ %d DPI…", total_pages, dpi)
    t0 = time.time()
    images = convert_from_bytes(file_bytes, dpi=dpi, fmt="jpeg", thread_count=4)

    def _ocr_page(args):
        idx, img = args
        try:
            return idx, pytesseract.image_to_string(img, lang="eng", config="--oem 3 --psm 3")
        except Exception:
            return idx, ""

    results: dict[int, str] = {}
    with ThreadPoolExecutor(max_workers=4) as ex:
        for idx, text in ex.map(_ocr_page, enumerate(images)):
            results[idx] = text

    combined = "\n".join(results.get(i, "") for i in range(len(images)))
    log.info("OCR done: %d chars in %.1fs.", len(combined), time.time() - t0)
    if not combined.strip():
        raise ValueError("OCR extracted no text. The PDF may be very low quality.")
    return combined


def _clean_text(raw: str) -> str:
    """Clean extracted text — preserve Unicode, remove only control characters."""
    # Remove control chars except newline/tab
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", raw)
    # Collapse horizontal whitespace
    text = re.sub(r"[ \t]+", " ", text)
    # Collapse excessive blank lines (keep at most 2 consecutive)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()

# ════════════════════════════════════════════════════════════════════════════
#   BOILERPLATE FILTERING
# ════════════════════════════════════════════════════════════════════════════

_BOILERPLATE_LINE_PATTERNS = [
    r"^page\s*(no|number)?[\s.:]*\d*$",
    r"^-\s*\d+\s*-$",
    r"^\d+\s*\|?\s*p\s*a\s*g\s*e$",
    r"signature\s*of\s*(the\s*)?(faculty|examiner|supervisor|guide|hod)",
    r"^(faculty|examiner|hod|supervisor|guide)\s*(signature)?[\s.:_-]*$",
    r"verified\s*by",
    r"approved\s*by",
    r"roll\s*(no|number)\s*[:\-.]?\s*\d*",
    r"register\s*(no|number)\s*[:\-.]?\s*\d*",
    r"^(table\s*of\s*contents?|index|contents?)$",
    r"(university|institute|college|department)\s*of\s*(technology|science|engineering|arts)",
    r"(autonomous|affiliated\s*to|accredited\s*by)",
    r"(naac|nba|ugc|aicte)\s*(accredited|approved|recognized)?",
    r"(academic\s*year|batch)\s*[:\-.]?\s*\d{4}",
    r"^about\s*(the\s*)?(author|writer)s?$",
    r"all\s*rights?\s*reserved",
    r"copyright\s*\©?\s*\d{4}",
    r"isbn\s*[:\-.]?\s*[\d\-]+",
    r"www\.[a-z0-9\-]+\.[a-z]{2,}",
    r"^https?://",
    r"^[_\-=*#~.]{3,}$",
    r"^[\W\s]{0,3}$",
]
_BOILERPLATE_LINE_RE = re.compile("|".join(_BOILERPLATE_LINE_PATTERNS), re.IGNORECASE)
_BOILERPLATE_PARA_RE = re.compile(
    r"(table\s*of\s*contents?|pin\s*code|phone\s*no|fax\s*no)", re.IGNORECASE
)


def _regex_filter(text: str) -> str:
    paragraphs = re.split(r"\n{2,}", text)
    kept = []
    for para in paragraphs:
        if _BOILERPLATE_PARA_RE.search(para):
            continue
        lines = para.splitlines()
        good  = [l for l in lines if not _BOILERPLATE_LINE_RE.match(l.strip())]
        if len(good) < 2 and len(lines) > 3:
            continue
        cleaned = "\n".join(good).strip()
        if cleaned:
            kept.append(cleaned)
    return "\n\n".join(kept)


LLM_FILTER_PROMPT = """\
Is this text chunk MEANINGFUL CONTENT (concepts, data, arguments, findings) worth discussing in a podcast?
Or is it BOILERPLATE (table of contents, author bio, cover page, signatures, page numbers, copyright notices)?
Reply ONLY with: KEEP or DISCARD

CHUNK:
{chunk}
"""


def _llm_filter_chunks(chunks: list[str]) -> list[str]:
    def _filter_one(chunk):
        if len(chunk.split()) < 20:
            return None
        try:
            v = _llm(LLM_FILTER_PROMPT.format(chunk=chunk[:1500]), max_tokens=5).strip().upper()
            if v.startswith("KEEP"):
                return chunk
        except Exception:
            return chunk  # keep on error
        return None

    with ThreadPoolExecutor(max_workers=8) as ex:
        results = list(ex.map(_filter_one, chunks))
    return [r for r in results if r is not None]


def filter_boilerplate(text: str) -> str:
    after_regex = _regex_filter(text)
    if not after_regex.strip():
        after_regex = text
    # Split by paragraphs for LLM filtering
    candidates = [c.strip() for c in re.split(r"\n{2,}", after_regex) if len(c.strip()) > 80]
    if not candidates:
        candidates = [after_regex]
    kept = _llm_filter_chunks(candidates)
    return "\n\n".join(kept) if kept else after_regex

# ════════════════════════════════════════════════════════════════════════════
#   LLM WRAPPER (Groq primary → Gemini fallback)
# ════════════════════════════════════════════════════════════════════════════

def _llm(prompt: str, max_tokens: int = 1024, retries: int = 3) -> str:
    """
    Call the LLM. Tries Groq first; if unavailable or all retries fail,
    falls back to Gemini (if configured). Raises RuntimeError if both fail.
    """
    # ── Try Groq ──────────────────────────────────────────────────────────
    if groq_client is not None:
        last_err = None
        for attempt in range(1, retries + 1):
            try:
                resp = groq_client.chat.completions.create(
                    model=GROQ_MODEL,
                    messages=[{"role": "user", "content": prompt}],
                    max_tokens=max_tokens,
                    temperature=0.7,
                )
                return resp.choices[0].message.content.strip()
            except Exception as e:
                last_err = e
                err_str = str(e).lower()
                # Immediately fall through to Gemini on auth errors
                if "401" in err_str or "invalid" in err_str or "unauthorized" in err_str:
                    log.warning("Groq auth error — falling back to Gemini: %s", e)
                    break
                log.warning("Groq attempt %d/%d: %s", attempt, retries, e)
                if attempt < retries:
                    time.sleep(2 * attempt)

    # ── Try Gemini fallback ────────────────────────────────────────────────
    if gemini_client is not None:
        try:
            response = gemini_client.models.generate_content(
                model="gemini-2.0-flash",
                contents=prompt,
            )
            return response.text.strip()
        except Exception as e:
            raise RuntimeError(
                f"Both Groq and Gemini LLM calls failed. "
                f"Please check your API keys in .env. Last error: {e}"
            )

    raise RuntimeError(
        "No LLM is available. "
        "Set GROQ_API_KEY (and optionally GEMINI_API_KEY) in your .env file. "
        "Get a free Groq key at https://console.groq.com/"
    )

# ════════════════════════════════════════════════════════════════════════════
#   TEXT CHUNKING & SUMMARISATION
# ════════════════════════════════════════════════════════════════════════════

def chunk_text(text: str, target_chunk_size: int = 2000) -> list[str]:
    """
    Split text into chunks, preferring paragraph boundaries.
    Falls back to word-count splitting if paragraphs are too large.
    """
    paragraphs = [p.strip() for p in re.split(r"\n{2,}", text) if p.strip()]
    chunks, current = [], ""
    for para in paragraphs:
        if len(current) + len(para) + 2 <= target_chunk_size:
            current = (current + "\n\n" + para).strip()
        else:
            if current:
                chunks.append(current)
            # Para itself is too large — split by sentences
            if len(para) > target_chunk_size:
                sentences = re.split(r"(?<=[.!?])\s+", para)
                sub = ""
                for sent in sentences:
                    if len(sub) + len(sent) + 1 <= target_chunk_size:
                        sub = (sub + " " + sent).strip()
                    else:
                        if sub:
                            chunks.append(sub)
                        sub = sent[:target_chunk_size]
                if sub:
                    chunks.append(sub)
                current = ""
            else:
                current = para
    if current:
        chunks.append(current)
    log.info("Chunked into %d pieces.", len(chunks))
    return chunks


def summarise_chunks(chunks: list[str]) -> list[str]:
    summaries = []
    for i, chunk in enumerate(chunks, 1):
        s = _llm(f"Summarise in 100–150 words, preserving all key ideas and facts:\n\n{chunk}")
        summaries.append(s)
        if i % 5 == 0:
            log.info("  Summarised %d/%d chunks.", i, len(chunks))
    return summaries


def hierarchical_summarise(summaries: list[str]) -> list[str]:
    if len(summaries) <= 30:
        return summaries
    batches = [summaries[i:i+7] for i in range(0, len(summaries), 7)]
    return [
        _llm("Combine into ONE dense paragraph of 80–100 words:\n\n" + "\n\n".join(f"- {s}" for s in b))
        for b in batches
    ]

# ════════════════════════════════════════════════════════════════════════════
#   SCRIPT GENERATION
# ════════════════════════════════════════════════════════════════════════════

SCRIPT_PROMPT = """\
Write a natural, engaging podcast conversation between two hosts — Alex and Jordan.

RULES:
- Every line must start with exactly: Alex: <text>  OR  Jordan: <text>
- No stage directions, no narration, no scene descriptions
- Conversational, enthusiastic, educational tone
- Short to medium sentences — natural spoken English
- Target ~{target} words total
- Cover ALL the key points from the summaries below
- Add smooth transitions between topics
- Alex introduces topics; Jordan adds insights and asks follow-up questions

SUMMARIES:
{summaries}

BEGIN THE PODCAST:
"""

LINE_RE = re.compile(r"^(Alex|Jordan)\s*:\s*(.+)$", re.IGNORECASE)


def generate_script(summaries: list[str]) -> str:
    combined = "\n\n".join(summaries)
    target   = max(300, min(sum(len(s) for s in summaries) // 20, 2400))
    if len(combined) > 40000:
        combined = combined[:40000] + "\n[…content truncated for length]"
    log.info("Generating script (~%d words)…", target)
    script = _llm(
        SCRIPT_PROMPT.format(summaries=combined, target=target),
        max_tokens=min(int(target * 1.4) + 400, 8192),
    )
    # Validate output has dialogue lines
    if not LINE_RE.search(script):
        log.warning("Script generation returned unexpected format; retrying once…")
        script = _llm(
            SCRIPT_PROMPT.format(summaries=combined[:20000], target=min(target, 800)),
            max_tokens=4096,
        )
    return script


def parse_script(script: str) -> list[dict]:
    dialogue, last = [], "Alex"
    for line in script.splitlines():
        line = line.strip()
        if not line:
            continue
        m = LINE_RE.match(line)
        speaker = m.group(1).capitalize() if m else last
        text    = m.group(2).strip()      if m else line
        if not text:
            continue
        dialogue.append({
            "speaker":  speaker,
            "text":     text,
            "voice_id": VOICE_ALEX if speaker == "Alex" else VOICE_JORDAN,
        })
        last = speaker
    return dialogue

# ════════════════════════════════════════════════════════════════════════════
#   AUDIO GENERATION (ElevenLabs SDK v2.x — MP3 output)
# ════════════════════════════════════════════════════════════════════════════

_MAX_TTS_CHARS = 500   # ElevenLabs recommended chunk size


def _split_tts(text: str, size: int = _MAX_TTS_CHARS) -> list[str]:
    """Split text into TTS-safe chunks at sentence boundaries."""
    if len(text) <= size:
        return [text]
    sentences = re.split(r"(?<=[.!?])\s+", text)
    chunks, cur = [], ""
    for sent in sentences:
        if len(cur) + len(sent) + 1 <= size:
            cur = (cur + " " + sent).strip()
        else:
            if cur:
                chunks.append(cur)
            cur = sent[:size]
    if cur:
        chunks.append(cur)
    return chunks or [text[:size]]


def _tts(text: str, voice_id: str, retries: int = 3) -> bytes:
    """
    Call ElevenLabs TTS API (SDK v2.x compatible).
    Returns raw MP3 bytes.
    """
    if elevenlabs_client is None:
        raise RuntimeError(
            "ElevenLabs API key is not configured. "
            "Set ELEVENLABS_API_KEY in your .env file. "
            "Get a free key at https://elevenlabs.io/"
        )

    last_err = None
    for attempt in range(1, retries + 1):
        try:
            # SDK v2.x: convert() returns a generator of bytes chunks
            audio_chunks = elevenlabs_client.text_to_speech.convert(
                text=text,
                voice_id=voice_id,
                model_id="eleven_turbo_v2_5",   # faster, cheaper than v2
                output_format="mp3_44100_128",   # standard MP3 — reliable with v2 SDK
            )
            return b"".join(audio_chunks)
        except Exception as e:
            last_err = e
            err_str = str(e).lower()
            body_str = getattr(e, "body", None)
            if isinstance(body_str, dict):
                detail = body_str.get("detail", {})
                if isinstance(detail, dict):
                    status = detail.get("status", "")
                    if status == "missing_permissions":
                        raise RuntimeError(
                            "ElevenLabs API key is missing 'text_to_speech' permission. "
                            "Fix: Go to https://elevenlabs.io/app/settings/api-keys, "
                            "delete the current key and create a new one making sure "
                            "'Text to Speech' permission is enabled. "
                            "Then update ELEVENLABS_API_KEY in your .env file."
                        )
            # Auth error — don't retry
            if "401" in err_str or "unauthorized" in err_str:
                raise RuntimeError(
                    f"ElevenLabs authentication failed (401). "
                    f"Verify your ELEVENLABS_API_KEY in .env is correct and active. "
                    f"Error detail: {e}"
                )
            if "quota" in err_str or "limit" in err_str or "429" in err_str:
                raise RuntimeError(
                    "ElevenLabs quota exceeded. "
                    "Your free tier allows 10,000 characters/month. "
                    "Try a shorter document or upgrade your ElevenLabs plan."
                )
            log.warning("TTS attempt %d/%d: %s", attempt, retries, e)
            if attempt < retries:
                time.sleep(2 * attempt)

    raise RuntimeError(f"ElevenLabs TTS failed after {retries} retries: {last_err}")


# Silence between speaker turns (ID3-free minimal MP3 silence ~0.3s at 44100Hz)
# We use a short pause by adding small empty segments
_SILENCE_MS = 350  # ms of silence between turns


def _make_silence_mp3() -> bytes:
    """Return minimal valid MP3 silence bytes (~350ms, mono 44100)."""
    # We'll return empty bytes and handle pauses in the client (audio element handles it naturally)
    return b""


def generate_audio(dialogue: list[dict]) -> bytes:
    """
    Convert dialogue to audio. Each speaker line is voiced separately.
    Returns concatenated MP3 bytes. Uses parallel execution to speed up requests.
    """
    if not dialogue:
        raise ValueError("No dialogue lines to convert to audio.")

    # Flatten the dialogue lines into individual TTS chunks with their original order
    tts_tasks = []
    task_idx = 0
    for i, entry in enumerate(dialogue, 1):
        text     = entry["text"]
        voice_id = entry["voice_id"]
        speaker  = entry["speaker"]
        for chunk in _split_tts(text):
            if chunk.strip():
                tts_tasks.append({
                    "idx": task_idx,
                    "line_num": i,
                    "speaker": speaker,
                    "chunk": chunk,
                    "voice_id": voice_id
                })
                task_idx += 1

    if not tts_tasks:
        raise ValueError("No text found in dialogue lines to convert to audio.")

    # Task runner for ThreadPoolExecutor
    def _tts_task_runner(task):
        try:
            mp3_bytes = _tts(task["chunk"], task["voice_id"])
            log.info("TTS ✅ line %d (%s) chunk %d done", task["line_num"], task["speaker"], task["idx"])
            return task["idx"], mp3_bytes
        except Exception as e:
            log.warning("TTS ⚠️ line %d (chunk %d) failed: %s", task["line_num"], task["idx"], e)
            raise

    # Call ElevenLabs in parallel (max 3 concurrent requests to prevent rate limit spikes)
    results = {}
    errors = 0
    with ThreadPoolExecutor(max_workers=3) as executor:
        futures = {executor.submit(_tts_task_runner, task): task for task in tts_tasks}
        for future in futures:
            task = futures[future]
            try:
                idx, mp3_bytes = future.result()
                results[idx] = mp3_bytes
            except Exception as e:
                errors += 1
                if errors > len(tts_tasks) * 0.3:
                    # Cancel other tasks and raise exception
                    executor.shutdown(wait=False, cancel_futures=True)
                    raise RuntimeError(
                        f"Too many TTS errors ({errors}). "
                        "Check your ElevenLabs API key and quota."
                    ) from e

    # Reconstruct segments in order
    segments = []
    for idx in range(len(tts_tasks)):
        if idx in results:
            segments.append(results[idx])
        else:
            log.warning("Missing audio segment for chunk %d", idx)

    if not segments:
        raise RuntimeError(
            "Audio generation produced no output. "
            "Check your ElevenLabs API key and account quota."
        )

    audio = b"".join(segments)
    log.info("Audio: %.1f KB total MP3.", len(audio) / 1024)
    return audio

# ════════════════════════════════════════════════════════════════════════════
#   MAIN PIPELINE
# ════════════════════════════════════════════════════════════════════════════

def run_pipeline(file_bytes: bytes, filename: str) -> dict:
    t0 = time.time()
    log.info("=== Pipeline START: %s ===", filename)

    text       = extract_text(file_bytes, filename)
    filtered   = filter_boilerplate(text)
    if not filtered.strip():
        filtered = text

    chunks = chunk_text(filtered)
    if not chunks:
        raise ValueError("No meaningful content found after filtering.")

    summaries  = summarise_chunks(chunks)
    final_sums = hierarchical_summarise(summaries)
    script     = generate_script(final_sums)
    dialogue   = parse_script(script)

    if not dialogue:
        raise ValueError("Script parsing produced no dialogue lines.")

    audio_bytes = generate_audio(dialogue)
    audio_b64   = base64.b64encode(audio_bytes).decode("ascii")

    log.info("=== Pipeline DONE in %.1fs ===", time.time() - t0)
    return {"script": script, "audio": audio_b64, "audio_format": "mp3"}

# ════════════════════════════════════════════════════════════════════════════
#   MAIN PODCAST ROUTE
# ════════════════════════════════════════════════════════════════════════════

@app.route("/api/generate-podcast", methods=["POST"])
@require_auth
def generate_podcast():
    if "file" not in request.files:
        return jsonify({"error": "No file attached to the request."}), 400

    f = request.files["file"]
    if not f.filename or not allowed_file(f.filename):
        return jsonify({
            "error": (
                "Unsupported file type. "
                "Accepted formats: PDF, TXT, DOCX, DOC, PPT, PPTX, MD"
            )
        }), 400

    file_bytes = f.read()
    if not file_bytes:
        return jsonify({"error": "The uploaded file is empty."}), 400
    if len(file_bytes) > 10 * 1024 * 1024:
        return jsonify({"error": "File exceeds the 10 MB limit."}), 413

    log.info(
        "📄 File: %s (%.1f KB) — user: %s",
        f.filename, len(file_bytes) / 1024, request.user["email"],
    )

    # Pre-flight: warn if API keys are still placeholder
    if _is_fake(GROQ_API_KEY) and gemini_client is None:
        return jsonify({
            "error": (
                "No LLM API key is configured. "
                "Add your GROQ_API_KEY to the .env file at the project root. "
                "Get a free key at https://console.groq.com/"
            )
        }), 503

    if _is_fake(ELEVENLABS_API_KEY):
        return jsonify({
            "error": (
                "ElevenLabs API key is not configured. "
                "Add your ELEVENLABS_API_KEY to the .env file at the project root. "
                "Get a free key at https://elevenlabs.io/"
            )
        }), 503

    try:
        result = run_pipeline(file_bytes, f.filename)
    except ValueError as e:
        return jsonify({"error": str(e)}), 422
    except RuntimeError as e:
        return jsonify({"error": str(e)}), 502
    except Exception as e:
        log.exception("Pipeline error: %s", e)
        return jsonify({"error": "An internal error occurred. Check the server logs."}), 500

    share_id   = str(uuid.uuid4()).replace("-", "")[:16]
    podcast_id = str(uuid.uuid4())
    entry = {
        "podcast_id":  podcast_id,
        "user_id":     request.user["sub"],
        "filename":    f.filename,
        "title":       f.filename.rsplit(".", 1)[0],
        "script":      result["script"],
        "audio":       result["audio"],
        "audio_format": result.get("audio_format", "mp3"),
        "created_at":  datetime.utcnow().isoformat(),
        "share_id":    share_id,
    }
    db_save_podcast(entry)
    log.info("✅ Saved podcast %s (share: %s)", podcast_id, share_id)

    return jsonify({
        "podcast_id":   podcast_id,
        "script":       result["script"],
        "audio":        result["audio"],
        "audio_format": result.get("audio_format", "mp3"),
        "share_id":     share_id,
    }), 200

# ════════════════════════════════════════════════════════════════════════════
#   STATUS & FRONTEND SERVING
# ════════════════════════════════════════════════════════════════════════════

@app.route("/api/status", methods=["GET"])
def status():
    groq_ok    = groq_client is not None and not _is_fake(GROQ_API_KEY)
    eleven_ok  = elevenlabs_client is not None and not _is_fake(ELEVENLABS_API_KEY)
    gemini_ok  = gemini_client is not None

    return jsonify({
        "status":         "online",
        "service":        "AI Podcast Generator",
        "version":        "2.0.0",
        "groq":           "configured" if groq_ok else "missing_key",
        "elevenlabs":     "configured" if eleven_ok else "missing_key",
        "gemini":         "configured" if gemini_ok else "disabled",
        "ocr_support":    OCR_AVAILABLE,
        "db":             "mongodb" if db is not None else "memory",
        "ready":          groq_ok or gemini_ok,
        "audio_ready":    eleven_ok,
    })


@app.route("/", defaults={"path": ""})
@app.route("/<path:path>")
def serve_frontend(path):
    """Serve the SPA for all non-API routes."""
    if path and path.startswith("api/"):
        return jsonify({"error": "Not found"}), 404
    return send_from_directory("../frontend", "index.html")

# ════════════════════════════════════════════════════════════════════════════
#   ENTRY POINT
# ════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))

    groq_ok   = groq_client is not None and not _is_fake(GROQ_API_KEY)
    eleven_ok = elevenlabs_client is not None and not _is_fake(ELEVENLABS_API_KEY)

    print("\n" + "=" * 62)
    print("  🎙  AI PODCAST GENERATOR  v2.0")
    print(f"  🌐  http://localhost:{port}")
    print(f"  🤖  Groq LLM:      {'✅ Ready' if groq_ok else '❌ Key missing — add GROQ_API_KEY to .env'}")
    print(f"  🔊  ElevenLabs:    {'✅ Ready' if eleven_ok else '❌ Key missing — add ELEVENLABS_API_KEY to .env'}")
    print(f"  🤖  Gemini backup: {'✅ Ready' if gemini_ok else '— Not configured (optional)'}")
    print(f"  🗄   Database:      {'MongoDB Atlas' if db is not None else 'In-memory (set MONGO_URI for persistence)'}")
    print(f"  🔍  OCR Support:   {'✅ Enabled' if OCR_AVAILABLE else '— Disabled (install tesseract + pdf2image)'}")
    if not groq_ok and not eleven_ok:
        print()
        print("  ⚠️  WARNING: Add real API keys to .env before generating podcasts.")
        print("     GROQ_API_KEY    → https://console.groq.com/")
        print("     ELEVENLABS_API_KEY → https://elevenlabs.io/")
    print("=" * 62 + "\n")

    app.run(
        host="0.0.0.0",
        port=port,
        debug=os.environ.get("FLASK_ENV") == "development",
    )
