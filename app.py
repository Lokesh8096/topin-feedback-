import base64
import json
import os
import secrets
import smtplib
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from html import escape
from pathlib import Path

# Load .env file if present
_env_file = Path(__file__).resolve().parent / ".env"
if _env_file.exists():
    for _line in _env_file.read_text().splitlines():
        _line = _line.strip()
        if _line and not _line.startswith("#") and "=" in _line:
            _k, _v = _line.split("=", 1)
            os.environ.setdefault(_k.strip(), _v.strip())

import pandas as pd
from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse
from fastapi.templating import Jinja2Templates
from google.auth.transport.requests import Request as GoogleRequest
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import Flow
from starlette.middleware.sessions import SessionMiddleware


BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
REPORT_DIR = BASE_DIR / "reports"
CACHE_DIR = BASE_DIR / "cache"
TOKENS_FILE = BASE_DIR / "tokens.json"
UPLOAD_DIR.mkdir(exist_ok=True)
REPORT_DIR.mkdir(exist_ok=True)
CACHE_DIR.mkdir(exist_ok=True)

def _get_session_secret() -> str:
    env_secret = os.getenv("SESSION_SECRET")
    if env_secret:
        return env_secret
    secret_file = BASE_DIR / ".session_secret"
    if secret_file.exists():
        return secret_file.read_text().strip()
    new_secret = secrets.token_hex(32)
    secret_file.write_text(new_secret)
    return new_secret

SESSION_SECRET = _get_session_secret()

app = FastAPI(title="AI Exam Evaluation System")
app.add_middleware(SessionMiddleware, secret_key=SESSION_SECRET)
templates = Jinja2Templates(directory=str(BASE_DIR / "templates"))

# Per-user isolated data: each manager's uploads and results are stored separately.
# Key = logged-in email, value = {"results": list, "report_path": Path | None}
_user_data: dict = {}

_DATA_TTL = 2 * 60 * 60  # 2 hours in seconds


def _get_user_store(email: str) -> dict:
    if email in _user_data:
        store = _user_data[email]
        # Expire data after 2 hours
        if store.get("results") and store.get("expires_at", 0) < time.time():
            _user_data[email] = {"results": [], "report_path": None, "expires_at": 0}
    else:
        _user_data[email] = {"results": [], "report_path": None, "expires_at": 0}
    return _user_data[email]

MISTRAL_API_KEY = os.getenv("MISTRAL_API_KEY", "")
MISTRAL_API_URL = "https://api.mistral.ai/v1/chat/completions"
MISTRAL_MODEL = os.getenv("MISTRAL_MODEL", "mistral-small-latest")

# ── Microsoft Graph config ─────────────────────────────────────────────────────
MS_CLIENT_ID     = os.getenv("MS_CLIENT_ID", "")
MS_CLIENT_SECRET = os.getenv("MS_CLIENT_SECRET", "")
MS_REDIRECT_URI  = os.getenv("MS_REDIRECT_URI", "http://localhost:8000/ms/callback")
MS_TENANT_ID     = os.getenv("MS_TENANT_ID", "common")   # "common" = any work/personal MS account
MS_SCOPES        = "https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/User.Read offline_access openid email"

GOOGLE_REDIRECT_URI = os.getenv("GOOGLE_REDIRECT_URI", "http://localhost:8000/oauth/callback")
GMAIL_SEND_SCOPE = "https://www.googleapis.com/auth/gmail.send"
OAUTH_SCOPES = [
    GMAIL_SEND_SCOPE,
    "openid",
    "https://www.googleapis.com/auth/userinfo.email",
]

CREDENTIALS_FILE = BASE_DIR / "credentials.json"

def _load_google_client_config() -> dict:
    """Load client_id/secret from credentials.json or env vars."""
    if CREDENTIALS_FILE.exists():
        with open(CREDENTIALS_FILE) as f:
            data = json.load(f)
        # credentials.json has either a "web" or "installed" key
        info = data.get("web") or data.get("installed") or {}
        return {
            "client_id": info.get("client_id", ""),
            "client_secret": info.get("client_secret", ""),
        }
    return {
        "client_id": os.getenv("GOOGLE_CLIENT_ID", ""),
        "client_secret": os.getenv("GOOGLE_CLIENT_SECRET", ""),
    }

_google_config = _load_google_client_config()
GOOGLE_CLIENT_ID = _google_config["client_id"]
GOOGLE_CLIENT_SECRET = _google_config["client_secret"]


# Add reference material links here when ready, e.g.:
# {"title": "Python OOP Guide", "url": "https://example.com/oop"}
REFERENCE_LINKS = []

CONCEPT_RESOURCES = [
    {
        "keywords": ["html", "hypertext", "markup", "web page", "webpage", "tags", "elements", "dom"],
        "title": "HTML — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=fe4c935d-3ad5-4bb8-a1a5-9b045ae70010&t_id=4877b6f0-3900-48e5-b05d-61b82169ebcf&s_id=7c555af9-36bb-4f27-a160-a2bbff69d0c8",
    },
    {
        "keywords": ["css", "style", "styling", "selector", "stylesheet", "flexbox", "grid", "responsive", "display"],
        "title": "CSS — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=fe4c935d-3ad5-4bb8-a1a5-9b045ae70010&t_id=4877b6f0-3900-48e5-b05d-61b82169ebcf&s_id=d6053341-83ae-4d1c-ad86-cffc40321acb",
    },
    {
        "keywords": ["box model", "margin", "padding", "border", "content area", "box sizing"],
        "title": "CSS Box Model — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=fe4c935d-3ad5-4bb8-a1a5-9b045ae70010&t_id=814c9506-b7a9-4cdf-8747-aab8d58add76&s_id=7e78c355-5cc2-451e-b0c8-77f41f5567e9",
    },
    {
        "keywords": ["bootstrap", "framework", "navbar", "grid system", "component", "card", "modal"],
        "title": "Bootstrap — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=fe4c935d-3ad5-4bb8-a1a5-9b045ae70010&t_id=a5451761-cf9a-473f-9b6e-f9bde4641239&s_id=cced1662-8460-43e2-a0c7-8c4b68af357b",
    },
    {
        "keywords": ["python", "intro", "introduction", "basics", "getting started", "syntax", "script"],
        "title": "Python Introduction — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=6bdf14a9-2664-4a96-9764-89d965de71a0&s_id=0f715c8b-aeb3-45a8-80f1-d6dfb7f3fc15",
    },
    {
        "keywords": ["variable", "data type", "datatype", "integer", "float", "string", "boolean", "list", "dict", "tuple", "set", "type"],
        "title": "Variables & Data Types — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=6bdf14a9-2664-4a96-9764-89d965de71a0&s_id=abd72d9f-4ec4-4e1f-9193-4111314482f9",
    },
    {
        "keywords": ["sequence", "instruction", "step", "flow", "execution", "program flow", "sequential"],
        "title": "Python Sequence of Instructions — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=6bdf14a9-2664-4a96-9764-89d965de71a0&s_id=3a42963e-0b53-46dc-9dc6-db532b412431",
    },
    {
        "keywords": ["input", "output", "i/o", "print", "read", "stdin", "stdout", "user input"],
        "title": "Python I/O — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=56e26399-b147-4b8b-bb2c-d4f390c2a513&s_id=2689146e-7dac-4280-8120-a5b4434ab06b",
    },
    {
        "keywords": ["type conversion", "typecast", "casting", "int()", "float()", "str()", "type casting", "implicit", "explicit conversion"],
        "title": "Python Type Conversion — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=56e26399-b147-4b8b-bb2c-d4f390c2a513&s_id=3d05cc08-d449-4013-a562-110a0845a01f",
    },
    {
        "keywords": ["relational", "comparison", "operator", "equal", "greater", "less", "==", "!=", ">=", "<="],
        "title": "Relational Operators — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=36b50c7e-806a-4834-859f-1c031bdf9942&s_id=6e7a0638-14a0-48d9-9b3d-5987dd2fcd20",
    },
    {
        "keywords": ["logical", "and", "or", "not", "boolean operator", "logic", "truth table"],
        "title": "Logical Operators — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=36b50c7e-806a-4834-859f-1c031bdf9942&s_id=3e422df5-727e-4544-aba3-3b1c595d4ff5",
    },
    {
        "keywords": ["conditional", "if", "elif", "else", "condition", "branching", "decision", "if-else"],
        "title": "Conditional Statements — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=36b50c7e-806a-4834-859f-1c031bdf9942&s_id=375ee542-79eb-4779-a229-05c5f8bac92c",
    },
    {
        "keywords": ["nested conditional", "nested if", "if inside if", "multi-level condition"],
        "title": "Nested Conditional Statements — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=9b13ad84-b75c-4328-9cd3-0c6751ae6b4d&s_id=7944b1f6-78f0-44b5-9a80-ce94b47b0924",
    },
    {
        "keywords": ["loop", "for loop", "while loop", "iteration", "looping", "recursion", "recursive", "range", "iterate"],
        "title": "Loops — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=88a029ac-5f25-41c7-8c30-57115bd29dc8&s_id=a808a4ea-050b-4d00-825e-7b2602880bf4",
    },
    {
        "keywords": ["string", "string method", "split", "join", "replace", "strip", "upper", "lower", "find", "format", "slicing"],
        "title": "String Methods — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=88a029ac-5f25-41c7-8c30-57115bd29dc8&s_id=31d610f7-6464-43d8-9f7a-e271ed895d60",
    },
    {
        "keywords": ["oop", "object", "class", "inherit", "inheritance", "polymorphism", "encapsulation", "abstraction", "method", "instance", "attribute", "constructor", "__init__"],
        "title": "OOP — NxtWave Learning",
        "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=b6025dfc-a6e3-4225-ad36-ad07ca8d9f4e&s_id=e9a21316-4749-4807-a2b9-04bfcd478018",
    },
]

FALLBACK_RESOURCE = {
    "title": "Python Introduction — NxtWave Learning",
    "url": "https://learning.ccbp.in/course?c_id=a6454e48-d030-4d49-8920-253198052232&t_id=6bdf14a9-2664-4a96-9764-89d965de71a0&s_id=0f715c8b-aeb3-45a8-80f1-d6dfb7f3fc15",
}


def find_resources_for_concept(concept: str) -> list:
    concept_lower = concept.lower()
    matched = [r for r in CONCEPT_RESOURCES if any(kw in concept_lower for kw in r["keywords"])]
    return matched if matched else [FALLBACK_RESOURCE]


# ── OAuth2 helpers ────────────────────────────────────────────────────────────

def load_tokens() -> dict:
    if TOKENS_FILE.exists():
        with open(TOKENS_FILE) as f:
            return json.load(f)
    return {}


def save_tokens(tokens: dict):
    with open(TOKENS_FILE, "w") as f:
        json.dump(tokens, f, indent=2)


def get_connected_accounts() -> list:
    return list(load_tokens().keys())


def get_oauth_credentials(email: str) -> Credentials:
    tokens = load_tokens()
    if email not in tokens:
        raise ValueError(f"No connected account found for {email}. Please disconnect and reconnect the account.")
    data = tokens[email]

    saved_scopes = data.get("scopes") or []
    if saved_scopes and GMAIL_SEND_SCOPE not in saved_scopes:
        raise ValueError(
            f"Account {email} is missing Gmail send permission. "
            "Please disconnect it and log in again to re-authorize."
        )

    creds = Credentials(
        token=data.get("token"),
        refresh_token=data["refresh_token"],
        token_uri="https://oauth2.googleapis.com/token",
        client_id=GOOGLE_CLIENT_ID,
        client_secret=GOOGLE_CLIENT_SECRET,
        scopes=saved_scopes if saved_scopes else None,
    )
    if not creds.valid:
        creds.refresh(GoogleRequest())
        tokens[email]["token"] = creds.token
        save_tokens(tokens)
    return creds


def _make_flow() -> Flow:
    return Flow.from_client_config(
        {
            "web": {
                "client_id": GOOGLE_CLIENT_ID,
                "client_secret": GOOGLE_CLIENT_SECRET,
                "redirect_uris": [GOOGLE_REDIRECT_URI],
                "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                "token_uri": "https://oauth2.googleapis.com/token",
            }
        },
        scopes=OAUTH_SCOPES,
    )


def get_userinfo(access_token: str) -> dict:
    req = urllib.request.Request(
        "https://www.googleapis.com/oauth2/v2/userinfo",
        headers={"Authorization": f"Bearer {access_token}"},
    )
    with urllib.request.urlopen(req) as resp:
        return json.loads(resp.read().decode())


# ── Microsoft Graph OAuth2 helpers ────────────────────────────────────────────

def _ms_auth_url(state: str) -> str:
    params = urllib.parse.urlencode({
        "client_id":     MS_CLIENT_ID,
        "response_type": "code",
        "redirect_uri":  MS_REDIRECT_URI,
        "response_mode": "query",
        "scope":         MS_SCOPES,
        "state":         state,
        "prompt":        "select_account",
    })
    return f"https://login.microsoftonline.com/{MS_TENANT_ID}/oauth2/v2.0/authorize?{params}"


def _ms_token_request(body: dict) -> dict:
    data = urllib.parse.urlencode(body).encode()
    req = urllib.request.Request(
        f"https://login.microsoftonline.com/{MS_TENANT_ID}/oauth2/v2.0/token",
        data=data,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )
    with urllib.request.urlopen(req) as resp:
        return json.loads(resp.read().decode())


def _ms_exchange_code(code: str) -> dict:
    return _ms_token_request({
        "client_id":     MS_CLIENT_ID,
        "client_secret": MS_CLIENT_SECRET,
        "code":          code,
        "redirect_uri":  MS_REDIRECT_URI,
        "grant_type":    "authorization_code",
    })


def _ms_refresh(refresh_token: str) -> dict:
    return _ms_token_request({
        "client_id":     MS_CLIENT_ID,
        "client_secret": MS_CLIENT_SECRET,
        "refresh_token": refresh_token,
        "grant_type":    "refresh_token",
        "scope":         MS_SCOPES,
    })


def _ms_get_valid_token(email: str) -> str:
    store = _get_user_store(email)
    ms = store.get("ms_tokens")
    if not ms:
        raise ValueError(f"No Microsoft session for {email}. Please log in again.")
    if ms.get("expires_at", 0) < time.time() + 60:
        refreshed = _ms_refresh(ms["refresh_token"])
        ms["access_token"] = refreshed["access_token"]
        ms["expires_at"]   = time.time() + refreshed.get("expires_in", 3600)
        if "refresh_token" in refreshed:
            ms["refresh_token"] = refreshed["refresh_token"]
        store["ms_tokens"] = ms
    return ms["access_token"]


def _ms_get_me(access_token: str) -> dict:
    req = urllib.request.Request(
        "https://graph.microsoft.com/v1.0/me",
        headers={"Authorization": f"Bearer {access_token}"},
    )
    with urllib.request.urlopen(req) as resp:
        return json.loads(resp.read().decode())


def _send_via_ms_graph(to_email: str, subject: str, html_content: str, sender_email: str, reply_to: str = ""):
    access_token = _ms_get_valid_token(sender_email)
    payload: dict = {
        "message": {
            "subject": subject,
            "body": {"contentType": "HTML", "content": html_content},
            "toRecipients": [{"emailAddress": {"address": to_email}}],
        },
        "saveToSentItems": True,
    }
    if reply_to:
        payload["message"]["replyTo"] = [{"emailAddress": {"address": reply_to}}]
    req = urllib.request.Request(
        "https://graph.microsoft.com/v1.0/me/sendMail",
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Authorization":  f"Bearer {access_token}",
            "Content-Type":   "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req):
            pass
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"Microsoft Graph send failed ({exc.code}): {body}") from exc


# ── Email sending ─────────────────────────────────────────────────────────────

def _build_mime(subject: str, from_addr: str, to_addr: str, html_content: str, reply_to: str = "") -> MIMEMultipart:
    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"] = from_addr
    msg["To"] = to_addr
    if reply_to:
        msg["Reply-To"] = reply_to
    msg.attach(MIMEText(html_content, "html"))
    return msg


def _send_via_smtp(message: MIMEMultipart, smtp_config: dict):
    with smtplib.SMTP(smtp_config["host"], smtp_config["port"]) as server:
        server.ehlo()
        server.starttls()
        server.ehlo()
        server.login(smtp_config["username"], smtp_config["password"])
        server.sendmail(smtp_config["username"], message["To"], message.as_string())


def _send_via_gmail_api(message: MIMEMultipart, sender_email: str):
    from googleapiclient.discovery import build as google_build
    from googleapiclient.errors import HttpError

    creds = get_oauth_credentials(sender_email)
    raw = base64.urlsafe_b64encode(message.as_bytes()).decode()
    service = google_build("gmail", "v1", credentials=creds)
    try:
        service.users().messages().send(userId="me", body={"raw": raw}).execute()
    except HttpError as exc:
        status = exc.status_code if hasattr(exc, "status_code") else exc.resp.status
        reason = ""
        try:
            reason = exc.error_details[0].get("reason", "") if exc.error_details else ""
        except Exception:
            pass
        if status == 400 and reason == "failedPrecondition":
            raise RuntimeError(
                f"Gmail is not activated for '{sender_email}'. "
                "Please open mail.google.com with this account to complete Gmail setup, "
                "or log in with a personal @gmail.com account instead."
            ) from exc
        raise


def send_html_email(to_email: str, subject: str, html_content: str, sender_email: str, reply_to: str = ""):
    store = _get_user_store(sender_email)
    if store.get("ms_tokens"):
        _send_via_ms_graph(to_email, subject, html_content, sender_email, reply_to)
    elif store.get("smtp_config"):
        message = _build_mime(subject, sender_email, to_email, html_content, reply_to)
        _send_via_smtp(message, store["smtp_config"])
    else:
        message = _build_mime(subject, sender_email, to_email, html_content, reply_to)
        _send_via_gmail_api(message, sender_email)


def send_email(candidate: dict, sender_email: str, reply_to: str = ""):
    send_html_email(
        candidate["email"],
        "Your Exam Evaluation Report",
        build_email_html(candidate, reference_links=REFERENCE_LINKS),
        sender_email,
        reply_to=reply_to,
    )


# ── Analysis helpers ──────────────────────────────────────────────────────────

def read_uploaded_file(file_path: Path) -> pd.DataFrame:
    if file_path.suffix.lower() in [".xlsx", ".xls"]:
        return pd.read_excel(file_path)
    return pd.read_csv(file_path)


def clean_score(value):
    if pd.isna(value):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def detect_email(row):
    for column in ["email", "email_id", "candidate_email", "user_email"]:
        if column in row and pd.notna(row[column]):
            val = str(row[column]).strip()
            if val:
                return val
    return ""


def coding_feedback(score, max_score, code_content):
    if not max_score:
        return ""
    code_text = str(code_content or "")
    notes = []

    if score == 0:
        notes.append("Your coding submission scored 0, which usually points to syntax errors, compilation issues, missing logic, or OOPS concept gaps.")
    elif score < max_score:
        notes.append("Your coding logic appears partially correct, but some edge cases, structure, or implementation details need improvement.")
    else:
        notes.append("Your coding implementation is strong and meets the expected solution quality.")

    if len(code_text.strip()) < 30:
        notes.append("The submitted code is very short, so add complete logic, clear functions/classes, and meaningful handling of inputs.")
    elif "class " in code_text or "def " in code_text or "function " in code_text:
        notes.append("The code has visible structure. Keep improving readability with smaller functions and clear naming.")
    else:
        notes.append("Improve code structure by using functions/classes where suitable and keeping logic easier to review.")

    return " ".join(notes)


def performance_level_from_percentage(percentage):
    if percentage < 40:
        return "Low"
    if percentage < 75:
        return "Medium"
    return "High"


def _extract_topics_from_summary(issue_summary, max_topics=3):
    """Pull short readable topic hints out of the pipe-delimited issue summary string."""
    if not issue_summary or issue_summary in (
        "No major MCQ issues.", "No MCQ details available.",
        "No major coding issues.", "No coding details available.",
    ):
        return ""
    parts = issue_summary.split("|")
    topics = []
    for part in parts[:max_topics]:
        part = part.strip()
        for prefix in ("unattempted: ", "incorrect or partial: ", "low or partial score: "):
            if part.lower().startswith(prefix):
                part = part[len(prefix):]
                break
        if " (score " in part:
            part = part[: part.rfind(" (score ")].strip()
        if part and len(part) > 3:
            topics.append(part[:50].rstrip(".,; "))
    return "; ".join(topics) if topics else ""

def parse_json_response(text):
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        start = text.find("{")
        end = text.rfind("}")
        if start != -1 and end != -1 and end > start:
            return json.loads(text[start : end + 1])
        raise


def fallback_feedback(row):
    percentage = row["percentage"]
    incorrect = int(row["incorrect_answers"])
    missed_mcq = int(row["missed_questions"])
    total_mcqs = int(row.get("total_mcqs", 0))
    attempted_mcqs = int(row.get("attempted_mcqs", 0))
    # has_coding is True when the exam has a coding section — either because this candidate has
    # coding submission data OR because the uploaded dataset contains coding rows for others
    # (meaning the candidate was expected to attempt coding but skipped it entirely).
    coding_score = row["coding_score"]
    coding_max = row["coding_max_score"]
    total_coding = int(row.get("total_coding_questions", 0))
    attempted_coding = int(row.get("attempted_coding_questions", 0))
    exam_has_coding = bool(row.get("exam_has_coding", False))
    has_coding = coding_max > 0 or exam_has_coding
    coding_not_attempted = has_coding and attempted_coding == 0
    coding_partially_attempted = has_coding and 0 < attempted_coding < total_coding
    level = performance_level_from_percentage(percentage)
    is_tech_exam = has_coding

    mcq_issue_summary = str(row.get("mcq_issue_summary", "")).strip()
    coding_issue_summary = str(row.get("coding_issue_summary", "")).strip()

    remarks_list = []

    # --- MCQ remarks ---
    if missed_mcq > 0 and incorrect > 0:
        weakness = (
            f"You did not attempt {missed_mcq} question(s) and answered {incorrect} question(s) incorrectly "
            f"in the MCQ section ({attempted_mcqs}/{total_mcqs} attempted)."
        )
        topics = _extract_topics_from_summary(mcq_issue_summary)
        if topics:
            weakness += f" Topics that need attention: {topics}."
        remarks_list.append({
            "concept": "MCQ Accuracy & Coverage",
            "weakness": weakness,
            "suggestion": (
                "Attempt all questions and revisit the topics where you answered incorrectly. "
                "Practising topic-wise MCQs will improve both coverage and accuracy."
            ),
        })
    elif missed_mcq > 0:
        weakness = f"You did not attempt {missed_mcq} out of {total_mcqs} question(s) in the MCQ section."
        topics = _extract_topics_from_summary(mcq_issue_summary)
        if topics:
            weakness += f" The unattempted questions covered: {topics}."
        remarks_list.append({
            "concept": "MCQ Coverage",
            "weakness": weakness,
            "suggestion": (
                "Attempt every question — even an educated guess helps you identify gaps. "
                "Review the topics above and ensure you attempt all questions next time."
            ),
        })
    elif incorrect > 0:
        weakness = f"You answered {incorrect} out of {attempted_mcqs} attempted question(s) incorrectly in the MCQ section."
        topics = _extract_topics_from_summary(mcq_issue_summary)
        if topics:
            weakness += f" Topics to revisit: {topics}."
        remarks_list.append({
            "concept": "MCQ Accuracy",
            "weakness": weakness,
            "suggestion": "Revisit the concepts behind your incorrect answers and practise similar MCQs to strengthen your accuracy.",
        })

    # --- Coding remarks (tech exams only) ---
    if has_coding:
        if coding_not_attempted:
            if total_coding > 0:
                weakness = f"You did not attempt any of the {total_coding} coding question(s) in this assessment."
            else:
                weakness = "You did not attempt the coding questions in this assessment."
            remarks_list.append({
                "concept": "Coding Practice",
                "weakness": weakness,
                "suggestion": (
                    "Attempting coding questions helps strengthen the same concepts tested in the MCQs through "
                    "hands-on practice. Make sure to attempt all coding questions next time to earn additional "
                    "marks and solidify your understanding."
                ),
            })
        elif coding_partially_attempted:
            missed_coding = total_coding - attempted_coding
            weakness = (
                f"You attempted only {attempted_coding} out of {total_coding} coding question(s), "
                f"leaving {missed_coding} question(s) unattempted."
            )
            if coding_score < coding_max:
                weakness += f" Your coding score so far is {coding_score}/{coding_max}."
            remarks_list.append({
                "concept": "Coding Coverage",
                "weakness": weakness,
                "suggestion": "Attempt all coding questions — even partial solutions earn marks and demonstrate your problem-solving approach.",
            })
        elif coding_score < coding_max:
            weakness = f"Your coding score is {coding_score}/{coding_max}. "
            topics = _extract_topics_from_summary(coding_issue_summary)
            if topics:
                weakness += f"Areas to improve: {topics}."
            elif coding_issue_summary not in ("No major coding issues.", "No coding details available."):
                weakness += coding_issue_summary[:150]
            else:
                weakness += "Some edge cases or implementation details need improvement."
            remarks_list.append({
                "concept": "Coding Implementation",
                "weakness": weakness,
                "suggestion": "Test your solution with multiple edge cases and focus on clean code structure using functions or classes.",
            })

    # --- good_points ---
    if is_tech_exam:
        if coding_not_attempted and not missed_mcq and not incorrect:
            good_points = "Your MCQ performance is strong, showing good conceptual understanding of the topics covered."
        elif level == "High":
            good_points = "Excellent performance across both MCQ and coding sections. You show strong understanding, accuracy, and problem-solving ability."
        elif level == "Medium":
            good_points = "You show decent understanding in both conceptual (MCQ) and practical (coding) areas."
        else:
            good_points = "You completed part of the assessment and have established a baseline for improvement."
    else:
        # Non-tech / Aptitude
        if level == "High":
            good_points = "Excellent aptitude performance. You demonstrate strong conceptual reasoning and accuracy."
        elif level == "Medium":
            good_points = "You show a decent grasp of the concepts with room to improve accuracy and question coverage."
        else:
            good_points = "You completed part of the aptitude assessment. Consistent practice will help improve your score significantly."

    # --- overall_feedback ---
    if not remarks_list:
        if is_tech_exam:
            overall = "Excellent work across both MCQ and coding sections. Keep pushing with advanced topics, optimisation, and clean code patterns."
        else:
            overall = "Excellent performance in the aptitude section. Keep practising to maintain and further sharpen your reasoning skills."
    elif coding_not_attempted and incorrect == 0 and missed_mcq == 0:
        overall = (
            "Your MCQ score is strong, but the coding section was left entirely unattempted. "
            "Attempting all coding questions will significantly boost your overall score and demonstrate practical skills."
        )
    else:
        top_concept = remarks_list[0].get("concept", "the highlighted areas")
        if is_tech_exam:
            overall = (
                f"Focus on {top_concept} to improve your overall score. "
                "Review your mistakes carefully, practise topic-wise, and ensure you attempt all questions in every section."
            )
        else:
            overall = (
                f"Focus on {top_concept} to strengthen your aptitude score. "
                "Revisit weak topics, practise regularly, and make sure you attempt all questions."
            )

    remarks_text = " | ".join(f"{r['concept']}: {r['weakness']}" for r in remarks_list) or "No major weak areas."
    return {
        "performance_level": level,
        "good_points": good_points,
        "remarks": remarks_list,
        "overall_feedback": overall,
        "feedback": f"Good points: {good_points} Remarks: {remarks_text} Overall: {overall}",
    }


def build_llm_prompt(row):
    total_mcqs = int(row["total_mcqs"])
    attempted_mcqs = int(row["attempted_mcqs"])
    incorrect = int(row["incorrect_answers"])
    missed_mcq = int(row["missed_questions"])
    total_coding = int(row.get("total_coding_questions", 0))
    attempted_coding = int(row.get("attempted_coding_questions", 0))
    exam_has_coding = bool(row.get("exam_has_coding", False))
    has_coding = row.get("coding_max_score", 0) > 0 or exam_has_coding
    mcq_all_correct = incorrect == 0 and missed_mcq == 0 and attempted_mcqs == total_mcqs
    exam_type = "technical (MCQ + Coding)" if has_coding else "non-technical / aptitude (MCQ only)"

    # MCQ status for the prompt
    if mcq_all_correct:
        mcq_status = "MCQ: all questions attempted correctly — do NOT add any MCQ remark.\n"
    elif missed_mcq > 0 and incorrect > 0:
        mcq_status = (
            f"MCQ: {missed_mcq} question(s) NOT ATTEMPTED (candidate skipped them) and "
            f"{incorrect} answered incorrectly out of {total_mcqs} total ({attempted_mcqs} attempted). "
            "You MUST explicitly state in the weakness that the candidate did not attempt some questions "
            "AND got some wrong.\n"
        )
    elif missed_mcq > 0:
        mcq_status = (
            f"MCQ: {missed_mcq} out of {total_mcqs} question(s) NOT ATTEMPTED — candidate skipped them entirely. "
            "You MUST explicitly say the candidate did not attempt these questions in the weakness field.\n"
        )
    else:
        mcq_status = ""

    # Coding section for the prompt
    if not has_coding:
        coding_section = (
            "Coding: This is a non-technical/aptitude exam — NO coding section exists. "
            "Do NOT include any coding-related remark.\n"
        )
    elif attempted_coding == 0:
        q_count = f"the {total_coding} " if total_coding > 0 else "the "
        coding_section = (
            f"Coding: The candidate did NOT attempt any of {q_count}coding question(s) in this exam "
            f"(score 0 — no submissions recorded). "
            "You MUST include exactly one remark: concept='Coding Practice', "
            "weakness='You did not attempt any of the coding questions in this assessment.', "
            "suggestion='Attempting coding questions helps strengthen the same concepts tested in the MCQs "
            "through hands-on practice. Make sure to attempt all coding questions next time to earn additional "
            "marks and solidify your understanding.'\n"
        )
    elif attempted_coding < total_coding:
        missed_coding = total_coding - attempted_coding
        coding_section = (
            f"Coding: candidate attempted only {attempted_coding}/{total_coding} coding question(s) "
            f"({missed_coding} NOT ATTEMPTED), score {row['coding_score']}/{row['coding_max_score']}. "
            "You MUST mention that the candidate did not attempt all coding questions.\n"
            f"Coding weak evidence: {row.get('coding_issue_summary', '')}\n"
        )
    else:
        coding_section = (
            f"Coding: attempted {attempted_coding}/{total_coding}, "
            f"score {row['coding_score']}/{row['coding_max_score']}.\n"
            f"Coding weak evidence: {row.get('coding_issue_summary', '')}\n"
        )

    overall_scope = (
        "The overall_feedback MUST reflect combined MCQ + coding performance.\n"
        if has_coding else
        "The overall_feedback should focus entirely on MCQ/aptitude performance.\n"
    )

    return (
        "You are generating professional candidate exam feedback for an email. "
        "Use the evidence and scores only. Be concise, encouraging, and do not invent reference links. "
        "Return only valid JSON with these keys: performance_level, good_points, remarks, overall_feedback.\n"
        "performance_level must be one of Low, Medium, High.\n"
        "good_points: one sentence on where the candidate did well.\n"
        "remarks: a JSON array of UP TO 3 objects, each representing a CONCEPT AREA where the candidate is weak. "
        "Each object has exactly these keys: "
        "  'concept' — the broad concept name (e.g. 'MCQ Coverage', 'Coding Practice', 'Time Complexity'); "
        "  'weakness' — one short sentence; if the candidate did NOT ATTEMPT questions, state that explicitly; "
        "  'suggestion' — one actionable improvement tip. "
        f"{mcq_status}"
        "RULES:\n"
        "- Only generate remarks for sections that have questions (total > 0).\n"
        "- If a section has 0 total questions, skip it entirely.\n"
        "- If the candidate scored 100% on MCQ with all questions attempted, skip MCQ remarks.\n"
        "- If any questions were NOT ATTEMPTED, you MUST explicitly state this in the weakness — never soften it.\n"
        "- If coding was not attempted (attempted=0 but total>0), you MUST include a remark — never skip.\n"
        "- Do NOT mention specific question text or question IDs. Group weak areas under broad concept names.\n"
        f"{overall_scope}"
        "overall_feedback: two sentences — overall performance summary and the single most important action item.\n\n"
        f"Exam type: {exam_type}\n"
        f"MCQ: attempted {attempted_mcqs}/{total_mcqs}, "
        f"correct {int(row['correct_answers'])}, incorrect {incorrect}, missed/skipped {missed_mcq}, "
        f"score {row['mcq_score']}/{row['mcq_max_score']}.\n"
        f"{coding_section}"
        f"Overall: {row['total_final_score']}/{row['max_score']} ({row['percentage']}%).\n"
        f"MCQ weak evidence: {row.get('mcq_issue_summary', '')}\n"
    )


def call_mistral_feedback(row):
    payload = {
        "model": MISTRAL_MODEL,
        "temperature": 0.3,
        "max_tokens": 500,
        "messages": [
            {
                "role": "system",
                "content": "You write candidate assessment feedback in clean JSON only.",
            },
            {"role": "user", "content": build_llm_prompt(row)},
        ],
    }
    request = urllib.request.Request(
        MISTRAL_API_URL,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {MISTRAL_API_KEY}",
            "Content-Type": "application/json",
            "Accept": "application/json",
        },
        method="POST",
    )

    with urllib.request.urlopen(request, timeout=25) as response:
        response_data = json.loads(response.read().decode("utf-8"))
    content = response_data["choices"][0]["message"]["content"].strip()
    parsed = parse_json_response(content)
    raw_remarks = parsed.get("remarks")
    return {
        "performance_level": parsed.get("performance_level") or performance_level_from_percentage(row["percentage"]),
        "good_points": parsed.get("good_points") or "",
        "remarks": raw_remarks if isinstance(raw_remarks, list) else [],
        "overall_feedback": parsed.get("overall_feedback") or "",
    }


def _enrich_remarks_with_resources(remarks):
    """Attach matched resource links to each remark dict so they render in both UI and email."""
    if not isinstance(remarks, list):
        return remarks
    enriched = []
    for item in remarks:
        if isinstance(item, dict):
            item = dict(item)
            concept = str(item.get("concept") or item.get("topic", ""))
            item["resources"] = find_resources_for_concept(concept)
        enriched.append(item)
    return enriched


def generate_feedback(row):
    fallback = fallback_feedback(row)
    if not MISTRAL_API_KEY:
        return fallback

    try:
        llm_feedback = call_mistral_feedback(row)
    except (urllib.error.URLError, urllib.error.HTTPError, TimeoutError, KeyError, ValueError, json.JSONDecodeError):
        return fallback

    good_points = llm_feedback["good_points"] or fallback["good_points"]
    llm_remarks = llm_feedback["remarks"]
    # Preserve an empty list from the LLM (meaning "no weak areas") — don't fall back just because it's []
    remarks = _enrich_remarks_with_resources(
        llm_remarks if isinstance(llm_remarks, list) else fallback["remarks"]
    )
    overall_feedback = llm_feedback["overall_feedback"] or fallback["overall_feedback"]
    return {
        "performance_level": llm_feedback["performance_level"] or fallback["performance_level"],
        "good_points": good_points,
        "remarks": remarks,
        "overall_feedback": overall_feedback,
        "feedback": f"Good points: {good_points} Remarks: {remarks} Overall feedback: {overall_feedback}",
    }


def compact_text(value, limit=180):
    text = " ".join(str(value or "").split())
    return text[:limit]


def summarize_mcq_issues(group):
    issue_rows = []
    for _, item in group.iterrows():
        attempted = str(item.get("candidate_response_options") or "").strip() != ""
        score = clean_score(item.get("candidate_response_score"))
        max_score = clean_score(item.get("question_score"))
        if attempted and score >= max_score:
            continue
        status = "unattempted" if not attempted else "incorrect or partial"
        question = compact_text(item.get("question_content") or item.get("question_id"))
        issue_rows.append(f"{status}: {question} (score {score}/{max_score})")
    return " | ".join(issue_rows[:8]) or "No major MCQ issues."


def summarize_coding_issues(group):
    issue_rows = []
    for _, item in group.iterrows():
        score = clean_score(item.get("user_submission_score"))
        max_score = clean_score(item.get("question_score"))
        if max_score and score >= max_score:
            continue
        question = compact_text(item.get("question_short_text") or item.get("question_id"))
        complexity = compact_text(item.get("time_complexity_explanation") or item.get("space_complexity_explanation"), 120)
        detail = f"low or partial score: {question} (score {score}/{max_score})"
        if complexity:
            detail = f"{detail}; complexity note: {complexity}"
        issue_rows.append(detail)
    return " | ".join(issue_rows[:5]) or "No major coding issues."


def analyze_results(mcq_df: pd.DataFrame, coding_df: pd.DataFrame):
    mcq_df = mcq_df.copy()
    coding_df = coding_df.copy()

    required_mcq = {"candidate_id", "question_id", "candidate_response_score", "question_score"}
    required_coding = {"user_id", "user_submission_score", "question_score"}
    missing_mcq = required_mcq - set(mcq_df.columns)
    missing_coding = required_coding - set(coding_df.columns)
    if missing_mcq or missing_coding:
        raise ValueError(
            "Missing columns. "
            f"MCQ missing: {', '.join(sorted(missing_mcq)) or 'none'}. "
            f"Coding missing: {', '.join(sorted(missing_coding)) or 'none'}."
        )

    mcq_df["candidate_response_score"] = mcq_df["candidate_response_score"].apply(clean_score)
    mcq_df["question_score"] = mcq_df["question_score"].apply(clean_score)
    coding_df["user_submission_score"] = coding_df["user_submission_score"].apply(clean_score)
    coding_df["question_score"] = coding_df["question_score"].apply(clean_score)
    if "candidate_response_options" not in mcq_df.columns:
        mcq_df["candidate_response_options"] = None
    if "question_content" not in mcq_df.columns:
        mcq_df["question_content"] = ""
    if "code_content" not in coding_df.columns:
        coding_df["code_content"] = ""
    if "submission_datetime" not in coding_df.columns:
        coding_df["submission_datetime"] = ""
    if "question_short_text" not in coding_df.columns:
        coding_df["question_short_text"] = ""
    if "time_complexity_explanation" not in coding_df.columns:
        coding_df["time_complexity_explanation"] = ""
    if "space_complexity_explanation" not in coding_df.columns:
        coding_df["space_complexity_explanation"] = ""

    mcq_summary = (
        mcq_df.groupby("candidate_id")
        .agg(
            total_mcqs=("question_id", "count"),
            attempted_mcqs=(
                "candidate_response_options",
                lambda x: x.fillna("").astype(str).str.strip().ne("").sum(),
            ),
            correct_answers=("candidate_response_score", lambda x: (x > 0).sum()),
            mcq_score=("candidate_response_score", "sum"),
            mcq_max_score=("question_score", "sum"),
        )
        .reset_index()
    )

    mcq_summary["incorrect_answers"] = mcq_summary["attempted_mcqs"] - mcq_summary["correct_answers"]
    mcq_summary["missed_questions"] = mcq_summary["total_mcqs"] - mcq_summary["attempted_mcqs"]
    mcq_issues = (
        mcq_df.groupby("candidate_id")
        .apply(summarize_mcq_issues)
        .reset_index(name="mcq_issue_summary")
    )

    coding_summary = (
        coding_df.groupby("user_id")
        .agg(
            total_coding_questions=("question_score", "count"),
            attempted_coding_questions=(
                "code_content",
                lambda x: x.fillna("").astype(str).str.strip().ne("").sum(),
            ),
            coding_score=("user_submission_score", "sum"),
            coding_max_score=("question_score", "sum"),
            code_content=("code_content", lambda x: "\n\n".join(x.dropna().astype(str).head(3))),
        )
        .reset_index()
        .rename(columns={"user_id": "candidate_id"})
    )
    submitted_from_timestamp = (
        coding_df.groupby("user_id")["submission_datetime"]
        .apply(lambda x: x.fillna("").astype(str).str.strip().ne("").sum())
        .reset_index(name="timestamp_attempts")
        .rename(columns={"user_id": "candidate_id"})
    )
    coding_summary = pd.merge(coding_summary, submitted_from_timestamp, on="candidate_id", how="left")
    coding_summary["attempted_coding_questions"] = coding_summary[
        ["attempted_coding_questions", "timestamp_attempts"]
    ].max(axis=1)
    coding_summary["missed_coding_questions"] = (
        coding_summary["total_coding_questions"] - coding_summary["attempted_coding_questions"]
    )
    coding_summary = coding_summary.drop(columns=["timestamp_attempts"])
    coding_issues = (
        coding_df.groupby("user_id")
        .apply(summarize_coding_issues)
        .reset_index(name="coding_issue_summary")
        .rename(columns={"user_id": "candidate_id"})
    )

    merged = pd.merge(mcq_summary, coding_summary, on="candidate_id", how="outer").fillna(0)
    merged = pd.merge(merged, mcq_issues, on="candidate_id", how="left")
    merged = pd.merge(merged, coding_issues, on="candidate_id", how="left")
    merged["mcq_issue_summary"] = merged["mcq_issue_summary"].fillna("No MCQ details available.")
    merged["coding_issue_summary"] = merged["coding_issue_summary"].fillna("No coding details available.")

    # If the uploaded dataset contains coding questions for ANY candidate, the exam has a coding
    # section. Candidates absent from the coding CSV (0/0) skipped the section entirely — mark
    # them so feedback can call this out rather than show "No specific gaps identified."
    merged["exam_has_coding"] = not coding_df.empty

    email_rows = []
    for _, row in mcq_df.iterrows():
        email_rows.append({"candidate_id": row["candidate_id"], "email": detect_email(row)})
    for _, row in coding_df.rename(columns={"user_id": "candidate_id"}).iterrows():
        email_rows.append({"candidate_id": row["candidate_id"], "email": detect_email(row)})
    email_df = pd.DataFrame(email_rows)
    if not email_df.empty:
        email_df = email_df[email_df["email"] != ""].drop_duplicates("candidate_id")
        merged = pd.merge(merged, email_df, on="candidate_id", how="left")
    if "email" not in merged.columns:
        merged["email"] = ""
    merged["email"] = merged["email"].fillna("")

    merged["total_final_score"] = merged["mcq_score"] + merged["coding_score"]
    merged["max_score"] = merged["mcq_max_score"] + merged["coding_max_score"]
    merged["percentage"] = merged.apply(
        lambda row: round((row["total_final_score"] / row["max_score"]) * 100, 2) if row["max_score"] else 0,
        axis=1,
    )
    merged["coding_feedback"] = merged.apply(
        lambda row: coding_feedback(row["coding_score"], row["coding_max_score"], row.get("code_content", "")),
        axis=1,
    )

    feedback = merged.apply(generate_feedback, axis=1, result_type="expand")
    merged["performance_level"] = feedback["performance_level"]
    merged["good_points"] = feedback["good_points"]
    merged["remarks"] = feedback["remarks"]
    merged["overall_feedback"] = feedback["overall_feedback"]
    merged["feedback"] = feedback["feedback"]

    display_columns = [
        "candidate_id",
        "email",
        "total_mcqs",
        "attempted_mcqs",
        "missed_questions",
        "correct_answers",
        "incorrect_answers",
        "mcq_score",
        "mcq_max_score",
        "total_coding_questions",
        "attempted_coding_questions",
        "missed_coding_questions",
        "coding_score",
        "coding_max_score",
        "total_final_score",
        "max_score",
        "percentage",
        "performance_level",
        "good_points",
        "remarks",
        "overall_feedback",
        "feedback",
    ]
    return merged[display_columns].sort_values("percentage", ascending=False)


def save_upload(upload_file: UploadFile) -> Path:
    safe_name = Path(upload_file.filename).name
    file_path = UPLOAD_DIR / f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{safe_name}"
    with open(file_path, "wb") as output:
        output.write(upload_file.file.read())
    return file_path


def create_excel_report(results_df: pd.DataFrame) -> Path:
    report_path = REPORT_DIR / f"exam_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    results_df.to_excel(report_path, index=False, engine="openpyxl")
    return report_path


def get_improvement_points(candidate):
    points = []
    has_coding = candidate.get("coding_max_score", 0) > 0

    if candidate.get("missed_questions", 0) > 0:
        points.append("Attempt all questions where possible. Unattempted questions reduce your scoring opportunity.")
    if candidate.get("incorrect_answers", 0) > 0:
        points.append("Review incorrect MCQ answers and revise the related concepts before the next assessment.")
    if candidate.get("performance_level") == "Low":
        base = "Focus on fundamentals and daily MCQ practice."
        points.append(base + (" Work on syntax correction and small coding exercises." if has_coding else ""))
    elif candidate.get("performance_level") == "Medium":
        base = "Your basics are decent. Improve answer accuracy and conceptual depth."
        points.append(base + (" Also focus on coding logic and edge-case handling." if has_coding else ""))
    else:
        points.append("Keep the momentum. Practice advanced topics, optimization, and clean implementation patterns.")

    if has_coding:
        if candidate.get("coding_score", 0) == 0:
            points.append("For coding, check syntax, compilation errors, input/output handling, and OOPS concepts.")
        elif candidate.get("performance_level") != "High":
            points.append("For coding, write cleaner functions/classes and test your solution with multiple cases.")

    return points


def _score_circle(label, value, max_val, color, bg_color):
    # NOTE: Email clients (Gmail, Outlook, etc.) strip inline <svg>, which left only the
    # bare text nodes showing as stacked plain text in delivered mail. This is built from
    # email-safe HTML (rounded-border "ring" + table-based progress bar) so it renders the
    # same in the in-app preview and in the inbox. Legacy Outlook degrades to a square badge.
    pct = round(float(value) / float(max_val) * 100) if max_val else 0
    v = int(value) if float(value) == int(float(value)) else value
    m = int(max_val) if float(max_val) == int(float(max_val)) else max_val
    pct_clamped = max(0, min(100, pct))

    # Progress bar: a filled cell sized by percentage next to an empty remainder cell.
    if pct_clamped <= 0:
        bar = (
            f'<tr><td height="8" style="background:#e5e9f0;border-radius:5px;font-size:0;line-height:0;">&nbsp;</td></tr>'
        )
    elif pct_clamped >= 100:
        bar = (
            f'<tr><td height="8" style="background:{color};border-radius:5px;font-size:0;line-height:0;">&nbsp;</td></tr>'
        )
    else:
        bar = (
            f'<tr>'
            f'<td height="8" width="{pct_clamped}%" style="background:{color};border-radius:5px 0 0 5px;font-size:0;line-height:0;">&nbsp;</td>'
            f'<td height="8" style="background:#e5e9f0;border-radius:0 5px 5px 0;font-size:0;line-height:0;">&nbsp;</td>'
            f'</tr>'
        )

    return (
        f'<table cellpadding="0" cellspacing="0" align="center" style="margin:0 auto;">'
        f'<tr><td align="center" style="padding:10px 8px;">'
        # Circular ring badge (border-radius is honoured by Gmail/Apple Mail).
        f'<div style="width:122px;height:122px;border-radius:50%;border:10px solid {color};'
        f'background:#ffffff;margin:0 auto;">'
        f'<table width="122" height="122" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">'
        f'<tr><td align="center" valign="middle" style="text-align:center;">'
        f'<div style="font-family:Arial,sans-serif;font-size:28px;font-weight:bold;color:#1a3c5e;line-height:1.1;">{pct}%</div>'
        f'<div style="font-family:Arial,sans-serif;font-size:13px;color:#7a9bbf;line-height:1.2;">{v} / {m}</div>'
        f'</td></tr></table>'
        f'</div>'
        # Label
        f'<div style="margin-top:10px;font-family:Arial,sans-serif;font-size:14px;font-weight:bold;color:#374151;">{label}</div>'
        # Proportion bar
        f'<table width="130" cellpadding="0" cellspacing="0" border="0" style="margin:8px auto 0;border-collapse:collapse;width:130px;">'
        f'{bar}'
        f'</table>'
        f'</td></tr>'
        f'</table>'
    )


def _score_circle_na(label):
    """Grey 'Not Attempted' badge for sections with no questions (email-safe HTML, no SVG)."""
    return (
        f'<table cellpadding="0" cellspacing="0" align="center" style="margin:0 auto;">'
        f'<tr><td align="center" style="padding:10px 8px;">'
        f'<div style="width:122px;height:122px;border-radius:50%;border:10px solid #e5e9f0;'
        f'background:#ffffff;margin:0 auto;">'
        f'<table width="122" height="122" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">'
        f'<tr><td align="center" valign="middle" style="text-align:center;">'
        f'<div style="font-family:Arial,sans-serif;font-size:13px;color:#9ca3af;line-height:1.3;">Not<br>Attempted</div>'
        f'</td></tr></table>'
        f'</div>'
        f'<div style="margin-top:10px;font-family:Arial,sans-serif;font-size:14px;font-weight:bold;color:#374151;">{label}</div>'
        f'<table width="130" cellpadding="0" cellspacing="0" border="0" style="margin:8px auto 0;border-collapse:collapse;width:130px;">'
        f'<tr><td height="8" style="background:#e5e9f0;border-radius:5px;font-size:0;line-height:0;">&nbsp;</td></tr>'
        f'</table>'
        f'</td></tr>'
        f'</table>'
    )


def _format_remarks(remarks):
    """Render remarks as concept-level cards. Handles list[dict] or plain string."""
    if isinstance(remarks, list):
        if not remarks:
            return ""
        parts = []
        for item in remarks:
            if isinstance(item, dict):
                # support both new (concept/weakness) and old (topic/mistake) keys
                concept_raw = str(item.get("concept") or item.get("topic", ""))
                concept     = escape(concept_raw)
                weakness    = escape(str(item.get("weakness") or item.get("mistake", "")))
                suggestion  = escape(str(item.get("suggestion", "")))

                resources   = find_resources_for_concept(concept_raw)
                resource_links = " &nbsp;|&nbsp; ".join(
                    f'<a href="{escape(r["url"])}" style="color:#0f766e;text-decoration:underline;">'
                    f'{escape(r["title"])}</a>'
                    for r in resources
                )
                resource_html = (
                    f'<div style="margin-top:6px;font-size:13px;">&#128218; <strong>Learn:</strong> {resource_links}</div>'
                )

                parts.append(
                    f'<div style="margin-bottom:12px;padding:13px 15px;background:#fff8f0;'
                    f'border-left:4px solid #f59e0b;border-radius:4px;">'
                    f'<div style="font-weight:700;color:#92400e;margin-bottom:5px;">&#9888; {concept}</div>'
                    f'<div style="color:#7c2d12;font-size:14px;margin-bottom:4px;"><strong>Gap:</strong> {weakness}</div>'
                    f'<div style="color:#166534;font-size:14px;"><strong>Action:</strong> {suggestion}</div>'
                    f'{resource_html}'
                    f'</div>'
                )
        return "".join(parts) or '<p style="line-height:1.6;color:#6b7280;">No specific remarks.</p>'
    return f'<p style="line-height:1.6;">{escape(str(remarks or "No remarks available."))}</p>'


def build_reference_links_html(links):
    if not links:
        return ""
    items = "".join(
        f'<li><a href="{escape(link["url"])}" style="color:#0f766e;">{escape(link["title"])}</a></li>'
        for link in links
    )
    return (
        f'<h3 style="margin:24px 0 8px;font-size:15px;color:#16324f;">Reference Materials</h3>'
        f'<p style="margin:0 0 8px;line-height:1.6;">Use the following resources to strengthen your weak areas:</p>'
        f'<ul style="line-height:1.8;padding-left:22px;">{items}</ul>'
    )


def build_email_html(candidate, reference_links=None):
    cid        = escape(str(candidate["candidate_id"]))
    good_points = escape(str(candidate.get("good_points") or "Your assessment has been evaluated successfully."))
    # Use isinstance check so an empty list [] is treated as "no remarks", not as falsy fallback
    _remarks_val = candidate.get("remarks")
    remarks_raw = _remarks_val if isinstance(_remarks_val, list) else (candidate.get("overall_feedback") or "")
    overall_fb  = escape(str(candidate.get("overall_feedback") or ""))
    improvement = "".join(f'<li style="margin-bottom:6px;">{escape(p)}</li>' for p in get_improvement_points(candidate))
    ref_section = build_reference_links_html(reference_links or [])

    mcq_score        = candidate.get("mcq_score", 0)
    mcq_max          = candidate.get("mcq_max_score", 0)
    coding_score     = candidate.get("coding_score", 0)
    coding_max_raw   = candidate.get("coding_max_score", 0)
    total_score      = candidate.get("total_final_score", 0)
    max_score        = candidate.get("max_score", 0) or 1
    pct              = candidate.get("percentage", 0)
    level            = candidate.get("performance_level", "Medium")
    has_coding       = coding_max_raw > 0

    missed_mcq    = int(candidate.get("missed_questions", 0))
    missed_coding = int(candidate.get("missed_coding_questions", 0))
    total_mcqs    = int(candidate.get("total_mcqs", 0))
    total_coding  = int(candidate.get("total_coding_questions", 0))

    level_styles = {
        "High":   "background:#f0fdf4;color:#166534;border:1px solid #bbf7d0;",
        "Medium": "background:#fffbeb;color:#92400e;border:1px solid #fde68a;",
        "Low":    "background:#fff1f2;color:#be123c;border:1px solid #fecdd3;",
    }
    badge_style = level_styles.get(level, level_styles["Medium"])

    mcq_circle     = _score_circle("MCQ Score",    mcq_score,  mcq_max or 1,       "#4285F4", "")
    coding_circle  = _score_circle("Coding Score", coding_score, coding_max_raw,   "#34A853", "") if has_coding else _score_circle_na("Coding Score")
    overall_circle = _score_circle("Overall",      total_score,  max_score,         "#FBBC04", "")

    # Build unattempted-questions alert block
    unattempted_parts = []
    if missed_mcq > 0:
        unattempted_parts.append(
            f'<div style="display:flex;align-items:flex-start;gap:10px;margin-bottom:8px;padding:10px 14px;'
            f'background:#fff7ed;border-left:4px solid #f59e0b;border-radius:6px;">'
            f'<span style="font-size:18px;">&#9888;&#65039;</span>'
            f'<div><strong style="color:#92400e;font-size:13px;">MCQ — {missed_mcq} question{"s" if missed_mcq>1 else ""} not attempted</strong>'
            f'<p style="margin:3px 0 0;font-size:12px;color:#78350f;">You left {missed_mcq} out of {total_mcqs} MCQ questions unattempted. '
            f'Attempting all questions can significantly improve your score.</p></div></div>'
        )
    if has_coding and missed_coding > 0:
        unattempted_parts.append(
            f'<div style="display:flex;align-items:flex-start;gap:10px;margin-bottom:8px;padding:10px 14px;'
            f'background:#fdf2f8;border-left:4px solid #a855f7;border-radius:6px;">'
            f'<span style="font-size:18px;">&#128187;</span>'
            f'<div><strong style="color:#7e22ce;font-size:13px;">Coding — {missed_coding} question{"s" if missed_coding>1 else ""} not attempted</strong>'
            f'<p style="margin:3px 0 0;font-size:12px;color:#6b21a8;">You attempted {total_coding - missed_coding} out of {total_coding} coding questions. '
            f'Completing all coding tasks can boost your overall score considerably.</p></div></div>'
        )
    unattempted_html = "".join(unattempted_parts)
    remarks_html = _format_remarks(remarks_raw)
    _areas_body = unattempted_html + remarks_html
    areas_to_improve_html = (
        f'<h3 style="margin:0 0 10px;font-size:15px;color:#16324f;">Areas to Improve</h3>'
        f'<div style="margin-bottom:20px;">{_areas_body}</div>'
    ) if _areas_body.strip() else ""

    return f"""
<html>
<body style="margin:0;padding:0;background:#f0f4f8;font-family:Arial,sans-serif;color:#1f2937;">
<div style="max-width:680px;margin:0 auto;padding:24px;">

  <!-- Header -->
  <div style="background:#16324f;color:#fff;padding:22px 28px;border-radius:12px 12px 0 0;">
    <h2 style="margin:0 0 4px;font-size:22px;">Exam Evaluation Report</h2>
    <p style="margin:0;color:#d8e2ef;font-size:14px;">Personalized performance summary and improvement feedback</p>
  </div>

  <!-- Greeting -->
  <div style="background:#eef3f8;padding:18px 28px;border:1px solid #dde3ec;border-top:0;">
    <p style="margin:0 0 6px;font-size:16px;">Dear Candidate,</p>
    <p style="margin:0;color:#4b5563;font-size:14px;">Your exam evaluation has been completed. Please find your performance summary and personalised feedback below.</p>
  </div>

  <!-- Main card -->
  <div style="background:#fff;padding:24px 28px;border:1px solid #dde3ec;border-top:0;border-radius:0 0 12px 12px;">

    <!-- Score circles -->
    <h3 style="margin:0 0 16px;font-size:15px;color:#16324f;text-transform:uppercase;letter-spacing:.5px;text-align:center;">Score Overview</h3>
    <table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:20px;background:#f8fafc;border-radius:12px;">
      <tr>
        <td align="center" width="33%" style="padding:10px 4px;vertical-align:top;">{mcq_circle}</td>
        <td align="center" width="33%" style="padding:10px 4px;vertical-align:top;">{coding_circle}</td>
        <td align="center" width="33%" style="padding:10px 4px;vertical-align:top;">{overall_circle}</td>
      </tr>
    </table>

    <!-- Performance badge -->
    <div style="text-align:center;margin-bottom:24px;">
      <span style="display:inline-block;padding:7px 28px;border-radius:20px;font-weight:700;font-size:14px;{badge_style}">
        Overall Performance: {level} &nbsp;({pct}%)
      </span>
    </div>

    <hr style="border:0;border-top:1px solid #e5eaf1;margin:0 0 20px;">

    <!-- Question Summary stat grid -->
    <h3 style="margin:0 0 14px;font-size:15px;color:#16324f;">Question Summary</h3>
    <table width="100%" cellpadding="0" cellspacing="8" style="margin-bottom:22px;">
      <tr>
        <td width="50%" style="padding:4px;">
          <table width="100%" cellpadding="12" cellspacing="0" bgcolor="#eef3f8" style="border-radius:8px;">
            <tr><td style="font-size:12px;color:#6b7280;font-family:Arial,sans-serif;">Total MCQ Questions</td></tr>
            <tr><td style="font-size:26px;font-weight:bold;color:#16324f;font-family:Arial,sans-serif;padding-top:2px;">{int(candidate.get("total_mcqs",0))}</td></tr>
          </table>
        </td>
        <td width="50%" style="padding:4px;">
          <table width="100%" cellpadding="12" cellspacing="0" bgcolor="#f0fdf4" style="border-radius:8px;">
            <tr><td style="font-size:12px;color:#6b7280;font-family:Arial,sans-serif;">Correct Answers</td></tr>
            <tr><td style="font-size:26px;font-weight:bold;color:#16a34a;font-family:Arial,sans-serif;padding-top:2px;">{int(candidate.get("correct_answers",0))}</td></tr>
          </table>
        </td>
      </tr>
      <tr>
        <td width="50%" style="padding:4px;">
          <table width="100%" cellpadding="12" cellspacing="0" bgcolor="#fff7ed" style="border-radius:8px;">
            <tr><td style="font-size:12px;color:#6b7280;font-family:Arial,sans-serif;">Incorrect Answers</td></tr>
            <tr><td style="font-size:26px;font-weight:bold;color:#ea580c;font-family:Arial,sans-serif;padding-top:2px;">{int(candidate.get("incorrect_answers",0))}</td></tr>
          </table>
        </td>
        <td width="50%" style="padding:4px;">
          <table width="100%" cellpadding="12" cellspacing="0" bgcolor="#fef2f2" style="border-radius:8px;">
            <tr><td style="font-size:12px;color:#6b7280;font-family:Arial,sans-serif;">Unattempted MCQs</td></tr>
            <tr><td style="font-size:26px;font-weight:bold;color:#dc2626;font-family:Arial,sans-serif;padding-top:2px;">{int(candidate.get("missed_questions",0))}</td></tr>
          </table>
        </td>
      </tr>
      <tr>
        <td width="50%" style="padding:4px;">
          <table width="100%" cellpadding="12" cellspacing="0" bgcolor="#f0f9ff" style="border-radius:8px;">
            <tr><td style="font-size:12px;color:#6b7280;font-family:Arial,sans-serif;">Total Coding Questions</td></tr>
            <tr><td style="font-size:26px;font-weight:bold;color:#0369a1;font-family:Arial,sans-serif;padding-top:2px;">{int(candidate.get("total_coding_questions",0))}</td></tr>
          </table>
        </td>
        <td width="50%" style="padding:4px;">
          <table width="100%" cellpadding="12" cellspacing="0" bgcolor="#eef3f8" style="border-radius:8px;">
            <tr><td style="font-size:12px;color:#6b7280;font-family:Arial,sans-serif;">Attempted Coding</td></tr>
            <tr><td style="font-size:26px;font-weight:bold;color:#16324f;font-family:Arial,sans-serif;padding-top:2px;">{int(candidate.get("attempted_coding_questions",0))}</td></tr>
          </table>
        </td>
      </tr>
    </table>

    <!-- Good Points -->
    <h3 style="margin:0 0 10px;font-size:15px;color:#16324f;">Good Points</h3>
    <div style="padding:13px 15px;background:#f0fdf4;border-left:4px solid #22c55e;border-radius:4px;margin-bottom:20px;">
      <p style="margin:0;line-height:1.6;font-size:14px;">{good_points}</p>
    </div>

    {areas_to_improve_html}

    <!-- Overall Feedback -->
    <h3 style="margin:0 0 10px;font-size:15px;color:#16324f;">Overall Feedback</h3>
    <p style="margin:0 0 20px;line-height:1.6;font-size:14px;">{overall_fb}</p>

    <!-- Improvement Points -->
    <h3 style="margin:0 0 10px;font-size:15px;color:#16324f;">Improvement Points</h3>
    <ul style="margin:0 0 20px;padding-left:20px;line-height:1.6;font-size:14px;">{improvement}</ul>

    {ref_section}

    <hr style="border:0;border-top:1px solid #e5eaf1;margin:20px 0;">
    <p style="margin:0;font-size:14px;">Keep practising consistently and review your mistakes carefully.</p>
    <p style="margin:8px 0 0;font-size:14px;">Regards,<br><strong>Evaluation Team</strong></p>
  </div>

</div>
</body>
</html>"""


def build_test_email_html():
    sample = {
        "candidate_id": "TEST-CANDIDATE",
        "total_mcqs": 20,
        "attempted_mcqs": 18,
        "correct_answers": 14,
        "incorrect_answers": 4,
        "missed_questions": 2,
        "mcq_score": 14,
        "mcq_max_score": 20,
        "total_coding_questions": 2,
        "attempted_coding_questions": 2,
        "missed_coding_questions": 0,
        "coding_score": 7,
        "coding_max_score": 10,
        "total_final_score": 21,
        "max_score": 30,
        "percentage": 70,
        "performance_level": "Medium",
        "good_points": "You performed well on several MCQs and showed a usable coding approach.",
        "remarks": [
            {"topic": "MCQ Accuracy", "mistake": "Incorrect answers on 2 MCQs (0.0/2.0).", "suggestion": "Revise the related concepts and practice topic-wise questions."},
            {"topic": "Coding - Task 1", "mistake": "Partial score of 7/10 — some edge cases missed.", "suggestion": "Test your solution with boundary inputs and add clear comments to your logic."},
        ],
        "overall_feedback": "You have a decent base. With focused revision and cleaner implementation practice, you can improve strongly.",
        "feedback": (
            "You have a decent understanding of the concepts. Improve MCQ accuracy and coding implementation. "
            "Your coding logic appears partially correct, but some edge cases and structure need improvement."
        ),
    }
    return build_email_html(sample, reference_links=REFERENCE_LINKS)


def dashboard_stats(results):
    if not results:
        return {}
    total_candidates = len(results)
    average_score = round(sum(row["percentage"] for row in results) / total_candidates, 2)
    return {
        "total_candidates": total_candidates,
        "average_score": average_score,
        "top_performers": [row for row in results if row["percentage"] >= 75],
        "weak_performers": [row for row in results if row["percentage"] < 40],
    }


def _ctx(request: Request, request_extra=None):
    email = request.session.get("user_email", "")
    store = _get_user_store(email) if email else {"results": [], "report_path": None, "expires_at": 0}
    expires_at = store.get("expires_at", 0)
    base = {
        "results": store["results"],
        "stats": dashboard_stats(store["results"]),
        "report_available": store["report_path"] is not None,
        "connected_accounts": get_connected_accounts(),
        "oauth_configured": bool(GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET),
        "session_email": email,
        "smtp_mode": bool(store.get("smtp_config")),
        "ms_mode":   bool(store.get("ms_tokens")),
        "ms_configured": bool(MS_CLIENT_ID and MS_CLIENT_SECRET),
        "data_expires_at_ms": int(expires_at * 1000) if expires_at > time.time() else 0,
        "message": "",
        "error": "",
    }
    if request_extra:
        base.update(request_extra)
    return base


def _login_ctx(request: Request, extra=None):
    base = {
        "ms_configured": bool(MS_CLIENT_ID and MS_CLIENT_SECRET),
        "oauth_configured": bool(GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET),
        "message": "",
        "error": "",
    }
    if extra:
        base.update(extra)
    return base


# ── Routes ────────────────────────────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    if request.session.get("user_email"):
        return RedirectResponse("/dashboard", status_code=302)
    return RedirectResponse("/login", status_code=302)


@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    if request.session.get("user_email"):
        return RedirectResponse("/dashboard", status_code=302)
    return templates.TemplateResponse(request, "login.html", _login_ctx(request))


@app.get("/dashboard", response_class=HTMLResponse)
def dashboard_page(request: Request):
    if not request.session.get("user_email"):
        return RedirectResponse("/login", status_code=302)
    return templates.TemplateResponse(request, "dashboard.html", _ctx(request))


@app.post("/process", response_class=HTMLResponse)
def process_files(request: Request, mcq_file: UploadFile = File(...), coding_file: UploadFile = File(...)):
    if not request.session.get("user_email"):
        return RedirectResponse("/login", status_code=302)
    email = request.session.get("user_email", "")
    try:
        mcq_path = save_upload(mcq_file)
        coding_path = save_upload(coding_file)
        mcq_df = read_uploaded_file(mcq_path)
        coding_df = read_uploaded_file(coding_path)
        results_df = analyze_results(mcq_df, coding_df)
        store = _get_user_store(email)
        store["report_path"] = create_excel_report(results_df)
        store["results"] = results_df.to_dict(orient="records")
        store["expires_at"] = time.time() + _DATA_TTL
        message = f"Processed {len(store['results'])} candidates successfully."
        error = ""
    except Exception as exc:
        message = ""
        error = str(exc)

    return templates.TemplateResponse(request, "dashboard.html", _ctx(request, {"message": message, "error": error}))


@app.get("/download-report")
def download_report(request: Request):
    email = request.session.get("user_email", "")
    report_path = _get_user_store(email)["report_path"] if email else None
    if report_path and Path(report_path).exists():
        return FileResponse(
            report_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=Path(report_path).name,
        )
    return RedirectResponse("/dashboard")


# ── OAuth2 routes ─────────────────────────────────────────────────────────────

@app.get("/oauth/login")
def oauth_login(request: Request):
    flow = _make_flow()
    flow.redirect_uri = GOOGLE_REDIRECT_URI
    state = secrets.token_urlsafe(16)
    auth_url, _ = flow.authorization_url(
        access_type="offline",
        include_granted_scopes="false",
        prompt="consent",
        state=state,
    )
    code_verifier = getattr(flow, "code_verifier", None)
    request.session["oauth_state"] = state
    request.session["oauth_code_verifier"] = code_verifier
    return RedirectResponse(auth_url)


@app.get("/oauth/callback", response_class=HTMLResponse)
def oauth_callback(request: Request, code: str = "", state: str = "", error: str = ""):
    if error:
        return templates.TemplateResponse(request, "login.html", _login_ctx(request, {"error": f"Google login cancelled: {error}"}))
    expected_state = request.session.pop("oauth_state", None)
    code_verifier = request.session.pop("oauth_code_verifier", None)
    if not expected_state or state != expected_state:
        return templates.TemplateResponse(request, "login.html", _login_ctx(request, {"error": "Invalid OAuth state. Please try connecting again."}))

    try:
        flow = _make_flow()
        flow.redirect_uri = GOOGLE_REDIRECT_URI
        if code_verifier:
            flow.code_verifier = code_verifier
        flow.fetch_token(code=code)
        creds = flow.credentials
        userinfo = get_userinfo(creds.token)
        email = userinfo.get("email", "")
        if not email:
            raise ValueError("Could not retrieve email from Google.")

        granted_scopes = list(creds.scopes) if creds.scopes else []
        if GMAIL_SEND_SCOPE not in granted_scopes:
            return templates.TemplateResponse(request, "login.html", _login_ctx(request, {
                "error": (
                    "Gmail send permission was not granted. "
                    "Please ensure the Gmail API is enabled in your Google Cloud Console, "
                    "then disconnect and log in again."
                )
            }))

        tokens = load_tokens()
        tokens[email] = {
            "token": creds.token,
            "refresh_token": creds.refresh_token,
            "scopes": granted_scopes,
        }
        save_tokens(tokens)
        request.session["user_email"] = email
        return RedirectResponse("/dashboard", status_code=302)
    except Exception as exc:
        return templates.TemplateResponse(request, "login.html", _login_ctx(request, {"error": f"OAuth error: {exc}"}))


@app.post("/oauth/disconnect", response_class=HTMLResponse)
def oauth_disconnect(request: Request, email: str = Form(...)):
    tokens = load_tokens()
    tokens.pop(email, None)
    save_tokens(tokens)
    if request.session.get("user_email") == email:
        request.session.pop("user_email", None)
    return RedirectResponse("/login", status_code=302)


@app.get("/logout", response_class=HTMLResponse)
def logout(request: Request):
    request.session.pop("user_email", None)
    return RedirectResponse("/login", status_code=302)


@app.post("/clear-data", response_class=HTMLResponse)
def clear_data(request: Request):
    email = request.session.get("user_email", "")
    if email:
        _user_data[email] = {"results": [], "report_path": None, "expires_at": 0}
    return RedirectResponse("/dashboard", status_code=302)


@app.post("/restore-data")
async def restore_data(request: Request):
    email = request.session.get("user_email", "")
    if not email:
        return {"ok": False}
    try:
        body = await request.json()
        results = body.get("results", [])
        if not results:
            return {"ok": False}
        store = _get_user_store(email)
        store["results"] = results
        store["expires_at"] = time.time() + _DATA_TTL
        store["report_path"] = None
        return {"ok": True}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


# ── Outlook SMTP routes ───────────────────────────────────────────────────────

@app.post("/smtp/connect", response_class=HTMLResponse)
def smtp_connect(request: Request, smtp_email: str = Form(...), smtp_password: str = Form(...)):
    smtp_config = {
        "host": "smtp.office365.com",
        "port": 587,
        "username": smtp_email.strip(),
        "password": smtp_password,
    }
    try:
        with smtplib.SMTP(smtp_config["host"], smtp_config["port"]) as server:
            server.ehlo()
            server.starttls()
            server.login(smtp_config["username"], smtp_config["password"])
    except smtplib.SMTPAuthenticationError as exc:
        raw = str(exc)
        if "5.7.139" in raw or "SmtpClientAuthentication is disabled" in raw or "disabled for the Tenant" in raw:
            error_msg = (
                "SMTP Auth is disabled for your Microsoft 365 tenant by your IT admin. "
                "This means email+password login is blocked at the organization level — "
                "App Passwords won't fix this either. "
                "Ask your IT admin to enable SMTP AUTH for your mailbox, "
                "or use a personal Gmail account as the sender instead."
            )
        elif "5.7.57" in raw or "client was not authenticated" in raw.lower():
            error_msg = (
                "Authentication failed. Your account may require Modern Authentication (MFA). "
                "Generate an App Password: go to mysignins.microsoft.com → Security info → Add App Password."
            )
        else:
            error_msg = (
                f"Login failed ({raw}). "
                "Check your email and password. "
                "If MFA is enabled, use an App Password instead of your regular password."
            )
        return templates.TemplateResponse(request, "login.html", _login_ctx(request, {"error": error_msg}))
    except smtplib.SMTPConnectError as exc:
        return templates.TemplateResponse(request, "login.html", _login_ctx(request, {
            "error": f"Could not reach smtp.office365.com — check your internet connection. ({exc})"
        }))
    except Exception as exc:
        return templates.TemplateResponse(request, "login.html", _login_ctx(request, {
            "error": f"Could not connect to Outlook: {exc}"
        }))

    store = _get_user_store(smtp_email.strip())
    store["smtp_config"] = smtp_config
    request.session["user_email"] = smtp_email.strip()
    return RedirectResponse("/dashboard", status_code=302)


@app.post("/smtp/disconnect", response_class=HTMLResponse)
def smtp_disconnect(request: Request):
    email = request.session.get("user_email", "")
    if email:
        _get_user_store(email).pop("smtp_config", None)
    request.session.pop("user_email", None)
    return RedirectResponse("/login", status_code=302)


# ── Microsoft Graph OAuth routes ──────────────────────────────────────────────

@app.get("/ms/login")
def ms_login(request: Request):
    if not MS_CLIENT_ID:
        return templates.TemplateResponse(request, "login.html", _login_ctx(request, {
            "error": "Microsoft OAuth is not configured. Set MS_CLIENT_ID and MS_CLIENT_SECRET environment variables."
        }))
    state = secrets.token_urlsafe(16)
    request.session["ms_oauth_state"] = state
    response = RedirectResponse(_ms_auth_url(state))
    # Store state in a plain cookie too — session cookies sometimes get dropped
    # during external OAuth redirects, causing false "Invalid OAuth state" errors.
    response.set_cookie("ms_oauth_state", state, max_age=600, httponly=True, samesite="lax")
    return response


@app.get("/ms/callback", response_class=HTMLResponse)
def ms_callback(
    request: Request,
    code: str = "",
    state: str = "",
    error: str = "",
    error_description: str = "",
):
    if error:
        # Admin consent required → clear message
        if "AADSTS65001" in error or "consent_required" in error:
            msg = (
                "Your organization requires admin approval to use this app. "
                "Ask your IT admin to visit the Azure portal and grant admin consent for the app, "
                "or use a personal Gmail account instead."
            )
        else:
            msg = error_description or error
        return templates.TemplateResponse(request, "login.html", _login_ctx(request, {"error": msg}))

    expected = request.session.pop("ms_oauth_state", None) or request.cookies.get("ms_oauth_state", "")
    if not expected or state != expected:
        resp = templates.TemplateResponse(request, "login.html", _login_ctx(request, {
            "error": "Invalid OAuth state. Please try connecting again."
        }))
        resp.delete_cookie("ms_oauth_state")
        return resp

    try:
        tokens   = _ms_exchange_code(code)
        me       = _ms_get_me(tokens["access_token"])
        email    = me.get("mail") or me.get("userPrincipalName", "")
        if not email:
            raise ValueError("Could not retrieve email from Microsoft.")

        store = _get_user_store(email)
        store["ms_tokens"] = {
            "access_token":  tokens["access_token"],
            "refresh_token": tokens.get("refresh_token", ""),
            "expires_at":    time.time() + tokens.get("expires_in", 3600),
        }
        request.session["user_email"] = email
        response = RedirectResponse("/dashboard", status_code=302)
        response.delete_cookie("ms_oauth_state")
        return response
    except Exception as exc:
        resp = templates.TemplateResponse(request, "login.html", _login_ctx(request, {
            "error": f"Microsoft login error: {exc}"
        }))
        resp.delete_cookie("ms_oauth_state")
        return resp


@app.post("/ms/disconnect", response_class=HTMLResponse)
def ms_disconnect(request: Request):
    email = request.session.get("user_email", "")
    if email:
        _get_user_store(email).pop("ms_tokens", None)
    request.session.pop("user_email", None)
    return RedirectResponse("/login", status_code=302)


# ── Email routes ──────────────────────────────────────────────────────────────

@app.post("/send-test-email", response_class=HTMLResponse)
def send_test_email(
    request: Request,
    test_receiver_email: str = Form(...),
    reply_to_email: str = Form(""),
):
    sender_email = request.session.get("user_email", "")
    if not sender_email:
        return templates.TemplateResponse(request, "dashboard.html", _ctx(request, {"error": "You must log in with Google before sending emails."}))
    try:
        send_html_email(
            test_receiver_email,
            "Test - Exam Evaluation System",
            build_test_email_html(),
            sender_email,
            reply_to=reply_to_email.strip(),
        )
        reply_note = f" (Reply-To: {reply_to_email.strip()})" if reply_to_email.strip() else ""
        message = f"Test email sent from {sender_email} to {test_receiver_email}{reply_note}."
        error = ""
    except Exception as exc:
        message = ""
        error = f"Test email failed: {exc}"

    return templates.TemplateResponse(request, "dashboard.html", _ctx(request, {"message": message, "error": error}))


@app.post("/update-candidate", response_class=HTMLResponse)
def update_candidate(
    request: Request,
    candidate_id: str = Form(...),
    good_points: str = Form(""),
    remarks: str = Form(""),
    overall_feedback: str = Form(""),
):
    email = request.session.get("user_email", "")
    results = _get_user_store(email)["results"] if email else []
    for candidate in results:
        if str(candidate["candidate_id"]) == candidate_id:
            candidate["good_points"] = good_points.strip()
            candidate["remarks"] = remarks.strip()
            candidate["overall_feedback"] = overall_feedback.strip()
            candidate["feedback"] = remarks.strip()
            break
    return templates.TemplateResponse(request, "dashboard.html", _ctx(request, {"message": f"Feedback updated for {candidate_id}."}))


def _norm_id(v) -> str:
    """Normalize candidate IDs: '12345.0' and 12345 both become '12345'."""
    s = str(v).strip()
    try:
        f = float(s)
        if f == int(f):
            return str(int(f))
    except (ValueError, OverflowError):
        pass
    return s


@app.get("/preview-email", response_class=HTMLResponse)
def preview_email(request: Request, cid: str = ""):
    sender_email = request.session.get("user_email", "")
    results = _get_user_store(sender_email)["results"]
    if not results:
        # also check disk cache for all known users
        for cache_file in CACHE_DIR.glob("*.json"):
            try:
                data = json.loads(cache_file.read_text(encoding="utf-8"))
                if data.get("results"):
                    results = data["results"]
                    break
            except Exception:
                pass
    if not results or not cid:
        return HTMLResponse(content=build_test_email_html())
    norm = _norm_id(cid)
    candidate = next((r for r in results if _norm_id(r.get("candidate_id", "")) == norm), None)
    if not candidate:
        return HTMLResponse(content=build_test_email_html())
    remarks_list = candidate.get("remarks") or []
    concept_text = " ".join(
        str(r.get("concept") or r.get("topic", ""))
        for r in remarks_list if isinstance(r, dict)
    )
    links = find_resources_for_concept(concept_text)
    return HTMLResponse(content=build_email_html(candidate, reference_links=links))


@app.post("/send-emails", response_class=HTMLResponse)
def send_emails(request: Request, reply_to_email: str = Form("")):
    sender_email = request.session.get("user_email", "")
    reply_to = reply_to_email.strip()
    if not sender_email:
        return templates.TemplateResponse(request, "dashboard.html", _ctx(request, {"error": "You must log in with Google before sending emails."}))

    results = _get_user_store(sender_email)["results"]
    sent = 0
    skipped = 0
    errors = []

    for candidate in results:
        if not candidate.get("email"):
            skipped += 1
            continue
        try:
            send_email(candidate, sender_email, reply_to=reply_to)
            sent += 1
        except RuntimeError as exc:
            # Sender-account level error — no point retrying for other candidates.
            return templates.TemplateResponse(request, "dashboard.html", _ctx(request, {
                "message": f"{sent} email(s) sent before the error.",
                "error": str(exc),
            }))
        except Exception as exc:
            errors.append(f"{candidate['candidate_id']}: {exc}")

    reply_note = f" | Reply-To: {reply_to}" if reply_to else ""
    message = f"Emails sent from {sender_email}{reply_note}: {sent} sent, {skipped} skipped (no email)."
    error = " | ".join(errors)
    return templates.TemplateResponse(request, "dashboard.html", _ctx(request, {"message": message, "error": error}))


if __name__ == "__main__":
    import uvicorn

    # When PORT is set (Render/Railway/Heroku), bind to 0.0.0.0 and disable reload.
    # Otherwise, run a local dev server.
    port = int(os.getenv("PORT", "8000"))
    is_cloud = bool(os.getenv("PORT"))
    uvicorn.run(
        "app:app",
        host="0.0.0.0" if is_cloud else "127.0.0.1",
        port=port,
        reload=not is_cloud,
    )
