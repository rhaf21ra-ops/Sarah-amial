import os
import re
import json
import time
import asyncio
import sqlite3
import logging
import imaplib
import email as email_lib
from email.header import decode_header
from pathlib import Path
from dataclasses import dataclass, field
from typing import Optional, List, Dict

import requests
from dotenv import load_dotenv
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.constants import ParseMode
from telegram.ext import (
    Application,
    CommandHandler,
    CallbackQueryHandler,
    MessageHandler,
    ContextTypes,
    filters,
)

# ---------------- CONFIG ----------------

load_dotenv()

TOKEN = os.getenv("BOT_TOKEN", "").strip()
ADMIN_ID = int(os.getenv("ADMIN_ID", "0") or "0")
ALLOWED_IDS = {
    int(x.strip())
    for x in os.getenv("ALLOWED_IDS", str(ADMIN_ID) if ADMIN_ID else "").split(",")
    if x.strip().isdigit()
}

BASE = Path(__file__).resolve().parent
DATA = BASE / "data"
UPLOADS = DATA / "uploads"
DB_PATH = DATA / "bot.db"
OUTLOOK_DATA_DIR = DATA / "mail"
OUTLOOK_TOKEN_CACHE_PATH = OUTLOOK_DATA_DIR / "oauth_token_cache.json"

for p in (DATA, UPLOADS, OUTLOOK_DATA_DIR):
    p.mkdir(parents=True, exist_ok=True)

OUTLOOK_CLIENT_ID = os.getenv("OUTLOOK_CLIENT_ID", "0d33bf72-5e7c-4c88-861c-0ec795750c42").strip()
OUTLOOK_AUTHORITY = os.getenv("OUTLOOK_AUTHORITY", "https://login.microsoftonline.com/consumers").strip()
OUTLOOK_GRAPH_SCOPE = os.getenv(
    "OUTLOOK_GRAPH_SCOPE",
    "Mail.Read Mail.ReadWrite Mail.Send Calendars.ReadWrite offline_access",
).strip()
OUTLOOK_GRAPH_BASE_URL = os.getenv("OUTLOOK_GRAPH_BASE_URL", "https://graph.microsoft.com/v1.0").strip()

DEVICE_CODE_URL = f"{OUTLOOK_AUTHORITY}/oauth2/v2.0/devicecode"
TOKEN_URL = f"{OUTLOOK_AUTHORITY}/oauth2/v2.0/token"

SUPERLIVE_SENDER = "noreply@superlivellc.com"
PAGE_SIZE = 10
MAX_FILE_SIZE = 1024 * 1024

EMAIL_RE = re.compile(
    r"^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@"
    r"[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+$"
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
)
log = logging.getLogger("superlive-bot")


# ---------------- AUTH GUARD ----------------

def is_allowed(user_id: int) -> bool:
    # إذا لم يتم تحديد ALLOWED_IDS نسمح (مفيد للاختبار المحلي)، لكن يُنصح بتحديدها.
    if not ALLOWED_IDS:
        return True
    return user_id in ALLOWED_IDS


async def deny(update: Update):
    msg = "⛔ هذا البوت خاص. غير مسموح لك باستخدامه."
    if update.callback_query:
        await update.callback_query.answer("غير مسموح", show_alert=True)
        try:
            await update.callback_query.message.reply_text(msg)
        except Exception:
            pass
    elif update.message:
        await update.message.reply_text(msg)


# ---------------- DATABASE ----------------

def connect():
    db = sqlite3.connect(DB_PATH)
    db.row_factory = sqlite3.Row
    return db


def init_db():
    with connect() as db:
        db.execute(
            """
            CREATE TABLE IF NOT EXISTS mailboxes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                owner_id INTEGER NOT NULL,
                email TEXT NOT NULL,
                password TEXT DEFAULT '',
                refresh_token TEXT DEFAULT '',
                client_id TEXT DEFAULT '',
                raw_line TEXT DEFAULT '',
                UNIQUE(owner_id, email)
            )
            """
        )
        db.execute(
            """
            CREATE TABLE IF NOT EXISTS settings (
                owner_id INTEGER NOT NULL,
                key TEXT NOT NULL,
                value TEXT DEFAULT '',
                PRIMARY KEY(owner_id, key)
            )
            """
        )
        # migration for existing DBs
        cols = [r[1] for r in db.execute("PRAGMA table_info(mailboxes)").fetchall()]
        if "raw_line" not in cols:
            db.execute("ALTER TABLE mailboxes ADD COLUMN raw_line TEXT DEFAULT ''")


def db_get_setting(owner_id: int, key: str, default: str = "") -> str:
    with connect() as db:
        row = db.execute(
            "SELECT value FROM settings WHERE owner_id=? AND key=?",
            (owner_id, key),
        ).fetchone()
        return row["value"] if row else default


def db_set_setting(owner_id: int, key: str, value: str):
    with connect() as db:
        db.execute(
            """
            INSERT INTO settings(owner_id, key, value) VALUES(?,?,?)
            ON CONFLICT(owner_id, key) DO UPDATE SET value=excluded.value
            """,
            (owner_id, key, value),
        )


def db_upsert_mailbox(owner_id: int, email_addr: str, password: str = "", refresh_token: str = "", client_id: str = "", raw_line: str = ""):
    email_addr = email_addr.strip().lower()
    with connect() as db:
        row = db.execute(
            "SELECT id, password, refresh_token, client_id, raw_line FROM mailboxes WHERE owner_id=? AND email=?",
            (owner_id, email_addr),
        ).fetchone()
        if row:
            new_password = password if password else (row["password"] or "")
            new_rt = refresh_token if refresh_token else (row["refresh_token"] or "")
            new_cid = client_id if client_id else (row["client_id"] or "")
            new_raw = raw_line if raw_line else (row["raw_line"] or "")
            db.execute(
                "UPDATE mailboxes SET password=?, refresh_token=?, client_id=?, raw_line=? WHERE id=?",
                (new_password, new_rt, new_cid, new_raw, row["id"]),
            )
            return row["id"], False
        cur = db.execute(
            "INSERT INTO mailboxes(owner_id, email, password, refresh_token, client_id, raw_line) VALUES(?,?,?,?,?,?)",
            (owner_id, email_addr, password, refresh_token, client_id, raw_line),
        )
        return cur.lastrowid, True


def db_list_mailboxes(owner_id: int) -> List[sqlite3.Row]:
    with connect() as db:
        return db.execute(
            "SELECT * FROM mailboxes WHERE owner_id=? ORDER BY id ASC",
            (owner_id,),
        ).fetchall()


def db_get_mailbox(owner_id: int, mailbox_id: int) -> Optional[sqlite3.Row]:
    with connect() as db:
        return db.execute(
            "SELECT * FROM mailboxes WHERE owner_id=? AND id=?",
            (owner_id, mailbox_id),
        ).fetchone()


def db_delete_mailbox(owner_id: int, mailbox_id: int) -> bool:
    with connect() as db:
        cur = db.execute(
            "DELETE FROM mailboxes WHERE owner_id=? AND id=?",
            (owner_id, mailbox_id),
        )
        return cur.rowcount > 0


def db_update_tokens(owner_id: int, mailbox_id: int, refresh_token: str = "", client_id: str = ""):
    with connect() as db:
        if refresh_token:
            db.execute(
                "UPDATE mailboxes SET refresh_token=?, client_id=COALESCE(NULLIF(?, ''), client_id) WHERE owner_id=? AND id=?",
                (refresh_token, client_id, owner_id, mailbox_id),
            )
        elif client_id:
            db.execute(
                "UPDATE mailboxes SET client_id=? WHERE owner_id=? AND id=?",
                (client_id, owner_id, mailbox_id),
            )


# ---------------- OUTLOOK HELPERS ----------------

def strip_html(text: str) -> str:
    if not text:
        return ""
    text = re.sub(r"(?is)<script.*?</script>", " ", text)
    text = re.sub(r"(?is)<style.*?</style>", " ", text)
    text = re.sub(r"(?i)<br\s*/?>|</p>|</div>", "\n", text)
    text = re.sub(r"<[^>]+>", " ", text)
    text = text.replace("&nbsp;", " ").replace("&amp;", "&").replace("&lt;", "<")
    text = text.replace("&gt;", ">").replace("&quot;", '"')
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def decode_mime_header_value(value: str) -> str:
    if not value:
        return ""
    parts = decode_header(value)
    out = ""
    for text, charset in parts:
        if isinstance(text, bytes):
            out += text.decode(charset or "utf-8", errors="ignore")
        else:
            out += text
    return out


def token_cache_path_for(email_addr: str) -> Path:
    safe = re.sub(r"[^A-Za-z0-9@._-]", "_", email_addr.strip().lower())
    return OUTLOOK_DATA_DIR / f"{safe}.token.json"


def save_tokens(email_addr: str, tokens: dict) -> Path:
    path = token_cache_path_for(email_addr)
    data = {"email": email_addr.strip().lower(), **tokens}
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    try:
        OUTLOOK_TOKEN_CACHE_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass
    return path


def load_tokens(email_addr: str):
    path = token_cache_path_for(email_addr)
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return None
    return None


def get_client_id(row=None) -> str:
    if row is not None:
        try:
            cid = (row["client_id"] or "").strip()
            if cid:
                return cid
        except Exception:
            pass
    return OUTLOOK_CLIENT_ID


def request_device_code(client_id: str) -> dict:
    resp = requests.post(
        DEVICE_CODE_URL,
        data={"client_id": client_id, "scope": OUTLOOK_GRAPH_SCOPE},
        timeout=30,
    )
    resp.raise_for_status()
    return resp.json()


def poll_device_code(device_code: str, interval: int, expires_in: int, client_id: str) -> dict:
    deadline = time.time() + max(30, expires_in)
    wait = max(3, int(interval or 5))
    while time.time() < deadline:
        time.sleep(wait)
        resp = requests.post(
            TOKEN_URL,
            data={
                "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "client_id": client_id,
                "device_code": device_code,
            },
            timeout=30,
        )
        try:
            data = resp.json()
        except Exception:
            data = {"error": resp.text[:300]}
        if resp.status_code == 200:
            return data
        err = data.get("error")
        if err == "authorization_pending":
            continue
        if err == "slow_down":
            wait += 5
            continue
        raise RuntimeError(f"OAuth error: {data}")
    raise TimeoutError("انتهت مهلة تسجيل الدخول، حاول مرة أخرى.")


def refresh_with_client(refresh_token: str, client_id: str) -> dict:
    cid = (client_id or OUTLOOK_CLIENT_ID).strip()
    attempts = [
        {"grant_type": "refresh_token", "client_id": cid, "refresh_token": refresh_token},
        {"grant_type": "refresh_token", "client_id": cid, "refresh_token": refresh_token, "scope": "offline_access"},
        {"grant_type": "refresh_token", "client_id": cid, "refresh_token": refresh_token, "scope": "https://graph.microsoft.com/Mail.Read offline_access"},
        {"grant_type": "refresh_token", "client_id": cid, "refresh_token": refresh_token, "scope": OUTLOOK_GRAPH_SCOPE},
    ]
    last_error = None
    for data in attempts:
        try:
            resp = requests.post(TOKEN_URL, data=data, timeout=30)
            if resp.status_code == 200:
                return resp.json()
            try:
                last_error = resp.json()
            except Exception:
                last_error = {"error": resp.text[:300]}
            log.warning("Refresh attempt failed (scope=%s): %s", data.get("scope", "(none)"), last_error)
        except Exception as e:
            last_error = {"error": str(e)}
            log.warning("Refresh attempt exception: %s", e)
    raise RuntimeError(f"Refresh failed after all attempts: {last_error}")


def get_access_for_mailbox(row) -> Optional[str]:
    email_addr = row["email"]
    db_refresh = (row["refresh_token"] or "").strip()
    db_client = (row["client_id"] or "").strip() or OUTLOOK_CLIENT_ID
    if db_refresh:
        try:
            new = refresh_with_client(db_refresh, db_client)
            access = new.get("access_token")
            new_refresh = new.get("refresh_token")
            if new_refresh and new_refresh != db_refresh:
                with connect() as db:
                    db.execute("UPDATE mailboxes SET refresh_token=? WHERE id=?", (new_refresh, row["id"]))
            try:
                save_tokens(email_addr, {**(load_tokens(email_addr) or {}), **new, "email": email_addr.lower()})
            except Exception:
                pass
            return access
        except Exception:
            log.exception("DB refresh_token failed for %s", email_addr)
    # fallback to cached file
    tokens = load_tokens(email_addr)
    if tokens and tokens.get("refresh_token"):
        try:
            new = refresh_with_client(tokens["refresh_token"], db_client)
            merged = {**tokens, **new, "email": email_addr.lower()}
            save_tokens(email_addr, merged)
            if new.get("refresh_token"):
                with connect() as db:
                    db.execute("UPDATE mailboxes SET refresh_token=? WHERE id=?", (new["refresh_token"], row["id"]))
            return new.get("access_token")
        except Exception:
            log.exception("File refresh_token failed for %s", email_addr)
            return tokens.get("access_token")
    return None
def graph_get_message(access_token: str, url: str, params: dict = None):
    resp = requests.get(
        url,
        headers={"Authorization": f"Bearer {access_token}"},
        params=params,
        timeout=30,
    )
    return resp


def format_message_text(email_addr: str, subject: str, sender: str, date_str: str, body: str, otp: str = None, source: str = "") -> str:
    source_line = f"\nالمصدر: {source}" if source else ""
    otp_line = f"\n\n🔑 رمز التحقق: {otp}" if otp else ""
    text = (
        f"📩 آخر رسالة — {email_addr}\n"
        f"{'─' * 22}\n"
        f"📌 الموضوع: {subject or '(بدون عنوان)'}\n"
        f"👤 من: {sender or 'غير معروف'}\n"
        f"🕐 التاريخ: {date_str or ''}{source_line}\n"
        f"{'─' * 22}\n\n"
        f"{body or '(لا يوجد نص)'}{otp_line}"
    )
    if len(text) > 4000:
        text = text[:4000] + "\n\n... [تم اقتطاع النص]"
    return text


def extract_otp(body: str) -> Optional[str]:
    if not body:
        return None
    cues = ["أدخل هذا الرمز", "رمز", "verification code", "enter this code", "one-time code"]
    if not any(c.lower() in body.lower() for c in cues):
        return None
    m = re.search(r"(?<!\d)(\d{4,8})(?!\d)", body)
    return m.group(1) if m else None


def is_superlive_sender(sender: str, subject: str = "") -> bool:
    s = (sender or "").lower()
    sub = (subject or "").lower()
    return "superlivellc.com" in s or "superlive" in sub


def imap_connect_oauth(email_addr: str, access_token: str):
    imap = imaplib.IMAP4_SSL("outlook.office365.com", 993)
    auth_string = f"user={email_addr}\x01auth=Bearer {access_token}\x01\x01"
    imap.authenticate("XOAUTH2", lambda x: auth_string)
    return imap


def imap_connect_password(email_addr: str, password: str):
    imap = imaplib.IMAP4_SSL("outlook.office365.com", 993)
    imap.login(email_addr, password)
    return imap


def imap_fetch_last_message(imap) -> Optional[dict]:
    imap.select("INBOX")
    status, data = imap.search(None, "ALL")
    if status != "OK" or not data or not data[0]:
        return None
    ids = data[0].split()
    if not ids:
        return None
    last_id = ids[-1]
    status, fetched = imap.fetch(last_id, "(RFC822)")
    if status != "OK" or not fetched or not fetched[0]:
        return None
    raw = fetched[0][1]
    msg = email_lib.message_from_bytes(raw)
    subject = decode_mime_header_value(msg.get("Subject", "(بدون عنوان)"))
    sender = decode_mime_header_value(msg.get("From", "غير معروف"))
    date_str = msg.get("Date", "")
    body_text = extract_email_body(msg)
    return {
        "subject": subject,
        "sender": sender,
        "date": date_str,
        "body": body_text,
    }


def imap_find_superlive_message(imap) -> Optional[dict]:
    imap.select("INBOX")
    # Try SEARCH FROM first
    msg_ids = []
    try:
        status, data = imap.search(None, f'FROM "{SUPERLIVE_SENDER}"')
        if status == "OK" and data and data[0]:
            msg_ids = data[0].split()
    except Exception:
        msg_ids = []

    if not msg_ids:
        # fallback: scan recent messages
        status, data = imap.search(None, "ALL")
        if status != "OK" or not data or not data[0]:
            return None
        all_ids = data[0].split()
        # scan last 50
        for msg_id in reversed(all_ids[-50:]):
            status, fetched = imap.fetch(msg_id, "(RFC822)")
            if status != "OK" or not fetched or not fetched[0]:
                continue
            raw = fetched[0][1]
            msg = email_lib.message_from_bytes(raw)
            sender = decode_mime_header_value(msg.get("From", ""))
            subject = decode_mime_header_value(msg.get("Subject", ""))
            if SUPERLIVE_SENDER.lower() in sender.lower() or "superlive" in subject.lower():
                body_text = extract_email_body(msg)
                return {
                    "subject": subject or "(بدون عنوان)",
                    "sender": sender or "غير معروف",
                    "date": msg.get("Date", ""),
                    "body": body_text,
                }
        return None

    last_id = msg_ids[-1]
    status, fetched = imap.fetch(last_id, "(RFC822)")
    if status != "OK" or not fetched or not fetched[0]:
        return None
    raw = fetched[0][1]
    msg = email_lib.message_from_bytes(raw)
    subject = decode_mime_header_value(msg.get("Subject", "(بدون عنوان)"))
    sender = decode_mime_header_value(msg.get("From", "غير معروف"))
    date_str = msg.get("Date", "")
    body_text = extract_email_body(msg)
    return {
        "subject": subject,
        "sender": sender,
        "date": date_str,
        "body": body_text,
    }


def extract_email_body(msg) -> str:
    body_text = ""
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            disp = str(part.get("Content-Disposition", ""))
            if ctype == "text/plain" and "attachment" not in disp.lower():
                payload = part.get_payload(decode=True)
                if payload:
                    charset = part.get_content_charset() or "utf-8"
                    body_text = payload.decode(charset, errors="ignore")
                    break
        if not body_text:
            for part in msg.walk():
                if part.get_content_type() == "text/html":
                    payload = part.get_payload(decode=True)
                    if payload:
                        charset = part.get_content_charset() or "utf-8"
                        body_text = strip_html(payload.decode(charset, errors="ignore"))
                        break
    else:
        payload = msg.get_payload(decode=True)
        if payload:
            charset = msg.get_content_charset() or "utf-8"
            body_text = payload.decode(charset, errors="ignore")
            if msg.get_content_type() == "text/html":
                body_text = strip_html(body_text)
    body_text = (body_text or "").strip()
    if len(body_text) > 3000:
        body_text = body_text[:3000] + "\n\n... [تم اقتطاع النص]"
    return body_text or "(لا يوجد نص)"


def get_token_via_ropc(email_addr: str, password: str, client_id: str):
    cid = (client_id or OUTLOOK_CLIENT_ID).strip()
    resp = requests.post(
        TOKEN_URL,
        data={
            "grant_type": "password",
            "client_id": cid,
            "username": email_addr,
            "password": password,
            "scope": "https://graph.microsoft.com/Mail.Read offline_access",
        },
        timeout=30,
    )
    if resp.status_code == 200:
        return resp.json().get("access_token")
    return None


def fetch_last_for_mailbox(row) -> dict:
    """
    Returns dict:
      {ok: bool, status: str, subject, sender, date, body, otp, rotated_refresh_token}
    """
    email_addr = row["email"]
    access = get_access_for_mailbox(row)
    rotated = None
    password = (row["password"] or "") if "password" in row.keys() else ""
    client_id = (row["client_id"] or "") if "client_id" in row.keys() else ""

    # Try Graph
    if access:
        try:
            params = {
                "$top": 1,
                "$orderby": "receivedDateTime desc",
                "$select": "subject,from,receivedDateTime,body,bodyPreview",
            }
            resp = graph_get_message(access, f"{OUTLOOK_GRAPH_BASE_URL}/me/messages", params=params)
            if resp.status_code == 200:
                msgs = (resp.json() or {}).get("value", [])
                if not msgs:
                    return {"ok": False, "status": "empty", "error": "صندوق البريد فارغ"}
                m = msgs[0]
                sender_obj = ((m.get("from") or {}).get("emailAddress") or {})
                sender_name = sender_obj.get("name") or ""
                sender_email = sender_obj.get("address") or ""
                sender = f"{sender_name} <{sender_email}>".strip() if sender_name else (sender_email or "غير معروف")
                subject = m.get("subject") or "(بدون عنوان)"
                date_str = m.get("receivedDateTime") or ""
                body_obj = m.get("body") or {}
                body_content = body_obj.get("content") or ""
                body_type = (body_obj.get("contentType") or "").lower()
                body = strip_html(body_content) if body_type == "html" else (body_content or "").strip()
                if not body:
                    body = (m.get("bodyPreview") or "").strip() or "(لا يوجد نص)"
                otp = extract_otp(body) if is_superlive_sender(sender, subject) else None
                return {
                    "ok": True, "status": "ok_graph", "subject": subject, "sender": sender,
                    "date": date_str, "body": body, "otp": otp, "rotated_refresh_token": rotated,
                }
            # Graph failed; try IMAP XOAUTH2
            graph_err = f"Graph {resp.status_code}"
        except Exception as e:
            graph_err = f"Graph error: {e}"

        # IMAP XOAUTH2 fallback
        try:
            imap = imap_connect_oauth(email_addr, access)
            try:
                msg = imap_fetch_last_message(imap)
            finally:
                try:
                    imap.logout()
                except Exception:
                    pass
            if not msg:
                return {"ok": False, "status": "empty", "error": "صندوق البريد فارغ"}
            otp = extract_otp(msg["body"]) if is_superlive_sender(msg["sender"], msg["subject"]) else None
            return {"ok": True, "status": "ok_imap", **msg, "otp": otp, "rotated_refresh_token": rotated}
        except Exception as e:
            if not password:
                return {"ok": False, "status": "error", "error": f"{graph_err}؛ وفشل IMAP XOAUTH2: {e}"}
            # fall through to password

    # Password fallbacks
    if password:
        # Try ROPC -> Graph
        ropc_access = None
        try:
            ropc_access = get_token_via_ropc(email_addr, password, client_id)
        except Exception:
            ropc_access = None
        if ropc_access:
            try:
                params = {
                    "$top": 1,
                    "$orderby": "receivedDateTime desc",
                    "$select": "subject,from,receivedDateTime,body,bodyPreview",
                }
                resp = graph_get_message(ropc_access, f"{OUTLOOK_GRAPH_BASE_URL}/me/messages", params=params)
                if resp.status_code == 200:
                    msgs = (resp.json() or {}).get("value", [])
                    if not msgs:
                        return {"ok": False, "status": "empty", "error": "صندوق البريد فارغ"}
                    m = msgs[0]
                    sender_obj = ((m.get("from") or {}).get("emailAddress") or {})
                    sender_name = sender_obj.get("name") or ""
                    sender_email = sender_obj.get("address") or ""
                    sender = f"{sender_name} <{sender_email}>".strip() if sender_name else (sender_email or "غير معروف")
                    subject = m.get("subject") or "(بدون عنوان)"
                    date_str = m.get("receivedDateTime") or ""
                    body_obj = m.get("body") or {}
                    body_content = body_obj.get("content") or ""
                    body_type = (body_obj.get("contentType") or "").lower()
                    body = strip_html(body_content) if body_type == "html" else (body_content or "").strip()
                    if not body:
                        body = (m.get("bodyPreview") or "").strip() or "(لا يوجد نص)"
                    otp = extract_otp(body) if is_superlive_sender(sender, subject) else None
                    return {"ok": True, "status": "ok_graph_password", "subject": subject, "sender": sender,
                            "date": date_str, "body": body, "otp": otp, "rotated_refresh_token": None}
            except Exception:
                pass

        # IMAP password
        try:
            imap = imap_connect_password(email_addr, password)
            try:
                msg = imap_fetch_last_message(imap)
            finally:
                try:
                    imap.logout()
                except Exception:
                    pass
            if not msg:
                return {"ok": False, "status": "empty", "error": "صندوق البريد فارغ"}
            otp = extract_otp(msg["body"]) if is_superlive_sender(msg["sender"], msg["subject"]) else None
            return {"ok": True, "status": "ok_imap_password", **msg, "otp": otp, "rotated_refresh_token": None}
        except Exception as e:
            return {"ok": False, "status": "error", "error": f"فشل IMAP بكلمة المرور: {e}"}

    return {"ok": False, "status": "not_logged_in", "error": "لا يوجد تفويض صالح أو كلمة مرور محفوظة لهذا البريد"}
def find_superlive_message(row) -> dict:
    """
    Search specifically for messages from noreply@superlivellc.com.
    Returns:
      {ok: bool, found: bool, status: str, subject, sender, date, body, otp, rotated_refresh_token, error}
    """
    email_addr = row["email"]
    access = get_access_for_mailbox(row)
    password = (row["password"] or "") if "password" in row.keys() else ""
    client_id = (row["client_id"] or "") if "client_id" in row.keys() else ""

    # 1) Graph filter
    if access:
        try:
            params = {
                "$filter": f"from/emailAddress/address eq '{SUPERLIVE_SENDER}'",
                "$top": 1,
                "$orderby": "receivedDateTime desc",
                "$select": "subject,from,receivedDateTime,body,bodyPreview",
            }
            resp = graph_get_message(access, f"{OUTLOOK_GRAPH_BASE_URL}/me/messages", params=params)
            if resp.status_code == 200:
                msgs = (resp.json() or {}).get("value", [])
                if not msgs:
                    return {"ok": True, "found": False, "status": "not_found"}
                m = msgs[0]
                sender_obj = ((m.get("from") or {}).get("emailAddress") or {})
                sender_name = sender_obj.get("name") or ""
                sender_email_addr = sender_obj.get("address") or ""
                sender = f"{sender_name} <{sender_email_addr}>".strip() if sender_name else (sender_email_addr or "غير معروف")
                subject = m.get("subject") or "(بدون عنوان)"
                date_str = m.get("receivedDateTime") or ""
                body_obj = m.get("body") or {}
                body_content = body_obj.get("content") or ""
                body_type = (body_obj.get("contentType") or "").lower()
                body = strip_html(body_content) if body_type == "html" else (body_content or "").strip()
                if not body:
                    body = (m.get("bodyPreview") or "").strip() or "(لا يوجد نص)"
                otp = extract_otp(body)
                return {
                    "ok": True, "found": True, "status": "ok_graph",
                    "subject": subject, "sender": sender, "date": date_str,
                    "body": body, "otp": otp, "rotated_refresh_token": None,
                }
            graph_err = f"Graph {resp.status_code}"
        except Exception as e:
            graph_err = f"Graph error: {e}"

        # 2) IMAP XOAUTH2
        try:
            imap = imap_connect_oauth(email_addr, access)
            try:
                msg = imap_find_superlive_message(imap)
            finally:
                try:
                    imap.logout()
                except Exception:
                    pass
            if not msg:
                return {"ok": True, "found": False, "status": "not_found"}
            otp = extract_otp(msg["body"])
            return {"ok": True, "found": True, "status": "ok_imap", **msg, "otp": otp, "rotated_refresh_token": None}
        except Exception as e:
            if not password:
                return {"ok": False, "found": False, "status": "error", "error": f"{graph_err}؛ وفشل IMAP XOAUTH2: {e}"}

    # 3) Password fallbacks
    if password:
        ropc_access = None
        try:
            ropc_access = get_token_via_ropc(email_addr, password, client_id)
        except Exception:
            ropc_access = None
        if ropc_access:
            try:
                params = {
                    "$filter": f"from/emailAddress/address eq '{SUPERLIVE_SENDER}'",
                    "$top": 1,
                    "$orderby": "receivedDateTime desc",
                    "$select": "subject,from,receivedDateTime,body,bodyPreview",
                }
                resp = graph_get_message(ropc_access, f"{OUTLOOK_GRAPH_BASE_URL}/me/messages", params=params)
                if resp.status_code == 200:
                    msgs = (resp.json() or {}).get("value", [])
                    if not msgs:
                        return {"ok": True, "found": False, "status": "not_found"}
                    m = msgs[0]
                    sender_obj = ((m.get("from") or {}).get("emailAddress") or {})
                    sender_name = sender_obj.get("name") or ""
                    sender_email_addr = sender_obj.get("address") or ""
                    sender = f"{sender_name} <{sender_email_addr}>".strip() if sender_name else (sender_email_addr or "غير معروف")
                    subject = m.get("subject") or "(بدون عنوان)"
                    date_str = m.get("receivedDateTime") or ""
                    body_obj = m.get("body") or {}
                    body_content = body_obj.get("content") or ""
                    body_type = (body_obj.get("contentType") or "").lower()
                    body = strip_html(body_content) if body_type == "html" else (body_content or "").strip()
                    if not body:
                        body = (m.get("bodyPreview") or "").strip() or "(لا يوجد نص)"
                    otp = extract_otp(body)
                    return {"ok": True, "found": True, "status": "ok_graph_password", "subject": subject, "sender": sender, "date": date_str, "body": body, "otp": otp, "rotated_refresh_token": None}
            except Exception:
                pass

        # IMAP password
        try:
            imap = imap_connect_password(email_addr, password)
            try:
                msg = imap_find_superlive_message(imap)
            finally:
                try:
                    imap.logout()
                except Exception:
                    pass
            if not msg:
                return {"ok": True, "found": False, "status": "not_found"}
            otp = extract_otp(msg["body"])
            return {"ok": True, "found": True, "status": "ok_imap_password", **msg, "otp": otp, "rotated_refresh_token": None}
        except Exception as e:
            return {"ok": False, "found": False, "status": "error", "error": f"فشل IMAP بكلمة المرور: {e}"}

    return {"ok": False, "found": False, "status": "not_logged_in", "error": "لا يوجد تفويض صالح أو كلمة مرور محفوظة لهذا البريد"}


# ---------------- IMPORT PARSING ----------------

def parse_accounts_from_text(text: str):
    accounts = []
    invalid = 0
    seen = set()
    for raw in text.replace("\ufeff", "").splitlines():
        line = raw.strip()
        if not line:
            continue
        if "|" in line:
            parts = line.split("|")
        elif "----" in line:
            parts = line.split("----")
        else:
            parts = [line]

        email_addr = (parts[0] or "").strip().lower()
        if not EMAIL_RE.match(email_addr):
            invalid += 1
            continue

        password = ""
        refresh_token = ""
        client_id = ""

        if "|" in line:
            password = (parts[1] if len(parts) > 1 else "").strip()
            uuid_re = re.compile(r"(?i)^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$")
            last = len(parts) - 1
            uuid_at_end = last >= 3 and uuid_re.match((parts[last] or "").strip())
            if uuid_at_end:
                client_id = (parts[last] or "").strip()
                refresh_token = "|".join(parts[2:last]).strip()
            else:
                idx = next((i for i, p in enumerate(parts) if i >= 2 and uuid_re.match((p or "").strip())), -1)
                if idx >= 2:
                    client_id = (parts[idx] or "").strip()
                    refresh_token = "|".join(parts[2:idx]).strip()
                elif len(parts) >= 4:
                    refresh_token = "|".join(parts[2:-1]).strip()
                    client_id = (parts[-1] or "").strip()
                elif len(parts) == 3:
                    refresh_token = (parts[2] or "").strip()
        elif "----" in line:
            password = (parts[1] if len(parts) > 1 else "").strip()
            refresh_token = (parts[2] if len(parts) > 2 else "").strip()
            client_id = (parts[3] if len(parts) > 3 else "").strip()

        entry = {
            "email": email_addr,
            "password": password,
            "refresh_token": refresh_token,
            "client_id": client_id,
            "raw_line": line,
        }

        if email_addr in seen:
            # keep the better one (with refresh token), but preserve raw_line if missing
            for i, a in enumerate(accounts):
                if a["email"] == email_addr:
                    if refresh_token and not a.get("refresh_token"):
                        if not entry.get("raw_line"):
                            entry["raw_line"] = a.get("raw_line", "")
                        accounts[i] = entry
                    elif not a.get("raw_line") and line:
                        a["raw_line"] = line
                    break
            continue

        seen.add(email_addr)
        accounts.append(entry)
    return accounts, invalid


def mailbox_to_export_line(row: dict) -> str:
    """Return original-format line for export."""
    raw = (row.get("raw_line") or "").strip()
    if raw:
        return raw
    # reconstruct in pipe format
    email_addr = (row.get("email") or "").strip()
    password = (row.get("password") or "").strip()
    refresh = (row.get("refresh_token") or "").strip()
    client_id = (row.get("client_id") or "").strip()
    if refresh or client_id or password:
        parts = [email_addr, password, refresh, client_id]
        # trim trailing empty fields
        while len(parts) > 1 and not parts[-1]:
            parts.pop()
        return "|".join(parts)
    return email_addr


async def send_bulk_result_files(bot, chat_id: int, st: "BulkCheckState"):
    """Send found/not-found/error TXT files after check completes."""
    found_lines = []
    not_found_lines = []
    error_lines = []
    for row in st.accounts:
        email_addr = (row.get("email") or "").strip()
        r = st.results.get(email_addr.lower())
        line = mailbox_to_export_line(row)
        if r and r.status == "found":
            found_lines.append(line)
        elif r and r.status == "notfound":
            not_found_lines.append(line)
        else:
            # error أو لم يُفحص
            error_lines.append(line)

    import io
    if found_lines:
        buf = io.BytesIO(("\n".join(found_lines) + "\n").encode("utf-8"))
        buf.name = "superlive_found.txt"
        await bot.send_document(chat_id=chat_id, document=buf, caption=f"✅ حسابات وُجدت فيها رسالة SuperLive ({len(found_lines)})")

    if not_found_lines:
        buf = io.BytesIO(("\n".join(not_found_lines) + "\n").encode("utf-8"))
        buf.name = "superlive_not_found.txt"
        await bot.send_document(chat_id=chat_id, document=buf, caption=f"❌ حسابات لم يُعثر فيها على رسالة SuperLive ({len(not_found_lines)})")

    if error_lines:
        buf = io.BytesIO(("\n".join(error_lines) + "\n").encode("utf-8"))
        buf.name = "superlive_errors.txt"
        await bot.send_document(chat_id=chat_id, document=buf, caption=f"⚠️ حسابات حدث لها خطأ أثناء الفحص ({len(error_lines)})")

    if not found_lines and not not_found_lines and not error_lines:
        await bot.send_message(chat_id=chat_id, text="لا توجد نتائج لتصديرها.")


# ---------------- BULK CHECK STATE ----------------

@dataclass
class CheckResult:
    status: str  # checking, found, notfound, error
    message: str
    otp: Optional[str] = None


@dataclass
class BulkCheckState:
    running: bool = False
    stop_requested: bool = False
    next_index: int = 0
    accounts: List[dict] = field(default_factory=list)  # list of mailbox rows as dict
    results: Dict[str, CheckResult] = field(default_factory=dict)  # key email lower
    found_emails: List[str] = field(default_factory=list)
    found_count: int = 0
    not_found_count: int = 0
    error_count: int = 0
    chat_id: Optional[int] = None
    message_id: Optional[int] = None
    task: Optional[asyncio.Task] = None


BULK_CHECKS: Dict[int, BulkCheckState] = {}


def get_bulk_state(owner_id: int) -> BulkCheckState:
    st = BULK_CHECKS.get(owner_id)
    if not st:
        st = BulkCheckState()
        BULK_CHECKS[owner_id] = st
    return st


def format_progress_text(st: BulkCheckState) -> str:
    total = len(st.accounts)
    done = min(st.next_index, total)
    percent = int((done / total) * 100) if total else 0

    if st.running:
        header = "🔄 فحص حسابات SuperLive جارٍ..."
    elif st.stop_requested or (st.next_index > 0 and st.next_index < total):
        header = "⏸ تم إيقاف الفحص مؤقتًا"
    elif st.next_index >= total and total > 0:
        header = "✅ اكتمل فحص جميع الحسابات"
    else:
        header = "🔍 فحص حسابات SuperLive"

    lines = [
        header,
        "",
        f"التقدم: {done}/{total} ({percent}%)",
        f"تم العثور: {st.found_count} | لم يُعثر: {st.not_found_count} | أخطاء: {st.error_count}",
    ]

    # current/last status
    if st.running and st.next_index < total:
        current = st.accounts[st.next_index]["email"]
        lines.append(f"الحالي: {current}")

    if st.found_emails:
        lines.append("")
        lines.append("عناوين وُجدت فيها رسالة SuperLive:")
        for em in st.found_emails:
            lines.append(f"• {em}")
    elif done > 0 and not st.running:
        lines.append("")
        lines.append("لم يتم العثور على رسائل من noreply@superlivellc.com حتى الآن.")

    # show last few results for context
    if st.results:
        lines.append("")
        lines.append("آخر النتائج:")
        # show up to last 10 results in order of accounts processed
        shown = 0
        for i in range(min(done, total)):
            acc = st.accounts[i]
            email_addr = acc["email"]
            r = st.results.get(email_addr.lower())
            if not r:
                continue
            if r.status == "found":
                mark = "✅"
            elif r.status == "notfound":
                mark = "❌"
            elif r.status == "error":
                mark = "⚠️"
            elif r.status == "checking":
                mark = "⏳"
            else:
                mark = "•"
            # keep it compact
            short_msg = r.message
            if len(short_msg) > 70:
                short_msg = short_msg[:67] + "..."
            lines.append(f"{mark} {email_addr} — {short_msg}")
            shown += 1
            if shown >= 15:
                remaining = done - shown
                if remaining > 0:
                    lines.append(f"... و {remaining} حساب آخر")
                break

    return "\n".join(lines)


def bulk_check_keyboard(st: BulkCheckState) -> InlineKeyboardMarkup:
    buttons = []
    if st.running:
        buttons.append([InlineKeyboardButton("⏸ إيقاف الفحص", callback_data="bulk:stop")])
    else:
        total = len(st.accounts)
        if st.next_index > 0 and st.next_index < total:
            buttons.append([
                InlineKeyboardButton("▶️ استكمال الفحص", callback_data="bulk:resume"),
                InlineKeyboardButton("🔁 إعادة من البداية", callback_data="bulk:restart"),
            ])
        else:
            buttons.append([InlineKeyboardButton("🔍 فحص جميع الحسابات", callback_data="bulk:start")])
    # export results when we have any results
    if (not st.running) and st.results:
        buttons.append([InlineKeyboardButton("📄 تصدير النتائج (3 ملفات)", callback_data="bulk:export")])
    buttons.append([InlineKeyboardButton("🏠 القائمة", callback_data="home")])
    return InlineKeyboardMarkup(buttons)


async def safe_edit_message(bot, chat_id: int, message_id: int, text: str, reply_markup=None):
    try:
        await bot.edit_message_text(
            chat_id=chat_id,
            message_id=message_id,
            text=text,
            reply_markup=reply_markup,
        )
    except Exception as e:
        # ignore "message is not modified" and other minor edit errors
        msg = str(e).lower()
        if "message is not modified" in msg:
            return
        log.warning("edit message failed: %s", e)


async def run_bulk_check(owner_id: int, context: ContextTypes.DEFAULT_TYPE):
    st = get_bulk_state(owner_id)
    bot = context.bot
    total = len(st.accounts)
    try:
        while st.running and st.next_index < total:
            idx = st.next_index
            row = st.accounts[idx]
            email_addr = row["email"]
            key = email_addr.lower()

            st.results[key] = CheckResult(status="checking", message="جارٍ فحص الرسائل...")
            await safe_edit_message(bot, st.chat_id, st.message_id, format_progress_text(st), bulk_check_keyboard(st))

            try:
                result = await asyncio.to_thread(find_superlive_message, row)
            except asyncio.CancelledError:
                # stop requested mid-flight
                st.results.pop(key, None)
                st.running = False
                st.stop_requested = True
                await safe_edit_message(bot, st.chat_id, st.message_id, format_progress_text(st), bulk_check_keyboard(st))
                return
            except Exception as e:
                result = {"ok": False, "found": False, "status": "error", "error": str(e)}

            # handle rotated refresh token (if any)
            if result.get("rotated_refresh_token"):
                try:
                    with connect() as db:
                        db.execute("UPDATE mailboxes SET refresh_token=? WHERE id=?", (result["rotated_refresh_token"], row["id"]))
                    row["refresh_token"] = result["rotated_refresh_token"]
                except Exception:
                    pass

            if result.get("ok") and result.get("found"):
                st.found_count += 1
                if email_addr not in st.found_emails:
                    st.found_emails.append(email_addr)
                otp = result.get("otp")
                st.results[key] = CheckResult(status="found", message="تم العثور على رسالة SuperLive", otp=otp)
                # بدون إرسال تفاصيل الرسالة؛ ننتقل مباشرة للحساب التالي.
            elif result.get("ok") and not result.get("found"):
                st.not_found_count += 1
                st.results[key] = CheckResult(status="notfound", message="لا توجد رسالة من noreply@superlivellc.com")
            else:
                st.error_count += 1
                err = (result.get("error") or "فشل غير معروف")
                if len(err) > 180:
                    err = err[:177] + "..."
                st.results[key] = CheckResult(status="error", message=f"خطأ: {err}")

            st.next_index = idx + 1
            await safe_edit_message(bot, st.chat_id, st.message_id, format_progress_text(st), bulk_check_keyboard(st))

        # finished
        if st.running:
            st.running = False
            st.stop_requested = False
            await safe_edit_message(bot, st.chat_id, st.message_id, format_progress_text(st), bulk_check_keyboard(st))
            # بعد اكتمال فحص كل الإيميلات: إرسال ملفين بنفس الصيغة الأصلية
            try:
                await send_bulk_result_files(bot, st.chat_id, st)
            except Exception as e:
                log.exception("failed to send result files: %s", e)
                try:
                    await bot.send_message(st.chat_id, f"⚠️ تم الفحص لكن تعذر إرسال ملفات النتائج: {e}")
                except Exception:
                    pass
    except asyncio.CancelledError:
        st.running = False
        st.stop_requested = True
        await safe_edit_message(bot, st.chat_id, st.message_id, format_progress_text(st), bulk_check_keyboard(st))
        return
    except Exception as e:
        st.running = False
        log.exception("bulk check crashed: %s", e)
        try:
            await bot.send_message(st.chat_id, f"⚠️ توقف الفحص بسبب خطأ: {e}")
        except Exception:
            pass


# ---------------- UI HELPERS ----------------

PENDING_ACTION: Dict[int, str] = {}  # owner_id -> action name (e.g. "awaiting_add_email")
LAST_IMPORTED_BATCH: Dict[int, List[dict]] = {}  # owner_id -> list of mailbox-like dicts from last TXT import


def main_menu_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("➕ إضافة حساب", callback_data="menu:add"),
         InlineKeyboardButton("📥 استيراد TXT", callback_data="menu:import")],
        [InlineKeyboardButton("📋 الحسابات", callback_data="menu:list"),
         InlineKeyboardButton("🔍 فحص الجميع", callback_data="bulk:start")],
        [InlineKeyboardButton("⚙️ الإعدادات", callback_data="menu:settings"),
         InlineKeyboardButton("ℹ️ مساعدة", callback_data="menu:help")],
    ])


def back_home_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([[InlineKeyboardButton("🏠 القائمة", callback_data="home")]])


def accounts_keyboard(owner_id: int, page: int = 0) -> InlineKeyboardMarkup:
    rows = db_list_mailboxes(owner_id)
    start = page * PAGE_SIZE
    chunk = rows[start:start + PAGE_SIZE]
    buttons = []
    for r in chunk:
        label = r["email"]
        if len(label) > 40:
            label = label[:37] + "..."
        buttons.append([InlineKeyboardButton(label, callback_data=f"acc:{r['id']}")])

    nav = []
    if start > 0:
        nav.append(InlineKeyboardButton("◀️", callback_data=f"list:{page-1}"))
    if start + PAGE_SIZE < len(rows):
        nav.append(InlineKeyboardButton("▶️", callback_data=f"list:{page+1}"))
    if nav:
        buttons.append(nav)

    buttons.append([InlineKeyboardButton("🔍 فحص الجميع", callback_data="bulk:start")])
    buttons.append([InlineKeyboardButton("🏠 القائمة", callback_data="home")])
    return InlineKeyboardMarkup(buttons)


def account_actions_keyboard(mailbox_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📩 جلب آخر رسالة", callback_data=f"fetch:{mailbox_id}"),
         InlineKeyboardButton("🔍 فحص SuperLive", callback_data=f"check:{mailbox_id}")],
        [InlineKeyboardButton("🧪 اختبار التفويض", callback_data=f"test:{mailbox_id}"),
         InlineKeyboardButton("🔐 إعادة ربط", callback_data=f"relink:{mailbox_id}")],
        [InlineKeyboardButton("🗑 حذف", callback_data=f"del:{mailbox_id}")],
        [InlineKeyboardButton("⬅️ رجوع للحسابات", callback_data="menu:list")],
    ])


# ---------------- COMMANDS ----------------

async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    PENDING_ACTION.pop(update.effective_user.id, None)
    text = (
        "مرحباً بك في بوت SuperLive Mail ✅\n\n"
        "هذا البوت يساعدك على:\n"
        "• إضافة حسابات Outlook (عبر رمز Microsoft Device Code)\n"
        "• استيراد حسابات من ملف TXT\n"
        "• جلب آخر رسالة لكل حساب\n"
        "• فحص جميع الحسابات بالتتابع والبحث عن رسائل SuperLive من noreply@superlivellc.com\n\n"
        "اختر من القائمة:"
    )
    await update.message.reply_text(text, reply_markup=main_menu_keyboard())


async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    text = (
        "الأوامر:\n"
        "/start — القائمة الرئيسية\n"
        "/add email@example.com — إضافة حساب Outlook\n"
        "/import — استيراد حسابات من TXT (ثم أرسل الملف)\n"
        "/accounts — عرض الحسابات\n"
        "/checkall — فحص جميع الحسابات بحثاً عن رسائل SuperLive\n"
        "/stop — إيقاف الفحص الحالي\n"
        "/resume — استكمال الفحص\n"
        "/status — حالة الفحص الحالية\n"
        "/cancel — إلغاء الإجراء الحالي\n\n"
        "ملاحظة: فحص SuperLive يبحث عن رسائل من noreply@superlivellc.com."
    )
    await update.message.reply_text(text, reply_markup=back_home_keyboard())


async def cmd_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    PENDING_ACTION.pop(update.effective_user.id, None)
    await update.message.reply_text("تم الإلغاء.", reply_markup=main_menu_keyboard())


async def cmd_add(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    owner_id = update.effective_user.id
    args = context.args or []
    if not args:
        PENDING_ACTION[owner_id] = "awaiting_add_email"
        await update.message.reply_text(
            "أرسل البريد الإلكتروني لحساب Outlook الذي تريد إضافته.\n"
            "مثال: `name@outlook.com`\n\n"
            "أو أرسل /cancel للإلغاء.",
            parse_mode=ParseMode.MARKDOWN,
        )
        return
    email_addr = args[0].strip().lower()
    await start_device_login(update.message, context, owner_id, email_addr)


async def cmd_import(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    PENDING_ACTION[update.effective_user.id] = "awaiting_import_file"
    await update.message.reply_text(
        "أرسل الآن ملف TXT للاستيراد.\n"
        "الصيغ المدعومة:\n"
        "• email\n"
        "• email|password|refresh_token|client_id\n"
        "• email----password----refresh_token----client_id\n\n"
        "أرسل /cancel للإلغاء."
    )


async def cmd_accounts(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    await show_accounts(update.message, update.effective_user.id, page=0)


async def cmd_checkall(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    await start_bulk_check(update.message, context, update.effective_user.id, restart=True)


async def cmd_stop(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    st = get_bulk_state(update.effective_user.id)
    if not st.running:
        await update.message.reply_text("لا يوجد فحص جارٍ حالياً.", reply_markup=bulk_check_keyboard(st))
        return
    st.stop_requested = True
    st.running = False
    if st.task and not st.task.done():
        st.task.cancel()
    await update.message.reply_text("⏸ تم طلب إيقاف الفحص. سيتم الإيقاف بعد انتهاء العملية الحالية.", reply_markup=bulk_check_keyboard(st))


async def cmd_resume(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    await resume_bulk_check(update.message, context, update.effective_user.id)


async def cmd_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    st = get_bulk_state(update.effective_user.id)
    await update.message.reply_text(format_progress_text(st), reply_markup=bulk_check_keyboard(st))


# ---------------- CORE ACTIONS ----------------

async def show_accounts(message, owner_id: int, page: int = 0, edit: bool = False):
    rows = db_list_mailboxes(owner_id)
    if not rows:
        text = "لا توجد حسابات محفوظة بعد.\n\nاستخدم ➕ إضافة حساب أو 📥 استيراد TXT."
        markup = InlineKeyboardMarkup([
            [InlineKeyboardButton("➕ إضافة حساب", callback_data="menu:add"),
             InlineKeyboardButton("📥 استيراد TXT", callback_data="menu:import")],
            [InlineKeyboardButton("🏠 القائمة", callback_data="home")],
        ])
        if edit:
            await message.edit_text(text, reply_markup=markup)
        else:
            await message.reply_text(text, reply_markup=markup)
        return

    total = len(rows)
    start = page * PAGE_SIZE
    chunk = rows[start:start + PAGE_SIZE]
    lines = [f"📋 الحسابات ({total})", f"الصفحة {page+1}/{max(1, (total + PAGE_SIZE - 1)//PAGE_SIZE)}", ""]
    for i, r in enumerate(chunk, start=start + 1):
        has_auth = bool((r["refresh_token"] or "").strip()) or bool((r["password"] or "").strip())
        mark = "🔓" if has_auth else "🔒"
        lines.append(f"{i}. {mark} {r['email']}")
    lines.append("")
    lines.append("اضغط على حساب لإدارته (جلب/فحص/حذف...).")
    text = "\n".join(lines)
    markup = accounts_keyboard(owner_id, page=page)
    if edit:
        await message.edit_text(text, reply_markup=markup)
    else:
        await message.reply_text(text, reply_markup=markup)


async def start_device_login(message, context: ContextTypes.DEFAULT_TYPE, owner_id: int, email_addr: str):
    email_addr = (email_addr or "").strip().lower()
    if not EMAIL_RE.match(email_addr):
        await message.reply_text("❌ البريد الإلكتروني غير صالح.", reply_markup=back_home_keyboard())
        return

    client_id = db_get_setting(owner_id, "client_id", OUTLOOK_CLIENT_ID) or OUTLOOK_CLIENT_ID
    mailbox_id, created = db_upsert_mailbox(owner_id, email_addr, client_id=client_id)

    await message.reply_text(f"⏳ جارٍ إنشاء رمز تسجيل الدخول لـ {email_addr} ...")
    try:
        dc = await asyncio.to_thread(request_device_code, client_id)
    except Exception as e:
        await message.reply_text(f"❌ تعذر بدء تسجيل الدخول: {e}", reply_markup=back_home_keyboard())
        return

    verification_uri = dc.get("verification_uri") or dc.get("verification_url") or "https://microsoft.com/devicelogin"
    verification_uri_complete = dc.get("verification_uri_complete") or verification_uri
    user_code = dc.get("user_code") or ""
    device_code = dc.get("device_code") or ""
    interval = int(dc.get("interval", 5) or 5)
    expires_in = int(dc.get("expires_in", 900) or 900)

    await message.reply_text(
        "🔐 تسجيل دخول Outlook\n"
        f"البريد: {email_addr}\n\n"
        f"1) افتح الرابط:\n{verification_uri_complete}\n\n"
        f"أو افتح: {verification_uri}\n"
        f"وأدخل الكود: `{user_code}`\n\n"
        f"2) سجّل الدخول بالحساب نفسه ووافق على الصلاحيات.\n"
        f"⏳ سأنتظر الموافقة لمدة {expires_in // 60} دقيقة ثم أحفظ التفويض تلقائياً.",
        parse_mode=ParseMode.MARKDOWN,
        reply_markup=back_home_keyboard(),
    )

    async def poll_and_notify():
        try:
            tokens = await asyncio.to_thread(poll_device_code, device_code, interval, expires_in, client_id)
            refresh_token = tokens.get("refresh_token", "")
            if not refresh_token:
                raise RuntimeError("لم يتم إصدار refresh_token. تأكد من الموافقة على صلاحية offline_access.")
            db_update_tokens(owner_id, mailbox_id, refresh_token=refresh_token, client_id=client_id)
            save_tokens(email_addr, {**tokens, "email": email_addr})
            await context.bot.send_message(
                owner_id,
                f"✅ تم ربط الحساب بنجاح: {email_addr}\nيمكنك الآن جلب الرسائل أو تشغيل فحص SuperLive.",
                reply_markup=account_actions_keyboard(mailbox_id),
            )
        except asyncio.CancelledError:
            return
        except Exception as e:
            log.exception("device code poll failed")
            try:
                await context.bot.send_message(owner_id, f"❌ فشل تسجيل دخول {email_addr}: {e}")
            except Exception:
                pass

    context.application.create_task(poll_and_notify())


async def handle_txt_import(message, context: ContextTypes.DEFAULT_TYPE, owner_id: int, document):
    if not document:
        await message.reply_text("أرسل ملف TXT صالح.")
        return
    name = (document.file_name or "accounts.txt").lower()
    if not name.endswith(".txt"):
        await message.reply_text("❌ يرجى إرسال ملف بامتداد .txt فقط.")
        return
    if document.file_size and document.file_size > MAX_FILE_SIZE:
        await message.reply_text("❌ الملف أكبر من 1 ميغابايت.")
        return

    tg_file = await document.get_file()
    dest = UPLOADS / f"{owner_id}_{int(time.time())}_{name}"
    await tg_file.download_to_drive(custom_path=str(dest))
    try:
        text = dest.read_text(encoding="utf-8", errors="ignore")
    except Exception as e:
        await message.reply_text(f"❌ تعذر قراءة الملف: {e}")
        return

    accounts, invalid = parse_accounts_from_text(text)
    if not accounts:
        await message.reply_text("❌ لم يتم العثور على حسابات صالحة في الملف.")
        return

    created = 0
    updated = 0
    with_tokens = 0
    imported_rows = []
    for a in accounts:
        mailbox_id, is_created = db_upsert_mailbox(
            owner_id,
            a["email"],
            password=a.get("password", ""),
            refresh_token=a.get("refresh_token", ""),
            client_id=a.get("client_id", ""),
            raw_line=a.get("raw_line", ""),
        )
        if is_created:
            created += 1
        else:
            updated += 1
        if a.get("refresh_token"):
            with_tokens += 1
        row = db_get_mailbox(owner_id, mailbox_id)
        if row:
            imported_rows.append(dict(row))

    # حفظ الدفعة المستوردة الأخيرة (لفحص الملف المرفوع فقط)
    LAST_IMPORTED_BATCH[owner_id] = imported_rows

    await message.reply_text(
        "✅ تم الاستيراد\n"
        f"الملف: {document.file_name}\n"
        f"عناوين صالحة: {len(accounts)}\n"
        f"غير صالحة: {invalid}\n"
        f"جديدة: {created}\n"
        f"محدّثة: {updated}\n"
        f"تحتوي refresh_token: {with_tokens}\n\n"
        "يمكنك الآن فحص هذا الملف فقط، أو فحص جميع الحسابات المحفوظة.",
        reply_markup=InlineKeyboardMarkup([
            [InlineKeyboardButton("🔍 فحص الملف المستورد الآن", callback_data="bulk:start_imported")],
            [InlineKeyboardButton("🔍 فحص جميع الحسابات", callback_data="bulk:start")],
            [InlineKeyboardButton("📋 عرض الحسابات", callback_data="menu:list")],
        ])
    )


async def show_account(message, owner_id: int, mailbox_id: int, edit: bool = False):
    row = db_get_mailbox(owner_id, mailbox_id)
    if not row:
        text = "الحساب غير موجود."
        markup = back_home_keyboard()
    else:
        has_rt = bool((row["refresh_token"] or "").strip())
        has_pw = bool((row["password"] or "").strip())
        auth = "refresh_token ✅" if has_rt else ("كلمة مرور فقط ⚠️" if has_pw else "لا يوجد تفويض ❌")
        text = (
            "📧 تفاصيل الحساب\n"
            f"البريد: {row['email']}\n"
            f"الحالة: {auth}\n"
            f"Client ID: {(row['client_id'] or OUTLOOK_CLIENT_ID)}"
        )
        markup = account_actions_keyboard(mailbox_id)
    if edit:
        await message.edit_text(text, reply_markup=markup)
    else:
        await message.reply_text(text, reply_markup=markup)


async def do_fetch_latest(message, context: ContextTypes.DEFAULT_TYPE, owner_id: int, mailbox_id: int):
    row = db_get_mailbox(owner_id, mailbox_id)
    if not row:
        await message.reply_text("الحساب غير موجود.")
        return
    await message.reply_text(f"⏳ جارٍ جلب آخر رسالة من {row['email']} ...")
    result = await asyncio.to_thread(fetch_last_for_mailbox, row)
    if not result.get("ok"):
        err = result.get("error") or result.get("status")
        await message.reply_text(f"❌ تعذر الجلب: {err}", reply_markup=account_actions_keyboard(mailbox_id))
        return
    text = format_message_text(
        row["email"],
        result.get("subject", ""),
        result.get("sender", ""),
        result.get("date", ""),
        result.get("body", ""),
        result.get("otp"),
        source=result.get("status", ""),
    )
    await message.reply_text(text, reply_markup=account_actions_keyboard(mailbox_id))


async def do_test_account(message, context: ContextTypes.DEFAULT_TYPE, owner_id: int, mailbox_id: int):
    row = db_get_mailbox(owner_id, mailbox_id)
    if not row:
        await message.reply_text("الحساب غير موجود.")
        return
    await message.reply_text(f"⏳ جارٍ اختبار التفويض لـ {row['email']} ...")
    # try fetch (lightweight enough) but treat "empty inbox" as success
    result = await asyncio.to_thread(fetch_last_for_mailbox, row)
    if result.get("ok") or result.get("status") == "empty":
        await message.reply_text(f"✅ التفويض يعمل ويمكن الوصول إلى البريد: {row['email']}", reply_markup=account_actions_keyboard(mailbox_id))
    else:
        err = result.get("error") or result.get("status")
        await message.reply_text(f"❌ فشل الاختبار: {err}", reply_markup=account_actions_keyboard(mailbox_id))


async def do_check_one_superlive(message, context: ContextTypes.DEFAULT_TYPE, owner_id: int, mailbox_id: int):
    row = db_get_mailbox(owner_id, mailbox_id)
    if not row:
        await message.reply_text("الحساب غير موجود.")
        return
    await message.reply_text(f"🔍 جارٍ فحص {row['email']} بحثاً عن رسالة من {SUPERLIVE_SENDER} ...")
    result = await asyncio.to_thread(find_superlive_message, row)
    if result.get("ok") and result.get("found"):
        otp = result.get("otp")
        text = (
            f"✅ تم العثور على رسالة SuperLive\n"
            f"البريد: {row['email']}\n"
            f"الموضوع: {result.get('subject','')}\n"
            f"المرسل: {result.get('sender','')}\n"
            f"التاريخ: {result.get('date','')}"
        )
        if otp:
            text += f"\n\n🔑 رمز التحقق: {otp}"
        await message.reply_text(text, reply_markup=account_actions_keyboard(mailbox_id))
    elif result.get("ok") and not result.get("found"):
        await message.reply_text(
            f"❌ لم يتم العثور على رسالة من {SUPERLIVE_SENDER}\nالبريد: {row['email']}",
            reply_markup=account_actions_keyboard(mailbox_id),
        )
    else:
        err = result.get("error") or "فشل غير معروف"
        await message.reply_text(f"⚠️ خطأ أثناء فحص {row['email']}: {err}", reply_markup=account_actions_keyboard(mailbox_id))


async def start_bulk_check(message, context: ContextTypes.DEFAULT_TYPE, owner_id: int, restart: bool = False):
    st = get_bulk_state(owner_id)
    if st.running:
        await message.reply_text("هناك فحص جارٍ بالفعل.", reply_markup=bulk_check_keyboard(st))
        return

    rows = db_list_mailboxes(owner_id)
    if not rows:
        await message.reply_text("لا توجد حسابات لفحصها.", reply_markup=back_home_keyboard())
        return

    st.running = True
    st.stop_requested = False
    st.next_index = 0
    st.accounts = [dict(r) for r in rows]
    st.results = {}
    st.found_emails = []
    st.found_count = 0
    st.not_found_count = 0
    st.error_count = 0

    status_msg = await message.reply_text("⏳ جارٍ بدء فحص جميع الحسابات...", reply_markup=bulk_check_keyboard(st))
    st.chat_id = status_msg.chat_id
    st.message_id = status_msg.message_id

    st.task = context.application.create_task(run_bulk_check(owner_id, context))


async def resume_bulk_check(message, context: ContextTypes.DEFAULT_TYPE, owner_id: int):
    st = get_bulk_state(owner_id)
    if st.running:
        await message.reply_text("الفحص جارٍ بالفعل.", reply_markup=bulk_check_keyboard(st))
        return
    total = len(st.accounts)
    if total == 0 or st.next_index >= total:
        # nothing to resume; start fresh
        await start_bulk_check(message, context, owner_id, restart=True)
        return

    st.running = True
    st.stop_requested = False
    status_msg = await message.reply_text("▶️ جارٍ استكمال الفحص...", reply_markup=bulk_check_keyboard(st))
    st.chat_id = status_msg.chat_id
    st.message_id = status_msg.message_id
    st.task = context.application.create_task(run_bulk_check(owner_id, context))


# ---------------- CALLBACKS / MESSAGES ----------------

async def on_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    owner_id = update.effective_user.id
    data = query.data or ""

    if data == "home":
        PENDING_ACTION.pop(owner_id, None)
        await query.message.edit_text(
            "القائمة الرئيسية:",
            reply_markup=main_menu_keyboard(),
        )
        return

    if data == "menu:help":
        await cmd_help_callback(query)
        return

    if data == "menu:add":
        PENDING_ACTION[owner_id] = "awaiting_add_email"
        await query.message.edit_text(
            "أرسل البريد الإلكتروني لحساب Outlook الذي تريد إضافته.\nمثال: name@outlook.com\n\nأرسل /cancel للإلغاء.",
            reply_markup=back_home_keyboard(),
        )
        return

    if data == "menu:import":
        PENDING_ACTION[owner_id] = "awaiting_import_file"
        await query.message.edit_text(
            "أرسل الآن ملف TXT للاستيراد (email|password|refresh_token|client_id ...).\n\nأرسل /cancel للإلغاء.",
            reply_markup=back_home_keyboard(),
        )
        return

    if data == "menu:list":
        await show_accounts(query.message, owner_id, page=0, edit=True)
        return

    if data.startswith("list:"):
        page = int(data.split(":", 1)[1])
        await show_accounts(query.message, owner_id, page=page, edit=True)
        return

    if data == "menu:settings":
        client_id = db_get_setting(owner_id, "client_id", OUTLOOK_CLIENT_ID) or OUTLOOK_CLIENT_ID
        text = (
            "⚙️ الإعدادات\n\n"
            f"Client ID الحالي:\n{client_id}\n\n"
            "لتغيير Client ID أرسل:\n"
            "/setclient <CLIENT_ID>\n\n"
            "لتقييد البوت بمستخدمين معينين استخدم متغير البيئة ALLOWED_IDS."
        )
        await query.message.edit_text(text, reply_markup=back_home_keyboard())
        return

    if data.startswith("acc:"):
        mailbox_id = int(data.split(":", 1)[1])
        await show_account(query.message, owner_id, mailbox_id, edit=True)
        return

    if data.startswith("fetch:"):
        mailbox_id = int(data.split(":", 1)[1])
        await query.message.edit_text("⏳ جارٍ جلب آخر رسالة...", reply_markup=back_home_keyboard())
        await do_fetch_latest(query.message, context, owner_id, mailbox_id)
        return

    if data.startswith("check:"):
        mailbox_id = int(data.split(":", 1)[1])
        await query.message.edit_text("🔍 جارٍ فحص الحساب...", reply_markup=back_home_keyboard())
        await do_check_one_superlive(query.message, context, owner_id, mailbox_id)
        return

    if data.startswith("test:"):
        mailbox_id = int(data.split(":", 1)[1])
        await query.message.edit_text("🧪 جارٍ اختبار التفويض...", reply_markup=back_home_keyboard())
        await do_test_account(query.message, context, owner_id, mailbox_id)
        return

    if data.startswith("relink:"):
        mailbox_id = int(data.split(":", 1)[1])
        row = db_get_mailbox(owner_id, mailbox_id)
        if not row:
            await query.message.edit_text("الحساب غير موجود.", reply_markup=back_home_keyboard())
            return
        await start_device_login(query.message, context, owner_id, row["email"])
        return

    if data.startswith("del:"):
        mailbox_id = int(data.split(":", 1)[1])
        row = db_get_mailbox(owner_id, mailbox_id)
        if not row:
            await query.message.edit_text("الحساب غير موجود.", reply_markup=back_home_keyboard())
            return
        await query.message.edit_text(
            f"هل أنت متأكد من حذف الحساب؟\n{row['email']}",
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton("✅ نعم، احذف", callback_data=f"delok:{mailbox_id}"),
                 InlineKeyboardButton("إلغاء", callback_data=f"acc:{mailbox_id}")],
            ]),
        )
        return

    if data.startswith("delok:"):
        mailbox_id = int(data.split(":", 1)[1])
        row = db_get_mailbox(owner_id, mailbox_id)
        if not row:
            await query.message.edit_text("الحساب غير موجود.", reply_markup=back_home_keyboard())
            return
        ok = db_delete_mailbox(owner_id, mailbox_id)
        msg = f"🗑 تم حذف الحساب: {row['email']}" if ok else "تعذر حذف الحساب."
        await query.message.edit_text(msg, reply_markup=accounts_keyboard(owner_id, page=0))
        return

    # Bulk check callbacks
    if data == "bulk:start":
        # start fresh
        st = get_bulk_state(owner_id)
        if st.running:
            await safe_edit_message(context.bot, st.chat_id or query.message.chat_id, st.message_id or query.message.message_id, format_progress_text(st), bulk_check_keyboard(st))
            return
        # Use the callback message as the status message
        rows = db_list_mailboxes(owner_id)
        if not rows:
            await query.message.edit_text("لا توجد حسابات لفحصها.", reply_markup=back_home_keyboard())
            return
        st.running = True
        st.stop_requested = False
        st.next_index = 0
        st.accounts = [dict(r) for r in rows]
        st.results = {}
        st.found_emails = []
        st.found_count = 0
        st.not_found_count = 0
        st.error_count = 0
        st.chat_id = query.message.chat_id
        st.message_id = query.message.message_id
        await safe_edit_message(context.bot, st.chat_id, st.message_id, format_progress_text(st), bulk_check_keyboard(st))
        st.task = context.application.create_task(run_bulk_check(owner_id, context))
        return

    if data == "bulk:start_imported":
        st = get_bulk_state(owner_id)
        if st.running:
            await safe_edit_message(context.bot, st.chat_id or query.message.chat_id, st.message_id or query.message.message_id, format_progress_text(st), bulk_check_keyboard(st))
            return
        batch = LAST_IMPORTED_BATCH.get(owner_id) or []
        if not batch:
            await query.message.edit_text("لا يوجد ملف مستورد حديث لفحصه. ارفع ملف TXT أولاً.", reply_markup=back_home_keyboard())
            return
        st.running = True
        st.stop_requested = False
        st.next_index = 0
        st.accounts = [dict(r) for r in batch]
        st.results = {}
        st.found_emails = []
        st.found_count = 0
        st.not_found_count = 0
        st.error_count = 0
        st.chat_id = query.message.chat_id
        st.message_id = query.message.message_id
        await safe_edit_message(context.bot, st.chat_id, st.message_id, format_progress_text(st), bulk_check_keyboard(st))
        st.task = context.application.create_task(run_bulk_check(owner_id, context))
        return

    if data == "bulk:stop":
        st = get_bulk_state(owner_id)
        if st.running:
            st.stop_requested = True
            st.running = False
            if st.task and not st.task.done():
                st.task.cancel()
        await safe_edit_message(context.bot, query.message.chat_id, query.message.message_id, format_progress_text(st), bulk_check_keyboard(st))
        return

    if data == "bulk:resume":
        st = get_bulk_state(owner_id)
        if st.running:
            return
        total = len(st.accounts)
        if total == 0 or st.next_index >= total:
            # start fresh
            rows = db_list_mailboxes(owner_id)
            if not rows:
                await query.message.edit_text("لا توجد حسابات لفحصها.", reply_markup=back_home_keyboard())
                return
            st.running = True
            st.stop_requested = False
            st.next_index = 0
            st.accounts = [dict(r) for r in rows]
            st.results = {}
            st.found_emails = []
            st.found_count = 0
            st.not_found_count = 0
            st.error_count = 0
        else:
            st.running = True
            st.stop_requested = False
        st.chat_id = query.message.chat_id
        st.message_id = query.message.message_id
        await safe_edit_message(context.bot, st.chat_id, st.message_id, format_progress_text(st), bulk_check_keyboard(st))
        st.task = context.application.create_task(run_bulk_check(owner_id, context))
        return

    if data == "bulk:restart":
        st = get_bulk_state(owner_id)
        if st.running:
            st.running = False
            st.stop_requested = True
            if st.task and not st.task.done():
                st.task.cancel()
        rows = db_list_mailboxes(owner_id)
        if not rows:
            await query.message.edit_text("لا توجد حسابات لفحصها.", reply_markup=back_home_keyboard())
            return
        st.running = True
        st.stop_requested = False
        st.next_index = 0
        st.accounts = [dict(r) for r in rows]
        st.results = {}
        st.found_emails = []
        st.found_count = 0
        st.not_found_count = 0
        st.error_count = 0
        st.chat_id = query.message.chat_id
        st.message_id = query.message.message_id
        await safe_edit_message(context.bot, st.chat_id, st.message_id, format_progress_text(st), bulk_check_keyboard(st))
        st.task = context.application.create_task(run_bulk_check(owner_id, context))
        return

    if data == "bulk:export":
        st = get_bulk_state(owner_id)
        if not st.results:
            await query.message.reply_text("لا توجد نتائج لتصديرها بعد.")
            return
        await query.message.reply_text("⏳ جارٍ تجهيز ملفات النتائج...")
        try:
            await send_bulk_result_files(context.bot, query.message.chat_id, st)
        except Exception as e:
            await query.message.reply_text(f"⚠️ تعذر تصدير الملفات: {e}")
        return


async def cmd_help_callback(query):
    text = (
        "الأوامر:\n"
        "/start — القائمة الرئيسية\n"
        "/add email@example.com — إضافة حساب Outlook\n"
        "/import — استيراد حسابات من TXT\n"
        "/accounts — عرض الحسابات\n"
        "/checkall — فحص جميع الحسابات بحثاً عن رسائل SuperLive\n"
        "/stop — إيقاف الفحص الحالي\n"
        "/resume — استكمال الفحص\n"
        "/status — حالة الفحص الحالية\n"
        "/setclient <id> — تغيير Client ID\n"
        "/cancel — إلغاء الإجراء الحالي\n\n"
        "ملاحظة: الفحص يبحث عن رسائل من noreply@superlivellc.com بشكل تسلسلي."
    )
    await query.message.edit_text(text, reply_markup=back_home_keyboard())


async def on_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    owner_id = update.effective_user.id
    text = (update.message.text or "").strip()
    action = PENDING_ACTION.get(owner_id)

    if action == "awaiting_add_email":
        PENDING_ACTION.pop(owner_id, None)
        await start_device_login(update.message, context, owner_id, text)
        return

    # default
    await update.message.reply_text("استخدم القائمة أو الأوامر. /start", reply_markup=main_menu_keyboard())


async def on_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    owner_id = update.effective_user.id
    action = PENDING_ACTION.get(owner_id)
    # accept import if waiting or if commandless upload of .txt
    doc = update.message.document
    if action == "awaiting_import_file" or (doc and (doc.file_name or "").lower().endswith(".txt")):
        PENDING_ACTION.pop(owner_id, None)
        await handle_txt_import(update.message, context, owner_id, doc)
        return
    await update.message.reply_text("لم أفهم المطلوب. استخدم /import لاستيراد ملف TXT.", reply_markup=main_menu_keyboard())


async def cmd_setclient(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update.effective_user.id):
        return await deny(update)
    args = context.args or []
    if not args:
        await update.message.reply_text("الاستخدام: /setclient <CLIENT_ID>")
        return
    cid = args[0].strip()
    db_set_setting(update.effective_user.id, "client_id", cid)
    await update.message.reply_text(f"✅ تم حفظ Client ID:\n{cid}", reply_markup=back_home_keyboard())


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE):
    log.exception("Unhandled error: %s", context.error)


def main():
    if not TOKEN:
        raise SystemExit("BOT_TOKEN is missing. ضع توكن البوت في متغير البيئة BOT_TOKEN أو ملف .env")

    init_db()
    app = Application.builder().token(TOKEN).build()

    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_help))
    app.add_handler(CommandHandler("cancel", cmd_cancel))
    app.add_handler(CommandHandler("add", cmd_add))
    app.add_handler(CommandHandler("import", cmd_import))
    app.add_handler(CommandHandler("accounts", cmd_accounts))
    app.add_handler(CommandHandler("checkall", cmd_checkall))
    app.add_handler(CommandHandler("stop", cmd_stop))
    app.add_handler(CommandHandler("resume", cmd_resume))
    app.add_handler(CommandHandler("status", cmd_status))
    app.add_handler(CommandHandler("setclient", cmd_setclient))

    app.add_handler(CallbackQueryHandler(on_callback))
    app.add_handler(MessageHandler(filters.Document.ALL, on_document))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, on_text))

    app.add_error_handler(error_handler)

    log.info("Bot started")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
