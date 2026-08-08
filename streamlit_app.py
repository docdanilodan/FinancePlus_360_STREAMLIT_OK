# ============================================================
# FinancePlus 360 - Streamlit Cloud OK
# Versione web senza Tkinter: compatibile GitHub + Streamlit.
# ============================================================

from __future__ import annotations

import base64
import csv
import email
import hashlib
import html
import imaplib
import json
import os
import re
import shutil
import sqlite3
import ssl
import tempfile
import zipfile
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from email.header import decode_header
from email.utils import parsedate_to_datetime
from pathlib import Path
from typing import Any, Iterable

import streamlit as st

try:
    from pypdf import PdfReader
    PYPDF_OK = True
except Exception:
    PdfReader = None
    PYPDF_OK = False

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
    REPORTLAB_OK = True
except Exception:
    REPORTLAB_OK = False

APP_TITLE = "FinancePlus 360 CLEAN PRO - Streamlit"
APP_VERSION = "2.0-streamlit-ok"
BRAND = "FinancePlus.Tech"

DATA_DIR = Path(os.environ.get("FINANCEPLUS_DATA_DIR", "financeplus_data"))
DB_PATH = DATA_DIR / "financeplus.db"
CONFIG_PATH = DATA_DIR / "mail_config.json"
DOCS_DIR = DATA_DIR / "archivio_clienti"
TEMP_DIR = DATA_DIR / "documenti_non_abbinati"
MAIL_DIR = DATA_DIR / "mail_salvate"
REPORT_DIR = DATA_DIR / "report_pdf"
BACKUP_DIR = DATA_DIR / "backup"

PRIMARY = "#173B63"
COPPER = "#B87333"
BG = "#F4F6FB"
CARD = "#FFFFFF"
TEXT = "#1F2937"
MUTED = "#667085"

DEFAULT_SENDERS = [
    "elibetty731@gmail.com",
    "valentinaboratto82@gmail.com",
    "stefano.faraone@eurofintechsrl.it",
    "pratichebs@proton.me",
    "sergio.pedolazzi@katudi.it",
    "paolo.baldinelli@katudi.it",
    "pratiche@katudi.it",
    "niccolo.sovico@ener2crowd.com",
]

DEFAULT_ACCOUNTS = [
    {
        "active": True,
        "label": "Account 1",
        "email_address": "dangelo.danilo.pri@gmail.com",
        "username": "dangelo.danilo.pri@gmail.com",
        "password": "",
        "imap_host": "imap.gmail.com",
        "imap_port": 993,
        "mailbox": "INBOX",
        "use_ssl": True,
    },
    {
        "active": False,
        "label": "FinancePlus pratiche",
        "email_address": "pratiche@financeplus.tech",
        "username": "pratiche@financeplus.tech",
        "password": "",
        "imap_host": "imap.aruba.com",
        "imap_port": 993,
        "mailbox": "INBOX",
        "use_ssl": True,
    },
    {
        "active": False,
        "label": "FinancePlus d.dangelo",
        "email_address": "d.dangelo@financeplus.tech",
        "username": "d.dangelo@financeplus.tech",
        "password": "",
        "imap_host": "imap.aruba.com",
        "imap_port": 993,
        "mailbox": "INBOX",
        "use_ssl": True,
    },
]

DOC_CATEGORIES = [
    "Visura", "Bilancio", "Centrale Rischi", "Report", "Estratti conto",
    "Contratti", "Documenti identita", "Preventivi", "Business Plan", "Altro",
]

# -----------------------------------------------------------------------------
# Utility
# -----------------------------------------------------------------------------


def ensure_dirs() -> None:
    for folder in [DATA_DIR, DOCS_DIR, TEMP_DIR, MAIL_DIR, REPORT_DIR, BACKUP_DIR]:
        folder.mkdir(parents=True, exist_ok=True)


def safe_filename(value: str, fallback: str = "file") -> str:
    value = str(value or "").strip()
    value = re.sub(r"[\\/:*?\"<>|]+", "_", value)
    value = re.sub(r"\s+", " ", value).strip(" ._")
    return value[:160] or fallback


def normalize_text(value: str) -> str:
    value = (value or "").lower()
    value = re.sub(r"[^a-z0-9]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def euro(value: Any) -> str:
    try:
        n = float(str(value).replace(".", "").replace(",", "."))
    except Exception:
        n = 0.0
    return f"EUR {n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def decode_mime(value: str) -> str:
    if not value:
        return ""
    parts = []
    for fragment, enc in decode_header(value):
        if isinstance(fragment, bytes):
            try:
                parts.append(fragment.decode(enc or "utf-8", errors="replace"))
            except Exception:
                parts.append(fragment.decode("latin1", errors="replace"))
        else:
            parts.append(fragment)
    return "".join(parts).strip()


def extract_email_address(raw: str) -> str:
    m = re.search(r"[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}", raw or "", re.IGNORECASE)
    return m.group(0).lower() if m else ""


def read_uploaded_file(uploaded_file) -> Path:
    suffix = Path(uploaded_file.name).suffix or ".bin"
    target = DATA_DIR / "upload_tmp" / f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_{safe_filename(uploaded_file.name)}"
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(uploaded_file.getvalue())
    return target


def read_document_text(path: Path, limit: int = 120000) -> str:
    suffix = path.suffix.lower()
    if suffix == ".pdf" and PYPDF_OK:
        chunks = []
        try:
            reader = PdfReader(str(path))
            for page in reader.pages[:25]:
                try:
                    chunks.append(page.extract_text() or "")
                except Exception:
                    pass
        except Exception:
            return ""
        return "\n".join(chunks)[:limit]
    if suffix in {".txt", ".csv", ".md"}:
        for enc in ["utf-8", "latin1", "cp1252"]:
            try:
                return path.read_text(encoding=enc, errors="ignore")[:limit]
            except Exception:
                pass
    return ""


def parse_company_data_from_text(text: str) -> dict[str, str]:
    raw = text or ""
    compact = re.sub(r"\s+", " ", raw)
    data: dict[str, str] = {
        "denominazione": "",
        "partita_iva": "",
        "codice_fiscale": "",
        "pec": "",
        "email": "",
        "telefono": "",
        "indirizzo": "",
        "amministratore": "",
        "ateco": "",
        "note": "",
    }

    patterns = [
        r"(?:denominazione|ragione sociale|impresa|societa)\s*[:\-]?\s*([A-Z0-9 '&.,\-/]{4,120})",
        r"([A-Z0-9 '&.,\-/]{3,90}\s+(?:S\.R\.L\.|SRL|S\.P\.A\.|SPA|S\.A\.S\.|SAS|S\.N\.C\.|SNC))",
    ]
    for p in patterns:
        m = re.search(p, compact, re.IGNORECASE)
        if m:
            data["denominazione"] = re.sub(r"\s+", " ", m.group(1)).strip(" .,-")[:120]
            break

    piva = re.search(r"(?:partita\s*iva|p\.\s*iva|piva)\s*[:\-]?\s*(\d{11})", compact, re.IGNORECASE)
    if not piva:
        piva = re.search(r"\b(\d{11})\b", compact)
    if piva:
        data["partita_iva"] = piva.group(1)

    cf = re.search(r"(?:codice\s*fiscale|c\.\s*f\.)\s*[:\-]?\s*([A-Z0-9]{11,16})", compact, re.IGNORECASE)
    if cf:
        data["codice_fiscale"] = cf.group(1).upper()

    pecs = re.findall(r"[A-Z0-9._%+\-]+@[A-Z0-9.\-]*pec[A-Z0-9.\-]*\.[A-Z]{2,}", raw, re.IGNORECASE)
    emails = re.findall(r"[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}", raw, re.IGNORECASE)
    if pecs:
        data["pec"] = pecs[0].lower()
    if emails:
        data["email"] = emails[0].lower()

    phone = re.search(r"(?:tel\.?|telefono|cell\.?|mobile)\s*[:\-]?\s*([+0-9 ()/.-]{7,24})", compact, re.IGNORECASE)
    if phone:
        data["telefono"] = phone.group(1).strip()

    ateco = re.search(r"(?:ateco|codice attivita)\s*[:\-]?\s*([0-9]{2}\.?[0-9]{0,2}\.?[0-9]{0,2})", compact, re.IGNORECASE)
    if ateco:
        data["ateco"] = ateco.group(1)

    admin = re.search(r"(?:amministratore(?:\s+unico)?|legale rappresentante|rappresentante)\s*[:\-]?\s*([A-Z][A-Z' ]{3,80})", compact, re.IGNORECASE)
    if admin:
        data["amministratore"] = re.sub(r"\s+", " ", admin.group(1)).strip(" .,-")[:100]

    addr = re.search(r"(?:sede legale|indirizzo|via|viale|piazza|corso)\s*[:\-]?\s*([A-Z0-9 ',.\-/]{8,160})", compact, re.IGNORECASE)
    if addr:
        data["indirizzo"] = re.sub(r"\s+", " ", addr.group(0)).strip()[:160]

    data["note"] = f"Dati estratti automaticamente da documento il {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    return data


def row_to_dict(row: sqlite3.Row | None) -> dict[str, Any] | None:
    return dict(row) if row else None

# -----------------------------------------------------------------------------
# Database
# -----------------------------------------------------------------------------


class Database:
    def __init__(self, path: Path = DB_PATH):
        ensure_dirs()
        self.path = path
        self.conn = sqlite3.connect(str(path), check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self.init_schema()

    def init_schema(self) -> None:
        cur = self.conn.cursor()
        cur.executescript(
            """
            CREATE TABLE IF NOT EXISTS clients (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                denominazione TEXT NOT NULL DEFAULT '',
                partita_iva TEXT DEFAULT '',
                codice_fiscale TEXT DEFAULT '',
                pec TEXT DEFAULT '',
                email TEXT DEFAULT '',
                telefono TEXT DEFAULT '',
                indirizzo TEXT DEFAULT '',
                amministratore TEXT DEFAULT '',
                ateco TEXT DEFAULT '',
                note TEXT DEFAULT '',
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP
            );
            CREATE TABLE IF NOT EXISTS documents (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id INTEGER,
                filename TEXT NOT NULL,
                category TEXT DEFAULT 'Altro',
                path TEXT NOT NULL,
                sha256 TEXT NOT NULL UNIQUE,
                source TEXT DEFAULT '',
                sender TEXT DEFAULT '',
                subject TEXT DEFAULT '',
                notes TEXT DEFAULT '',
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY(client_id) REFERENCES clients(id)
            );
            CREATE TABLE IF NOT EXISTS requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id INTEGER,
                title TEXT NOT NULL DEFAULT '',
                amount REAL DEFAULT 0,
                bank TEXT DEFAULT '',
                status TEXT DEFAULT 'Bozza',
                priority TEXT DEFAULT 'Media',
                notes TEXT DEFAULT '',
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY(client_id) REFERENCES clients(id)
            );
            CREATE TABLE IF NOT EXISTS allowed_senders (
                email TEXT PRIMARY KEY
            );
            """
        )
        self.conn.commit()
        for sender in DEFAULT_SENDERS:
            self.add_allowed_sender(sender)

    def execute(self, sql: str, params: tuple = ()):
        cur = self.conn.cursor()
        cur.execute(sql, params)
        self.conn.commit()
        return cur

    def list_clients(self) -> list[sqlite3.Row]:
        return list(self.conn.execute("SELECT * FROM clients ORDER BY denominazione COLLATE NOCASE"))

    def get_client(self, client_id: int) -> dict[str, Any] | None:
        return row_to_dict(self.conn.execute("SELECT * FROM clients WHERE id=?", (client_id,)).fetchone())

    def add_client(self, data: dict[str, Any]) -> int:
        fields = ["denominazione", "partita_iva", "codice_fiscale", "pec", "email", "telefono", "indirizzo", "amministratore", "ateco", "note"]
        values = [str(data.get(f, "") or "").strip() for f in fields]
        cur = self.execute(
            f"INSERT INTO clients ({','.join(fields)}) VALUES ({','.join(['?']*len(fields))})",
            tuple(values),
        )
        return int(cur.lastrowid)

    def update_client(self, client_id: int, data: dict[str, Any]) -> None:
        fields = ["denominazione", "partita_iva", "codice_fiscale", "pec", "email", "telefono", "indirizzo", "amministratore", "ateco", "note"]
        values = [str(data.get(f, "") or "").strip() for f in fields]
        self.execute(
            f"UPDATE clients SET {','.join([f'{x}=?' for x in fields])}, updated_at=CURRENT_TIMESTAMP WHERE id=?",
            tuple(values + [client_id]),
        )

    def find_client(self, partita_iva: str = "", codice_fiscale: str = "", denominazione: str = "") -> dict[str, Any] | None:
        if partita_iva:
            row = self.conn.execute("SELECT * FROM clients WHERE partita_iva=?", (partita_iva,)).fetchone()
            if row:
                return dict(row)
        if codice_fiscale:
            row = self.conn.execute("SELECT * FROM clients WHERE codice_fiscale=?", (codice_fiscale,)).fetchone()
            if row:
                return dict(row)
        if denominazione:
            norm = normalize_text(denominazione)
            for row in self.list_clients():
                if normalize_text(row["denominazione"]) == norm:
                    return dict(row)
        return None

    def upsert_client(self, data: dict[str, Any]) -> int:
        found = self.find_client(data.get("partita_iva", ""), data.get("codice_fiscale", ""), data.get("denominazione", ""))
        if found:
            merged = dict(found)
            for k, v in data.items():
                if v and not merged.get(k):
                    merged[k] = v
            self.update_client(int(found["id"]), merged)
            return int(found["id"])
        return self.add_client(data)

    def delete_client(self, client_id: int) -> None:
        self.execute("DELETE FROM clients WHERE id=?", (client_id,))

    def add_allowed_sender(self, sender: str) -> None:
        sender = extract_email_address(sender) or sender.lower().strip()
        if sender:
            self.execute("INSERT OR IGNORE INTO allowed_senders(email) VALUES(?)", (sender,))

    def delete_allowed_sender(self, sender: str) -> None:
        self.execute("DELETE FROM allowed_senders WHERE email=?", (sender.lower().strip(),))

    def list_allowed_senders(self) -> list[str]:
        rows = self.conn.execute("SELECT email FROM allowed_senders ORDER BY email").fetchall()
        return [r["email"] for r in rows]

    def add_document(self, client_id: int | None, source_path: Path, category: str = "Altro", source: str = "", sender: str = "", subject: str = "", notes: str = "") -> bool:
        source_path = Path(source_path)
        if not source_path.exists():
            return False
        digest = sha256_file(source_path)
        exists = self.conn.execute("SELECT id FROM documents WHERE sha256=?", (digest,)).fetchone()
        if exists:
            return False
        if client_id:
            client = self.get_client(client_id)
            folder_name = safe_filename(client.get("denominazione") or f"cliente_{client_id}") if client else f"cliente_{client_id}"
            folder = DOCS_DIR / folder_name / safe_filename(category, "Altro")
        else:
            folder = TEMP_DIR / datetime.now().strftime("%Y_%m")
        folder.mkdir(parents=True, exist_ok=True)
        target = folder / safe_filename(source_path.name)
        counter = 1
        while target.exists():
            target = folder / f"{target.stem}_{counter}{target.suffix}"
            counter += 1
        shutil.copy2(source_path, target)
        self.execute(
            """INSERT INTO documents(client_id, filename, category, path, sha256, source, sender, subject, notes)
               VALUES(?,?,?,?,?,?,?,?,?)""",
            (client_id, target.name, category, str(target), digest, source, sender, subject, notes),
        )
        return True

    def list_documents(self, client_id: int | None = None) -> list[sqlite3.Row]:
        if client_id:
            return list(self.conn.execute("SELECT * FROM documents WHERE client_id=? ORDER BY created_at DESC", (client_id,)))
        return list(self.conn.execute("SELECT * FROM documents ORDER BY created_at DESC LIMIT 1000"))

    def delete_document(self, doc_id: int, delete_file: bool = False) -> None:
        row = self.conn.execute("SELECT * FROM documents WHERE id=?", (doc_id,)).fetchone()
        if row and delete_file:
            try:
                Path(row["path"]).unlink(missing_ok=True)
            except Exception:
                pass
        self.execute("DELETE FROM documents WHERE id=?", (doc_id,))

    def add_request(self, data: dict[str, Any]) -> int:
        cur = self.execute(
            """INSERT INTO requests(client_id, title, amount, bank, status, priority, notes)
               VALUES(?,?,?,?,?,?,?)""",
            (
                data.get("client_id"), data.get("title", ""), float(data.get("amount") or 0),
                data.get("bank", ""), data.get("status", "Bozza"), data.get("priority", "Media"), data.get("notes", ""),
            ),
        )
        return int(cur.lastrowid)

    def list_requests(self) -> list[sqlite3.Row]:
        return list(self.conn.execute(
            """SELECT r.*, c.denominazione AS cliente FROM requests r
               LEFT JOIN clients c ON c.id=r.client_id ORDER BY r.created_at DESC"""
        ))

    def stats(self) -> dict[str, int]:
        return {
            "clients": self.conn.execute("SELECT COUNT(*) n FROM clients").fetchone()["n"],
            "documents": self.conn.execute("SELECT COUNT(*) n FROM documents").fetchone()["n"],
            "requests": self.conn.execute("SELECT COUNT(*) n FROM requests").fetchone()["n"],
            "senders": self.conn.execute("SELECT COUNT(*) n FROM allowed_senders").fetchone()["n"],
        }

# -----------------------------------------------------------------------------
# Configurazione mail
# -----------------------------------------------------------------------------


def load_mail_config() -> dict[str, Any]:
    ensure_dirs()
    if CONFIG_PATH.exists():
        try:
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            data.setdefault("accounts", DEFAULT_ACCOUNTS)
            data.setdefault("save_eml", True)
            data.setdefault("only_allowed_senders", True)
            data.setdefault("delete_after_save", False)
            data.setdefault("max_messages", 120)
            return data
        except Exception:
            pass
    return {
        "accounts": DEFAULT_ACCOUNTS,
        "save_eml": True,
        "only_allowed_senders": True,
        "delete_after_save": False,
        "max_messages": 120,
    }


def save_mail_config(config: dict[str, Any]) -> None:
    ensure_dirs()
    CONFIG_PATH.write_text(json.dumps(config, indent=2, ensure_ascii=False), encoding="utf-8")


def account_imap_search(start: date | None, end: date | None) -> list[str]:
    tokens: list[str] = ["ALL"]
    if start:
        tokens.extend(["SINCE", start.strftime("%d-%b-%Y")])
    if end:
        # IMAP BEFORE is exclusive, add one day to include end date.
        tokens.extend(["BEFORE", (end + timedelta(days=1)).strftime("%d-%b-%Y")])
    return tokens


def save_eml_file(account_email: str, sender: str, subject: str, raw: bytes, msg_date: datetime | None) -> Path:
    dt = msg_date or datetime.now()
    folder = MAIL_DIR / safe_filename(account_email, "account") / safe_filename(sender, "mittente") / dt.strftime("%Y_%m")
    folder.mkdir(parents=True, exist_ok=True)
    name = f"{dt.strftime('%Y%m%d_%H%M%S')}_{safe_filename(subject, 'email')}.eml"
    target = folder / name
    counter = 1
    while target.exists():
        target = folder / f"{Path(name).stem}_{counter}.eml"
        counter += 1
    target.write_bytes(raw)
    return target


@dataclass
class DownloadResult:
    account: str
    saved: int = 0
    duplicates: int = 0
    skipped: int = 0
    deleted: int = 0
    eml_saved: int = 0
    errors: int = 0
    log: list[str] | None = None

    def add(self, text: str) -> None:
        if self.log is None:
            self.log = []
        self.log.append(text)


def match_client_for_mail(db: Database, sender: str, subject: str, attachment_path: Path) -> int | None:
    base = normalize_text(sender + " " + subject + " " + attachment_path.name)
    text = read_document_text(attachment_path, 60000)
    parsed = parse_company_data_from_text(text)
    found = db.find_client(parsed.get("partita_iva", ""), parsed.get("codice_fiscale", ""), parsed.get("denominazione", ""))
    if found:
        return int(found["id"])
    if parsed.get("denominazione") and (parsed.get("partita_iva") or parsed.get("codice_fiscale")):
        return db.upsert_client(parsed)
    for client in db.list_clients():
        keys = [normalize_text(client["denominazione"]), normalize_text(client["partita_iva"]), normalize_text(client["codice_fiscale"])]
        if client["email"]:
            keys.append(normalize_text(client["email"]))
            keys.append(normalize_text(client["email"].split("@")[0]))
        if any(k and k in base for k in keys):
            return int(client["id"])
    return None


def download_attachments_from_account(db: Database, account: dict[str, Any], start: date | None, end: date | None,
                                      only_allowed_senders: bool, delete_after_save: bool, save_eml: bool,
                                      max_messages: int) -> DownloadResult:
    email_address = account.get("email_address") or account.get("username") or "account"
    res = DownloadResult(account=email_address, log=[])
    allowed = set(db.list_allowed_senders())
    host = str(account.get("imap_host") or "").strip()
    port = int(account.get("imap_port") or 993)
    username = str(account.get("username") or email_address).strip()
    password = str(account.get("password") or "")
    mailbox = str(account.get("mailbox") or "INBOX")
    use_ssl = bool(account.get("use_ssl", True))
    if not host or not username or not password:
        res.errors += 1
        res.add(f"Configurazione incompleta per {email_address}.")
        return res

    mail = None
    try:
        context = ssl.create_default_context()
        if use_ssl:
            mail = imaplib.IMAP4_SSL(host, port, ssl_context=context)
        else:
            mail = imaplib.IMAP4(host, port)
        mail.login(username, password)
        status, _ = mail.select(mailbox, readonly=not delete_after_save)
        if status != "OK":
            raise RuntimeError(f"Mailbox non accessibile: {mailbox}")
        tokens = account_imap_search(start, end)
        status, data = mail.search(None, *tokens)
        if status != "OK":
            raise RuntimeError("Ricerca IMAP non riuscita")
        uids = data[0].split()[-int(max_messages):]
        for uid in reversed(uids):
            try:
                status, msg_data = mail.fetch(uid, "(RFC822)")
                if status != "OK" or not msg_data:
                    res.skipped += 1
                    continue
                raw = next((x[1] for x in msg_data if isinstance(x, tuple)), None)
                if not raw:
                    res.skipped += 1
                    continue
                msg = email.message_from_bytes(raw)
                sender_raw = decode_mime(msg.get("From", ""))
                sender = extract_email_address(sender_raw)
                subject = decode_mime(msg.get("Subject", "")) or "senza oggetto"
                try:
                    msg_date = parsedate_to_datetime(msg.get("Date")) if msg.get("Date") else None
                    if msg_date and msg_date.tzinfo:
                        msg_date = msg_date.replace(tzinfo=None)
                except Exception:
                    msg_date = None

                if only_allowed_senders and allowed and sender not in allowed:
                    res.skipped += 1
                    continue

                if save_eml:
                    save_eml_file(email_address, sender, subject, raw, msg_date)
                    res.eml_saved += 1

                saved_for_msg = 0
                for part in msg.walk():
                    if part.get_content_maintype() == "multipart":
                        continue
                    filename = decode_mime(part.get_filename() or "")
                    if not filename:
                        continue
                    payload = part.get_payload(decode=True)
                    if not payload:
                        continue
                    tmp_dir = DATA_DIR / "mail_tmp" / safe_filename(email_address, "account")
                    tmp_dir.mkdir(parents=True, exist_ok=True)
                    tmp_path = tmp_dir / f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}_{safe_filename(filename)}"
                    tmp_path.write_bytes(payload)
                    client_id = match_client_for_mail(db, sender, subject, tmp_path)
                    category = "Altro"
                    low = filename.lower() + " " + subject.lower()
                    if "visura" in low:
                        category = "Visura"
                    elif "bilancio" in low:
                        category = "Bilancio"
                    elif "centrale" in low or "cr" in low:
                        category = "Centrale Rischi"
                    elif "report" in low:
                        category = "Report"
                    ok = db.add_document(client_id, tmp_path, category=category, source="mail", sender=sender, subject=subject,
                                         notes=f"Scaricato da {email_address}")
                    try:
                        tmp_path.unlink(missing_ok=True)
                    except Exception:
                        pass
                    if ok:
                        res.saved += 1
                        saved_for_msg += 1
                    else:
                        res.duplicates += 1
                if delete_after_save and saved_for_msg:
                    mail.store(uid, "+FLAGS", "\\Deleted")
                    res.deleted += 1
            except Exception as exc:
                res.errors += 1
                res.add(f"Errore messaggio {uid!r}: {exc}")
        if delete_after_save:
            mail.expunge()
        mail.logout()
    except Exception as exc:
        res.errors += 1
        res.add(f"Errore account {email_address}: {exc}")
        try:
            if mail:
                mail.logout()
        except Exception:
            pass
    return res

# -----------------------------------------------------------------------------
# PDF report
# -----------------------------------------------------------------------------


def make_pdf_report(db: Database, client_id: int, kind: str = "dossier") -> Path | None:
    if not REPORTLAB_OK:
        return None
    client = db.get_client(client_id)
    if not client:
        return None
    docs = db.list_documents(client_id)
    target = REPORT_DIR / f"{safe_filename(client['denominazione'], 'cliente')}_{kind}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("TitleFP", parent=styles["Title"], textColor=colors.HexColor(PRIMARY), fontSize=20, leading=24)
    h_style = ParagraphStyle("HFP", parent=styles["Heading2"], textColor=colors.HexColor(PRIMARY), fontSize=13)
    body = styles["BodyText"]
    doc = SimpleDocTemplate(str(target), pagesize=A4, rightMargin=36, leftMargin=36, topMargin=42, bottomMargin=36)
    story = []
    story.append(Paragraph(f"{BRAND} - Report Cliente", title_style))
    story.append(Paragraph(f"Generato il {datetime.now().strftime('%d/%m/%Y %H:%M')}", body))
    story.append(Spacer(1, 18))
    rows = [
        ["Campo", "Valore"],
        ["Denominazione", client.get("denominazione", "")],
        ["Partita IVA", client.get("partita_iva", "")],
        ["Codice fiscale", client.get("codice_fiscale", "")],
        ["PEC", client.get("pec", "")],
        ["Email", client.get("email", "")],
        ["Amministratore", client.get("amministratore", "")],
        ["ATECO", client.get("ateco", "")],
    ]
    table = Table(rows, colWidths=[120, 350])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(PRIMARY)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    story.append(table)
    story.append(Spacer(1, 16))
    story.append(Paragraph("Documenti archiviati", h_style))
    doc_rows = [["Categoria", "File", "Fonte", "Data"]]
    for d in docs[:80]:
        doc_rows.append([d["category"], d["filename"], d["source"], d["created_at"]])
    if len(doc_rows) == 1:
        doc_rows.append(["-", "Nessun documento", "-", "-"])
    dt = Table(doc_rows, colWidths=[90, 220, 70, 100])
    dt.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(COPPER)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    story.append(dt)
    story.append(Spacer(1, 16))
    story.append(Paragraph("Valutazione bancaria sintetica", h_style))
    score = min(100, 40 + len(docs) * 7 + (10 if client.get("partita_iva") else 0) + (8 if client.get("amministratore") else 0))
    rating = "A" if score >= 80 else "B" if score >= 65 else "C" if score >= 50 else "D"
    story.append(Paragraph(f"Score documentale stimato: <b>{score}/100</b> - Rating operativo: <b>{rating}</b>.", body))
    story.append(Paragraph("Nota: rating indicativo basato sulla completezza del fascicolo. Per rating bancario effettivo servono bilancio, Centrale Rischi e dati andamentali.", body))
    doc.build(story)
    return target

# -----------------------------------------------------------------------------
# Export
# -----------------------------------------------------------------------------


def export_csv_clients(db: Database) -> Path:
    target = DATA_DIR / f"clienti_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
    rows = db.list_clients()
    fields = ["id", "denominazione", "partita_iva", "codice_fiscale", "pec", "email", "telefono", "indirizzo", "amministratore", "ateco", "note"]
    with target.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        for row in rows:
            writer.writerow({k: row[k] for k in fields})
    return target


def create_backup_zip() -> Path:
    ensure_dirs()
    target = BACKUP_DIR / f"financeplus_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for base in [DATA_DIR]:
            for path in base.rglob("*"):
                if path.is_file() and path != target:
                    zf.write(path, path.relative_to(DATA_DIR.parent))
    return target

# -----------------------------------------------------------------------------
# UI Streamlit
# -----------------------------------------------------------------------------


def inject_css() -> None:
    st.markdown(
        f"""
        <style>
        .stApp {{ background: {BG}; }}
        h1, h2, h3 {{ color: {PRIMARY}; }}
        .fp-card {{ background: {CARD}; padding: 1.1rem; border-radius: 14px; border: 1px solid #e5e7eb; box-shadow: 0 1px 2px rgba(0,0,0,.04); }}
        .fp-muted {{ color: {MUTED}; }}
        .metric-card {{ background: white; border-left: 5px solid {COPPER}; padding: 12px; border-radius: 12px; }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def init_state() -> None:
    ensure_dirs()
    if "db" not in st.session_state:
        st.session_state.db = Database()
    if "mail_config" not in st.session_state:
        st.session_state.mail_config = load_mail_config()


def clients_options(db: Database) -> dict[str, int]:
    options = {}
    for c in db.list_clients():
        name = c["denominazione"] or f"Cliente {c['id']}"
        options[f"{name} | ID {c['id']}"] = int(c["id"])
    return options


def render_header() -> None:
    st.title("FinancePlus 360 CLEAN PRO")
    st.caption(f"{APP_VERSION} - Web app Streamlit senza Tkinter, pronta per GitHub e Streamlit Cloud.")


def page_dashboard(db: Database) -> None:
    render_header()
    stats = db.stats()
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Clienti", stats["clients"])
    c2.metric("Documenti", stats["documents"])
    c3.metric("Richieste", stats["requests"])
    c4.metric("Mittenti autorizzati", stats["senders"])
    st.divider()
    st.subheader("Stato archivio")
    st.write(f"Cartella dati: `{DATA_DIR.resolve()}`")
    st.write(f"Database: `{DB_PATH.resolve()}`")
    st.info("Su Streamlit Cloud l'archivio locale puo essere temporaneo. Per produzione stabile usare Google Drive, pCloud o database esterno.")
    st.subheader("Ultimi documenti")
    docs = db.list_documents(None)[:20]
    if docs:
        st.dataframe([dict(d) for d in docs], use_container_width=True, hide_index=True)
    else:
        st.write("Nessun documento ancora archiviato.")


def page_new_client(db: Database) -> None:
    st.header("Nuovo Cliente")
    st.write("Carica una visura/report PDF per precompilare automaticamente i dati, oppure inserisci i dati manualmente.")
    upload = st.file_uploader("Inserisci Report PDF / Visura", type=["pdf", "txt"], key="new_client_upload")
    parsed = {}
    if upload:
        path = read_uploaded_file(upload)
        text = read_document_text(path)
        parsed = parse_company_data_from_text(text)
        st.success("Dati letti dal documento. Controlla e salva.")
        with st.expander("Anteprima dati estratti"):
            st.json(parsed)

    with st.form("client_form"):
        denominazione = st.text_input("Denominazione", value=parsed.get("denominazione", ""))
        col1, col2 = st.columns(2)
        partita_iva = col1.text_input("Partita IVA", value=parsed.get("partita_iva", ""))
        codice_fiscale = col2.text_input("Codice fiscale", value=parsed.get("codice_fiscale", ""))
        col3, col4 = st.columns(2)
        pec = col3.text_input("PEC", value=parsed.get("pec", ""))
        email_value = col4.text_input("Email", value=parsed.get("email", ""))
        telefono = st.text_input("Telefono", value=parsed.get("telefono", ""))
        indirizzo = st.text_input("Indirizzo / Sede", value=parsed.get("indirizzo", ""))
        amministratore = st.text_input("Amministratore / Legale rappresentante", value=parsed.get("amministratore", ""))
        ateco = st.text_input("ATECO", value=parsed.get("ateco", ""))
        note = st.text_area("Note", value=parsed.get("note", ""), height=120)
        submitted = st.form_submit_button("Salva cliente")
    if submitted:
        if not denominazione.strip():
            st.error("La denominazione e obbligatoria.")
        else:
            data = {
                "denominazione": denominazione,
                "partita_iva": partita_iva,
                "codice_fiscale": codice_fiscale,
                "pec": pec,
                "email": email_value,
                "telefono": telefono,
                "indirizzo": indirizzo,
                "amministratore": amministratore,
                "ateco": ateco,
                "note": note,
            }
            client_id = db.upsert_client(data)
            if upload:
                db.add_document(client_id, path, category="Visura" if "visura" in upload.name.lower() else "Report", source="upload", notes="Documento usato per precompilazione cliente")
            st.success(f"Cliente salvato con ID {client_id}.")


def page_clients(db: Database) -> None:
    st.header("Elenco Clienti")
    clients = db.list_clients()
    if not clients:
        st.warning("Nessun cliente presente.")
        return
    rows = [dict(c) for c in clients]
    st.dataframe(rows, use_container_width=True, hide_index=True)
    options = clients_options(db)
    selected = st.selectbox("Seleziona cliente", list(options.keys()))
    client_id = options[selected]
    client = db.get_client(client_id)
    if not client:
        return
    st.subheader("Scheda cliente")
    with st.form("edit_client"):
        denominazione = st.text_input("Denominazione", client.get("denominazione", ""))
        col1, col2 = st.columns(2)
        partita_iva = col1.text_input("Partita IVA", client.get("partita_iva", ""))
        codice_fiscale = col2.text_input("Codice fiscale", client.get("codice_fiscale", ""))
        pec = st.text_input("PEC", client.get("pec", ""))
        email_value = st.text_input("Email", client.get("email", ""))
        telefono = st.text_input("Telefono", client.get("telefono", ""))
        indirizzo = st.text_input("Indirizzo", client.get("indirizzo", ""))
        amministratore = st.text_input("Amministratore", client.get("amministratore", ""))
        ateco = st.text_input("ATECO", client.get("ateco", ""))
        note = st.text_area("Note", client.get("note", ""), height=120)
        save = st.form_submit_button("Aggiorna cliente")
    if save:
        db.update_client(client_id, {
            "denominazione": denominazione, "partita_iva": partita_iva, "codice_fiscale": codice_fiscale,
            "pec": pec, "email": email_value, "telefono": telefono, "indirizzo": indirizzo,
            "amministratore": amministratore, "ateco": ateco, "note": note,
        })
        st.success("Cliente aggiornato.")
    st.subheader("Documenti cliente")
    docs = db.list_documents(client_id)
    if docs:
        st.dataframe([dict(d) for d in docs], use_container_width=True, hide_index=True)
    else:
        st.write("Nessun documento associato.")


def page_documents(db: Database) -> None:
    st.header("Gestione Documenti")
    options = clients_options(db)
    client_label = st.selectbox("Cliente", ["Non abbinato / temporanea"] + list(options.keys()))
    client_id = None if client_label.startswith("Non abbinato") else options[client_label]
    category = st.selectbox("Categoria", DOC_CATEGORIES)
    uploads = st.file_uploader("Carica uno o piu documenti", type=None, accept_multiple_files=True)
    if st.button("Salva documenti"):
        if not uploads:
            st.warning("Carica almeno un file.")
        else:
            saved = duplicates = 0
            for up in uploads:
                path = read_uploaded_file(up)
                if db.add_document(client_id, path, category=category, source="upload"):
                    saved += 1
                else:
                    duplicates += 1
            st.success(f"Documenti salvati: {saved}. Duplicati: {duplicates}.")
    st.subheader("Archivio documenti")
    docs = db.list_documents(client_id) if client_id else db.list_documents(None)
    if docs:
        st.dataframe([dict(d) for d in docs], use_container_width=True, hide_index=True)
        doc_id = st.number_input("ID documento da eliminare", min_value=0, step=1)
        delete_file = st.checkbox("Elimina anche il file fisico")
        if st.button("Elimina documento selezionato") and doc_id:
            db.delete_document(int(doc_id), delete_file=delete_file)
            st.success("Documento eliminato.")
    else:
        st.write("Nessun documento presente.")


def page_requests(db: Database) -> None:
    st.header("Gestione Richieste")
    options = clients_options(db)
    if not options:
        st.warning("Crea prima almeno un cliente.")
        return
    with st.form("request_form"):
        client_label = st.selectbox("Cliente", list(options.keys()))
        title = st.text_input("Titolo richiesta", "Finanziamento chirografario")
        amount = st.number_input("Importo", min_value=0.0, step=1000.0)
        bank = st.text_input("Banca / Intermediario")
        status = st.selectbox("Stato", ["Bozza", "Documenti richiesti", "Inviata", "In istruttoria", "Deliberata", "Respinta", "Archiviata"])
        priority = st.selectbox("Priorita", ["Bassa", "Media", "Alta", "Urgente"])
        notes = st.text_area("Note", height=120)
        submit = st.form_submit_button("Salva richiesta")
    if submit:
        db.add_request({
            "client_id": options[client_label], "title": title, "amount": amount, "bank": bank,
            "status": status, "priority": priority, "notes": notes,
        })
        st.success("Richiesta salvata.")
    rows = [dict(r) for r in db.list_requests()]
    if rows:
        st.dataframe(rows, use_container_width=True, hide_index=True)


def page_mail(db: Database) -> None:
    st.header("Mail multi-account")
    st.error("Questa pagina sostituisce la versione Tkinter desktop: su Streamlit Cloud non si puo usare tkinter.")
    cfg = st.session_state.mail_config
    st.subheader("Account IMAP")
    accounts = cfg.get("accounts", DEFAULT_ACCOUNTS)
    edited_accounts = []
    for i, acc in enumerate(accounts):
        with st.expander(f"Account {i+1}: {acc.get('label') or acc.get('email_address')}", expanded=i == 0):
            c1, c2 = st.columns([1, 2])
            active = c1.checkbox("Attivo", value=bool(acc.get("active", False)), key=f"acc_active_{i}")
            label = c2.text_input("Nome", value=acc.get("label", f"Account {i+1}"), key=f"acc_label_{i}")
            email_address = st.text_input("Email account", value=acc.get("email_address", ""), key=f"acc_email_{i}")
            username = st.text_input("Username", value=acc.get("username", email_address), key=f"acc_user_{i}")
            password = st.text_input("Password app/IMAP", value=acc.get("password", ""), type="password", key=f"acc_pwd_{i}")
            c3, c4, c5 = st.columns(3)
            imap_host = c3.text_input("Host IMAP", value=acc.get("imap_host", "imap.gmail.com"), key=f"acc_host_{i}")
            imap_port = c4.number_input("Porta", min_value=1, max_value=9999, value=int(acc.get("imap_port", 993)), key=f"acc_port_{i}")
            mailbox = c5.text_input("Cartella", value=acc.get("mailbox", "INBOX"), key=f"acc_box_{i}")
            use_ssl = st.checkbox("SSL", value=bool(acc.get("use_ssl", True)), key=f"acc_ssl_{i}")
            edited_accounts.append({
                "active": active, "label": label, "email_address": email_address, "username": username,
                "password": password, "imap_host": imap_host, "imap_port": int(imap_port), "mailbox": mailbox, "use_ssl": use_ssl,
            })
    col_add, col_save = st.columns(2)
    if col_add.button("Aggiungi account"):
        edited_accounts.append({"active": False, "label": "Nuovo account", "email_address": "", "username": "", "password": "", "imap_host": "imap.gmail.com", "imap_port": 993, "mailbox": "INBOX", "use_ssl": True})
        cfg["accounts"] = edited_accounts
        save_mail_config(cfg)
        st.session_state.mail_config = cfg
        st.rerun()

    st.subheader("Opzioni scarico")
    c1, c2, c3, c4 = st.columns(4)
    start = c1.date_input("Data inizio", value=date.today().replace(day=1))
    end = c2.date_input("Data fine", value=date.today())
    max_messages = c3.number_input("Max messaggi/account", min_value=10, max_value=5000, value=int(cfg.get("max_messages", 120)), step=10)
    only_allowed = c4.checkbox("Solo mittenti autorizzati", value=bool(cfg.get("only_allowed_senders", True)))
    save_eml = st.checkbox("Salva anche email completa .eml", value=bool(cfg.get("save_eml", True)))
    delete_after = st.checkbox("Elimina dal server le mail da cui sono stati salvati allegati", value=bool(cfg.get("delete_after_save", False)))

    if col_save.button("Salva configurazione"):
        cfg.update({
            "accounts": edited_accounts,
            "save_eml": save_eml,
            "only_allowed_senders": only_allowed,
            "delete_after_save": delete_after,
            "max_messages": int(max_messages),
        })
        save_mail_config(cfg)
        st.session_state.mail_config = cfg
        st.success("Configurazione salvata. Non dovrai reinserirla finche il file dati resta disponibile.")

    st.subheader("Mittenti autorizzati")
    senders = db.list_allowed_senders()
    sender_text = st.text_area("Uno per riga", value="\n".join(senders), height=160)
    if st.button("Aggiorna mittenti"):
        current = set(senders)
        new = set([extract_email_address(x) or x.lower().strip() for x in sender_text.splitlines() if x.strip()])
        for s in new:
            db.add_allowed_sender(s)
        for s in current - new:
            db.delete_allowed_sender(s)
        st.success("Mittenti aggiornati.")

    st.divider()
    if st.button("Scarica allegati/email", type="primary"):
        cfg.update({
            "accounts": edited_accounts,
            "save_eml": save_eml,
            "only_allowed_senders": only_allowed,
            "delete_after_save": delete_after,
            "max_messages": int(max_messages),
        })
        save_mail_config(cfg)
        active_accounts = [a for a in edited_accounts if a.get("active")]
        if not active_accounts:
            st.error("Attiva almeno un account.")
        else:
            all_results = []
            progress = st.progress(0)
            for idx, account in enumerate(active_accounts, start=1):
                with st.spinner(f"Scarico da {account.get('email_address')}..."):
                    result = download_attachments_from_account(db, account, start, end, only_allowed, delete_after, save_eml, int(max_messages))
                    all_results.append(result)
                progress.progress(idx / len(active_accounts))
            st.success("Operazione completata.")
            for r in all_results:
                st.write(f"**{r.account}** - allegati salvati: {r.saved}, duplicati: {r.duplicates}, email .eml: {r.eml_saved}, saltati: {r.skipped}, eliminati: {r.deleted}, errori: {r.errors}")
                if r.log:
                    with st.expander(f"Log {r.account}"):
                        st.code("\n".join(r.log))


def page_reports(db: Database) -> None:
    st.header("Report PDF")
    options = clients_options(db)
    if not options:
        st.warning("Crea prima un cliente.")
        return
    selected = st.selectbox("Cliente", list(options.keys()))
    if st.button("Genera report PDF"):
        target = make_pdf_report(db, options[selected])
        if not target:
            st.error("ReportLab non disponibile. Installa reportlab nei requirements.")
        else:
            st.success(f"Report generato: {target.name}")
            st.download_button("Scarica PDF", data=target.read_bytes(), file_name=target.name, mime="application/pdf")


def page_archive(db: Database) -> None:
    st.header("Archivio locale / Backup")
    st.write(f"Archivio: `{DATA_DIR.resolve()}`")
    c1, c2 = st.columns(2)
    if c1.button("Esporta clienti CSV"):
        target = export_csv_clients(db)
        st.download_button("Scarica CSV", data=target.read_bytes(), file_name=target.name, mime="text/csv")
    if c2.button("Crea backup ZIP"):
        target = create_backup_zip()
        st.download_button("Scarica ZIP", data=target.read_bytes(), file_name=target.name, mime="application/zip")
    st.subheader("Predisposizione cloud")
    st.info("Google Drive e pCloud sono predisposti come cartelle/backup. Per collegamento API stabile servono credenziali e token del tuo account.")


def require_access_password() -> bool:
    try:
        expected = st.secrets.get("ACCESS_PASSWORD", "")
    except Exception:
        expected = ""
    if not expected:
        return True
    if st.session_state.get("_access_ok"):
        return True
    st.title("🔒 Accesso protetto")
    pwd = st.text_input("Password di accesso", type="password")
    if st.button("Entra"):
        if pwd == expected:
            st.session_state["_access_ok"] = True
            st.rerun()
        else:
            st.error("Password errata.")
    return False


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide")
    if not require_access_password():
        return
    inject_css()
    init_state()
    db: Database = st.session_state.db
    with st.sidebar:
        st.markdown(f"### {BRAND}")
        st.caption(APP_VERSION)
        menu = st.radio(
            "Menu",
            [
                "Dashboard",
                "Nuovo Cliente",
                "Elenco Clienti",
                "Gestione Documenti",
                "Gestione Richieste",
                "Mail",
                "Report PDF",
                "Archivio locale",
            ],
        )
    if menu == "Dashboard":
        page_dashboard(db)
    elif menu == "Nuovo Cliente":
        page_new_client(db)
    elif menu == "Elenco Clienti":
        page_clients(db)
    elif menu == "Gestione Documenti":
        page_documents(db)
    elif menu == "Gestione Richieste":
        page_requests(db)
    elif menu == "Mail":
        page_mail(db)
    elif menu == "Report PDF":
        page_reports(db)
    elif menu == "Archivio locale":
        page_archive(db)


if __name__ == "__main__":
    main()
