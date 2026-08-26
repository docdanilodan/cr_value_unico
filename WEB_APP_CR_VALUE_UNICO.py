# -*- coding: utf-8 -*-
"""
WEB APP CR VALUE UNICO - FinancePlus.Tech
=========================================
Web app Streamlit monofile per gestione Cliente 360 e valutazione creditizia PMI.

Funzioni principali
- anagrafiche cliente univoche per P.IVA/CF;
- archivio documentale con hash SHA-256 e cartelle per cliente;
- import PDF, DOCX, XLSX, CSV, TXT e immagini con OCR opzionale;
- analisi Centrale Rischi ultimo mese / 12 / 36 mesi;
- analisi bilancio e KPI economico-finanziari;
- analisi estratti conto e flussi bancari;
- score integrato consulenziale 0-100, rating e azioni correttive;
- report PDF professionale, anteprima, download e storico;
- backup ZIP dell'intero archivio.

Avvio
    pip install streamlit pandas openpyxl pymupdf reportlab pillow python-docx pytesseract matplotlib
    streamlit run WEB_APP_CR_VALUE_UNICO.py

Nota metodologica
Gli score, le PD e le stime di finanziabilita sono indicatori consulenziali interni.
Non costituiscono rating ufficiali Banca d'Italia, MCC, banca o intermediario.
"""
from __future__ import annotations

import base64
import hashlib
import io
import json
import math
import os
import re
import shutil
import sqlite3
import subprocess
import email
from email import policy
from xml.etree import ElementTree as ET
import tempfile
import unicodedata
import uuid
import zipfile
from dataclasses import dataclass, asdict
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

try:
    import fitz
except Exception:
    fitz = None
try:
    from PIL import Image
except Exception:
    Image = None
try:
    import pytesseract
except Exception:
    pytesseract = None
try:
    from docx import Document
except Exception:
    Document = None

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    BaseDocTemplate, Frame, PageTemplate, Paragraph, Spacer, Table, TableStyle,
    PageBreak, KeepTogether, Image as RLImage, HRFlowable
)

# -----------------------------------------------------------------------------
# CONFIGURAZIONE
# -----------------------------------------------------------------------------
APP_NAME = "WEB APP CR VALUE UNICO"
APP_VERSION = "4.1"
SITE = "www.financeplus.tech"
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("CR_VALUE_DATA_DIR", BASE_DIR / "web_app_cr_value_unico_data"))
DB_PATH = DATA_DIR / "cr_value_unico.sqlite3"
CLIENTS_DIR = DATA_DIR / "clienti"
TEMP_DIR = DATA_DIR / "temp"
EXPORT_DIR = DATA_DIR / "export"

NAVY = "#071A2B"
NAVY_2 = "#102F4C"
BLUE = "#1A5E8C"
COPPER = "#C9793D"
COPPER_2 = "#E09A63"
LIGHT = "#F3F6F9"
WHITE = "#FFFFFF"
GRAY = "#667487"
GREEN = "#16805A"
AMBER = "#D99A22"
RED = "#C74242"
CYAN = "#2EA9C7"

SUPPORTED = [
    "pdf", "doc", "docx", "odt", "rtf", "txt", "md", "log", "json", "xml", "html", "htm",
    "xls", "xlsx", "xlsm", "ods", "csv", "tsv",
    "ppt", "pptx", "odp",
    "png", "jpg", "jpeg", "tif", "tiff", "bmp", "gif", "webp", "heic",
    "eml", "msg", "p7m", "zip", "rar", "7z"
]
DOC_CATEGORIES = [
    "Centrale Rischi", "Bilancio", "Situazione contabile", "Estratto conto",
    "Esposizioni bancarie", "Visura camerale", "Documento identita",
    "Preventivo investimento", "Business plan", "DURC", "Altro"
]

# -----------------------------------------------------------------------------
# UTILITA
# -----------------------------------------------------------------------------
def ensure_dirs() -> None:
    for p in (DATA_DIR, CLIENTS_DIR, TEMP_DIR, EXPORT_DIR):
        p.mkdir(parents=True, exist_ok=True)


def now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")


def it_date(value: Any = None, with_time: bool = False) -> str:
    if value is None:
        dt = datetime.now()
    elif isinstance(value, (datetime, date)):
        dt = value if isinstance(value, datetime) else datetime.combine(value, datetime.min.time())
    else:
        try:
            dt = datetime.fromisoformat(str(value))
        except Exception:
            return str(value)
    return dt.strftime("%d-%m-%Y %H:%M" if with_time else "%d-%m-%Y")


def clean_text(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def normalize_key(value: Any) -> str:
    txt = unicodedata.normalize("NFKD", clean_text(value).upper())
    txt = "".join(c for c in txt if not unicodedata.combining(c))
    return re.sub(r"[^A-Z0-9]", "", txt)


def safe_name(value: Any, max_len: int = 90) -> str:
    txt = unicodedata.normalize("NFKD", clean_text(value))
    txt = "".join(c for c in txt if not unicodedata.combining(c))
    txt = re.sub(r"[^A-Za-z0-9._-]+", "_", txt).strip("._-")
    return (txt or "FILE")[:max_len]


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def num(value: Any) -> float:
    if value is None:
        return 0.0
    if isinstance(value, (int, float)) and not pd.isna(value):
        return float(value)
    s = clean_text(value).replace("€", "").replace(" ", "")
    s = re.sub(r"[^0-9,.-]", "", s)
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif s.count(".") > 1 or ("." in s and len(s.split(".")[-1]) == 3):
        s = s.replace(".", "")
    try:
        return float(s)
    except Exception:
        return 0.0


def euro(value: Any) -> str:
    x = num(value)
    s = f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"€ {s}"


def pct(value: Any, decimals: int = 1) -> str:
    try:
        x = float(value or 0)
    except Exception:
        x = 0.0
    return f"{x:.{decimals}f}%".replace(".", ",")


def ratio(a: float, b: float, multiplier: float = 1.0) -> float:
    return (a / b * multiplier) if b else 0.0


def json_safe(value: Any) -> Any:
    if isinstance(value, pd.DataFrame):
        return value.to_dict(orient="records")
    if isinstance(value, pd.Series):
        return value.to_dict()
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    if isinstance(value, dict):
        return {str(k): json_safe(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [json_safe(v) for v in value]
    if hasattr(value, "item"):
        try:
            return value.item()
        except Exception:
            pass
    return value

# -----------------------------------------------------------------------------
# DATABASE
# -----------------------------------------------------------------------------
def db() -> sqlite3.Connection:
    ensure_dirs()
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys=ON")
    return conn


def init_db() -> None:
    with db() as conn:
        conn.executescript("""
        CREATE TABLE IF NOT EXISTS clients(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            vat_cf TEXT NOT NULL UNIQUE,
            company_name TEXT NOT NULL,
            legal_form TEXT,
            address TEXT,
            city TEXT,
            province TEXT,
            pec TEXT,
            ateco TEXT,
            activity TEXT,
            administrator TEXT,
            admin_cf TEXT,
            responsible TEXT,
            notes TEXT,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS documents(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id INTEGER NOT NULL,
            category TEXT NOT NULL,
            filename TEXT NOT NULL,
            file_hash TEXT NOT NULL,
            file_path TEXT NOT NULL,
            file_date TEXT,
            extracted_text TEXT,
            metadata_json TEXT,
            created_at TEXT NOT NULL,
            UNIQUE(client_id, file_hash),
            FOREIGN KEY(client_id) REFERENCES clients(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS analyses(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id INTEGER NOT NULL,
            analysis_type TEXT NOT NULL,
            title TEXT NOT NULL,
            score REAL,
            rating TEXT,
            period TEXT,
            source_document_ids TEXT,
            data_json TEXT NOT NULL,
            report_path TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY(client_id) REFERENCES clients(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS settings(
            key TEXT PRIMARY KEY,
            value TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_documents_client ON documents(client_id);
        CREATE INDEX IF NOT EXISTS idx_analyses_client ON analyses(client_id);
        CREATE INDEX IF NOT EXISTS idx_analyses_type ON analyses(analysis_type);
        """)


def query_df(sql: str, params: Sequence[Any] = ()) -> pd.DataFrame:
    with db() as conn:
        return pd.read_sql_query(sql, conn, params=params)


def get_clients() -> pd.DataFrame:
    return query_df("SELECT * FROM clients ORDER BY company_name")


def get_client(client_id: int) -> Optional[Dict[str, Any]]:
    with db() as conn:
        row = conn.execute("SELECT * FROM clients WHERE id=?", (client_id,)).fetchone()
    return dict(row) if row else None


def is_internal_client_key(value: Any) -> bool:
    return clean_text(value).upper().startswith("SENZAID_")


def display_vat_cf(value: Any) -> str:
    value = clean_text(value)
    return "" if is_internal_client_key(value) else value


def save_client(data: Dict[str, Any]) -> Tuple[int, bool]:
    # P.IVA/CF e' facoltativo. Quando manca viene usata una chiave tecnica interna,
    # invisibile nell'interfaccia, per rispettare il vincolo del database esistente.
    supplied_key = normalize_key(data.get("vat_cf"))
    key = supplied_key or f"SENZAID_{uuid.uuid4().hex.upper()}"
    name = clean_text(data.get("company_name")) or "CLIENTE DA VERIFICARE"
    values = [
        name, clean_text(data.get("legal_form")), clean_text(data.get("address")),
        clean_text(data.get("city")), clean_text(data.get("province")).upper(),
        clean_text(data.get("pec")), clean_text(data.get("ateco")), clean_text(data.get("activity")),
        clean_text(data.get("administrator")), normalize_key(data.get("admin_cf")),
        clean_text(data.get("responsible")), clean_text(data.get("notes")), now_iso()
    ]
    with db() as conn:
        row = conn.execute("SELECT id FROM clients WHERE vat_cf=?", (key,)).fetchone()
        if row:
            conn.execute("""UPDATE clients SET company_name=?,legal_form=?,address=?,city=?,province=?,pec=?,ateco=?,activity=?,administrator=?,admin_cf=?,responsible=?,notes=?,updated_at=? WHERE id=?""", values + [row["id"]])
            return int(row["id"]), False
        cur = conn.execute("""INSERT INTO clients(vat_cf,company_name,legal_form,address,city,province,pec,ateco,activity,administrator,admin_cf,responsible,notes,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", [key] + values[:-1] + [now_iso(), now_iso()])
        return int(cur.lastrowid), True


def client_folder(client: Dict[str, Any]) -> Path:
    public_key = display_vat_cf(client.get("vat_cf"))
    folder_key = normalize_key(public_key) or f"CLIENTE_{client.get('id', 'ND')}"
    folder = CLIENTS_DIR / f"{folder_key}_{safe_name(client['company_name'], 55)}"
    for sub in ("documenti", "report", "export"):
        (folder / sub).mkdir(parents=True, exist_ok=True)
    return folder

# -----------------------------------------------------------------------------
# ESTRAZIONE DOCUMENTI
# -----------------------------------------------------------------------------
@dataclass
class Extracted:
    filename: str
    text: str
    tables: List[pd.DataFrame]
    pages: int
    warnings: List[str]


class DocumentExtractor:
    def extract(self, filename: str, data: bytes) -> Extracted:
        ext = Path(filename).suffix.lower()
        try:
            if ext == ".pdf":
                return self._pdf(filename, data)
            if ext == ".docx":
                return self._docx(filename, data)
            if ext == ".doc":
                return self._legacy_doc(filename, data)
            if ext in {".xlsx", ".xls", ".xlsm", ".ods", ".csv", ".tsv"}:
                return self._table(filename, data, ext)
            if ext in {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".gif", ".webp", ".heic"}:
                return self._image(filename, data)
            if ext in {".odt", ".odp"}:
                return self._open_document(filename, data)
            if ext == ".pptx":
                return self._pptx(filename, data)
            if ext == ".rtf":
                return self._rtf(filename, data)
            if ext == ".eml":
                return self._eml(filename, data)
            if ext == ".zip":
                return self._zip(filename, data)
            if ext in {".txt", ".md", ".log", ".json", ".xml", ".html", ".htm"}:
                return Extracted(filename, data.decode("utf-8", errors="replace"), [], 1, [])
            return Extracted(filename, "", [], 0, [
                f"Formato {ext or 'senza estensione'} acquisito e archiviato. Estrazione testo non disponibile."
            ])
        except Exception as exc:
            return Extracted(filename, "", [], 0, [f"File acquisito; estrazione non riuscita: {exc}"])

    def _pdf(self, filename: str, data: bytes) -> Extracted:
        if fitz is None:
            return Extracted(filename, "", [], 0, ["PyMuPDF non installato."])
        chunks, warnings = [], []
        doc = fitz.open(stream=data, filetype="pdf")
        for i, page in enumerate(doc):
            text = page.get_text("text") or ""
            if len(text.strip()) < 40 and Image is not None and pytesseract is not None:
                try:
                    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                    img = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
                    text = pytesseract.image_to_string(img, lang="ita+eng")
                except Exception as exc:
                    warnings.append(f"OCR pagina {i+1}: {exc}")
            chunks.append(text)
        pages = len(doc)
        doc.close()
        if not any(x.strip() for x in chunks):
            warnings.append("Nessun testo estratto. Verificare OCR o qualita del PDF.")
        return Extracted(filename, "\n\f\n".join(chunks), [], pages, warnings)

    def _docx(self, filename: str, data: bytes) -> Extracted:
        if Document is None:
            return Extracted(filename, "", [], 0, ["python-docx non installato."])
        try:
            doc = Document(io.BytesIO(data))
            parts = [p.text for p in doc.paragraphs]
            for table in doc.tables:
                for row in table.rows:
                    parts.append("\t".join(c.text for c in row.cells))
            return Extracted(filename, "\n".join(parts), [], 1, [])
        except Exception as exc:
            return Extracted(filename, "", [], 0, [f"Errore DOCX: {exc}"])

    def _table(self, filename: str, data: bytes, ext: str) -> Extracted:
        try:
            if ext in {".csv", ".tsv"}:
                df = pd.read_csv(io.BytesIO(data), sep="\t" if ext == ".tsv" else None, engine="python")
                tables = [df]
            else:
                book = pd.read_excel(io.BytesIO(data), sheet_name=None)
                tables = list(book.values())
            text = "\n\n".join(t.to_csv(index=False) for t in tables)
            return Extracted(filename, text, tables, 1, [])
        except Exception as exc:
            return Extracted(filename, "", [], 0, [f"Errore tabellare: {exc}"])

    def _legacy_doc(self, filename: str, data: bytes) -> Extracted:
        # Il file viene sempre accettato. Se antiword e' disponibile ne estrae il testo.
        try:
            with tempfile.NamedTemporaryFile(suffix=".doc", delete=False) as tmp:
                tmp.write(data); tmp_path = tmp.name
            proc = subprocess.run(["antiword", tmp_path], capture_output=True, timeout=30)
            text = proc.stdout.decode("utf-8", errors="replace")
            Path(tmp_path).unlink(missing_ok=True)
            if text.strip():
                return Extracted(filename, text, [], 1, [])
        except Exception:
            pass
        return Extracted(filename, "", [], 1, ["Documento Word .doc archiviato; per estrarre il testo installare antiword."])

    def _open_document(self, filename: str, data: bytes) -> Extracted:
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                raw = z.read("content.xml")
            root = ET.fromstring(raw)
            text = " ".join(x.strip() for x in root.itertext() if x.strip())
            return Extracted(filename, text, [], 1, [])
        except Exception as exc:
            return Extracted(filename, "", [], 1, [f"Documento OpenDocument archiviato; testo non estratto: {exc}"])

    def _pptx(self, filename: str, data: bytes) -> Extracted:
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                names = sorted(n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml"))
                parts = []
                for name in names:
                    root = ET.fromstring(z.read(name))
                    parts.extend(x.strip() for x in root.itertext() if x.strip())
            return Extracted(filename, "\n".join(parts), [], max(1, len(names)), [])
        except Exception as exc:
            return Extracted(filename, "", [], 1, [f"Presentazione archiviata; testo non estratto: {exc}"])

    def _rtf(self, filename: str, data: bytes) -> Extracted:
        raw = data.decode("latin-1", errors="replace")
        text = re.sub(r"\\'[0-9a-fA-F]{2}", " ", raw)
        text = re.sub(r"\\[a-zA-Z]+-?\d* ?", " ", text)
        text = re.sub(r"[{}]", " ", text)
        return Extracted(filename, clean_text(text), [], 1, [])

    def _eml(self, filename: str, data: bytes) -> Extracted:
        msg = email.message_from_bytes(data, policy=policy.default)
        parts = [f"Oggetto: {msg.get('subject','')}", f"Da: {msg.get('from','')}", f"A: {msg.get('to','')}"]
        if msg.is_multipart():
            for part in msg.walk():
                if part.get_content_type() == "text/plain":
                    try: parts.append(part.get_content())
                    except Exception: pass
        else:
            try: parts.append(msg.get_content())
            except Exception: pass
        return Extracted(filename, "\n".join(parts), [], 1, [])

    def _zip(self, filename: str, data: bytes) -> Extracted:
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                names = z.namelist()
            return Extracted(filename, "Contenuto archivio ZIP:\n" + "\n".join(names), [], 1, [])
        except Exception as exc:
            return Extracted(filename, "", [], 1, [f"Archivio ZIP salvato; elenco non disponibile: {exc}"])

    def _image(self, filename: str, data: bytes) -> Extracted:
        if Image is None or pytesseract is None:
            return Extracted(filename, "", [], 1, ["OCR non disponibile."])
        try:
            img = Image.open(io.BytesIO(data)).convert("RGB")
            text = pytesseract.image_to_string(img, lang="ita+eng")
            return Extracted(filename, text, [], 1, [])
        except Exception as exc:
            return Extracted(filename, "", [], 1, [f"Errore OCR: {exc}"])


def extract_company(text: str) -> Dict[str, str]:
    t = text.replace("\r", "")
    def find(patterns: Iterable[str]) -> str:
        for p in patterns:
            m = re.search(p, t, re.I | re.M)
            if m:
                return clean_text(m.group(1)).strip(" :-")
        return ""
    company = find([
        r"(?:denominazione|ragione sociale|intestatario|soggetto della visura)\s*[:\-]?\s*([^\n]{4,120})",
        r"\b([A-Z][A-Z0-9À-Ù' .&-]{3,90}\s(?:S\.?R\.?L\.?|S\.?P\.?A\.?|S\.?A\.?S\.?|S\.?N\.?C\.?))\b"
    ])
    vat = find([r"(?:partita iva|p\.?iva|codice fiscale)\s*[:\-]?\s*([A-Z0-9]{11,16})", r"\b([0-9]{11})\b"])
    address = find([r"(?:sede legale|indirizzo)\s*[:\-]?\s*([^\n]{5,120})"])
    city = find([r"(?:comune|citta)\s*[:\-]?\s*([A-ZÀ-Ù' ]{2,60})"])
    province = find([r"(?:provincia|prov\.)\s*[:\-]?\s*([A-Z]{2})"])
    pec = find([r"(?:pec|posta elettronica certificata)\s*[:\-]?\s*([\w.+'-]+@[\w.-]+\.[A-Z]{2,})"])
    ateco = find([r"(?:codice ateco|attivita prevalente)\s*[:\-]?\s*([0-9.]{2,10})"])
    administrator = find([r"(?:amministratore unico|legale rappresentante|amministratore)\s*[:\-]?\s*([^\n]{4,90})"])
    admin_cf = find([r"(?:codice fiscale amministratore|c\.f\. amministratore)\s*[:\-]?\s*([A-Z0-9]{16})"])
    return {
        "company_name": company.upper() if company else "CLIENTE DA VERIFICARE",
        "vat_cf": normalize_key(vat), "address": address, "city": city,
        "province": province.upper(), "pec": pec, "ateco": ateco,
        "administrator": administrator, "admin_cf": admin_cf
    }


def save_document(client_id: int, category: str, filename: str, data: bytes, extracted: Extracted, file_date: str = "") -> Tuple[int, bool, Path]:
    client = get_client(client_id)
    if not client:
        raise ValueError("Cliente non trovato.")
    digest = sha256_bytes(data)
    with db() as conn:
        row = conn.execute("SELECT id,file_path FROM documents WHERE client_id=? AND file_hash=?", (client_id, digest)).fetchone()
        if row:
            return int(row["id"]), False, Path(row["file_path"])
    folder = client_folder(client) / "documenti" / safe_name(category)
    folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%d-%m-%Y_%H%M%S")
    path = folder / f"{stamp}_{safe_name(filename)}"
    path.write_bytes(data)
    meta = {"pages": extracted.pages, "warnings": extracted.warnings, "size": len(data)}
    with db() as conn:
        cur = conn.execute("""INSERT INTO documents(client_id,category,filename,file_hash,file_path,file_date,extracted_text,metadata_json,created_at) VALUES(?,?,?,?,?,?,?,?,?)""",
                           (client_id, category, filename, digest, str(path), file_date, extracted.text[:1000000], json.dumps(meta, ensure_ascii=False), now_iso()))
        return int(cur.lastrowid), True, path

# -----------------------------------------------------------------------------
# ANALISI CENTRALE RISCHI
# -----------------------------------------------------------------------------
class CRAnalyzer:
    BANK_TOKENS = ("BANCA", "BANCO", "INTESA", "UNICREDIT", "BPER", "BPM", "BCC", "IFIS", "BNL", "CREDITO", "MEDIOCREDITO", "SANTANDER")

    def analyze(self, text: str, manual: Optional[Dict[str, float]] = None) -> Dict[str, Any]:
        manual = manual or {}
        amounts = {
            "accordato": manual.get("accordato") or self._amount(text, ["accordato operativo", "monte affidamenti", "accordato"]),
            "utilizzato": manual.get("utilizzato") or self._amount(text, ["monte utilizzi", "utilizzato"]),
            "sconfini": manual.get("sconfini") or self._amount(text, ["sconfinamenti", "sconfini", "importo sconfinato"]),
            "scaduti": manual.get("scaduti") or self._amount(text, ["scaduti", "past due"]),
            "sofferenze": manual.get("sofferenze") or self._amount(text, ["sofferenze", "crediti passati a perdita"]),
            "garanzie": manual.get("garanzie") or self._amount(text, ["garanzie ricevute", "garanzie"]),
            "autoliquidanti": manual.get("autoliquidanti") or self._amount(text, ["rischi autoliquidanti", "autoliquidanti"]),
            "revoca": manual.get("revoca") or self._amount(text, ["rischi a revoca", "a revoca"]),
            "scadenza": manual.get("scadenza") or self._amount(text, ["rischi a scadenza", "a scadenza"]),
        }
        amounts["margine"] = amounts["accordato"] - amounts["utilizzato"]
        amounts["utilizzo_pct"] = ratio(amounts["utilizzato"], amounts["accordato"], 100)
        banks = self._banks(text)
        months = self._months(text)
        score, rating, pd, alerts, actions = self._score(amounts, len(banks), len(months))
        period = f"{months[0]} - {months[-1]}" if len(months) > 1 else (months[0] if months else "Da verificare")
        return {
            "module": "Centrale Rischi", "metrics": amounts, "banks": banks, "months": months,
            "period": period, "score": score, "rating": rating, "pd_est": pd,
            "alerts": alerts, "actions": actions,
            "narrative": self._narrative(amounts, score, rating, len(banks))
        }

    def _amount(self, text: str, labels: List[str]) -> float:
        values = []
        for label in labels:
            pat = rf"{label}[^\d€]{{0,70}}€?\s*([0-9][0-9. ]*(?:,[0-9]{{1,2}})?)"
            values.extend(num(m.group(1)) for m in re.finditer(pat, text, re.I))
        return max(values) if values else 0.0

    def _banks(self, text: str) -> List[str]:
        out = []
        for line in text.splitlines():
            u = clean_text(line).upper()
            if 5 < len(u) < 140 and any(tok in u for tok in self.BANK_TOKENS):
                u = re.sub(r"\s+", " ", u)
                if u not in out:
                    out.append(u[:100])
        return out[:30]

    def _months(self, text: str) -> List[str]:
        months = []
        names = "gen(?:naio)?|feb(?:braio)?|mar(?:zo)?|apr(?:ile)?|mag(?:gio)?|giu(?:gno)?|lug(?:lio)?|ago(?:sto)?|set(?:tembre)?|ott(?:obre)?|nov(?:embre)?|dic(?:embre)?"
        for m in re.finditer(rf"\b({names})\s+(20\d{{2}})\b", text, re.I):
            value = clean_text(m.group(0)).lower()
            if value not in months:
                months.append(value)
        return months

    def _score(self, m: Dict[str, float], banks: int, months: int) -> Tuple[float, str, float, List[str], List[str]]:
        score = 100.0
        alerts, actions = [], []
        util = m["utilizzo_pct"]
        if m["sofferenze"] > 0:
            score -= 48; alerts.append("Presenza di sofferenze o perdite"); actions.append("Verificare la segnalazione e predisporre una strategia di regolarizzazione/documentazione.")
        if m["scaduti"] > 0:
            inc = ratio(m["scaduti"], max(m["utilizzato"], 1), 100)
            score -= min(28, 10 + inc); alerts.append("Crediti scaduti/past due rilevati"); actions.append("Azzerare gli scaduti e documentare eventuali contestazioni.")
        if m["sconfini"] > 0:
            inc = ratio(m["sconfini"], max(m["accordato"], 1), 100)
            score -= min(24, 7 + inc * 2); alerts.append("Sconfinamenti presenti"); actions.append("Riportare gli utilizzi entro accordato e stabilizzare il margine disponibile.")
        if util >= 100:
            score -= 18; alerts.append("Utilizzo pari o superiore al 100%")
        elif util >= 90:
            score -= 11; alerts.append("Saturazione affidamenti molto elevata")
        elif util >= 80:
            score -= 5; alerts.append("Saturazione affidamenti elevata")
        if banks >= 8:
            score -= 5; alerts.append("Elevata frammentazione bancaria")
        if months and months < 6:
            alerts.append("Storico CR limitato: analisi tendenziale parziale")
        if not alerts:
            alerts.append("Nessuna anomalia quantitativa grave rilevata automaticamente")
        actions += [
            "Mantenere un margine libero almeno del 15-20% sulle linee operative.",
            "Confrontare CR, bilancio, situazione contabile ed estratti conto.",
            "Verificare manualmente importi, periodi e categorie prima dell'uso professionale."
        ]
        score = max(0.0, min(100.0, score))
        if score >= 85: rating, pd = "A - SICUREZZA", 0.8
        elif score >= 70: rating, pd = "B - SOLVIBILITA", 2.2
        elif score >= 55: rating, pd = "C - VULNERABILITA", 5.5
        elif score >= 35: rating, pd = "D - RISCHIO", 12.0
        else: rating, pd = "E - RISCHIO DEFAULT", 25.0
        return round(score, 1), rating, pd, alerts, list(dict.fromkeys(actions))

    def _narrative(self, m: Dict[str, float], score: float, rating: str, banks: int) -> str:
        return (f"Affidamenti riconosciuti {euro(m['accordato'])}, utilizzi {euro(m['utilizzato'])}, "
                f"saturazione {pct(m['utilizzo_pct'])} e margine {euro(m['margine'])}. "
                f"Sono stati individuati {banks} riferimenti a intermediari. Score CR {score:.0f}/100, giudizio {rating}.")

# -----------------------------------------------------------------------------
# ANALISI BILANCIO
# -----------------------------------------------------------------------------
class BalanceAnalyzer:
    LABELS = {
        "ricavi": ["ricavi delle vendite", "ricavi", "fatturato", "valore della produzione"],
        "ebitda": ["mol", "ebitda", "margine operativo lordo"],
        "ebit": ["risultato operativo", "ebit"],
        "utile": ["utile d'esercizio", "utile netto", "risultato netto"],
        "patrimonio": ["patrimonio netto"],
        "debiti": ["totale debiti", "debiti"],
        "debiti_fin": ["debiti verso banche", "debiti finanziari"],
        "liquidita": ["disponibilita liquide", "liquidità"],
        "crediti": ["crediti verso clienti"],
        "attivo_corrente": ["attivo circolante"],
        "passivo_corrente": ["debiti entro l'esercizio", "passivo corrente"],
        "oneri_fin": ["oneri finanziari", "interessi passivi"],
    }

    def analyze(self, text: str, manual: Optional[Dict[str, float]] = None) -> Dict[str, Any]:
        values = {}
        manual = manual or {}
        for k, labels in self.LABELS.items():
            values[k] = manual.get(k) or self._find(text, labels)
        ricavi = values["ricavi"]
        ebitda = values["ebitda"]
        pfn = values["debiti_fin"] - values["liquidita"]
        kpi = {
            "EBITDA margin": ratio(ebitda, ricavi, 100),
            "ROS": ratio(values["ebit"], ricavi, 100),
            "ROE": ratio(values["utile"], values["patrimonio"], 100),
            "Autonomia finanziaria": ratio(values["patrimonio"], values["patrimonio"] + values["debiti"], 100),
            "PFN/EBITDA": ratio(pfn, ebitda),
            "Debt/Equity": ratio(values["debiti"], values["patrimonio"]),
            "Current ratio": ratio(values["attivo_corrente"], values["passivo_corrente"]),
            "Interest coverage": ratio(ebitda, values["oneri_fin"]),
            "PFN": pfn,
        }
        score, rating, alerts, actions = self._score(kpi, values)
        return {
            "module": "Bilancio e KPI", "values": values, "kpi": kpi,
            "score": score, "rating": rating, "alerts": alerts, "actions": actions,
            "narrative": f"Ricavi {euro(ricavi)}, EBITDA {euro(ebitda)}, PFN {euro(pfn)}. Score economico-finanziario {score:.0f}/100, {rating}."
        }

    def _find(self, text: str, labels: List[str]) -> float:
        vals = []
        for label in labels:
            for m in re.finditer(rf"{label}[^\d-]{{0,60}}(-?[0-9][0-9. ]*(?:,[0-9]{{1,2}})?)", text, re.I):
                vals.append(num(m.group(1)))
        return max(vals, key=abs) if vals else 0.0

    def _score(self, k: Dict[str, float], v: Dict[str, float]) -> Tuple[float, str, List[str], List[str]]:
        score, alerts, actions = 70.0, [], []
        if k["EBITDA margin"] >= 12: score += 10
        elif k["EBITDA margin"] < 5: score -= 12; alerts.append("Marginalita operativa debole")
        if k["PFN/EBITDA"] and k["PFN/EBITDA"] <= 3: score += 10
        elif k["PFN/EBITDA"] > 5: score -= 18; alerts.append("PFN/EBITDA elevato")
        if k["Autonomia finanziaria"] >= 25: score += 8
        elif 0 < k["Autonomia finanziaria"] < 15: score -= 12; alerts.append("Patrimonializzazione contenuta")
        if k["Current ratio"] >= 1.1: score += 5
        elif 0 < k["Current ratio"] < 0.9: score -= 8; alerts.append("Equilibrio corrente debole")
        if k["Interest coverage"] >= 3: score += 5
        elif 0 < k["Interest coverage"] < 1.5: score -= 10; alerts.append("Copertura oneri finanziari insufficiente")
        if v["utile"] < 0: score -= 12; alerts.append("Risultato netto negativo")
        if not alerts: alerts.append("Indicatori principali senza criticita automatiche rilevanti")
        actions = [
            "Rafforzare marginalita e generazione di cassa operativa.",
            "Ridurre PFN mediante capitale proprio, dismissioni o rimodulazione del debito.",
            "Preservare un current ratio superiore a 1 e adeguata copertura degli interessi."
        ]
        score = max(0, min(100, score))
        rating = "A - SOLIDO" if score >= 85 else "B - ADEGUATO" if score >= 70 else "C - ATTENZIONE" if score >= 55 else "D - DEBOLE" if score >= 35 else "E - CRITICO"
        return round(score, 1), rating, alerts, actions

# -----------------------------------------------------------------------------
# ANALISI CONTO CORRENTE
# -----------------------------------------------------------------------------
class CashFlowAnalyzer:
    def analyze(self, extracted: Extracted) -> Dict[str, Any]:
        df = self._find_transactions(extracted)
        if df.empty:
            return {"module": "Analisi CC/Flussi", "score": 0, "rating": "DATI INSUFFICIENTI", "transactions": [],
                    "metrics": {}, "alerts": ["Nessuna tabella movimenti riconosciuta."],
                    "actions": ["Caricare CSV/XLSX con data, descrizione, dare/avere o importo."], "narrative": "Dati insufficienti."}
        amount_col = self._amount_col(df)
        date_col = self._date_col(df)
        desc_col = self._desc_col(df)
        values = pd.to_numeric(df[amount_col].map(num), errors="coerce").fillna(0)
        inflows = float(values[values > 0].sum())
        outflows = float(-values[values < 0].sum())
        net = inflows - outflows
        monthly = pd.DataFrame()
        if date_col:
            dates = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True)
            tmp = pd.DataFrame({"month": dates.dt.to_period("M").astype(str), "amount": values})
            monthly = tmp.dropna().groupby("month", as_index=False)["amount"].sum()
        neg_count = int((values < 0).sum())
        recurring = self._recurring(df[desc_col] if desc_col else pd.Series(dtype=str))
        score = 65 + (10 if net > 0 else -15) + (5 if inflows > outflows * 1.1 else 0)
        score = max(0, min(100, score))
        rating = "A - FLUSSI SOLIDI" if score >= 85 else "B - ADEGUATI" if score >= 70 else "C - TENSIONE" if score >= 55 else "D - CRITICI"
        alerts = [] if net >= 0 else ["Flusso netto negativo nel periodo"]
        if neg_count > len(values) * 0.75: alerts.append("Elevata incidenza di movimenti in uscita")
        if not alerts: alerts.append("Flussi complessivamente equilibrati nel periodo analizzato")
        return {
            "module": "Analisi CC/Flussi", "score": round(score, 1), "rating": rating,
            "metrics": {"entrate": inflows, "uscite": outflows, "saldo_flussi": net, "movimenti": len(df), "mesi": len(monthly)},
            "monthly": monthly.to_dict(orient="records"), "recurring": recurring,
            "transactions": df.head(1000).astype(str).to_dict(orient="records"), "alerts": alerts,
            "actions": ["Verificare coerenza tra accrediti e fatturato dichiarato.", "Monitorare insoluti, commissioni e picchi di utilizzo.", "Mantenere una riserva di liquidita coerente con almeno 1-2 mesi di uscite."],
            "narrative": f"Entrate {euro(inflows)}, uscite {euro(outflows)}, saldo dei flussi {euro(net)}. Score flussi {score:.0f}/100, {rating}."
        }

    def _find_transactions(self, extracted: Extracted) -> pd.DataFrame:
        for df in extracted.tables:
            if len(df) >= 3 and len(df.columns) >= 2:
                return df.copy()
        try:
            return pd.read_csv(io.StringIO(extracted.text), sep=None, engine="python")
        except Exception:
            return pd.DataFrame()

    def _amount_col(self, df: pd.DataFrame) -> str:
        norm = {re.sub(r"\W", "", str(c).lower()): c for c in df.columns}
        for key in ("importo", "amount", "movimento", "saldo", "dareavere"):
            for n, c in norm.items():
                if key in n: return c
        numeric = sorted(df.columns, key=lambda c: pd.to_numeric(df[c].map(num), errors="coerce").notna().sum(), reverse=True)
        return numeric[0]

    def _date_col(self, df: pd.DataFrame) -> Optional[str]:
        for c in df.columns:
            if any(k in str(c).lower() for k in ("data", "date", "valuta")): return c
        return None

    def _desc_col(self, df: pd.DataFrame) -> Optional[str]:
        for c in df.columns:
            if any(k in str(c).lower() for k in ("descr", "causale", "note")): return c
        return None

    def _recurring(self, s: pd.Series) -> List[Dict[str, Any]]:
        if s.empty: return []
        cleaned = s.astype(str).str.upper().str.replace(r"\d+", "", regex=True).str.replace(r"\W+", " ", regex=True).str.strip()
        vc = cleaned[cleaned.str.len() > 5].value_counts().head(10)
        return [{"descrizione": k[:80], "occorrenze": int(v)} for k, v in vc.items() if v >= 2]

# -----------------------------------------------------------------------------
# SCORE INTEGRATO E FINANZIABILITA
# -----------------------------------------------------------------------------
def integrated_score(cr: Optional[Dict[str, Any]], bal: Optional[Dict[str, Any]], cc: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    parts, weights = [], []
    if cr and cr.get("score") is not None: parts.append(cr["score"]); weights.append(0.45)
    if bal and bal.get("score") is not None: parts.append(bal["score"]); weights.append(0.35)
    if cc and cc.get("score") not in (None, 0): parts.append(cc["score"]); weights.append(0.20)
    if not parts:
        return {"score": 0, "rating": "N/D", "pd_est": 0, "max_financing": 0, "debt_service": 0, "alerts": ["Nessun modulo disponibile"]}
    active_weights = weights[:len(parts)]
    total_w = sum(active_weights)
    score = sum(p*w for p, w in zip(parts, active_weights)) / total_w
    if score >= 85: rating, pd = "A1 - MOLTO BUONO", 0.7
    elif score >= 75: rating, pd = "A2 - BUONO", 1.5
    elif score >= 65: rating, pd = "B - ADEGUATO", 3.0
    elif score >= 55: rating, pd = "C - VULNERABILE", 6.5
    elif score >= 40: rating, pd = "D - RISCHIOSO", 14.0
    else: rating, pd = "E - CRITICO", 28.0
    ebitda = bal.get("values", {}).get("ebitda", 0) if bal else 0
    pfn = bal.get("kpi", {}).get("PFN", 0) if bal else 0
    cr_util = cr.get("metrics", {}).get("utilizzato", 0) if cr else 0
    capacity = max(0, ebitda * 3.0 - max(pfn, cr_util * 0.15)) if ebitda else 0
    capacity *= max(0.25, min(1.0, score/85))
    debt_service = ebitda * 0.65 if ebitda else 0
    alerts = []
    for obj in (cr, bal, cc):
        if obj: alerts.extend(obj.get("alerts", []))
    return {"score": round(score, 1), "rating": rating, "pd_est": pd, "max_financing": round(capacity, 2), "debt_service": round(debt_service, 2), "alerts": list(dict.fromkeys(alerts))}

# -----------------------------------------------------------------------------
# REPORT PDF
# -----------------------------------------------------------------------------
class NumberedDocTemplate(BaseDocTemplate):
    pass


def pdf_report(client: Dict[str, Any], analysis: Dict[str, Any], title: str) -> bytes:
    out = io.BytesIO()
    doc = BaseDocTemplate(out, pagesize=A4, rightMargin=16*mm, leftMargin=16*mm, topMargin=22*mm, bottomMargin=18*mm,
                          title=title, author="FinancePlus.Tech")
    frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id="normal")

    def on_page(canvas, d):
        canvas.saveState()
        canvas.setFillColor(colors.HexColor(NAVY)); canvas.rect(0, A4[1]-14*mm, A4[0], 14*mm, fill=1, stroke=0)
        canvas.setFillColor(colors.white); canvas.setFont("Helvetica-Bold", 8)
        canvas.drawString(16*mm, A4[1]-9*mm, f"FINANCEPLUS.TECH | {title.upper()}")
        canvas.setFillColor(colors.HexColor(COPPER)); canvas.rect(0, 0, A4[0], 1.5*mm, fill=1, stroke=0)
        canvas.setFillColor(colors.HexColor(GRAY)); canvas.setFont("Helvetica", 8)
        canvas.drawString(16*mm, 8*mm, SITE); canvas.drawRightString(A4[0]-16*mm, 8*mm, f"Pagina {d.page}")
        canvas.restoreState()
    doc.addPageTemplates([PageTemplate(id="all", frames=[frame], onPage=on_page)])
    styles = getSampleStyleSheet()
    h1 = ParagraphStyle("H1", parent=styles["Heading1"], fontName="Helvetica-Bold", fontSize=22, leading=26, textColor=colors.HexColor(NAVY), spaceAfter=8)
    h2 = ParagraphStyle("H2", parent=styles["Heading2"], fontName="Helvetica-Bold", fontSize=13, leading=16, textColor=colors.HexColor(BLUE), spaceBefore=8, spaceAfter=6)
    body = ParagraphStyle("Body", parent=styles["BodyText"], fontName="Helvetica", fontSize=9, leading=13, alignment=TA_JUSTIFY)
    small = ParagraphStyle("Small", parent=body, fontSize=7.5, leading=10)
    white = ParagraphStyle("White", parent=body, textColor=colors.white, alignment=TA_CENTER, fontName="Helvetica-Bold")
    story = [Spacer(1, 12*mm), Paragraph(title, h1), Paragraph(client.get("company_name", ""), ParagraphStyle("company", parent=h1, fontSize=17, textColor=colors.HexColor(COPPER))),
             Paragraph(f"P.IVA/CF: {display_vat_cf(client.get('vat_cf',''))} | {client.get('city','')} {client.get('province','')}", body), Spacer(1, 8*mm)]
    score = analysis.get("score", 0); rating = analysis.get("rating", "N/D")
    cards = Table([[Paragraph(f"SCORE<br/><font size='18'>{score:.0f}/100</font>", white), Paragraph(f"RATING<br/><font size='12'>{rating}</font>", white), Paragraph(f"DATA<br/><font size='12'>{it_date()}</font>", white)]], colWidths=[58*mm]*3, rowHeights=[24*mm])
    cards.setStyle(TableStyle([("BACKGROUND",(0,0),(0,0),colors.HexColor(BLUE)),("BACKGROUND",(1,0),(1,0),colors.HexColor(NAVY)),("BACKGROUND",(2,0),(2,0),colors.HexColor(COPPER)),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("BOX",(0,0),(-1,-1),0.5,colors.white)]))
    story += [cards, Spacer(1, 7*mm), Paragraph("Sintesi esecutiva", h2), Paragraph(analysis.get("narrative", ""), body)]
    if analysis.get("module") == "Centrale Rischi":
        m = analysis.get("metrics", {})
        rows = [["Indicatore", "Valore"], ["Accordato", euro(m.get("accordato"))], ["Utilizzato", euro(m.get("utilizzato"))], ["Margine", euro(m.get("margine"))], ["Utilizzo", pct(m.get("utilizzo_pct"))], ["Sconfini", euro(m.get("sconfini"))], ["Scaduti", euro(m.get("scaduti"))], ["Sofferenze", euro(m.get("sofferenze"))], ["Garanzie", euro(m.get("garanzie"))]]
    elif analysis.get("module") == "Bilancio e KPI":
        rows = [["KPI", "Valore"]] + [[k, euro(v) if k=="PFN" else f"{v:.2f}"] for k,v in analysis.get("kpi", {}).items()]
    elif analysis.get("module") == "Analisi CC/Flussi":
        m = analysis.get("metrics", {})
        rows = [["Indicatore", "Valore"], ["Entrate", euro(m.get("entrate"))], ["Uscite", euro(m.get("uscite"))], ["Saldo flussi", euro(m.get("saldo_flussi"))], ["Movimenti", str(m.get("movimenti",0))], ["Mesi", str(m.get("mesi",0))]]
    else:
        rows = [["Indicatore", "Valore"], ["Score integrato", f"{score:.1f}/100"], ["PD stimata", pct(analysis.get("pd_est"))], ["Finanziamento indicativo", euro(analysis.get("max_financing"))], ["Servizio debito annuo indicativo", euro(analysis.get("debt_service"))]]
    t = Table(rows, colWidths=[90*mm, 80*mm], repeatRows=1)
    t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor(NAVY)),("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTNAME",(0,1),(-1,-1),"Helvetica"),("FONTSIZE",(0,0),(-1,-1),8),("GRID",(0,0),(-1,-1),0.3,colors.HexColor("#C9D3DE")),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor(LIGHT)]),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("LEFTPADDING",(0,0),(-1,-1),6),("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5)]))
    story += [Spacer(1, 6*mm), Paragraph("Indicatori principali", h2), t]
    story += [Paragraph("Alert e fattori di rischio", h2)]
    for x in analysis.get("alerts", []): story.append(Paragraph(f"- {x}", body))
    story += [Paragraph("Azioni consigliate", h2)]
    for x in analysis.get("actions", []): story.append(Paragraph(f"- {x}", body))
    if analysis.get("banks"):
        story += [PageBreak(), Paragraph("Intermediari riconosciuti", h2)]
        for b in analysis["banks"]: story.append(Paragraph(f"- {b}", small))
    story += [Spacer(1, 10*mm), HRFlowable(width="100%", thickness=0.5, color=colors.HexColor(COPPER)), Spacer(1, 3*mm),
              Paragraph("Avvertenza metodologica", h2), Paragraph("Il documento e un supporto consulenziale basato sui dati estratti automaticamente e su eventuali integrazioni manuali. Non costituisce rating ufficiale, delibera bancaria, attestazione MCC o garanzia di finanziamento. Ogni dato deve essere verificato sui documenti originali.", small)]
    doc.build(story)
    return out.getvalue()


def save_analysis(client_id: int, analysis_type: str, title: str, data: Dict[str, Any], source_ids: List[int]) -> Tuple[int, Path]:
    client = get_client(client_id)
    if not client: raise ValueError("Cliente non trovato")
    pdf = pdf_report(client, data, title)
    folder = client_folder(client) / "report"
    stamp = datetime.now().strftime("%d-%m-%Y_%H%M%S")
    path = folder / f"{safe_name(client['company_name']).upper()}_{safe_name(analysis_type).upper()}_{stamp}.pdf"
    path.write_bytes(pdf)
    with db() as conn:
        cur = conn.execute("""INSERT INTO analyses(client_id,analysis_type,title,score,rating,period,source_document_ids,data_json,report_path,created_at) VALUES(?,?,?,?,?,?,?,?,?,?)""",
                           (client_id, analysis_type, title, data.get("score"), data.get("rating"), data.get("period", ""), json.dumps(source_ids), json.dumps(json_safe(data), ensure_ascii=False), str(path), now_iso()))
        return int(cur.lastrowid), path


def pdf_iframe(data: bytes, height: int = 780) -> None:
    b64 = base64.b64encode(data).decode()
    components.html(f'<iframe src="data:application/pdf;base64,{b64}" width="100%" height="{height}" style="border:1px solid #d9e0e7;border-radius:8px"></iframe>', height=height+10)

# -----------------------------------------------------------------------------
# INTERFACCIA
# -----------------------------------------------------------------------------
CSS = f"""
<style>
:root{{--navy:{NAVY};--blue:{BLUE};--copper:{COPPER};--light:{LIGHT};}}
.stApp {{background: linear-gradient(180deg,#F7F9FB 0%,#EEF3F7 100%);}}
[data-testid="stSidebar"] {{background:linear-gradient(180deg,{NAVY} 0%,{NAVY_2} 100%);}}
[data-testid="stSidebar"] * {{color:white;}}
.block-container {{padding-top:1.4rem; padding-bottom:3rem; max-width:1500px;}}
h1,h2,h3 {{color:{NAVY}; letter-spacing:-.02em;}}
.fp-head {{background:linear-gradient(110deg,{NAVY} 0%,{NAVY_2} 72%,{COPPER} 72%);padding:25px 28px;border-radius:14px;color:white;margin-bottom:18px;box-shadow:0 10px 28px rgba(7,26,43,.16)}}
.fp-head h1 {{color:white;margin:0;font-size:30px}} .fp-head p{{margin:5px 0 0;color:#DCE7F0}}
.fp-card {{background:white;border:1px solid #DDE5EC;border-radius:13px;padding:17px;box-shadow:0 5px 18px rgba(7,26,43,.07);height:100%}}
.fp-kpi {{font-size:26px;font-weight:800;color:{NAVY};margin-top:4px}} .fp-label{{font-size:11px;color:{GRAY};text-transform:uppercase;letter-spacing:.08em;font-weight:700}}
.fp-badge {{display:inline-block;padding:5px 10px;border-radius:999px;background:#EDF4F8;color:{BLUE};font-weight:700;font-size:12px}}
.stButton>button {{border-radius:8px;font-weight:700;border:0;background:{COPPER};color:white;}}
.stButton>button:hover {{background:{NAVY};color:white;}}
[data-testid="stMetric"] {{background:white;border:1px solid #DDE5EC;padding:12px;border-radius:12px;box-shadow:0 3px 12px rgba(7,26,43,.05)}}
</style>
"""


def header(title: str, subtitle: str) -> None:
    st.markdown(f'<div class="fp-head"><h1>{title}</h1><p>{subtitle}</p></div>', unsafe_allow_html=True)


def sidebar() -> str:
    st.sidebar.markdown(f"## FINANCE<span style='color:{COPPER_2}'>PLUS</span>", unsafe_allow_html=True)
    st.sidebar.caption(f"{APP_NAME} · v{APP_VERSION}")
    options = ["Dashboard", "Cliente 360", "Documenti", "Analisi CR", "Bilancio & KPI", "Analisi CC/Flussi", "Valutazione Integrata", "Report e Archivio", "Backup & Impostazioni"]
    current = st.session_state.get("nav_page", "Dashboard")
    if current not in options: current = "Dashboard"
    menu = st.sidebar.radio("Navigazione", options, index=options.index(current), key="nav_radio")
    st.session_state["nav_page"] = menu
    st.sidebar.markdown("---")
    st.sidebar.caption("Motore consulenziale locale · SQLite · PDF professionali")
    st.sidebar.markdown(f"**{SITE}**")
    return menu


def client_selector(key: str) -> Optional[int]:
    clients = get_clients()
    if clients.empty:
        st.warning("Creare prima un cliente in Cliente 360.")
        return None
    labels = {f"{r.company_name} | {display_vat_cf(r.vat_cf) or 'senza P.IVA/CF'}": int(r.id) for r in clients.itertuples()}
    selected = st.selectbox("Cliente", list(labels), key=key)
    return labels[selected]


def page_dashboard() -> None:
    header("Dashboard CR Value", "Controllo centralizzato di clienti, documenti, analisi e report creditizi")
    clients = query_df("SELECT COUNT(*) n FROM clients").iloc[0,0]
    docs = query_df("SELECT COUNT(*) n FROM documents").iloc[0,0]
    analyses = query_df("SELECT COUNT(*) n FROM analyses").iloc[0,0]
    avg = query_df("SELECT AVG(score) n FROM analyses WHERE score IS NOT NULL").iloc[0,0]
    cols = st.columns(4)
    for col, label, value in zip(cols, ["Clienti", "Documenti", "Analisi", "Score medio"], [clients, docs, analyses, f"{(avg or 0):.0f}/100"]):
        col.markdown(f'<div class="fp-card"><div class="fp-label">{label}</div><div class="fp-kpi">{value}</div></div>', unsafe_allow_html=True)
    st.markdown("### Ultime analisi")
    df = query_df("""SELECT a.created_at,c.company_name,a.analysis_type,a.score,a.rating,a.report_path FROM analyses a JOIN clients c ON c.id=a.client_id ORDER BY a.created_at DESC LIMIT 12""")
    if df.empty: st.info("Nessuna analisi salvata.")
    else:
        df["Data"] = df["created_at"].map(it_date)
        st.dataframe(df[["Data","company_name","analysis_type","score","rating"]].rename(columns={"company_name":"Cliente","analysis_type":"Modulo","score":"Score","rating":"Rating"}), use_container_width=True, hide_index=True)
    st.markdown("### Flusso operativo consigliato")
    st.markdown("**1. Cliente 360** → **2. Documenti** → **3. Analisi CR / Bilancio / Flussi** → **4. Valutazione integrata** → **5. Report PDF e archivio**")


def page_clients() -> None:
    header("Cliente 360", "Anagrafica cliente con P.IVA/CF facoltativo e fascicolo documentale")
    tab1, tab2 = st.tabs(["Nuovo / modifica cliente", "Elenco clienti"])
    with tab1:
        uploaded = st.file_uploader("Carica visura o report per precompilare (qualsiasi formato)", type=None, key="client_doc")
        parsed = {}
        if uploaded and st.button("Estrai anagrafica", key="extract_client"):
            ext = DocumentExtractor().extract(uploaded.name, uploaded.getvalue())
            parsed = extract_company(ext.text); st.session_state["parsed_client"] = parsed
        parsed = st.session_state.get("parsed_client", {})
        with st.form("client_form"):
            c1,c2 = st.columns(2)
            company = c1.text_input("Denominazione", parsed.get("company_name", ""))
            vat = c2.text_input("P.IVA / Codice fiscale", parsed.get("vat_cf", ""))
            legal = c1.text_input("Forma giuridica")
            ateco = c2.text_input("Codice ATECO", parsed.get("ateco", ""))
            address = c1.text_input("Indirizzo", parsed.get("address", ""))
            city = c2.text_input("Comune", parsed.get("city", ""))
            province = c1.text_input("Provincia", parsed.get("province", ""))
            pec = c2.text_input("PEC", parsed.get("pec", ""))
            administrator = c1.text_input("Amministratore", parsed.get("administrator", ""))
            admin_cf = c2.text_input("C.F. amministratore", parsed.get("admin_cf", ""))
            responsible = c1.text_input("Responsabile pratica")
            activity = c2.text_input("Attivita")
            notes = st.text_area("Note")
            submit = st.form_submit_button("Salva cliente", use_container_width=True)
        if submit:
            try:
                cid, created = save_client(locals())
                st.success("Cliente creato." if created else "Cliente aggiornato senza creare duplicati.")
                st.session_state.pop("parsed_client", None)
                st.session_state["nav_page"] = "Cliente 360"
            except Exception as exc: st.error(str(exc))
    with tab2:
        df = get_clients()
        if df.empty: st.info("Archivio vuoto.")
        else:
            search = st.text_input("Cerca cliente")
            if search:
                mask = df.astype(str).apply(lambda col: col.str.contains(search, case=False, na=False)).any(axis=1); df = df[mask]
            df = df.copy()
            df["vat_cf"] = df["vat_cf"].map(display_vat_cf)
            st.dataframe(df[["company_name","vat_cf","city","province","administrator","responsible","updated_at"]].rename(columns={"company_name":"Denominazione","vat_cf":"P.IVA/CF","city":"Comune","province":"Prov.","administrator":"Amministratore","responsible":"Responsabile","updated_at":"Aggiornato"}), use_container_width=True, hide_index=True)


def page_documents() -> None:
    header("Gestione documenti", "Importazione multi-formato, OCR opzionale, classificazione e anti-duplicato SHA-256")
    cid = client_selector("docs_client")
    if not cid: return
    category = st.selectbox("Categoria", DOC_CATEGORIES)
    files = st.file_uploader("Carica uno o piu documenti (qualsiasi formato)", type=None, accept_multiple_files=True, key="documents_uploader")
    file_date = st.date_input("Data documento", value=date.today())
    if files and st.button("Acquisisci documenti", use_container_width=True):
        extractor = DocumentExtractor(); results=[]
        for f in files:
            ex = extractor.extract(f.name, f.getvalue())
            did, created, path = save_document(cid, category, f.name, f.getvalue(), ex, file_date.isoformat())
            results.append((f.name, created, path, ex.warnings))
        for name, created, path, warnings in results:
            st.success(f"{name}: {'salvato' if created else 'duplicato gia presente'}")
            for w in warnings: st.warning(w)
    df = query_df("SELECT id,category,filename,file_date,created_at,file_path FROM documents WHERE client_id=? ORDER BY created_at DESC", (cid,))
    st.markdown("### Fascicolo cliente")
    if df.empty: st.info("Nessun documento.")
    else: st.dataframe(df[["id","category","filename","file_date","created_at"]].rename(columns={"category":"Categoria","filename":"File","file_date":"Data documento","created_at":"Acquisito"}), use_container_width=True, hide_index=True)


def select_document(cid: int, category_contains: str, key: str) -> Optional[Dict[str, Any]]:
    df = query_df("SELECT * FROM documents WHERE client_id=? AND category LIKE ? ORDER BY created_at DESC", (cid, f"%{category_contains}%"))
    if df.empty:
        st.info(f"Nessun documento classificato come {category_contains}.")
        return None
    labels = {f"#{r.id} - {r.filename} ({it_date(r.created_at)})": int(r.id) for r in df.itertuples()}
    chosen = st.selectbox("Documento sorgente", list(labels), key=key)
    row = df[df.id == labels[chosen]].iloc[0]
    return row.to_dict()


def analysis_result_ui(client_id: int, source_id: int, result: Dict[str, Any], analysis_type: str, title: str, state_key: str) -> None:
    st.session_state[state_key] = result
    c1,c2,c3,c4 = st.columns(4)
    c1.metric("Score", f"{result.get('score',0):.0f}/100")
    c2.metric("Rating", result.get("rating","N/D"))
    if result.get("pd_est") is not None: c3.metric("PD stimata", pct(result.get("pd_est")))
    c4.metric("Alert", len(result.get("alerts",[])))
    st.markdown(result.get("narrative", ""))
    with st.expander("Alert", expanded=True):
        for x in result.get("alerts",[]): st.write("-",x)
    with st.expander("Azioni consigliate"):
        for x in result.get("actions",[]): st.write("-",x)
    client = get_client(client_id); pdf = pdf_report(client, result, title)
    b1,b2 = st.columns(2)
    b1.download_button("Scarica anteprima PDF", pdf, file_name=f"ANTEPRIMA_{safe_name(title)}.pdf", mime="application/pdf", use_container_width=True)
    if b2.button("Salva analisi e report definitivo", use_container_width=True):
        aid,path = save_analysis(client_id, analysis_type, title, result, [source_id])
        st.success(f"Analisi #{aid} salvata: {path.name}")
    with st.expander("Anteprima PDF"):
        pdf_iframe(pdf)


def page_cr() -> None:
    header("Analisi Centrale Rischi", "Ultimo mese, 12/36 mesi, utilizzi, sconfini, scaduti, deteriorati e score CF-Credit")
    cid = client_selector("cr_client")
    if not cid: return
    doc = select_document(cid, "Centrale Rischi", "cr_doc")
    if not doc: return
    with st.expander("Correzione manuale importi", expanded=False):
        cols = st.columns(3)
        manual = {k: cols[i%3].number_input(k.replace("_"," ").title(), min_value=0.0, step=1000.0, key=f"cr_{k}") for i,k in enumerate(["accordato","utilizzato","sconfini","scaduti","sofferenze","garanzie","autoliquidanti","revoca","scadenza"])}
    if st.button("Elabora analisi CR", use_container_width=True):
        result = CRAnalyzer().analyze(doc.get("extracted_text", ""), manual)
        analysis_result_ui(cid, int(doc["id"]), result, "CR", "REPORT ANALISI CENTRALE RISCHI", "last_cr")
    elif st.session_state.get("last_cr"):
        result = st.session_state["last_cr"]
        analysis_result_ui(cid, int(doc["id"]), result, "CR", "REPORT ANALISI CENTRALE RISCHI", "last_cr")


def page_balance() -> None:
    header("Bilancio e KPI", "Marginalita, leverage, PFN/EBITDA, liquidita, patrimonializzazione e sostenibilita finanziaria")
    cid = client_selector("bal_client")
    if not cid: return
    doc = select_document(cid, "Bilancio", "bal_doc")
    if not doc: return
    with st.expander("Integrazione manuale dati", expanded=False):
        keys = list(BalanceAnalyzer.LABELS)
        cols = st.columns(3)
        manual = {k: cols[i%3].number_input(k.replace("_"," ").title(), step=1000.0, key=f"bal_{k}") for i,k in enumerate(keys)}
    if st.button("Elabora bilancio e KPI", use_container_width=True):
        result = BalanceAnalyzer().analyze(doc.get("extracted_text", ""), manual)
        analysis_result_ui(cid, int(doc["id"]), result, "BILANCIO", "REPORT BILANCIO E KPI", "last_bal")
    elif st.session_state.get("last_bal"):
        analysis_result_ui(cid, int(doc["id"]), st.session_state["last_bal"], "BILANCIO", "REPORT BILANCIO E KPI", "last_bal")


def page_cashflow() -> None:
    header("Analisi CC / Flussi", "Entrate, uscite, saldo dei flussi, ricorrenze e coerenza con il fatturato")
    cid = client_selector("cc_client")
    if not cid: return
    doc = select_document(cid, "Estratto conto", "cc_doc")
    if not doc: return
    if st.button("Elabora flussi", use_container_width=True):
        path = Path(doc["file_path"]); ex = DocumentExtractor().extract(doc["filename"], path.read_bytes())
        result = CashFlowAnalyzer().analyze(ex)
        analysis_result_ui(cid, int(doc["id"]), result, "CONTO CORRENTE", "REPORT ANALISI CONTO CORRENTE E FLUSSI", "last_cc")
    elif st.session_state.get("last_cc"):
        analysis_result_ui(cid, int(doc["id"]), st.session_state["last_cc"], "CONTO CORRENTE", "REPORT ANALISI CONTO CORRENTE E FLUSSI", "last_cc")


def latest_analysis(cid: int, typ: str) -> Optional[Dict[str, Any]]:
    with db() as conn:
        row = conn.execute("SELECT data_json FROM analyses WHERE client_id=? AND analysis_type=? ORDER BY created_at DESC LIMIT 1", (cid,typ)).fetchone()
    return json.loads(row["data_json"]) if row else None


def page_integrated() -> None:
    header("Valutazione Integrata", "Sintesi ponderata di Centrale Rischi, bilancio e flussi bancari")
    cid = client_selector("int_client")
    if not cid: return
    cr = latest_analysis(cid,"CR"); bal = latest_analysis(cid,"BILANCIO"); cc = latest_analysis(cid,"CONTO CORRENTE")
    st.write("Moduli disponibili:", "CR" if cr else "-", "| Bilancio" if bal else "| -", "| Flussi" if cc else "| -")
    result = integrated_score(cr,bal,cc)
    result.update({"module":"Valutazione Integrata","narrative":f"Score integrato {result['score']:.0f}/100, rating {result['rating']}, PD consulenziale {pct(result['pd_est'])}. Capacita di nuovo finanziamento indicativa {euro(result['max_financing'])}." ,
                   "actions":["Validare la stima con piano finanziario e DSCR prospettico.","Confrontare durata e rata con la generazione di cassa normalizzata.","Preparare dossier banca con motivazione dell'investimento e fonti di rimborso."]})
    c1,c2,c3,c4 = st.columns(4); c1.metric("Score",f"{result['score']:.0f}/100"); c2.metric("Rating",result["rating"]); c3.metric("PD",pct(result["pd_est"])); c4.metric("Finanziabile indicativo",euro(result["max_financing"]))
    client=get_client(cid); pdf=pdf_report(client,result,"DOSSIER VALUTAZIONE CREDITIZIA INTEGRATA")
    st.download_button("Scarica anteprima dossier",pdf,file_name=f"{safe_name(client['company_name'])}_DOSSIER_INTEGRATO.pdf",mime="application/pdf",use_container_width=True)
    if st.button("Salva dossier integrato",use_container_width=True):
        aid,path=save_analysis(cid,"INTEGRATA","DOSSIER VALUTAZIONE CREDITIZIA INTEGRATA",result,[]); st.success(f"Dossier #{aid} salvato: {path.name}")
    with st.expander("Anteprima dossier"): pdf_iframe(pdf)


def page_reports() -> None:
    header("Report e Archivio", "Ricerca, anteprima, download e storico completo per cliente")
    df = query_df("""SELECT a.id,a.created_at,c.company_name,c.vat_cf,a.analysis_type,a.title,a.score,a.rating,a.report_path FROM analyses a JOIN clients c ON c.id=a.client_id ORDER BY a.created_at DESC""")
    if df.empty: st.info("Nessun report."); return
    search = st.text_input("Cerca per cliente, P.IVA, modulo o rating")
    if search:
        mask=df.astype(str).apply(lambda col:col.str.contains(search,case=False,na=False)).any(axis=1);df=df[mask]
    st.dataframe(df[["id","created_at","company_name","analysis_type","score","rating"]].rename(columns={"created_at":"Data","company_name":"Cliente","analysis_type":"Modulo","score":"Score","rating":"Rating"}),use_container_width=True,hide_index=True)
    ids=df.id.astype(int).tolist(); selected=st.selectbox("Apri report",ids,format_func=lambda x:f"#{x} - {df[df.id==x].iloc[0].company_name} - {df[df.id==x].iloc[0].analysis_type}")
    row=df[df.id==selected].iloc[0];path=Path(row.report_path)
    if path.exists():
        data=path.read_bytes(); st.download_button("Scarica PDF",data,file_name=path.name,mime="application/pdf",use_container_width=True)
        with st.expander("Anteprima",expanded=True): pdf_iframe(data)
    else: st.error("File PDF non trovato nel percorso archivio.")


def backup_zip() -> bytes:
    ensure_dirs(); out=io.BytesIO()
    with zipfile.ZipFile(out,"w",zipfile.ZIP_DEFLATED) as z:
        for p in DATA_DIR.rglob("*"):
            if p.is_file() and p != DB_PATH.with_suffix(".zip"):
                z.write(p,p.relative_to(DATA_DIR))
    return out.getvalue()


def page_settings() -> None:
    header("Backup e Impostazioni", "Protezione dati, esportazione archivio e informazioni tecniche")
    st.markdown("### Backup completo")
    st.write("Il backup comprende database SQLite, documenti originali e report PDF.")
    data=backup_zip(); st.download_button("Scarica backup ZIP",data,file_name=f"CR_VALUE_BACKUP_{datetime.now():%d-%m-%Y_%H%M}.zip",mime="application/zip",use_container_width=True)
    st.markdown("### Percorsi")
    st.code(f"Archivio: {DATA_DIR}\nDatabase: {DB_PATH}\nClienti: {CLIENTS_DIR}")
    st.markdown("### Requisiti")
    st.code("pip install streamlit pandas openpyxl pymupdf reportlab pillow python-docx pytesseract matplotlib")
    st.info("Per PDF scansiti installare anche Tesseract OCR nel sistema operativo. Per uso multiutente o cloud e opportuno sostituire SQLite con PostgreSQL e aggiungere autenticazione, cifratura e controllo ruoli.")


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
    st.set_page_config(page_title=APP_NAME,page_icon="📊",layout="wide",initial_sidebar_state="expanded")
    if not require_access_password(): return
    ensure_dirs(); init_db(); st.markdown(CSS,unsafe_allow_html=True)
    page=sidebar()
    pages={"Dashboard":page_dashboard,"Cliente 360":page_clients,"Documenti":page_documents,"Analisi CR":page_cr,"Bilancio & KPI":page_balance,"Analisi CC/Flussi":page_cashflow,"Valutazione Integrata":page_integrated,"Report e Archivio":page_reports,"Backup & Impostazioni":page_settings}
    pages[page]()


if __name__ == "__main__":
    main()
