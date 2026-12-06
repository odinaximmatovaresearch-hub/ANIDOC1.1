"""
OncoResearch AI Co-Pilot Platform
=================================
Single-file Streamlit application for preclinical / translational oncology research.

Modules
-------
 0. Authentication + isolated multi-user SQLite workspace (bcrypt, session_state)
 1. Research Workspace: calculation engine (IC50/EC50 4PL fit, HED, docking) + strict AI peer reviewer
 2. 3D Molecular & Structural Viewer (3Dmol.js, RCSB fetch / upload, pocket analysis)
 3. AI Co-Pilot chat (per-case persistent history; Claude API if a key is supplied, local expert engine otherwise)
 4. Cases & History manager (per-case timeline of experiments, calculations, critiques, notes, chats)
 5. Publication-ready exporters (Word / PDF / Excel)

Run:   streamlit run app.py
IMPORTANT: Research decision-support only. Not a medical device. Do not enter identifiable patient data.
"""
from __future__ import annotations

import base64
import datetime as dt
import hashlib
import html
import io
import json
import math
import os
import re
import sqlite3
import urllib.request
from collections import Counter
from contextlib import contextmanager
from typing import Any
from xml.sax.saxutils import escape as xml_escape

import altair as alt
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
import streamlit as st  # noqa: E402
import streamlit.components.v1 as components  # noqa: E402
from scipy import stats as sp_stats  # noqa: E402
from scipy.optimize import curve_fit  # noqa: E402

import sys  # noqa: E402
import time  # noqa: E402

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core.database import connect as core_connect, migrate as core_migrate  # noqa: E402
from core.authentication import authenticate as core_authenticate, register_user as core_register_user  # noqa: E402
from core.exceptions import OncoError  # noqa: E402
from core.logging import get_logger  # noqa: E402
from core.exceptions import SecurityError  # noqa: E402
from core.security import password_backend_name, validate_upload  # noqa: E402
from core.session import evaluate as session_evaluate, load_policy as load_session_policy  # noqa: E402
from database.repositories.analyses import AnalysisRepository, AuditRepository, DatasetRepository  # noqa: E402
from modules.dose_response.adapter import to_ui_result  # noqa: E402
from modules.dose_response.model import fit_four_pl  # noqa: E402
from modules.hed import hed as HEDM  # noqa: E402
from modules.docking_evaluator.evaluator import evaluate_docking_scores, parse_docking_csv, to_ui_result as docking_to_ui  # noqa: E402
from modules.validation_center import runner as VC  # noqa: E402
from modules.ai_reviewer.reviewer import (  # noqa: E402
    evidence_to_str, experiment_subset, extract_calc_facts, review_experiment, to_legacy_review, verify_quotes, review_to_text as structured_review_to_text)
from database.repositories.reviews import ReviewDecisionRepository  # noqa: E402
from services.analysis_service import (  # noqa: E402
    STATISTICAL_TESTS, compare_with_stored, flatten_scalars, make_stat_dataset, rerun_statistical, run_statistical_test)

# python-docx
from docx import Document  # noqa: E402
from docx.enum.table import WD_TABLE_ALIGNMENT  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Inches, Pt, RGBColor  # noqa: E402

# ReportLab
from reportlab.lib import colors as rl_colors  # noqa: E402
from reportlab.lib.enums import TA_CENTER  # noqa: E402
from reportlab.lib.pagesizes import A4  # noqa: E402
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet  # noqa: E402
from reportlab.lib.units import mm  # noqa: E402
from reportlab.lib.utils import ImageReader  # noqa: E402
from reportlab.platypus import (  # noqa: E402
    Image as RLImage,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# ---------------------------------------------------------------------------
# Global configuration
# ---------------------------------------------------------------------------
APP_NAME = "OncoResearch AI Co-Pilot Platform"
APP_VERSION = "1.0.0"
DB_PATH = os.environ.get("ONCO_DB_PATH", "research_platform.db")
LLM_MODEL = os.environ.get("ONCO_LLM_MODEL", "claude-sonnet-5-5")
MAX_FAILED_LOGINS = 5
LOCKOUT_MINUTES = 10
MAX_STRUCTURE_BYTES = 15 * 1024 * 1024

DISCLAIMER = (
    "Research decision-support output only. This platform is not a medical device and does not provide "
    "clinical advice. All calculations are screening-level estimates that must be verified against primary "
    "literature, current prescribing information, institutional safety review and ethics approval before use."
)

CANCER_TYPES = [
    "Breast cancer", "Non-small cell lung cancer (NSCLC)", "Small cell lung cancer (SCLC)", "Colorectal cancer",
    "Pancreatic ductal adenocarcinoma", "Prostate cancer", "Hepatocellular carcinoma", "Gastric cancer",
    "Ovarian cancer", "Cervical cancer", "Endometrial cancer", "Glioblastoma", "Melanoma", "Renal cell carcinoma",
    "Bladder / urothelial cancer", "Head and neck squamous cell carcinoma", "Esophageal cancer",
    "Acute myeloid leukemia (AML)", "Chronic myeloid leukemia (CML)", "Acute lymphoblastic leukemia (ALL)",
    "Multiple myeloma", "Diffuse large B-cell lymphoma", "Hodgkin lymphoma", "Thyroid cancer", "Osteosarcoma",
    "Neuroblastoma", "Soft tissue sarcoma", "Cholangiocarcinoma", "Mesothelioma", "Other / pan-cancer",
]
STUDY_TYPES = ["In vitro", "In vivo", "Molecular docking", "Patient-derived model", "Clinical correlative"]
CASE_TYPES = ["Research project", "Preclinical trial", "Cell-line study", "Computational study",
              "Patient case (de-identified)"]
CASE_STATUS = ["Active", "On hold", "Completed", "Archived"]
NOTE_TYPES = ["General", "Observation", "Result", "Decision", "Protocol deviation", "Adverse event",
              "Literature", "Structural analysis"]

# HED conversion constants and logic live in modules/hed (the platform ships NO dose limits; references are user-supplied with a source).

SEVERITY_ORDER = {"GREEN": 0, "AMBER": 1, "RED": 2}


# ---------------------------------------------------------------------------
# Generic helpers
# ---------------------------------------------------------------------------
def utcnow() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M:%S")


def _json_default(o: Any):
    if isinstance(o, (np.integer,)):
        return int(o)
    if isinstance(o, (np.floating,)):
        v = float(o)
        return None if (math.isnan(v) or math.isinf(v)) else v
    if isinstance(o, np.ndarray):
        return o.tolist()
    if isinstance(o, (dt.date, dt.datetime)):
        return o.isoformat()
    return str(o)


def jdump(obj: Any) -> str:
    return json.dumps(_scrub(obj), default=_json_default, ensure_ascii=False)


def _scrub(o: Any):
    """Replace NaN/inf with None recursively so JSON is always valid."""
    if isinstance(o, dict):
        return {k: _scrub(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)):
        return [_scrub(v) for v in o]
    if isinstance(o, (float, np.floating)):
        v = float(o)
        return None if (math.isnan(v) or math.isinf(v)) else v
    return o


def jload(s: str | None, default: Any = None) -> Any:
    if not s:
        return default
    try:
        return json.loads(s)
    except (ValueError, TypeError):
        return default


def esc(s: Any) -> str:
    return html.escape("" if s is None else str(s), quote=True)


def fnum(x: Any, nd: int = 3, unit: str = "") -> str:
    """Format number with significant digits; em dash for missing."""
    try:
        if x is None or (isinstance(x, float) and (math.isnan(x) or math.isinf(x))):
            return "—"
        v = float(x)
    except (TypeError, ValueError):
        return "—"
    s = f"{v:.{nd}g}"
    return f"{s} {unit}".strip()


_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def clean_text(s: Any) -> str:
    return _CTRL_RE.sub("", "" if s is None else str(s))


def strip_md(text: str) -> str:
    """Lightweight markdown -> plain text for DOCX/PDF/XLSX export."""
    t = clean_text(text)
    t = re.sub(r"```[a-zA-Z]*\n?", "", t)
    t = re.sub(r"^\s{0,3}#{1,6}\s*", "", t, flags=re.M)
    t = re.sub(r"\*\*(.+?)\*\*", r"\1", t)
    t = re.sub(r"__(.+?)__", r"\1", t)
    t = re.sub(r"(?<!\w)\*(?!\s)(.+?)(?<!\s)\*(?!\w)", r"\1", t)
    t = re.sub(r"`([^`]+)`", r"\1", t)
    t = re.sub(r"^\s*[-*]\s+", "• ", t, flags=re.M)
    return t.strip()


def worst_level(levels: list[str]) -> str:
    best = "GREEN"
    for lv in levels:
        if SEVERITY_ORDER.get(lv, 0) > SEVERITY_ORDER[best]:
            best = lv
    return best


def level_label(level: str) -> str:
    return {"RED": "CRITICAL", "AMBER": "CAUTION", "GREEN": "NO FLAG RAISED"}.get(level, level)


# ---------------------------------------------------------------------------
# Theme / CSS
# ---------------------------------------------------------------------------
THEMES = {
    "light": dict(bg="#f3f7fa", surface="#ffffff", surface2="#eef4f8", text="#0f2233", muted="#5b6f82",
                  border="#d8e2ea", accent="#0d9488", accent2="#2563eb", sidebar="#0b2236", shadow="rgba(15,34,51,.08)"),
    "dark": dict(bg="#08121c", surface="#0f1f2e", surface2="#142a3d", text="#e7eff6", muted="#8fa5b8",
                 border="#223a50", accent="#2dd4bf", accent2="#60a5fa", sidebar="#050d15", shadow="rgba(0,0,0,.45)"),
}

_STATIC_CSS = """
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
html, body, .stApp, button, input, textarea, select { font-family: 'Inter', -apple-system, 'Segoe UI', Roboto, sans-serif !important; }
.stApp { background: var(--bg); color: var(--text); }
#MainMenu, footer { visibility: hidden; }
.block-container { padding-top: 1.4rem; padding-bottom: 3rem; max-width: 1280px; }
h1, h2, h3, h4, h5, .stMarkdown, .stMarkdown p, .stMarkdown li, label, .stCaption, [data-testid="stWidgetLabel"] p { color: var(--text); }
h1, h2, h3 { letter-spacing: -0.01em; font-weight: 650; }
.stCaption, [data-testid="stCaptionContainer"] { color: var(--muted) !important; }
section[data-testid="stSidebar"] { background: var(--sidebar); }
section[data-testid="stSidebar"] * { color: #dbe8f2; }
section[data-testid="stSidebar"] input, section[data-testid="stSidebar"] textarea { color: #0f2233 !important; }
section[data-testid="stSidebar"] [data-baseweb="select"] * { color: #0f2233 !important; }
section[data-testid="stSidebar"] hr { border-color: rgba(255,255,255,.12); }
.stTabs [data-baseweb="tab-list"] { gap: 4px; border-bottom: 1px solid var(--border); }
.stTabs [data-baseweb="tab"] { height: 46px; padding: 0 16px; border-radius: 10px 10px 0 0; color: var(--muted); font-weight: 600; background: transparent; }
.stTabs [aria-selected="true"] { color: var(--accent) !important; background: var(--surface); border: 1px solid var(--border); border-bottom: 2px solid var(--accent); }
.stTabs [data-baseweb="tab-highlight"] { background-color: var(--accent) !important; }
div[data-testid="stVerticalBlockBorderWrapper"] { background: var(--surface); border-color: var(--border) !important; border-radius: 14px; box-shadow: 0 1px 3px var(--shadow); }
.stButton > button, .stDownloadButton > button, div[data-testid="stFormSubmitButton"] > button {
  border-radius: 10px; font-weight: 600; border: 1px solid var(--border); background: var(--surface); color: var(--text); transition: all .15s ease; }
.stButton > button:hover, .stDownloadButton > button:hover, div[data-testid="stFormSubmitButton"] > button:hover { border-color: var(--accent); color: var(--accent); transform: translateY(-1px); }
.stButton > button[kind="primary"], div[data-testid="stFormSubmitButton"] > button[kind="primary"], .stDownloadButton > button[kind="primary"] {
  background: linear-gradient(135deg, var(--accent), var(--accent2)); color: #fff !important; border: none; }
.stButton > button[kind="primary"]:hover, div[data-testid="stFormSubmitButton"] > button[kind="primary"]:hover { color: #fff !important; filter: brightness(1.07); }
div[data-baseweb="input"] > div, div[data-baseweb="textarea"] > div, div[data-baseweb="select"] > div, div[data-baseweb="base-input"] {
  background: var(--surface) !important; border-color: var(--border) !important; border-radius: 10px !important; }
div[data-baseweb="input"] input, div[data-baseweb="textarea"] textarea, div[data-baseweb="select"] input, div[data-baseweb="select"] span { color: var(--text) !important; -webkit-text-fill-color: var(--text) !important; }
div[data-baseweb="popover"] li, div[data-baseweb="popover"] ul { background: var(--surface) !important; color: var(--text) !important; }
[data-testid="stExpander"] { border: 1px solid var(--border); border-radius: 12px; background: var(--surface); }
[data-testid="stExpander"] summary, [data-testid="stExpander"] summary p { color: var(--text) !important; }
[data-testid="stChatMessage"] { background: var(--surface); border: 1px solid var(--border); border-radius: 14px; padding: 12px 16px; }
[data-testid="stChatMessage"] p, [data-testid="stChatMessage"] li { color: var(--text); }

.onco-hero { background: linear-gradient(120deg, #0b2236 0%, #0d4a5a 55%, #0d9488 100%); color: #fff; padding: 22px 28px; border-radius: 18px;
  margin-bottom: 18px; box-shadow: 0 8px 28px rgba(13,74,90,.28); display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; }
.onco-hero h1 { color: #fff !important; margin: 0; font-size: 1.65rem; }
.onco-hero p { color: #c5e6ea !important; margin: 4px 0 0 0; font-size: .92rem; }
.onco-chip { display: inline-block; background: rgba(255,255,255,.14); border: 1px solid rgba(255,255,255,.28); color: #fff; padding: 5px 12px; border-radius: 999px; font-size: .8rem; font-weight: 600; }
.mcard { background: var(--surface); border: 1px solid var(--border); border-left: 5px solid var(--accent); border-radius: 12px; padding: 12px 16px; box-shadow: 0 1px 3px var(--shadow); height: 100%; }
.mcard .lbl { color: var(--muted); font-size: .72rem; text-transform: uppercase; letter-spacing: .06em; font-weight: 600; }
.mcard .val { color: var(--text); font-size: 1.45rem; font-weight: 700; margin-top: 2px; line-height: 1.2; word-break: break-word; }
.mcard .sub { color: var(--muted); font-size: .78rem; margin-top: 2px; }
.mcard.RED { border-left-color: #dc2626; } .mcard.AMBER { border-left-color: #d97706; } .mcard.GREEN { border-left-color: #059669; }
.badge { display: inline-block; padding: 2px 10px; border-radius: 999px; font-size: .72rem; font-weight: 700; letter-spacing: .03em; color: #fff; }
.badge.RED, .badge.CRITICAL { background: #dc2626; } .badge.AMBER, .badge.MAJOR { background: #d97706; } .badge.GREEN { background: #059669; }
.badge.MINOR { background: #2563eb; } .badge.INFO, .badge.INFORMATIONAL { background: #64748b; } .badge.MODERATE { background: #7c3aed; }
.evidence { border-left: 3px solid var(--border); margin: 6px 0; padding: 4px 10px; font-size: .86rem; color: var(--text); background: var(--surface2); border-radius: 0 8px 8px 0; }
.alert { border-radius: 12px; padding: 12px 16px; margin: 8px 0; border: 1px solid; font-size: .93rem; }
.alert.RED { background: rgba(220,38,38,.10); border-color: #dc2626; color: var(--text); }
.alert.AMBER { background: rgba(217,119,6,.10); border-color: #d97706; color: var(--text); }
.alert.GREEN { background: rgba(5,150,105,.10); border-color: #059669; color: var(--text); }
.alert.INFO { background: rgba(37,99,235,.08); border-color: #2563eb; color: var(--text); }
.finding { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 12px 16px; margin: 8px 0; }
.finding .ttl { font-weight: 650; color: var(--text); margin: 4px 0; }
.finding .why { color: var(--muted); font-size: .88rem; margin: 2px 0 6px 0; }
.finding .fix { color: var(--text); font-size: .88rem; border-top: 1px dashed var(--border); padding-top: 6px; }
.score-ring { width: 120px; height: 120px; border-radius: 50%; display: flex; align-items: center; justify-content: center; margin: auto; }
.score-ring > div { width: 92px; height: 92px; border-radius: 50%; background: var(--surface); display: flex; flex-direction: column; align-items: center; justify-content: center; }
.score-ring .n { font-size: 1.7rem; font-weight: 750; color: var(--text); line-height: 1; } .score-ring .t { font-size: .62rem; color: var(--muted); letter-spacing: .08em; }
.tl-item { border-left: 3px solid var(--accent); padding: 2px 0 2px 14px; margin: 0 0 12px 6px; }
.tl-item .meta { color: var(--muted); font-size: .76rem; } .tl-item .ttl { font-weight: 600; color: var(--text); }
.auth-card { max-width: 460px; margin: 2rem auto 0 auto; }
.footer-note { color: var(--muted); font-size: .75rem; text-align: center; margin-top: 2.2rem; }
"""


def inject_css(theme: str) -> None:
    p = THEMES.get(theme, THEMES["light"])
    root = ":root{" + ";".join(f"--{k}:{v}" for k, v in p.items()) + "}"
    st.markdown(f"<style>{root}{_STATIC_CSS}</style>", unsafe_allow_html=True)


def badge(text: str, level: str = "INFO") -> str:
    return f'<span class="badge {esc(level)}">{esc(text)}</span>'


def metric_card(label: str, value: Any, sub: str = "", level: str = "") -> str:
    return (f'<div class="mcard {esc(level)}"><div class="lbl">{esc(label)}</div>'
            f'<div class="val">{esc(value)}</div><div class="sub">{esc(sub)}</div></div>')


def alert_box(text: str, level: str = "INFO") -> str:
    icon = {"RED": "⛔", "AMBER": "⚠️", "GREEN": "✅", "INFO": "ℹ️"}.get(level, "ℹ️")
    return f'<div class="alert {esc(level)}">{icon} {esc(text)}</div>'


# ---------------------------------------------------------------------------
# DATABASE LAYER (SQLite, strict per-user isolation: every query is scoped by user_id)
# ---------------------------------------------------------------------------
SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT NOT NULL UNIQUE COLLATE NOCASE,
    full_name TEXT NOT NULL,
    email TEXT,
    institution TEXT,
    password_hash BLOB NOT NULL,
    failed_attempts INTEGER NOT NULL DEFAULT 0,
    locked_until TEXT,
    created_at TEXT NOT NULL,
    last_login TEXT
);
CREATE TABLE IF NOT EXISTS cases (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    name TEXT NOT NULL,
    case_type TEXT NOT NULL,
    cancer_type TEXT,
    status TEXT NOT NULL DEFAULT 'Active',
    summary TEXT,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS experiments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    case_id INTEGER NOT NULL REFERENCES cases(id) ON DELETE CASCADE,
    title TEXT NOT NULL,
    cancer_type TEXT,
    model_system TEXT,
    hypothesis TEXT,
    design TEXT,
    study_types TEXT,
    stats_json TEXT,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS calculations (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    case_id INTEGER NOT NULL REFERENCES cases(id) ON DELETE CASCADE,
    experiment_id INTEGER NOT NULL REFERENCES experiments(id) ON DELETE CASCADE,
    kind TEXT NOT NULL,
    label TEXT,
    inputs_json TEXT,
    results_json TEXT,
    level TEXT,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS critiques (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    case_id INTEGER NOT NULL REFERENCES cases(id) ON DELETE CASCADE,
    experiment_id INTEGER NOT NULL REFERENCES experiments(id) ON DELETE CASCADE,
    engine TEXT NOT NULL,
    score INTEGER,
    verdict TEXT,
    review_json TEXT,
    narrative TEXT,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS chat_messages (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    case_id INTEGER NOT NULL REFERENCES cases(id) ON DELETE CASCADE,
    role TEXT NOT NULL,
    content TEXT NOT NULL,
    engine TEXT,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS case_notes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    case_id INTEGER NOT NULL REFERENCES cases(id) ON DELETE CASCADE,
    note_type TEXT NOT NULL,
    title TEXT NOT NULL,
    body TEXT,
    created_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS ix_cases_user ON cases(user_id);
CREATE INDEX IF NOT EXISTS ix_exp_case ON experiments(user_id, case_id);
CREATE INDEX IF NOT EXISTS ix_calc_exp ON calculations(user_id, case_id, experiment_id);
CREATE INDEX IF NOT EXISTS ix_crit_exp ON critiques(user_id, case_id, experiment_id);
CREATE INDEX IF NOT EXISTS ix_chat_case ON chat_messages(user_id, case_id);
CREATE INDEX IF NOT EXISTS ix_notes_case ON case_notes(user_id, case_id);
"""


@contextmanager
def db():
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db() -> None:
    """Apply versioned migrations. For an existing database a verified backup is taken first (see core/database.py)."""
    core_migrate(DB_PATH, os.environ.get("ONCO_BACKUP_DIR", "backups"))


def _all(conn, sql: str, params: tuple = ()) -> list[dict]:
    return [dict(r) for r in conn.execute(sql, params).fetchall()]


def _one(conn, sql: str, params: tuple = ()) -> dict | None:
    r = conn.execute(sql, params).fetchone()
    return dict(r) if r else None


def _require_case(conn, uid: int, case_id: int) -> dict:
    row = _one(conn, "SELECT * FROM cases WHERE id=? AND user_id=?", (case_id, uid))
    if not row:
        raise PermissionError("Case not found in your workspace.")
    return row


def _require_experiment(conn, uid: int, exp_id: int) -> dict:
    row = _one(conn, "SELECT * FROM experiments WHERE id=? AND user_id=?", (exp_id, uid))
    if not row:
        raise PermissionError("Experiment not found in your workspace.")
    return row


# ---- cases -----------------------------------------------------------------
def list_cases(uid: int) -> list[dict]:
    with db() as c:
        return _all(c, "SELECT * FROM cases WHERE user_id=? ORDER BY updated_at DESC, id DESC", (uid,))


def get_case(uid: int, case_id: int) -> dict | None:
    with db() as c:
        return _one(c, "SELECT * FROM cases WHERE id=? AND user_id=?", (case_id, uid))


def create_case(uid: int, name: str, case_type: str, cancer_type: str, summary: str) -> int:
    name = clean_text(name).strip()
    if not name:
        raise ValueError("Case name is required.")
    now = utcnow()
    with db() as c:
        cur = c.execute(
            "INSERT INTO cases(user_id,name,case_type,cancer_type,status,summary,created_at,updated_at) "
            "VALUES(?,?,?,?,?,?,?,?)",
            (uid, name[:160], case_type, cancer_type, "Active", clean_text(summary)[:4000], now, now))
        return int(cur.lastrowid)


def update_case(uid: int, case_id: int, name: str, case_type: str, cancer_type: str, status: str, summary: str) -> None:
    with db() as c:
        _require_case(c, uid, case_id)
        c.execute("UPDATE cases SET name=?,case_type=?,cancer_type=?,status=?,summary=?,updated_at=? "
                  "WHERE id=? AND user_id=?",
                  (clean_text(name).strip()[:160] or "Untitled case", case_type, cancer_type, status,
                   clean_text(summary)[:4000], utcnow(), case_id, uid))


def touch_case(conn, uid: int, case_id: int) -> None:
    conn.execute("UPDATE cases SET updated_at=? WHERE id=? AND user_id=?", (utcnow(), case_id, uid))


def delete_case(uid: int, case_id: int) -> None:
    with db() as c:
        _require_case(c, uid, case_id)
        c.execute("DELETE FROM cases WHERE id=? AND user_id=?", (case_id, uid))


# ---- experiments -----------------------------------------------------------
def list_experiments(uid: int, case_id: int) -> list[dict]:
    with db() as c:
        _require_case(c, uid, case_id)
        rows = _all(c, "SELECT * FROM experiments WHERE user_id=? AND case_id=? ORDER BY id DESC", (uid, case_id))
    for r in rows:
        r["study_types"] = jload(r.get("study_types"), [])
        r["stats"] = jload(r.get("stats_json"), {})
    return rows


def get_experiment(uid: int, exp_id: int) -> dict | None:
    with db() as c:
        r = _one(c, "SELECT * FROM experiments WHERE id=? AND user_id=?", (exp_id, uid))
    if r:
        r["study_types"] = jload(r.get("study_types"), [])
        r["stats"] = jload(r.get("stats_json"), {})
    return r


def save_experiment(uid: int, case_id: int, exp_id: int | None, title: str, cancer_type: str, model_system: str,
                    hypothesis: str, design: str, study_types: list[str], stats: dict) -> int:
    title = clean_text(title).strip()
    if not title:
        raise ValueError("Research title is required.")
    now = utcnow()
    with db() as c:
        _require_case(c, uid, case_id)
        if exp_id:
            _require_experiment(c, uid, exp_id)
            c.execute("UPDATE experiments SET title=?,cancer_type=?,model_system=?,hypothesis=?,design=?,study_types=?,"
                      "stats_json=?,updated_at=? WHERE id=? AND user_id=? AND case_id=?",
                      (title[:200], cancer_type, clean_text(model_system)[:200], clean_text(hypothesis),
                       clean_text(design), jdump(study_types), jdump(stats), now, exp_id, uid, case_id))
            new_id = exp_id
        else:
            cur = c.execute("INSERT INTO experiments(user_id,case_id,title,cancer_type,model_system,hypothesis,design,"
                            "study_types,stats_json,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                            (uid, case_id, title[:200], cancer_type, clean_text(model_system)[:200],
                             clean_text(hypothesis), clean_text(design), jdump(study_types), jdump(stats), now, now))
            new_id = int(cur.lastrowid)
        touch_case(c, uid, case_id)
    return new_id


def delete_experiment(uid: int, exp_id: int) -> None:
    with db() as c:
        _require_experiment(c, uid, exp_id)
        c.execute("DELETE FROM experiments WHERE id=? AND user_id=?", (exp_id, uid))


# ---- calculations ----------------------------------------------------------
def save_calculation(uid: int, exp_id: int, kind: str, label: str, inputs: dict, results: dict) -> int:
    with db() as c:
        exp = _require_experiment(c, uid, exp_id)
        cur = c.execute("INSERT INTO calculations(user_id,case_id,experiment_id,kind,label,inputs_json,results_json,"
                        "level,created_at) VALUES(?,?,?,?,?,?,?,?,?)",
                        (uid, exp["case_id"], exp_id, kind, clean_text(label)[:200], jdump(inputs), jdump(results),
                         results.get("level", "GREEN"), utcnow()))
        touch_case(c, uid, exp["case_id"])
        return int(cur.lastrowid)


def list_calculations(uid: int, case_id: int, exp_id: int | None = None, kind: str | None = None) -> list[dict]:
    sql = "SELECT * FROM calculations WHERE user_id=? AND case_id=?"
    params: list[Any] = [uid, case_id]
    if exp_id:
        sql += " AND experiment_id=?"
        params.append(exp_id)
    if kind:
        sql += " AND kind=?"
        params.append(kind)
    sql += " ORDER BY id DESC"
    with db() as c:
        rows = _all(c, sql, tuple(params))
    for r in rows:
        r["inputs"] = jload(r.get("inputs_json"), {})
        r["results"] = jload(r.get("results_json"), {})
    return rows


# ---- critiques -------------------------------------------------------------
def save_critique(uid: int, exp_id: int, engine: str, score: int | None, verdict: str, review: dict,
                  narrative: str) -> int:
    with db() as c:
        exp = _require_experiment(c, uid, exp_id)
        cur = c.execute("INSERT INTO critiques(user_id,case_id,experiment_id,engine,score,verdict,review_json,"
                        "narrative,created_at) VALUES(?,?,?,?,?,?,?,?,?)",
                        (uid, exp["case_id"], exp_id, engine, score, verdict, jdump(review),
                         clean_text(narrative), utcnow()))
        touch_case(c, uid, exp["case_id"])
        return int(cur.lastrowid)


def list_critiques(uid: int, case_id: int, exp_id: int | None = None) -> list[dict]:
    sql = "SELECT * FROM critiques WHERE user_id=? AND case_id=?"
    params: list[Any] = [uid, case_id]
    if exp_id:
        sql += " AND experiment_id=?"
        params.append(exp_id)
    sql += " ORDER BY id DESC"
    with db() as c:
        rows = _all(c, sql, tuple(params))
    for r in rows:
        r["review"] = jload(r.get("review_json"), {})
    return rows


# ---- chat ------------------------------------------------------------------
def add_chat(uid: int, case_id: int, role: str, content: str, engine: str = "") -> None:
    with db() as c:
        _require_case(c, uid, case_id)
        c.execute("INSERT INTO chat_messages(user_id,case_id,role,content,engine,created_at) VALUES(?,?,?,?,?,?)",
                  (uid, case_id, role, clean_text(content), engine, utcnow()))


def list_chat(uid: int, case_id: int, limit: int | None = None) -> list[dict]:
    with db() as c:
        _require_case(c, uid, case_id)
        rows = _all(c, "SELECT * FROM chat_messages WHERE user_id=? AND case_id=? ORDER BY id ASC", (uid, case_id))
    return rows[-limit:] if limit else rows


def clear_chat(uid: int, case_id: int) -> None:
    with db() as c:
        _require_case(c, uid, case_id)
        c.execute("DELETE FROM chat_messages WHERE user_id=? AND case_id=?", (uid, case_id))


# ---- notes -----------------------------------------------------------------
def add_note(uid: int, case_id: int, note_type: str, title: str, body: str) -> int:
    title = clean_text(title).strip()
    if not title:
        raise ValueError("Note title is required.")
    with db() as c:
        _require_case(c, uid, case_id)
        cur = c.execute("INSERT INTO case_notes(user_id,case_id,note_type,title,body,created_at) VALUES(?,?,?,?,?,?)",
                        (uid, case_id, note_type, title[:200], clean_text(body), utcnow()))
        touch_case(c, uid, case_id)
        return int(cur.lastrowid)


def list_notes(uid: int, case_id: int) -> list[dict]:
    with db() as c:
        _require_case(c, uid, case_id)
        return _all(c, "SELECT * FROM case_notes WHERE user_id=? AND case_id=? ORDER BY id DESC", (uid, case_id))


def delete_note(uid: int, note_id: int) -> None:
    with db() as c:
        c.execute("DELETE FROM case_notes WHERE id=? AND user_id=?", (note_id, uid))


# ---- timeline --------------------------------------------------------------
def case_timeline(uid: int, case_id: int) -> list[dict]:
    """Unified, newest-first history for one case."""
    events: list[dict] = []
    exps = {e["id"]: e for e in list_experiments(uid, case_id)}
    for e in exps.values():
        events.append(dict(ts=e["created_at"], type="Experiment", title=e["title"],
                           body=f"Cancer type: {e.get('cancer_type') or '—'}\n\nHypothesis: {e.get('hypothesis') or '—'}",
                           exp_id=e["id"]))
    for c_ in list_calculations(uid, case_id):
        res = c_["results"]
        events.append(dict(ts=c_["created_at"], type="Calculation",
                           title=f"{c_['kind'].replace('_', ' ').title()}: {c_.get('label') or ''}".strip(": "),
                           body=calc_one_liner(c_["kind"], res), level=c_.get("level"), exp_id=c_["experiment_id"]))
    for k in list_critiques(uid, case_id):
        rev = k["review"]
        events.append(dict(ts=k["created_at"], type="Peer review",
                           title=f"{k['engine']} review: {k.get('verdict') or ''}",
                           body=(k.get("narrative") or rev.get("summary") or "")[:1500], score=k.get("score"),
                           exp_id=k["experiment_id"]))
    for n in list_notes(uid, case_id):
        events.append(dict(ts=n["created_at"], type="Note", title=f"[{n['note_type']}] {n['title']}",
                           body=n.get("body") or "", note_id=n["id"]))
    chats = list_chat(uid, case_id)
    for m in chats:
        if m["role"] == "user":
            events.append(dict(ts=m["created_at"], type="Chat", title="Co-Pilot question", body=m["content"][:600]))
    events.sort(key=lambda x: x["ts"], reverse=True)
    return events


# ---------------------------------------------------------------------------
# AUTHENTICATION (bcrypt + st.session_state)
# ---------------------------------------------------------------------------
SESSION_POLICY = load_session_policy()
_log = get_logger("app")


def register_user(username: str, full_name: str, email: str, institution: str, password: str, confirm: str) -> tuple[bool, str]:
    """Delegates to core.authentication (bcrypt, lockout, audit trail)."""
    return core_register_user(DB_PATH, username, full_name, email, institution, password, confirm)


def authenticate(username: str, password: str) -> tuple[dict | None, str]:
    return core_authenticate(DB_PATH, username, password)


def audit(uid: int | None, action: str, entity: str = "", entity_id: str = "", detail: str = "") -> None:
    """Write an audit-log entry. A failure is logged (never silent) but must not break the user's action."""
    try:
        with core_connect(DB_PATH) as conn:
            AuditRepository(conn).log(uid, action, entity, entity_id, detail)
    except Exception as exc:  # noqa: BLE001
        _log.warning("audit log write failed (%s): %s", action, type(exc).__name__)


# ---------------------------------------------------------------------------
# CALCULATION ENGINE
# ---------------------------------------------------------------------------
def _flag(level: str, msg: str) -> dict:
    return {"level": level, "msg": msg}


# ---- In vitro: 4-parameter logistic dose-response ---------------------------
def _four_pl(lx, y0, yinf, lc, h):
    """y = yinf + (y0 - yinf) / (1 + 10^((log10(x) - log10(C)) * h)); y0 = response at zero dose."""
    return yinf + (y0 - yinf) / (1.0 + np.power(10.0, (lx - lc) * h))


def od_to_viability(od: float, vehicle_od: float, blank_od: float) -> float:
    denom = vehicle_od - blank_od
    if denom <= 0:
        raise ValueError("Vehicle-control absorbance must exceed the blank absorbance.")
    return (od - blank_od) / denom * 100.0


def fit_dose_response(conc: list[float], reps: list[list[float]], kind: str = "IC50", unit: str = "µM",
                      constrain: bool = False) -> dict:
    """Fit a 4PL curve to replicate data. conc==0 rows are treated as the vehicle control (not fitted)."""
    pts = []
    for c, r in zip(conc, reps):
        if c is None or (isinstance(c, float) and math.isnan(c)) or c < 0:
            continue
        vals = [float(v) for v in r if v is not None and not (isinstance(v, float) and math.isnan(v))]
        if not vals:
            continue
        pts.append({"conc": float(c), "n": len(vals), "mean": float(np.mean(vals)),
                    "sd": float(np.std(vals, ddof=1)) if len(vals) > 1 else None, "values": vals})
    pts.sort(key=lambda p: p["conc"])
    control = [p for p in pts if p["conc"] == 0]
    treated = [p for p in pts if p["conc"] > 0]
    if len(treated) < 4:
        raise ValueError("At least 4 distinct non-zero concentrations with data are required (6–10 recommended).")

    x = np.array([p["conc"] for p in treated for _ in p["values"]], dtype=float)
    y = np.array([v for p in treated for v in p["values"]], dtype=float)
    lx = np.log10(x)
    cm = np.array([p["conc"] for p in treated])
    means = np.array([p["mean"] for p in treated])
    decreasing = means[0] >= means[-1]
    lo_c, hi_c = float(lx.min()), float(lx.max())

    ctrl_mean = control[0]["mean"] if control else None
    flags: list[dict] = []
    method = "4-parameter logistic (least squares)"
    fit = None
    try:
        if constrain:
            y0_fix, yinf_fix = (100.0, 0.0) if decreasing else (0.0, 100.0)

            def f(l_, lc, h):
                return _four_pl(l_, y0_fix, yinf_fix, lc, h)

            mid = 50.0
            lc0 = float(np.log10(cm[np.argmin(np.abs(means - mid))]))
            popt, pcov = curve_fit(f, lx, y, p0=[lc0, 1.0], bounds=([lo_c - 2, 0.2], [hi_c + 2, 10.0]), maxfev=50000)
            lc, h = popt
            y0, yinf = y0_fix, yinf_fix
            ses = np.sqrt(np.diag(pcov)) if np.all(np.isfinite(pcov)) else np.full(2, np.nan)
            se_lc = float(ses[0])
            pred = f(lx, lc, h)
            k = 2
            method += ", bottom/top constrained to 0/100 %"
        else:
            y0g = float(means[0]) if decreasing else float(means.min())
            yig = float(means[-1]) if decreasing else float(means.max())
            if abs(y0g - yig) < 1e-6:
                y0g, yig = yig + 1.0, yig
            mid = (y0g + yig) / 2.0
            lc0 = float(np.log10(cm[np.argmin(np.abs(means - mid))]))
            popt, pcov = curve_fit(_four_pl, lx, y, p0=[y0g, yig, lc0, 1.0],
                                   bounds=([-20, -20, lo_c - 2, 0.2], [220, 220, hi_c + 2, 10.0]), maxfev=50000)
            y0, yinf, lc, h = popt
            ses = np.sqrt(np.diag(pcov)) if np.all(np.isfinite(pcov)) else np.full(4, np.nan)
            se_lc = float(ses[2])
            pred = _four_pl(lx, y0, yinf, lc, h)
            k = 4
        ss_res = float(np.sum((y - pred) ** 2))
        ss_tot = float(np.sum((y - y.mean()) ** 2))
        r2 = 1.0 - ss_res / ss_tot if ss_tot > 0 else float("nan")
        dof = max(len(y) - k, 1)
        rmse = math.sqrt(ss_res / dof)
        ic50 = float(10 ** lc)
        ci = None
        if np.isfinite(se_lc) and len(y) > k:
            tcrit = float(sp_stats.t.ppf(0.975, dof))
            ci = (float(10 ** (lc - tcrit * se_lc)), float(10 ** (lc + tcrit * se_lc)))
        fit = dict(y0=float(y0), yinf=float(yinf), lc=float(lc), hill=float(h), r2=r2, rmse=rmse, ic50=ic50, ci=ci)
    except (RuntimeError, ValueError, FloatingPointError):
        fit = None

    if fit is None:  # fallback: log-linear interpolation around 50 %
        method = "log-linear interpolation (4PL fit did not converge)"
        flags.append(_flag("AMBER", "4PL fit failed to converge; fell back to interpolation – no CI or Hill slope available."))
        ic50 = None
        for i in range(len(cm) - 1):
            a, b = means[i], means[i + 1]
            if (a - 50) * (b - 50) <= 0 and a != b:
                frac = (50 - a) / (b - a)
                ic50 = float(10 ** (np.log10(cm[i]) + frac * (np.log10(cm[i + 1]) - np.log10(cm[i]))))
                break
        fit = dict(y0=float(means[0]), yinf=float(means[-1]), lc=float(np.log10(ic50)) if ic50 else None,
                   hill=None, r2=None, rmse=None, ic50=ic50, ci=None)

    ic50 = fit["ic50"]
    # absolute IC50 (50 % response level)
    abs_ic50 = None
    if fit["hill"]:
        y0, yinf, h, lc = fit["y0"], fit["yinf"], fit["hill"], fit["lc"]
        if (y0 - 50) * (50 - yinf) > 0:
            r = (y0 - 50) / (50 - yinf)
            abs_ic50 = float(10 ** (lc + math.log10(r) / h))

    # -------- quality flags --------
    nmin = min(p["n"] for p in treated)
    if fit["r2"] is not None and np.isfinite(fit["r2"]):
        if fit["r2"] < 0.80:
            flags.append(_flag("RED", f"Poor curve fit (R² = {fit['r2']:.3f}); the IC50 estimate is unreliable."))
        elif fit["r2"] < 0.90:
            flags.append(_flag("AMBER", f"Moderate curve fit (R² = {fit['r2']:.3f}); inspect residuals and outliers."))
    if ic50 is None:
        flags.append(_flag("RED", "No 50 % crossing found within the tested range – IC50 cannot be estimated."))
    else:
        if ic50 < cm.min() or ic50 > cm.max():
            flags.append(_flag("RED", f"IC50 ({fnum(ic50)} {unit}) lies outside the tested range "
                                      f"({fnum(cm.min())}–{fnum(cm.max())} {unit}): extrapolation, not measurement."))
        if ic50 > 10 and unit == "µM":
            flags.append(_flag("AMBER", "IC50 > 10 µM: limited potency for a cell-based oncology hit."))
    if fit["hill"] is not None and (fit["hill"] > 3 or fit["hill"] < 0.5):
        flags.append(_flag("AMBER", f"Hill slope {fit['hill']:.2f} is atypical (0.5–3): consider non-specific "
                                    "cytotoxicity, solubility limits or heterogeneous response."))
    if fit["ci"] and fit["ci"][0] > 0 and fit["ci"][1] / fit["ci"][0] > 10:
        flags.append(_flag("AMBER", "95 % CI spans > 10-fold: the potency estimate is poorly constrained."))
    if fit["hill"] is not None and abs(means[-1] - fit["yinf"]) > 15:
        flags.append(_flag("AMBER", "Upper/lower plateau not defined by the data at the highest concentration; "
                                    "extend the dose range."))
    if nmin < 3:
        flags.append(_flag("AMBER", f"Some concentrations have only {nmin} replicate value(s); ≥3 independent "
                                    "biological replicates are expected."))
    if len(treated) < 6:
        flags.append(_flag("AMBER", f"Only {len(treated)} concentrations; 8–10 half-log points are standard."))
    if ctrl_mean is not None and not (90 <= ctrl_mean <= 110) and not constrain:
        flags.append(_flag("AMBER", f"Vehicle-control response is {ctrl_mean:.1f} % (expected ~100 %): check normalisation."))

    # -------- trends --------
    slope = r_lin = p_lin = None
    if len(cm) >= 3:
        lr = sp_stats.linregress(np.log10(cm), means)
        slope, r_lin, p_lin = float(lr.slope), float(lr.rvalue), float(lr.pvalue)
    ref = ctrl_mean if ctrl_mean is not None else 100.0
    trend = {
        "slope_per_log10": slope, "r": r_lin, "p": p_lin,
        "direction": "decreasing" if decreasing else "increasing",
        "response_at_max_conc": float(means[-1]),
        "max_effect_pct": float(abs(ref - means[-1])),
        "reference_level": float(ref),
    }
    xs = np.logspace(lo_c - 0.3, hi_c + 0.3, 120)
    if fit["hill"] is not None:
        ys = _four_pl(np.log10(xs), fit["y0"], fit["yinf"], fit["lc"], fit["hill"])
    else:
        ys = np.interp(np.log10(xs), np.log10(cm), means)
    level = worst_level([f["level"] for f in flags])
    return {
        "kind": kind, "unit": unit, "method": method, "ic50": ic50, "ic50_ci": fit["ci"], "ic50_abs": abs_ic50,
        "hill": fit["hill"], "y0": fit["y0"], "yinf": fit["yinf"], "r2": fit["r2"], "rmse": fit["rmse"],
        "n_conc": len(treated), "min_replicates": nmin, "constrained": bool(constrain),
        "points": [{"conc": p["conc"], "mean": p["mean"], "sd": p["sd"], "n": p["n"]} for p in pts],
        "curve": {"x": [float(v) for v in xs], "y": [float(v) for v in ys]},
        "trend": trend, "flags": flags, "level": level,
    }


# ---- In vivo: Human Equivalent Dose (BSA / Km scaling) ----------------------
# ---- Molecular docking ------------------------------------------------------
_RT = 0.001987204 * 298.15  # kcal/mol at 298.15 K


def evaluate_docking(rows: list[dict], reference_dg: float | None = None, redock_rmsd: float | None = None,
                     target: str = "") -> dict:
    clean = []
    skipped = 0
    for r in rows:
        name = clean_text(r.get("ligand")).strip()
        dg = r.get("dg")
        if not name or dg is None or (isinstance(dg, float) and math.isnan(dg)):
            if name or (dg is not None and not (isinstance(dg, float) and math.isnan(dg))):
                skipped += 1
            continue
        ha = r.get("heavy_atoms")
        ha = None if ha is None or (isinstance(ha, float) and math.isnan(ha)) or ha <= 0 else float(ha)
        clean.append((name, float(dg), ha))
    if not clean:
        raise ValueError("Enter at least one ligand with a binding free energy (ΔG).")
    clean.sort(key=lambda t: t[1])
    table = []
    flags: list[dict] = []
    for rank, (name, dg, ha) in enumerate(clean, 1):
        ki_nm = math.exp(max(min(dg / _RT, 50), -50)) * 1e9
        le = (-dg / ha) if ha else None
        notes = []
        if dg >= 0:
            cls, lvl = "Non-binding (ΔG ≥ 0)", "RED"
            notes.append("repulsive/unfavourable pose")
        elif dg > -6.0:
            cls, lvl = "WEAK (> −6.0)", "RED"
            notes.append("weak interaction – deprioritise")
        elif dg > -7.5:
            cls, lvl = "Moderate", "AMBER"
        elif dg > -9.0:
            cls, lvl = "Good", "GREEN"
        else:
            cls, lvl = "Strong (≤ −9.0)", "GREEN"
        if dg < -15:
            lvl = "AMBER"
            notes.append("implausibly strong for a small molecule – suspect scoring artefact/steric clash")
        if le is not None and le < 0.3 and dg < -6.0:
            notes.append(f"low ligand efficiency ({le:.2f} < 0.30)")
        if reference_dg is not None and dg > reference_dg:
            notes.append("weaker than reference ligand")
        table.append({"rank": rank, "ligand": name, "dg": dg, "ki_nm": ki_nm, "heavy_atoms": ha, "le": le,
                      "class": cls, "level": lvl, "notes": "; ".join(notes)})
    weak = [t for t in table if t["dg"] > -6.0]
    if weak:
        flags.append(_flag("RED", f"{len(weak)} of {len(table)} candidate(s) show weak binding (ΔG > −6.0 kcal/mol): "
                                  + ", ".join(t["ligand"] for t in weak) + "."))
    if len(table) > 1 and abs(table[0]["dg"] - table[1]["dg"]) < 1.0:
        flags.append(_flag("AMBER", "Top-ranked candidates differ by < 1 kcal/mol, which is within typical docking "
                                    "scoring error (≈2–3 kcal/mol): ranking is not statistically meaningful."))
    if redock_rmsd is None:
        flags.append(_flag("AMBER", "No re-docking validation supplied. Re-dock the co-crystallised ligand; RMSD ≤ 2.0 Å "
                                    "is the usual acceptance criterion."))
    elif redock_rmsd > 2.0:
        flags.append(_flag("RED", f"Re-docking RMSD {redock_rmsd:.2f} Å > 2.0 Å: the docking protocol failed "
                                  "validation; scores are not trustworthy."))
    if skipped:
        flags.append(_flag("AMBER", f"{skipped} row(s) were not evaluated because the ligand name or ΔG was missing; they are excluded from ranking."))
    flags.append(_flag("AMBER", "Docking scores are rank-ordering heuristics, not measured affinities; confirm with MD "
                                "(MM/GBSA), orthogonal docking and biophysical assays (SPR/ITC/TSA)."))
    level = worst_level([f["level"] for f in flags if "heuristics" not in f["msg"]] + [t["level"] for t in table[:1]])
    if weak and len(weak) == len(table):
        level = "RED"
    return {"target": target, "reference_dg": reference_dg, "redock_rmsd": redock_rmsd, "table": table,
            "n": len(table), "n_weak": len(weak), "best": table[0]["ligand"], "best_dg": table[0]["dg"],
            "flags": flags, "level": level}


# ---- Statistics helpers -----------------------------------------------------
def cohens_d(mean1: float, mean2: float, sd: float) -> float | None:
    if sd is None or sd <= 0:
        return None
    return abs(mean1 - mean2) / sd


def ttest_power(d: float, n: int, alpha: float = 0.05, two_sided: bool = True) -> float:
    """Power of an independent two-sample t-test (equal n) via the non-central t distribution."""
    if d is None or d <= 0 or n < 2:
        return 0.0
    df = 2 * n - 2
    ncp = d * math.sqrt(n / 2.0)
    if two_sided:
        tcrit = sp_stats.t.ppf(1 - alpha / 2, df)
        return float(1 - sp_stats.nct.cdf(tcrit, df, ncp) + sp_stats.nct.cdf(-tcrit, df, ncp))
    tcrit = sp_stats.t.ppf(1 - alpha, df)
    return float(1 - sp_stats.nct.cdf(tcrit, df, ncp))


def required_n(d: float, power: float = 0.8, alpha: float = 0.05, two_sided: bool = True) -> int | None:
    if d is None or d <= 0:
        return None
    hi = 2
    while ttest_power(d, hi, alpha, two_sided) < power:
        hi *= 2
        if hi > 2_000_000:
            return None
    lo = max(2, hi // 2)
    while lo < hi:
        mid = (lo + hi) // 2
        if ttest_power(d, mid, alpha, two_sided) >= power:
            hi = mid
        else:
            lo = mid + 1
    return int(lo)


def p_from_summary(mean1: float, mean2: float, sd: float, n: int) -> float | None:
    if sd is None or sd <= 0 or n < 2:
        return None
    t = abs(mean1 - mean2) / (sd * math.sqrt(2.0 / n))
    return float(2 * sp_stats.t.sf(t, 2 * n - 2))


def stats_summary(stats: dict) -> dict:
    """Derived statistics from the experiment's statistical plan inputs."""
    out: dict[str, Any] = {}
    n = int(stats.get("n_per_group") or 0)
    alpha = float(stats.get("alpha") or 0.05)
    d = cohens_d(stats.get("mean_ctrl"), stats.get("mean_trt"), stats.get("sd")) \
        if stats.get("mean_ctrl") is not None and stats.get("mean_trt") is not None else None
    out["d"] = d
    two = not bool(stats.get("one_sided"))
    k = max(int(stats.get("n_comparisons") or 1), 1)
    out["alpha_adj"] = alpha / k
    out["fwer"] = 1 - (1 - alpha) ** k
    if d and n >= 2:
        out["power"] = ttest_power(d, n, alpha, two)
        out["power_adj"] = ttest_power(d, n, alpha / k, two)
        out["n_required"] = required_n(d, float(stats.get("power_target") or 0.8), alpha / k, two)
        out["p_recomputed"] = p_from_summary(stats["mean_ctrl"], stats["mean_trt"], stats["sd"], n)
    return out


def test_family(name: str | None) -> str:
    """Map the selected test name to an explicit family. Never infer a test from a substring (audit S-01)."""
    n = (name or "").strip().lower()
    if n.startswith("student"):
        return "student_t"
    if n.startswith("welch"):
        return "welch_t"
    if n.startswith(("one-way anova", "two-way anova")):
        return "anova"
    if n.startswith("mann"):
        return "nonparametric"
    if n.startswith("log-rank"):
        return "survival"
    return "other"


def calc_one_liner(kind: str, res: dict) -> str:
    try:
        if kind == "in_vitro":
            if res.get("status") in ("not_identifiable", "failed"):
                return f"{res.get('kind', 'IC50')} NOT IDENTIFIABLE — " + "; ".join(f["msg"] for f in res.get("flags", [])[:2])
            ci = res.get("ic50_ci")
            ci_s = f" (95% CI {fnum(ci[0])}–{fnum(ci[1])})" if ci else ""
            return (f"{res.get('kind', 'IC50')} = {fnum(res.get('ic50'))} {res.get('unit', '')}{ci_s}; "
                    f"Hill {fnum(res.get('hill'), 3)}; R² {fnum(res.get('r2'), 3)}; "
                    f"max effect {fnum(res.get('trend', {}).get('max_effect_pct'), 3)} %; flags: {len(res.get('flags', []))}")
        if kind == "in_vivo":
            return (f"{res.get('drug')} / {res.get('species')} {fnum(res.get('animal_dose_mg_kg'))} mg/kg → HED "
                    f"{fnum(res.get('hed_mg_kg'))} mg/kg ({fnum(res.get('hed_mg_m2'))} mg/m²), "
                    f"{fnum(res.get('human_total_mg'), 4)} mg total (conversion arithmetic); {len([f for f in res.get('flags', []) if f.get('level') in ('RED', 'AMBER')])} warning(s)")
        if kind == "docking":
            return (f"{res.get('n')} ligands vs {res.get('target') or 'target'}; best-ranked {res.get('best')} "
                    f"({fnum(res.get('best_dg'))} {res.get('score_unit', 'kcal/mol')}, reported score); below screening threshold: {res.get('n_weak')}")
    except Exception:  # noqa: BLE001
        pass
    return ""


# ---------------------------------------------------------------------------
# AI PEER REVIEWER (deterministic rule engine + optional LLM)
# ---------------------------------------------------------------------------
PENALTY = {"CRITICAL": 15, "MAJOR": 8, "MINOR": 3}


def _has(text: str, terms: list[str]) -> bool:
    t = text.lower()
    return any(term in t for term in terms)


def _finding(sev: str, cat: str, issue: str, why: str, fix: str) -> dict:
    return {"severity": sev, "category": cat, "issue": issue, "rationale": why, "recommendation": fix}


def latest_by_kind(calcs: list[dict]) -> dict[str, dict]:
    out: dict[str, dict] = {}
    for c in calcs:  # calcs are newest-first
        out.setdefault(c["kind"], c)
    return out


def rule_based_review(exp: dict, calcs: list[dict]) -> dict:
    hyp = (exp.get("hypothesis") or "").strip()
    design = (exp.get("design") or "").strip()
    both = f"{hyp}\n{design}"
    types = exp.get("study_types") or []
    stats = exp.get("stats") or {}
    derived = stats_summary(stats) if stats else {}
    F: list[dict] = []
    strengths: list[str] = []
    by_kind = latest_by_kind(calcs)

    # ---------------- hypothesis ----------------
    if len(hyp) < 40:
        F.append(_finding("CRITICAL", "Hypothesis", "Hypothesis is missing or too vague to be tested.",
                          "A testable hypothesis names an intervention, a model, a measurable endpoint and a direction.",
                          "Rewrite as: 'In <model>, <intervention at dose/time> will <increase/decrease> <endpoint> by ≥ X %'."))
    else:
        if not _has(hyp, ["decrease", "increase", "reduce", "inhibit", "suppress", "enhance", "induce", "improve",
                          "prolong", "block", "sensitiz", "synerg", "downregulat", "upregulat", "shrink"]):
            F.append(_finding("MAJOR", "Hypothesis", "No directional, measurable prediction.",
                              "Without a predicted direction the result can be rationalised whichever way it falls.",
                              "State the expected direction and the minimum effect size that would matter biologically."))
        if not re.search(r"\d", hyp):
            F.append(_finding("MINOR", "Hypothesis", "No quantitative threshold in the hypothesis.",
                              "Un-quantified claims cannot be falsified or power-calculated.",
                              "Add a numeric success criterion (e.g. IC50 < 1 µM, ≥ 50 % tumour-growth inhibition)."))
        if _has(hyp, ["cure", "prove", "eliminate", "completely", "all cancers", "100%", "guarantee", "breakthrough"]):
            F.append(_finding("MAJOR", "Hypothesis", "Over-reaching language in the hypothesis.",
                              "Absolute claims are not supported by preclinical models and signal confirmation bias.",
                              "Use calibrated language; define what result would REFUTE the hypothesis."))
        if _has(hyp, ["patient", "clinical", "human"]) and not any(t in types for t in ("Patient-derived model", "Clinical correlative")):
            F.append(_finding("CRITICAL", "Translational validity",
                              "Hypothesis makes clinical/human claims, yet no patient-derived or clinical data are planned.",
                              "Cell-line and xenograft data routinely fail to predict clinical response (> 90 % attrition).",
                              "Add PDX/organoid/clinical-correlative arms or restrict the claim to the model system."))
    # ---------------- design (text-mining of the protocol) ----------------
    if len(design) < 80:
        F.append(_finding("CRITICAL", "Experimental design", "Experimental design description is insufficient to review.",
                          "A reproducible protocol needs model, groups, doses, timepoints, controls, endpoints and analysis.",
                          "Provide full detail: groups, n, dose range, duration, readouts, statistical test."))
    else:
        if not _has(both, ["vehicle", "dmso", "negative control", "untreated", "sham", "isotype", "scrambled", "control group", "control arm"]):
            F.append(_finding("CRITICAL", "Controls", "No negative/vehicle control described.",
                              "Without a vehicle control (matched solvent concentration) effects cannot be attributed to the drug.",
                              "Include a vehicle control at identical solvent concentration (e.g. DMSO ≤ 0.1 %)."))
        else:
            strengths.append("Negative/vehicle control is described.")
        if not _has(both, ["positive control", "reference compound", "standard of care", "standard-of-care", "known inhibitor",
                           "reference drug", "benchmark"]):
            F.append(_finding("MAJOR", "Controls", "No positive control / benchmark compound.",
                              "A benchmark demonstrates that the assay can detect an effect and anchors potency claims.",
                              "Add a clinically used or published reference agent run side-by-side."))
        else:
            strengths.append("Positive control / benchmark compound is included.")
        if "In vitro" in types:
            if not _has(both, ["replicate", "triplicate", "independent experiment", "biological", "n=", "n ="]):
                F.append(_finding("MAJOR", "Replication", "Replication structure not specified.",
                                  "Reviewers need independent biological replicates, not technical wells, as the unit of n.",
                                  "State 'n = 3 independent experiments on different days/passages, each in technical triplicate'."))
            if not _has(both, ["authenticat", "str profil", "mycoplasma"]):
                F.append(_finding("MAJOR", "Model validity", "Cell-line authentication and mycoplasma testing not stated.",
                                  "Misidentified or contaminated lines invalidate the entire dataset and block publication.",
                                  "Report STR authentication, mycoplasma status and passage number window."))
            if not _has(both, ["non-malignant", "normal cell", "fibroblast", "hek293", "mcf-10a", "mcf10a", "selectivity",
                               "non-tumor", "non-tumour", "healthy"]):
                F.append(_finding("MAJOR", "Selectivity", "No non-malignant comparator cell line / selectivity index.",
                                  "Potency without selectivity is generic cytotoxicity, not an anti-cancer effect.",
                                  "Include ≥ 1 non-transformed line and report the selectivity index (IC50 normal / IC50 tumour)."))
            if not _has(both, ["viability", "mtt", "mts", "cck", "celltiter", "atp", "annexin", "clonogenic", "apoptosis", "caspase"]):
                F.append(_finding("MINOR", "Readout", "Assay readout not identified.",
                                  "Metabolic assays (MTT/MTS) confound cytostasis, cytotoxicity and mitochondrial interference.",
                                  "Name the assay and add an orthogonal readout (ATP, clonogenic, Annexin V/PI)."))
        if "In vivo" in types:
            if not _has(both, ["random"]):
                F.append(_finding("MAJOR", "Bias control", "No randomisation described for the animal study.",
                                  "Non-randomised allocation inflates effect sizes (selection bias).",
                                  "Randomise by tumour volume at enrolment using a documented procedure."))
            if not _has(both, ["blind", "masked"]):
                F.append(_finding("MAJOR", "Bias control", "No blinding of outcome assessment.",
                                  "Unblinded tumour measurement overstates efficacy.",
                                  "Blind the person measuring tumours/scoring histology to group allocation."))
            if not _has(both, ["iacuc", "ethic", "animal care", "arrive", "3rs", "approval"]):
                F.append(_finding("MAJOR", "Ethics / reporting", "Animal-ethics approval / ARRIVE reporting not stated.",
                                  "Studies without documented approval are unpublishable and non-compliant.",
                                  "Cite committee approval number and follow ARRIVE 2.0 guidelines."))
            if not _has(both, ["endpoint", "tumor volume", "tumour volume", "survival", "body weight", "humane"]):
                F.append(_finding("MAJOR", "Endpoints", "Primary endpoint and humane endpoints not defined.",
                                  "A pre-specified primary endpoint prevents outcome switching.",
                                  "Define the primary endpoint (e.g. TGI at day X) and humane limits (e.g. > 20 % weight loss)."))
            if not _has(both, ["power analysis", "sample size", "power calc"]):
                F.append(_finding("MINOR", "Sample size", "No sample-size justification in the protocol text.",
                                  "Animal numbers must be justified a-priori (3Rs).",
                                  "Add a formal power calculation with the assumed effect size and variance."))
        if "Molecular docking" in types:
            if not _has(both, ["redock", "re-dock", "rmsd", "decoy", "molecular dynamics", " md ", "mm/gbsa", "mmgbsa"]):
                F.append(_finding("MAJOR", "Computational validity", "Docking protocol is not validated.",
                                  "Without re-docking RMSD or decoy enrichment the scoring function's reliability is unknown.",
                                  "Re-dock the co-crystal ligand (RMSD ≤ 2 Å), run decoys/ROC, refine top poses with MD/MM-GBSA."))
            if not _has(both, ["spr", "itc", "binding assay", "enzymatic", "biochemical", "thermal shift", "tsa", "experimental validation"]):
                F.append(_finding("MAJOR", "Computational validity", "No experimental validation of predicted binders.",
                                  "Docking scores correlate only weakly with measured affinity (typically r ≈ 0.3–0.5).",
                                  "Plan a biochemical/biophysical assay for the top and bottom-ranked compounds."))
        if _has(both, ["multiple endpoint", "several endpoints", "exploratory"]) and not _has(both, ["primary"]):
            F.append(_finding("MINOR", "Endpoints", "Multiple/exploratory endpoints without a declared primary endpoint.",
                              "Un-ranked endpoints enable p-hacking via selective reporting.",
                              "Declare one primary endpoint; label all others secondary/exploratory."))
    # ---------------- statistical plan ----------------
    n = int(stats.get("n_per_group") or 0)
    if not stats or n == 0:
        F.append(_finding("CRITICAL", "Statistics", "No statistical plan supplied (sample size = 0).",
                          "Inference is impossible without n, a test, an α level and a multiplicity strategy.",
                          "Complete the statistical-design panel in the Protocol tab."))
    else:
        rep = stats.get("replicate_type", "")
        if rep.startswith("Technical"):
            F.append(_finding("CRITICAL", "Statistics", "Pseudo-replication: technical replicates are being counted as n.",
                              "Wells from the same preparation are not independent; counting them inflates df and shrinks p-values.",
                              "Average technical replicates and use independent experiments/animals as n, or use a mixed-effects model."))
        elif rep.startswith("Mixed"):
            F.append(_finding("MAJOR", "Statistics", "Unit of replication is ambiguous.",
                              "Reviewers cannot judge independence of observations.",
                              "State precisely what n represents (animals, independent experiments, wells)."))
        if n < 3:
            F.append(_finding("CRITICAL", "Statistics", f"n = {n} per group cannot support inferential statistics.",
                              "With n < 3 variance cannot be estimated; any p-value is meaningless.",
                              "Use ≥ 3 independent biological replicates in vitro and ≥ 6–10 animals/group in vivo."))
        elif "In vivo" in types and n < 5:
            F.append(_finding("MAJOR", "Statistics", f"n = {n} animals/group is too small for a tumour-growth study.",
                              "Inter-animal variability and attrition make such studies badly underpowered.",
                              "Plan ≥ 8 animals/group (allow for 10–15 % attrition) unless a power analysis supports fewer."))
        d = derived.get("d")
        if d is not None and n >= 2:
            pw = derived.get("power")
            nreq = derived.get("n_required")
            if pw is not None and pw < 0.5:
                F.append(_finding("CRITICAL", "Statistics",
                                  f"Severely underpowered: power = {pw * 100:.0f} % (d = {d:.2f}, n = {n}/group, α = {stats.get('alpha', 0.05)}).",
                                  "Underpowered studies miss true effects and, when 'significant', overestimate them (winner's curse).",
                                  f"Required n ≈ {nreq} per group for {float(stats.get('power_target') or .8) * 100:.0f} % power"
                                  f"{' after multiplicity adjustment' if (stats.get('n_comparisons') or 1) > 1 else ''}."))
            elif pw is not None and pw < 0.8:
                F.append(_finding("MAJOR", "Statistics", f"Underpowered: power = {pw * 100:.0f} % (< 80 %).",
                                  "Below conventional power the false-negative risk exceeds 20 %.",
                                  f"Increase to ≈ {nreq} per group or justify a larger effect size from pilot data."))
            elif pw is not None:
                strengths.append(f"Adequate power ({pw * 100:.0f} %) for the assumed effect (d = {d:.2f}).")
            if d > 3:
                F.append(_finding("MAJOR", "Statistics", f"Implausibly large effect size (Cohen's d = {d:.1f}).",
                                  "Effects this large are rare in biology and usually reflect artefacts, tiny SD or normalisation errors.",
                                  "Re-examine controls, outlier handling and SD estimate; replicate independently."))
            pr = stats.get("p_reported")
            pre = derived.get("p_recomputed")
            if pr and pre and test_family(stats.get("test")) in ("student_t", "welch_t") and pr > 0 and pre > 0:
                if abs(math.log10(pr) - math.log10(pre)) > 1.0:
                    F.append(_finding("MAJOR", "Statistics",
                                      f"Reported p = {pr:g} is inconsistent with the summary statistics (recomputed p ≈ {pre:.2g}).",
                                      "A > 10-fold discrepancy suggests wrong test, wrong n, or transcription error.",
                                      "Re-run the analysis from raw data and state test, df and exact p."))
        pr = stats.get("p_reported")
        if pr and 0.04 <= pr < 0.05:
            F.append(_finding("MAJOR" if n < 6 else "MINOR", "Statistics",
                              f"Borderline significance (p = {pr:g}) with n = {n}.",
                              "p-values just under 0.05 are fragile and are the classic signature of selective analysis.",
                              "Pre-register the analysis, report effect size with 95 % CI, and replicate."))
        if pr and pr < 0.05 and derived.get("power") is not None and derived["power"] < 0.5:
            F.append(_finding("MAJOR", "Statistics", "Significant result obtained with power < 50 %.",
                              "Low-power significant findings have inflated effect sizes and a high false-discovery risk.",
                              "Treat as hypothesis-generating; confirm in an adequately powered replication."))
        k = int(stats.get("n_comparisons") or 1)
        corr = stats.get("correction", "None")
        if k > 1 and corr == "None":
            F.append(_finding("CRITICAL" if k >= 4 else "MAJOR", "Statistics",
                              f"{k} comparisons without multiplicity correction (family-wise error ≈ {derived.get('fwer', 0) * 100:.0f} %).",
                              "Uncorrected multiple testing inflates false positives well beyond the nominal α.",
                              f"Use Dunnett/Tukey/Holm/BH or a Bonferroni α of {derived.get('alpha_adj', 0.05):.4f}."))
        if stats.get("one_sided"):
            F.append(_finding("MAJOR", "Statistics", "One-sided test specified.",
                              "One-sided tests are only legitimate if the direction was pre-specified and the opposite result would be ignored.",
                              "Use a two-sided test unless justified in a registered protocol."))
        if int(stats.get("n_groups") or 2) >= 3 and test_family(stats.get("test")) in ("student_t", "welch_t"):
            F.append(_finding("MAJOR", "Statistics", "Multiple t-tests used for ≥ 3 groups.",
                              "Pairwise t-tests inflate type-I error and ignore the omnibus structure.",
                              "Use one-way/two-way ANOVA (or Kruskal–Wallis) with an appropriate post-hoc test."))
        if n and n < 6 and test_family(stats.get("test")) in ("student_t", "welch_t", "anova"):
            F.append(_finding("MINOR", "Statistics", "Parametric assumptions cannot be verified at this n.",
                              "Normality and variance homogeneity are untestable with such small groups.",
                              "Report effect sizes with CIs; consider permutation/non-parametric tests as sensitivity analyses."))
        if stats.get("outliers_removed"):
            F.append(_finding("MAJOR", "Statistics", "Outliers were removed.",
                              "Post-hoc outlier exclusion is a common source of bias.",
                              "Use a pre-specified rule (e.g. ROUT Q = 1 %) and show results with and without exclusions."))
        if float(stats.get("alpha") or 0.05) > 0.05:
            F.append(_finding("MAJOR", "Statistics", f"α = {stats.get('alpha')} exceeds the conventional 0.05.",
                              "A relaxed significance threshold increases false positives.", "Use α ≤ 0.05 (or stricter for exploratory screens)."))
        if "In vivo" in types:
            if not stats.get("randomized"):
                F.append(_finding("MAJOR", "Bias control", "Randomisation not declared in the statistical plan.",
                                  "Allocation bias directly inflates effect size.", "Randomise and document the method."))
            if not stats.get("blinded"):
                F.append(_finding("MAJOR", "Bias control", "Outcome assessment not blinded.",
                                  "Observer bias is the dominant driver of exaggerated efficacy in animal studies.",
                                  "Blind outcome assessors and analysts."))
        elif stats.get("randomized") or stats.get("blinded"):
            strengths.append("Randomisation/blinding declared.")
    # ---------------- calculation-driven critique ----------------
    iv = by_kind.get("in_vitro")
    if "In vitro" in types and not iv:
        F.append(_finding("MINOR", "Analysis", "No dose-response (IC50/EC50) analysis stored for this in-vitro study.",
                          "Potency claims need a fitted curve with CI, not a single-concentration readout.",
                          "Run the In Vitro calculator and save the result."))
    if iv:
        r = iv["results"]
        for f in r.get("flags", []):
            sev = "CRITICAL" if f["level"] == "RED" else "MAJOR"
            F.append(_finding(sev, "Dose-response analysis", f["msg"],
                              "Derived from the stored 4PL fit.", "Repeat the assay with a refined concentration series and independent replicates."))
        if not r.get("flags"):
            strengths.append(f"Dose-response fit is clean (R² = {fnum(r.get('r2'), 3)}).")
    vv = by_kind.get("in_vivo")
    if "In vivo" in types and not vv:
        F.append(_finding("MAJOR", "Dosing", "No dose-translation (HED) analysis stored for the in-vivo study.",
                          "Doses must be justified relative to human-relevant exposure and tolerability.",
                          "Run the In Vivo / HED calculator."))
    if vv:
        r = vv["results"]
        for f in r.get("flags", []):
            if f["level"] == "RED":
                F.append(_finding("CRITICAL", "Toxicology guardrail", f["msg"], "Safety guardrail triggered by the HED engine.",
                                  "Reduce the dose, add a dose-escalation design, and obtain toxicology/PK data."))
            elif f["level"] == "AMBER":
                F.append(_finding("MAJOR", "Toxicology guardrail", f["msg"], "Safety guardrail triggered by the HED engine.",
                                  "Justify the dose with NOAEL/MTD data and include stopping rules."))
        if r.get("level") == "GREEN":
            strengths.append("HED is within the toxicological guardrails.")
    dk = by_kind.get("docking")
    if "Molecular docking" in types and not dk:
        F.append(_finding("MINOR", "Analysis", "No docking evaluation stored.", "Rankings must be documented and reproducible.",
                          "Run the Docking evaluator and save the result."))
    if dk:
        r = dk["results"]
        for f in r.get("flags", []):
            if f["level"] == "RED":
                F.append(_finding("MAJOR", "Docking", f["msg"], "Derived from the stored docking evaluation.",
                                  "Re-dock with a validated protocol; deprioritise weak binders."))
            elif f["level"] == "AMBER" and "heuristics" not in f["msg"]:
                F.append(_finding("MINOR", "Docking", f["msg"], "Derived from the stored docking evaluation.",
                                  "Add MD/MM-GBSA refinement and experimental confirmation."))
    # ---------------- cross-module consistency ----------------
    if iv and dk:
        ic = iv["results"].get("ic50")
        unit = iv["results"].get("unit")
        bdg = dk["results"].get("best_dg")
        if ic and unit == "µM" and ic > 10 and bdg is not None and bdg <= -8.0:
            F.append(_finding("MAJOR", "Cross-module consistency",
                              f"Docking predicts strong binding (ΔG {bdg:.1f}) but cellular IC50 is {ic:.3g} µM.",
                              "Discordance suggests poor permeability, efflux, off-target biology, or a docking false positive.",
                              "Check target engagement in cells (CETSA/NanoBRET) and compound permeability/solubility."))
    if iv and vv:
        F.append(_finding("MINOR", "Translational bridging", "In-vitro potency and in-vivo dose are not linked by exposure data.",
                          "A dose is only meaningful relative to free plasma/tumour concentration versus the IC50 (protein-binding corrected).",
                          "Measure PK (Cmax, AUC, free fraction) and show coverage of the IC50 for the dosing interval."))
    # ---------------- scoring ----------------
    score = max(0, 100 - sum(PENALTY[f["severity"]] for f in F))
    nc = sum(f["severity"] == "CRITICAL" for f in F)
    nm = sum(f["severity"] == "MAJOR" for f in F)
    if nc >= 3 or score < 40:
        verdict = "REJECT — fundamental design/statistical flaws"
    elif nc >= 1 or score < 65:
        verdict = "MAJOR REVISION — critical issues must be resolved before data can be trusted"
    elif nm >= 1 or score < 85:
        verdict = "MINOR-TO-MAJOR REVISION — several substantive concerns"
    else:
        verdict = "ACCEPT WITH MINOR REVISIONS"
    order = {"CRITICAL": 0, "MAJOR": 1, "MINOR": 2}
    F.sort(key=lambda f: order[f["severity"]])
    questions = [
        "What specific result would convince you that the hypothesis is WRONG, and was that threshold fixed before the experiment?",
        "Which alternative explanation (off-target toxicity, assay interference, solvent effect, batch effect) have you actively excluded?",
        "How many independent biological replicates underlie each reported mean, and were they run on different days/passages?",
        "Is the effect size you assumed derived from pilot data, or from the result you hope to see?",
        "What happens to this conclusion if the two most extreme data points are removed?",
    ]
    if "In vivo" in types:
        questions.append("Is the dose achievable in humans at tolerable exposure, and what is the free-drug concentration versus the in-vitro IC50?")
    summary = (f"Verdict: {verdict}. Score {score}/100 with {nc} critical, {nm} major and "
               f"{sum(f['severity'] == 'MINOR' for f in F)} minor findings.")
    return {"engine": "Rule-based reviewer", "score": score, "verdict": verdict, "findings": F, "strengths": strengths,
            "questions": questions, "summary": summary, "counts": {"CRITICAL": nc, "MAJOR": nm,
                                                                   "MINOR": sum(f['severity'] == 'MINOR' for f in F)}}


def review_to_text(rev: dict) -> str:
    lines = [rev.get("summary", ""), ""]
    for f in rev.get("findings", []):
        lines.append(f"[{f['severity']}] {f['category']}: {f['issue']}")
        lines.append(f"   Why it matters: {f['rationale']}")
        lines.append(f"   Fix: {f['recommendation']}")
    if rev.get("strengths"):
        lines.append("")
        lines.append("Strengths: " + "; ".join(rev["strengths"]))
    if rev.get("questions"):
        lines.append("")
        lines.append("Reviewer questions:")
        lines += [f"  {i}. {q}" for i, q in enumerate(rev["questions"], 1)]
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# CONTEXT BUILDING + LLM BRIDGE
# ---------------------------------------------------------------------------
def build_case_context(case: dict, exps: list[dict], calcs: list[dict], critiques: list[dict], notes: list[dict],
                       max_chars: int = 14000) -> str:
    parts = [f"CASE: {case['name']} | type: {case['case_type']} | cancer: {case.get('cancer_type') or '—'} | "
             f"status: {case['status']}", f"Summary: {case.get('summary') or '—'}"]
    for e in exps[:6]:
        parts.append(f"\nEXPERIMENT #{e['id']}: {e['title']} | {e.get('cancer_type')} | model: {e.get('model_system') or '—'} | "
                     f"types: {', '.join(e.get('study_types') or [])}")
        parts.append(f"Hypothesis: {e.get('hypothesis')}")
        parts.append(f"Design: {(e.get('design') or '')[:1500]}")
        if e.get("stats"):
            parts.append(f"Statistical plan: {jdump(e['stats'])}")
        ec = [c for c in calcs if c["experiment_id"] == e["id"]]
        for kind, c in latest_by_kind(ec).items():
            parts.append(f"Calc[{kind}]: {calc_one_liner(kind, c['results'])}; flags: "
                         f"{'; '.join(f['msg'] for f in c['results'].get('flags', [])[:5])}")
        ek = [k for k in critiques if k["experiment_id"] == e["id"]]
        if ek:
            k = ek[0]
            top = [f"[{f['severity']}] {f['issue']}" for f in k["review"].get("findings", [])[:6]]
            parts.append(f"Latest review ({k['engine']}): {('score ' + str(k.get('score')) + ', ') if k.get('score') is not None else ''}{k.get('verdict')}; " + " | ".join(top))
    for n in notes[:8]:
        parts.append(f"NOTE [{n['note_type']}] {n['title']}: {(n.get('body') or '')[:300]}")
    return "\n".join(parts)[:max_chars]


COPILOT_SYSTEM = (
    "You are the OncoResearch AI Co-Pilot: an experienced translational-oncology lab partner and a rigorous scientific "
    "opponent. Analyse the user's project context, cross-check parameters (doses, units, n, power, controls), warn about "
    "methodological pitfalls, and challenge assumptions constructively but uncompromisingly. Be quantitative and concise. "
    "Dosage statements are research-level estimates: never present them as clinical instructions; remind the user to verify "
    "against primary literature, prescribing information and institutional safety/ethics review. If data are missing, say "
    "exactly what is needed. End with one pointed challenge question when useful. Never invent citations."
)

REVIEW_SYSTEM = (
    "You are a strict, senior peer reviewer for a high-impact oncology journal. Aggressively challenge assumptions; flag "
    "statistical flaws (underpowered tests, pseudo-replication, multiplicity, p-hacking), missing controls, model validity "
    "problems, over-interpretation and translational leaps. Structure the output as: 1) Overall assessment; 2) Critical "
    "flaws; 3) Major concerns; 4) Minor points; 5) Required additional experiments; 6) Recommendation (no numerical score). "
    "Be specific and quantitative. Do not flatter. Do NOT give a numerical score. Support every point with a verbatim quotation from the submitted text enclosed in « » characters; never invent quotations, citations, data or results; state uncertainty; separate missing information from confirmed errors."
)


def get_api_key() -> str:
    return (st.session_state.get("api_key") or os.environ.get("ANTHROPIC_API_KEY") or "").strip()


def llm_complete(system: str, messages: list[dict], max_tokens: int = 1800) -> tuple[str | None, str | None]:
    key = get_api_key()
    if not key:
        return None, "no_key"
    try:
        import anthropic  # lazy import: optional dependency
    except ImportError:
        return None, "The 'anthropic' package is not installed (pip install anthropic)."
    try:
        client = anthropic.Anthropic(api_key=key, timeout=90.0)
        resp = client.messages.create(model=LLM_MODEL, max_tokens=max_tokens, system=system, messages=messages)
        text = "".join(getattr(b, "text", "") for b in resp.content)
        return text.strip(), None
    except Exception as exc:  # noqa: BLE001
        return None, f"LLM request failed: {type(exc).__name__}: {str(exc)[:200]}"


# ---------------------------------------------------------------------------
# LOCAL CO-PILOT (offline expert engine – used when no API key is configured)
# ---------------------------------------------------------------------------
def local_copilot_reply(question: str, case: dict, exps: list[dict], calcs: list[dict], critiques: list[dict]) -> str:
    q = question.lower()
    out: list[str] = []
    if not exps:
        return ("I don't see any experiments in this case yet. Create one in **Research Workspace → Protocol** "
                "(hypothesis, design, statistical plan) and I'll cross-check it line by line.\n\n"
                "**Challenge:** Before you run anything — what exact result would falsify your idea?")
    exp = exps[0]
    ec = [c for c in calcs if c["experiment_id"] == exp["id"]]
    k = latest_by_kind(ec)
    ekc = [c for c in critiques if c["experiment_id"] == exp["id"]]
    stats = exp.get("stats") or {}
    derived = stats_summary(stats) if stats else {}

    def dose_block():
        r = k.get("in_vivo", {}).get("results")
        if not r:
            return ["**Dose conversion:** no HED calculation is stored for this experiment. The published Km arithmetic is: human mg/m² = animal mg/kg × Km "
                    "(mouse 3, rat 6, dog 20); HED mg/kg = animal mg/kg × Km_animal / 37. It is an arithmetic conversion only, not a dosing recommendation."]
        b = [f"**Dose conversion ({r['drug']}, {r['species']}):** {r['animal_dose_mg_kg']:g} mg/kg → HED **{r['hed_mg_kg']:.3g} mg/kg** "
             f"({r['hed_mg_m2']:.3g} mg/m²) ≈ {r['human_total_mg']:.0f} mg for {r['human_bw']:g} kg (arithmetic conversion; no safety conclusion)."]
        b += [f"- {'⛔' if f['level'] == 'RED' else '⚠️' if f['level'] == 'AMBER' else 'ℹ️'} {f['msg']}" for f in r.get("flags", [])]
        if r.get("mrsd_mg_kg"):
            b.append(f"- NOAEL-based arithmetic of the published method (÷ safety factor {r['safety_factor']:g}): {r['mrsd_mg_kg']:.3g} mg/kg — an illustration of the method, not a recommended dose.")
        b.append("_Educational conversion arithmetic only — it cannot establish safety and is not a dosing recommendation._")
        return b

    def stats_block():
        if not stats or not stats.get("n_per_group"):
            return ["**Statistics:** no statistical plan stored. I need n per group, means, SD, test and number of comparisons."]
        b = [f"**Statistics:** n = {stats['n_per_group']}/group, test = {stats.get('test', '—')}, "
             f"comparisons = {stats.get('n_comparisons', 1)} ({stats.get('correction', 'None')} correction)."]
        if derived.get("d") is not None:
            b.append(f"- Cohen's d = {derived['d']:.2f}; power = {derived.get('power', 0) * 100:.0f} % "
                     f"({derived.get('power_adj', 0) * 100:.0f} % after multiplicity); required n ≈ {derived.get('n_required')}/group.")
        if str(stats.get("replicate_type", "")).startswith("Technical"):
            b.append("- ⛔ You are treating technical replicates as n — pseudo-replication.")
        return b

    def vitro_block():
        r = k.get("in_vitro", {}).get("results")
        if not r:
            return ["**Dose-response:** nothing stored yet. Enter ≥ 6 concentrations in triplicate and I'll fit the 4PL curve."]
        if r.get("status") in ("not_identifiable", "failed"):
            return [f"**{r['kind']}: NOT IDENTIFIABLE** — no estimate can be reported. Reasons: " + "; ".join(f["msg"] for f in r.get("flags", [])[:3])]
        ci = r.get("ic50_ci")
        b = [f"**{r['kind']}:** {fnum(r['ic50'])} {r['unit']}" + (f" (95 % CI {fnum(ci[0])}–{fnum(ci[1])})" if ci else "") +
             f"; Hill {fnum(r.get('hill'), 3)}; R² {fnum(r.get('r2'), 3)}; max effect {fnum(r['trend']['max_effect_pct'], 3)} %."]
        b += [f"- ⚠️ {f['msg']}" for f in r.get("flags", [])]
        return b

    def dock_block():
        r = k.get("docking", {}).get("results")
        if not r:
            return ["**Docking:** no evaluation stored. Provide ΔG values (kcal/mol) per ligand; anything above −6.0 is flagged weak."]
        b = [f"**Docking vs {r.get('target') or 'target'}:** best {r['best']} at {r['best_dg']:.2f} kcal/mol; "
             f"{r['n_weak']}/{r['n']} below the user-set screening threshold (a score is not a measured affinity)."]
        b += [f"- ⚠️ {f['msg']}" for f in r.get("flags", [])[:4]]
        return b

    matched = False
    if re.search(r"\b(dose|dosage|dosing|mg/kg|hed|mtd|noael|toxic|safe)", q):
        out += dose_block()
        matched = True
    if re.search(r"(statist|power|sample size|\bn\b|p-?value|significan|replicate|anova|t-?test|multiple|correction)", q):
        out += stats_block()
        matched = True
    if re.search(r"(ic50|ec50|viability|dose-response|curve|potency|mtt|cell line|in vitro)", q):
        out += vitro_block()
        matched = True
    if re.search(r"(dock|binding|affinity|ligand|pocket|kcal|protein|target)", q):
        out += dock_block()
        matched = True
    if re.search(r"(control|design|protocol|weakness|flaw|critic|review|problem|pitfall|mistake|wrong|improve)", q):
        if ekc:
            rv = ekc[0]["review"]
            out.append(f"**Latest review ({ekc[0]['engine']}):** " + (f"score {ekc[0].get('score')}/100 — " if ekc[0].get('score') is not None else "") + f"{ekc[0].get('verdict')}.")
            out += [f"- [{f['severity']}] {f['issue']} → *{f['recommendation']}*" for f in rv.get("findings", [])[:6]]
        else:
            rv = to_legacy_review(review_experiment(exp, ec))
            out.append(f"**Instant review:** {rv['summary']}")
            out += [f"- [{f['severity']}] {f['issue']} → *{f['recommendation']}*" for f in rv["findings"][:6]]
        matched = True
    if re.search(r"(next step|what now|plan|prioriti|todo|recommend)", q) and not matched:
        rv = to_legacy_review(review_experiment(exp, ec))
        out.append("**Priority actions (highest impact first):**")
        out += [f"{i}. {f['recommendation']}  _(fixes: {f['issue']})_" for i, f in enumerate(rv["findings"][:5], 1)]
        matched = True
    if not matched:
        rv = to_legacy_review(review_experiment(exp, ec))
        out.append(f"**Project status — {exp['title']}** ({', '.join(exp.get('study_types') or []) or 'no study type set'}).")
        out.append(rv["summary"])
        out += [f"- [{f['severity']}] {f['issue']}" for f in rv["findings"][:4]]
        out.append("Ask me specifically about **dosing**, **statistics/power**, **IC50 results**, **docking**, "
                   "**controls/design**, or **next steps** for sharper answers.")
    challenge = {
        "dose": "Challenge: is your dose justified by exposure (free Cmax/AUC vs IC50), or only by what the mouse tolerated?",
        "stat": "Challenge: if you repeat this experiment 10 times, how many times do you expect p < 0.05 — and is that number acceptable?",
        "vitro": "Challenge: does the effect survive in a non-malignant line and an orthogonal viability assay?",
        "dock": "Challenge: would your docking protocol correctly rank a set of known inactives (decoys)?",
    }
    key = "dose" if re.search(r"dos|hed|mg", q) else "stat" if re.search(r"stat|power|\bn\b|p-?val", q) else \
        "dock" if re.search(r"dock|bind", q) else "vitro"
    out.append("\n" + challenge[key])
    out.append("\n_Research-level guidance only — verify against primary literature, prescribing information and your safety/ethics committee._")
    return "\n".join(out)


# ---------------------------------------------------------------------------
# REPORT ENGINE: neutral document model -> DOCX / PDF / XLSX
# ---------------------------------------------------------------------------
def dose_response_png(res: dict) -> bytes | None:
    try:
        pts = [p for p in res.get("points", []) if p["conc"] > 0]
        if not pts:
            return None
        fig, ax = plt.subplots(figsize=(6.2, 3.6), dpi=170)
        ax.set_xscale("log")
        cx = [p["conc"] for p in pts]
        cy = [p["mean"] for p in pts]
        ce = [p["sd"] or 0 for p in pts]
        ax.errorbar(cx, cy, yerr=ce, fmt="o", color="#0b2236", ecolor="#5b6f82", capsize=3, ms=5, label="Mean ± SD")
        cur = res.get("curve") or {}
        if cur.get("x"):
            ax.plot(cur["x"], cur["y"], color="#0d9488", lw=2, label="4PL fit" if res.get("hill") else "Interpolation")
        if res.get("ic50"):
            ax.axvline(res["ic50"], color="#dc2626", ls="--", lw=1)
            ax.annotate(f"{res.get('kind', 'IC50')} = {fnum(res['ic50'])} {res.get('unit', '')}", (res["ic50"], 50),
                        textcoords="offset points", xytext=(6, 8), fontsize=8, color="#dc2626")
        ax.axhline(50, color="#94a3b8", lw=0.7, ls=":")
        ax.set_xlabel(f"Concentration ({res.get('unit', 'µM')})", fontsize=9)
        ax.set_ylabel("Response (% of control)", fontsize=9)
        ax.grid(True, which="both", alpha=0.2)
        ax.legend(fontsize=8, frameon=False)
        ax.tick_params(labelsize=8)
        for s in ("top", "right"):
            ax.spines[s].set_visible(False)
        fig.tight_layout()
        buf = io.BytesIO()
        fig.savefig(buf, format="png")
        plt.close(fig)
        return buf.getvalue()
    except Exception:  # noqa: BLE001
        plt.close("all")
        return None


def invitro_rows(r: dict) -> list[list[str]]:
    ci = r.get("ic50_ci")
    u = r.get("unit", "")
    return [
        [f"{r.get('kind', 'IC50')} (relative)", f"{fnum(r.get('ic50'), 4)} {u}"],
        ["95 % confidence interval", f"{fnum(ci[0], 4)} – {fnum(ci[1], 4)} {u}" if ci else "—"],
        ["Absolute IC50 (50 % response)", f"{fnum(r.get('ic50_abs'), 4)} {u}" if r.get("ic50_abs") else "—"],
        ["Hill slope", fnum(r.get("hill"), 3)],
        ["R² / RMSE", f"{fnum(r.get('r2'), 3)} / {fnum(r.get('rmse'), 3)}"],
        ["Response at highest concentration", f"{fnum(r['trend']['response_at_max_conc'], 3)} %"],
        ["Maximum effect vs control", f"{fnum(r['trend']['max_effect_pct'], 3)} %"],
        ["Trend (slope per log10)", f"{fnum(r['trend'].get('slope_per_log10'), 3)} %/log ({r['trend']['direction']})"],
        ["Concentrations / min. replicates", f"{r.get('n_conc')} / {r.get('min_replicates')}"],
        ["Method", r.get("method", "")],
        ["Quality status", level_label(r.get("level", "GREEN"))],
    ] + ([["Analysis status", r.get("status", "")], ["Analysis ID", r.get("analysis_id", "")],
          ["Algorithm / software version", f"{r['scientific']['algorithm_version']} / {r['scientific']['software_version']}"],
          ["Input checksum (SHA-256)", r["scientific"]["input_checksum"]]] if r.get("scientific") else [])


def hed_rows(r: dict) -> list[list[str]]:
    rows = [
        ["Agent / species", f"{r['drug']} / {r['species']}"],
        ["Animal dose", f"{fnum(r['animal_dose_mg_kg'], 4)} mg/kg (Km {r['km_animal']})"],
        ["HED (mg/kg) = dose × Km_animal / 37", f"{fnum(r['hed_mg_kg'], 4)} mg/kg"],
        ["HED (BSA basis)", f"{fnum(r['hed_mg_m2'], 4)} mg/m²"],
        [f"Total for {fnum(r['human_bw'], 3)} kg body weight", f"{fnum(r['human_total_mg'], 4)} mg (conversion arithmetic)"],
    ]
    if r.get("mrsd_mg_kg"):
        rows.append([f"NOAEL-based arithmetic (NOAEL {fnum(r['noael_mg_kg'])} mg/kg ÷ SF {fnum(r['safety_factor'])}) — not a recommended dose",
                     f"{fnum(r['mrsd_mg_kg'], 4)} mg/kg ({fnum(r['mrsd_total_mg'], 4)} mg)"])
    if r.get("ref_max_mg_m2"):
        rows.append(["User-supplied reference value (unverified)", f"{fnum(r['ref_max_mg_m2'])} mg/m² — {r.get('ref_kind') or 'reference'}; source: {r.get('ref_source') or 'not recorded (legacy result)'}; "
                                                                  f"converted dose = {fnum((r.get('ref_ratio') or 0) * 100, 3)} % of it"])
    else:
        rows.append(["Comparison with a dose limit", "None made (no reference value with a source was supplied)"])
    rows.append(["Automated warnings", str(len([f for f in r.get("flags", []) if f.get("level") in ("RED", "AMBER")]))])
    return rows


def docking_table(r: dict) -> tuple[list[str], list[list[str]]]:
    tbl = r.get("table", [])
    has_ki = any(t.get("ki_nm") is not None for t in tbl)
    best = r.get("best_dg")
    head = ["Rank", "Group", "Ligand", f"Score ({r.get('score_unit', 'kcal/mol')})", "Δ to best", "LE", "Status vs threshold"] + (["Ki-equivalent (nM)*"] if has_ki else [])
    rows = []
    for t in tbl:
        row = [str(t["rank"]), str(t.get("rank_group", "—")), t["ligand"], f"{t['dg']:.2f}", f"{abs(t['dg'] - best):.2f}" if best is not None else "—",
               fnum(t.get("le"), 2), t["class"]]
        if has_ki:
            row.append(fnum(t.get("ki_nm"), 3))
        rows.append(row)
    return head, rows


def stats_rows(s: dict) -> list[list[str]]:
    if not s or not s.get("n_per_group"):
        return [["Statistical plan", "Not provided"]]
    d = stats_summary(s)
    rows = [["n per group / groups", f"{s.get('n_per_group')} / {s.get('n_groups', 2)}"],
            ["Replicate unit", s.get("replicate_type", "—")], ["Test / α", f"{s.get('test', '—')} / {s.get('alpha', 0.05)}"],
            ["Comparisons / correction", f"{s.get('n_comparisons', 1)} / {s.get('correction', 'None')}"],
            ["Randomised / blinded", f"{'yes' if s.get('randomized') else 'no'} / {'yes' if s.get('blinded') else 'no'}"]]
    if d.get("d") is not None:
        rows.append(["Cohen's d", fnum(d["d"], 3)])
    if d.get("power") is not None:
        rows.append(["Power (nominal / multiplicity-adjusted)", f"{d['power'] * 100:.0f} % / {d['power_adj'] * 100:.0f} %"])
        rows.append(["Required n per group", str(d.get("n_required") or "—")])
    return rows


def build_report_data(user: dict, case: dict, exps: list[dict], calcs: list[dict], critiques: list[dict],
                      notes: list[dict], chat: list[dict], include_chat: bool = False) -> dict:
    items = []
    for e in exps:
        ec = [c for c in calcs if c["experiment_id"] == e["id"]]
        ek = [k for k in critiques if k["experiment_id"] == e["id"]]
        items.append({"exp": e, "calcs": ec, "latest": latest_by_kind(ec), "reviews": ek})
    # ---- executive summary ----
    paras = [f"This report summarises {len(exps)} experiment(s) in the case “{case['name']}” "
             f"({case['case_type']}; {case.get('cancer_type') or 'cancer type not specified'}; status: {case['status']}). "
             f"{('Case summary: ' + case['summary']) if case.get('summary') else ''}".strip()]
    n_red = 0
    key_rows: list[list[str]] = []
    actions: list[str] = []
    for it in items:
        e, k = it["exp"], it["latest"]
        bits = []
        if "in_vitro" in k:
            r = k["in_vitro"]["results"]
            bits.append(f"{r.get('kind', 'IC50')} {fnum(r.get('ic50'), 3)} {r.get('unit', '')} (R² {fnum(r.get('r2'), 3)})")
            key_rows.append([e["title"], f"{r.get('kind', 'IC50')}", f"{fnum(r.get('ic50'), 3)} {r.get('unit', '')}",
                             level_label(r.get("level", "GREEN"))])
            n_red += sum(f["level"] == "RED" for f in r.get("flags", []))
        if "in_vivo" in k:
            r = k["in_vivo"]["results"]
            bits.append(f"HED {fnum(r.get('hed_mg_kg'), 3)} mg/kg ({level_label(r.get('level', 'GREEN'))})")
            key_rows.append([e["title"], "HED", f"{fnum(r.get('hed_mg_kg'), 3)} mg/kg ({fnum(r.get('hed_mg_m2'), 3)} mg/m²)",
                             level_label(r.get("level", "GREEN"))])
            n_red += sum(f["level"] == "RED" for f in r.get("flags", []))
        if "docking" in k:
            r = k["docking"]["results"]
            bits.append(f"best docking ΔG {fnum(r.get('best_dg'), 3)} kcal/mol ({r.get('best')}); {r.get('n_weak')} weak binder(s)")
            key_rows.append([e["title"], "Best ΔG", f"{fnum(r.get('best_dg'), 3)} kcal/mol – {r.get('best')}",
                             level_label(r.get("level", "GREEN"))])
        if it["reviews"]:
            rv = it["reviews"][0]
            cnt = rv["review"].get("counts") or {}
            if rv.get("score") is None:
                bits.append("structured review (no score): " + (", ".join(f"{n} {s.lower()}" for s, n in cnt.items() if n) or "no findings") + " — AI-generated, unvalidated")
                key_rows.append([e["title"], "Structured review", ", ".join(f"{n} {s.lower()}" for s, n in cnt.items() if n) or "no findings",
                                 "CRITICAL" if cnt.get("CRITICAL") else "CAUTION" if cnt.get("MAJOR") else "NO FLAG RAISED"])
            else:
                bits.append(f"legacy keyword-review score {rv.get('score')}/100 (unvalidated heuristic)")
                key_rows.append([e["title"], "Legacy review score (unvalidated)", f"{rv.get('score')}/100", "CAUTION"])
            for f in rv["review"].get("findings", [])[:3]:
                if f["severity"] in ("CRITICAL", "MAJOR") and f.get("decision") != "reject":
                    actions.append(f"{e['title']}: {f['recommendation']}")
        paras.append(f"{e['title']} — " + ("; ".join(bits) if bits else "no calculations or reviews stored yet") + ".")
    if n_red:
        paras.append(f"Safety / quality guardrails: {n_red} critical flag(s) were raised by the calculation engine and "
                     "require resolution before the data are used for decision-making.")
    if actions:
        paras.append("Priority actions: " + " | ".join(actions[:5]))
    return {
        "title": f"Research Report — {case['name']}", "generated": utcnow() + " UTC", "author": user.get("full_name", ""),
        "institution": user.get("institution", ""), "case": case, "items": items, "executive": paras,
        "key_rows": key_rows, "notes": notes, "chat": chat[-12:] if include_chat else [], "disclaimer": DISCLAIMER,
    }


def report_blocks(rep: dict) -> list[tuple]:
    B: list[tuple] = []
    case = rep["case"]
    B.append(("h1", "1. Executive Summary"))
    for p in rep["executive"]:
        B.append(("p", p))
    if rep["key_rows"]:
        B.append(("h2", "Key results at a glance"))
        B.append(("table", ["Experiment", "Metric", "Value", "Status"], rep["key_rows"], [3, 2, 3.2, 1.8]))
    B.append(("h1", "2. Case Overview"))
    B.append(("table", ["Field", "Value"], [["Case", case["name"]], ["Type", case["case_type"]],
                                            ["Cancer type", case.get("cancer_type") or "—"], ["Status", case["status"]],
                                            ["Created", case["created_at"] + " UTC"], ["Last updated", case["updated_at"] + " UTC"]],
              [2, 6]))
    sec = 3
    for it in rep["items"]:
        e, k = it["exp"], it["latest"]
        B.append(("pagebreak",))
        B.append(("h1", f"{sec}. Experiment: {e['title']}"))
        sec += 1
        B.append(("h2", "Protocol"))
        B.append(("table", ["Field", "Detail"], [
            ["Cancer type", e.get("cancer_type") or "—"], ["Model system", e.get("model_system") or "—"],
            ["Study types", ", ".join(e.get("study_types") or []) or "—"], ["Hypothesis", e.get("hypothesis") or "—"],
            ["Experimental design", e.get("design") or "—"]], [2, 6]))
        B.append(("h2", "Statistical plan"))
        B.append(("table", ["Parameter", "Value"], stats_rows(e.get("stats") or {}), [3.5, 4.5]))
        if "in_vitro" in k:
            r = k["in_vitro"]["results"]
            B.append(("h2", f"In vitro: {r.get('kind', 'IC50')} analysis — {k['in_vitro'].get('label') or ''}"))
            B.append(("table", ["Parameter", "Value"], invitro_rows(r), [3.5, 4.5]))
            png = dose_response_png(r)
            if png:
                B.append(("image", png, 5.6))
            pts = [[fnum(p["conc"], 4), fnum(p["mean"], 4), fnum(p["sd"], 3), str(p["n"])] for p in r.get("points", [])]
            B.append(("table", [f"Conc. ({r.get('unit', '')})", "Mean response (%)", "SD", "n"], pts, [2, 2, 2, 1]))
            for f in r.get("flags", []):
                B.append(("alert", f["level"], f["msg"]))
        if "in_vivo" in k:
            r = k["in_vivo"]["results"]
            B.append(("h2", "In vivo: Human Equivalent Dose (BSA / Km scaling)"))
            B.append(("table", ["Parameter", "Value"], hed_rows(r), [3.8, 4.2]))
            B.append(("alert", "AMBER", HED_NOTICE))
            for f in r.get("flags", []):
                B.append(("alert", f["level"], f["msg"]))
        if "docking" in k:
            r = k["docking"]["results"]
            B.append(("h2", f"Molecular docking — {r.get('target') or 'target'}"))
            head, rows = docking_table(r)
            B.append(("table", head, rows, [0.8, 0.8, 2.2, 1.3, 1.1, 0.9, 2.6] + ([1.5] if len(head) == 8 else [])))
            if len(head) == 8:
                B.append(("p", "* Ki-equivalent is a thermodynamic conversion of the docking score; it is not a measured or predicted Ki."))
            for f in r.get("flags", []):
                B.append(("alert", f["level"], f["msg"]))
        if it["reviews"]:
            rv = it["reviews"][0]
            rev = rv["review"]
            v2 = rev.get("version") == "2"
            B.append(("h2", f"AI review ({rv['engine']})" + ("" if rv.get("score") is None else f" — legacy score {rv.get('score')}/100 (unvalidated heuristic)")))
            B.append(("p", f"{rv.get('verdict')}. " + ("Generated by deterministic rules and arithmetic; it is not a validated assessment of scientific quality and has not been checked by an expert. "
                                                        "Missing information means a pattern was not found in the submitted text, not a confirmed error." if v2 else
                                                        "Produced by a legacy or language-model reviewer; findings are unverified.")))
            if rev.get("findings"):
                if v2:
                    def _ev(f):
                        return "; ".join(evidence_to_str(e) for e in f.get("evidence", []))
                    def _dec(f):
                        d = f.get("decision", "pending")
                        return {"pending": "pending", "accept": "ACCEPTED by researcher", "reject": "REJECTED by researcher", "defer": "deferred"}[d] + (f": {f['decision_note']}" if f.get("decision_note") else "")
                    B.append(("table", ["ID / Severity", "Type", "Issue", "Evidence", "Recommendation", "Researcher decision"],
                              [[f"{f['id']} {f['severity']}", f["type"].replace("_", " "), f["issue"], _ev(f), f["recommendation"], _dec(f)] for f in rev["findings"]],
                              [1.3, 1.2, 2.4, 2.8, 2.4, 1.4]))
                else:
                    B.append(("table", ["Severity", "Category", "Issue", "Recommendation"],
                              [[f["severity"], f["category"], f["issue"], f["recommendation"]] for f in rev["findings"]], [1.3, 1.7, 3.6, 3.6]))
            if rev.get("dimension_coverage"):
                B.append(("table", ["Review dimension", "Findings", "Status"], [[c["dimension"], str(c["n_findings"]), c["status"]] for c in rev["dimension_coverage"]], [3, 1, 4]))
            if rev.get("strengths"):
                B.append(("bullets", ["Strength: " + s for s in rev["strengths"]]))
            if rev.get("questions"):
                B.append(("p", "Reviewer challenge questions:"))
                B.append(("bullets", rev["questions"]))
            if rev.get("limitations"):
                B.append(("p", "Limitations of this review:"))
                B.append(("bullets", rev["limitations"]))
            if rev.get("quote_check") is not None:
                qc = rev["quote_check"]
                B.append(("alert", "AMBER", f"Quote check: {sum(1 for q in qc if q['found_verbatim'])} of {len(qc)} quoted passage(s) were found verbatim in the submission; unverified quotes must be disregarded."))
            if rv.get("narrative") and rv["engine"].startswith("LLM"):
                B.append(("h2", "Narrative (language-model output — not validated)"))
                for para in strip_md(rv["narrative"]).split("\n\n"):
                    B.append(("p", para))
    if rep["notes"]:
        B.append(("pagebreak",))
        B.append(("h1", f"{sec}. Case Notes & Observations"))
        sec += 1
        B.append(("table", ["Date (UTC)", "Type", "Title", "Note"],
                  [[n["created_at"], n["note_type"], n["title"], n.get("body") or ""] for n in rep["notes"]], [2, 1.6, 2.4, 4.4]))
    if rep["chat"]:
        B.append(("h1", f"{sec}. Co-Pilot Discussion Digest"))
        sec += 1
        for m in rep["chat"]:
            B.append(("p", f"{'Researcher' if m['role'] == 'user' else 'Co-Pilot'} ({m['created_at']}): {strip_md(m['content'])[:900]}"))
    B.append(("h1", "Disclaimer"))
    B.append(("p", rep["disclaimer"]))
    return B


# ---------------------------- DOCX ----------------------------------------
def _shade(cell, hex_fill: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def _cell_text(cell, text: str, bold: bool = False, size: float = 8.5, color: RGBColor | None = None) -> None:
    cell.text = ""
    par = cell.paragraphs[0]
    par.paragraph_format.space_after = Pt(1)
    run = par.add_run(clean_text(text))
    run.bold = bold
    run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color


def _add_field(par, instr: str) -> None:
    for kind, txt in (("begin", None), (None, instr), ("end", None)):
        run = par.add_run()
        run.font.size = Pt(8)
        if kind:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = txt
        run._r.append(el)


_SEV_FILL = {"CRITICAL": "FCA5A5", "RED": "FCA5A5", "MAJOR": "FCD34D", "AMBER": "FDE68A", "MINOR": "BFDBFE", "GREEN": "A7F3D0",
             "CRITICAL ": "FCA5A5"}


def build_docx(rep: dict) -> bytes:
    doc = Document()
    sec0 = doc.sections[0]
    sec0.left_margin = sec0.right_margin = Inches(0.9)
    sec0.top_margin = Inches(0.9)
    sec0.bottom_margin = Inches(0.8)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    for name, size in (("Heading 1", 16), ("Heading 2", 12.5), ("Title", 24)):
        st_ = doc.styles[name]
        st_.font.name = "Calibri"
        st_.font.size = Pt(size)
        st_.font.bold = True
        st_.font.color.rgb = RGBColor(0x0B, 0x22, 0x36) if name != "Heading 2" else RGBColor(0x0D, 0x94, 0x88)
    # header / footer
    hp = sec0.header.paragraphs[0]
    hr = hp.add_run(f"{APP_NAME}  ·  Confidential research report")
    hr.font.size = Pt(8)
    hr.font.color.rgb = RGBColor(0x5B, 0x6F, 0x82)
    fp = sec0.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r0 = fp.add_run(f"{rep['case']['name']}  ·  Generated {rep['generated']}  ·  Page ")
    r0.font.size = Pt(8)
    _add_field(fp, "PAGE")
    # title block
    t = doc.add_paragraph(style="Title")
    t.add_run(clean_text(rep["title"]))
    sub = doc.add_paragraph()
    sr = sub.add_run(f"Prepared by {rep['author']}" + (f", {rep['institution']}" if rep["institution"] else "") +
                     f"  |  {rep['generated']}")
    sr.font.size = Pt(10)
    sr.font.color.rgb = RGBColor(0x5B, 0x6F, 0x82)
    sub.paragraph_format.space_after = Pt(10)
    usable = 6.7  # inches
    for blk in report_blocks(rep):
        kind = blk[0]
        if kind == "h1":
            doc.add_heading(clean_text(blk[1]), level=1)
        elif kind == "h2":
            doc.add_heading(clean_text(blk[1]), level=2)
        elif kind == "p":
            para = doc.add_paragraph(clean_text(blk[1]))
            para.paragraph_format.space_after = Pt(6)
        elif kind == "bullets":
            for b in blk[1]:
                doc.add_paragraph(clean_text(b), style="List Bullet")
        elif kind == "pagebreak":
            doc.add_page_break()
        elif kind == "image":
            try:
                doc.add_picture(io.BytesIO(blk[1]), width=Inches(min(blk[2], usable)))
                doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            except Exception:  # noqa: BLE001
                pass
        elif kind == "alert":
            tbl = doc.add_table(rows=1, cols=1)
            tbl.style = "Table Grid"
            c = tbl.rows[0].cells[0]
            _cell_text(c, f"{level_label(blk[1])}: {blk[2]}", size=9)
            _shade(c, {"RED": "FEE2E2", "AMBER": "FEF3C7", "GREEN": "D1FAE5"}.get(blk[1], "E0F2FE"))
            doc.add_paragraph().paragraph_format.space_after = Pt(2)
        elif kind == "table":
            _, head, rows, weights = blk
            tbl = doc.add_table(rows=1, cols=len(head))
            tbl.style = "Table Grid"
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.autofit = False
            total = float(sum(weights))
            widths = [Inches(usable * w / total) for w in weights]
            for i, h in enumerate(head):
                _cell_text(tbl.rows[0].cells[i], h, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
                _shade(tbl.rows[0].cells[i], "0B2236")
            # repeat header row on page breaks
            trPr = tbl.rows[0]._tr.get_or_add_trPr()
            th = OxmlElement("w:tblHeader")
            th.set(qn("w:val"), "true")
            trPr.append(th)
            for ri, row in enumerate(rows):
                cells = tbl.add_row().cells
                for i, val in enumerate(row):
                    _cell_text(cells[i], str(val), bold=(len(head) == 2 and i == 0))
                    if ri % 2 == 1:
                        _shade(cells[i], "F1F5F9")
                    if str(val) in _SEV_FILL and i <= 1 or str(val) in ("CRITICAL", "CAUTION", "NO FLAG RAISED"):
                        _shade(cells[i], {"CAUTION": "FDE68A", "NO FLAG RAISED": "A7F3D0"}.get(str(val), _SEV_FILL.get(str(val), "F1F5F9")))
            for row in tbl.rows:
                for i, w in enumerate(widths):
                    row.cells[i].width = w
            doc.add_paragraph().paragraph_format.space_after = Pt(2)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------------------- PDF -----------------------------------------
_PDF_FONTS: dict[str, str] | None = None


def _pdf_fonts() -> dict[str, str]:
    """Register a Unicode TTF (DejaVu ships with matplotlib) so Greek/≥/→/− render; fall back to Helvetica."""
    global _PDF_FONTS
    if _PDF_FONTS is not None:
        return _PDF_FONTS
    try:
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        base = os.path.join(matplotlib.get_data_path(), "fonts", "ttf")
        pdfmetrics.registerFont(TTFont("DejaVu", os.path.join(base, "DejaVuSans.ttf")))
        pdfmetrics.registerFont(TTFont("DejaVu-Bold", os.path.join(base, "DejaVuSans-Bold.ttf")))
        pdfmetrics.registerFont(TTFont("DejaVu-Italic", os.path.join(base, "DejaVuSans-Oblique.ttf")))
        pdfmetrics.registerFontFamily("DejaVu", normal="DejaVu", bold="DejaVu-Bold", italic="DejaVu-Italic",
                                      boldItalic="DejaVu-Bold")
        _PDF_FONTS = {"regular": "DejaVu", "bold": "DejaVu-Bold"}
    except Exception:  # noqa: BLE001
        _PDF_FONTS = {"regular": "Helvetica", "bold": "Helvetica-Bold"}
    return _PDF_FONTS


def _pdf_safe(text: Any, fonts: dict[str, str]) -> str:
    s = xml_escape(clean_text(text)).replace("\n", "<br/>")
    if fonts["regular"] == "Helvetica":  # glyph fallback for the core font
        for a, b in (("Δ", "d"), ("≥", ">="), ("≤", "<="), ("→", "->"), ("≈", "~"), ("−", "-"), ("×", "x"), ("²", "2"),
                     ("µ", "u"), ("α", "alpha"), ("–", "-"), ("—", "-"), ("•", "-"), ("“", '"'), ("”", '"'), ("’", "'")):
            s = s.replace(a, b)
    return s


def build_pdf(rep: dict) -> bytes:
    fonts = _pdf_fonts()
    R, Bd = fonts["regular"], fonts["bold"]
    buf = io.BytesIO()
    page_w, page_h = A4
    lm = rm = 18 * mm
    avail = page_w - lm - rm
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=lm, rightMargin=rm, topMargin=24 * mm, bottomMargin=20 * mm,
                            title=clean_text(rep["title"]), author=clean_text(rep["author"]))
    ss = getSampleStyleSheet()
    s_title = ParagraphStyle("t", parent=ss["Title"], fontName=Bd, fontSize=22, leading=26, textColor=rl_colors.HexColor("#0b2236"),
                             alignment=0, spaceAfter=4)
    s_sub = ParagraphStyle("s", parent=ss["Normal"], fontName=R, fontSize=9, textColor=rl_colors.HexColor("#5b6f82"), spaceAfter=10)
    s_h1 = ParagraphStyle("h1", parent=ss["Heading1"], fontName=Bd, fontSize=15, leading=19, textColor=rl_colors.HexColor("#0b2236"),
                          spaceBefore=12, spaceAfter=6)
    s_h2 = ParagraphStyle("h2", parent=ss["Heading2"], fontName=Bd, fontSize=11.5, leading=15, textColor=rl_colors.HexColor("#0d9488"),
                          spaceBefore=9, spaceAfter=4)
    s_p = ParagraphStyle("p", parent=ss["BodyText"], fontName=R, fontSize=9.3, leading=13.2, spaceAfter=5, wordWrap="CJK")
    s_cell = ParagraphStyle("c", parent=s_p, fontSize=7.8, leading=10, spaceAfter=0)
    s_cellh = ParagraphStyle("ch", parent=s_cell, fontName=Bd, textColor=rl_colors.white)
    s_cellb = ParagraphStyle("cb", parent=s_cell, fontName=Bd)
    s_bullet = ParagraphStyle("b", parent=s_p, leftIndent=12, bulletIndent=2)
    fills = {"RED": "#fee2e2", "AMBER": "#fef3c7", "GREEN": "#d1fae5", "INFO": "#e0f2fe"}
    edges = {"RED": "#dc2626", "AMBER": "#d97706", "GREEN": "#059669", "INFO": "#2563eb"}
    story: list = [Paragraph(_pdf_safe(rep["title"], fonts), s_title),
                   Paragraph(_pdf_safe(f"Prepared by {rep['author']}" + (f", {rep['institution']}" if rep["institution"] else "") +
                                       f"  |  {rep['generated']}", fonts), s_sub)]
    for blk in report_blocks(rep):
        kind = blk[0]
        if kind == "h1":
            story.append(Paragraph(_pdf_safe(blk[1], fonts), s_h1))
        elif kind == "h2":
            story.append(Paragraph(_pdf_safe(blk[1], fonts), s_h2))
        elif kind == "p":
            story.append(Paragraph(_pdf_safe(blk[1], fonts), s_p))
        elif kind == "bullets":
            for b in blk[1]:
                story.append(Paragraph(_pdf_safe(b, fonts), s_bullet, bulletText="•" if R != "Helvetica" else "-"))
        elif kind == "pagebreak":
            story.append(PageBreak())
        elif kind == "image":
            try:
                iw, ih = ImageReader(io.BytesIO(blk[1])).getSize()
                w = min(avail, blk[2] * 72)
                story.append(RLImage(io.BytesIO(blk[1]), width=w, height=w * ih / iw))
                story.append(Spacer(1, 4))
            except Exception:  # noqa: BLE001
                pass
        elif kind == "alert":
            lvl = blk[1] if blk[1] in fills else "INFO"
            t = Table([[Paragraph(_pdf_safe(f"{level_label(lvl)}: {blk[2]}", fonts), s_cell)]], colWidths=[avail])
            t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), rl_colors.HexColor(fills[lvl])),
                                   ("LINEBEFORE", (0, 0), (0, -1), 3, rl_colors.HexColor(edges[lvl])),
                                   ("LEFTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 4),
                                   ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
            story += [t, Spacer(1, 3)]
        elif kind == "table":
            _, head, rows, weights = blk
            total = float(sum(weights))
            cw = [avail * w / total for w in weights]
            data = [[Paragraph(_pdf_safe(h, fonts), s_cellh) for h in head]]
            for row in rows:
                data.append([Paragraph(_pdf_safe(v, fonts), s_cellb if (len(head) == 2 and i == 0) else s_cell)
                             for i, v in enumerate(row)])
            t = Table(data, colWidths=cw, repeatRows=1)
            style = [("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor("#0b2236")),
                     ("GRID", (0, 0), (-1, -1), 0.4, rl_colors.HexColor("#cbd5e1")),
                     ("VALIGN", (0, 0), (-1, -1), "TOP"),
                     ("ROWBACKGROUNDS", (0, 1), (-1, -1), [rl_colors.white, rl_colors.HexColor("#f1f5f9")]),
                     ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                     ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]
            t.setStyle(TableStyle(style))
            story += [t, Spacer(1, 6)]

    def _decorate(canvas, d):
        canvas.saveState()
        canvas.setFont(R, 7.5)
        canvas.setFillColor(rl_colors.HexColor("#5b6f82"))
        canvas.drawString(lm, page_h - 14 * mm, f"{APP_NAME}  ·  Confidential research report")
        canvas.setStrokeColor(rl_colors.HexColor("#0d9488"))
        canvas.setLineWidth(1.2)
        canvas.line(lm, page_h - 16 * mm, page_w - rm, page_h - 16 * mm)
        canvas.drawString(lm, 11 * mm, _pdf_safe_plain(f"{rep['case']['name']}  ·  {rep['generated']}", fonts))
        canvas.drawRightString(page_w - rm, 11 * mm, f"Page {d.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=_decorate, onLaterPages=_decorate)
    return buf.getvalue()


def _pdf_safe_plain(text: str, fonts: dict[str, str]) -> str:
    s = clean_text(text)
    if fonts["regular"] == "Helvetica":
        s = s.encode("latin-1", "replace").decode("latin-1")
    return s


# ---------------------------- XLSX ----------------------------------------
def _xl(v: Any) -> Any:
    if isinstance(v, str):
        return clean_text(v)[:32000]
    return v


def build_xlsx(rep: dict) -> bytes:
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    case = rep["case"]
    sheets: dict[str, pd.DataFrame] = {}
    sheets["Summary"] = pd.DataFrame([
        ["Platform", f"{APP_NAME} v{APP_VERSION}"], ["Generated (UTC)", rep["generated"]], ["Author", rep["author"]],
        ["Institution", rep["institution"]], ["Case", case["name"]], ["Case type", case["case_type"]],
        ["Cancer type", case.get("cancer_type") or ""], ["Status", case["status"]], ["Experiments", len(rep["items"])],
        ["Executive summary", "\n\n".join(rep["executive"])], ["Disclaimer", rep["disclaimer"]]], columns=["Field", "Value"])
    exp_rows, vit_pts, vit_met, viv, dock, rev_rows = [], [], [], [], [], []
    for it in rep["items"]:
        e = it["exp"]
        s = e.get("stats") or {}
        d = stats_summary(s) if s.get("n_per_group") else {}
        exp_rows.append({"Experiment ID": e["id"], "Title": e["title"], "Cancer type": e.get("cancer_type"),
                         "Model system": e.get("model_system"), "Study types": ", ".join(e.get("study_types") or []),
                         "Hypothesis": e.get("hypothesis"), "Design": e.get("design"), "n per group": s.get("n_per_group"),
                         "Groups": s.get("n_groups"), "Replicate unit": s.get("replicate_type"), "Test": s.get("test"),
                         "Alpha": s.get("alpha"), "Comparisons": s.get("n_comparisons"), "Correction": s.get("correction"),
                         "Mean control": s.get("mean_ctrl"), "Mean treated": s.get("mean_trt"), "SD": s.get("sd"),
                         "Reported p": s.get("p_reported"), "Cohen d": d.get("d"), "Power": d.get("power"),
                         "Required n": d.get("n_required"), "Created (UTC)": e["created_at"]})
        for c in it["calcs"]:
            r = c["results"]
            if c["kind"] == "in_vitro":
                for p in r.get("points", []):
                    vit_pts.append({"Experiment ID": e["id"], "Calc ID": c["id"], "Label": c.get("label"),
                                    f"Conc ({r.get('unit', '')})": p["conc"], "Mean response (%)": p["mean"], "SD": p["sd"], "n": p["n"]})
                ci = r.get("ic50_ci") or [None, None]
                vit_met.append({"Experiment ID": e["id"], "Calc ID": c["id"], "Label": c.get("label"), "Type": r.get("kind"),
                                "Estimate": r.get("ic50"), "CI95 low": ci[0], "CI95 high": ci[1], "Absolute IC50": r.get("ic50_abs"),
                                "Unit": r.get("unit"), "Hill": r.get("hill"), "R2": r.get("r2"), "RMSE": r.get("rmse"),
                                "Top (y0)": r.get("y0"), "Bottom (yinf)": r.get("yinf"),
                                "Max effect %": r["trend"]["max_effect_pct"], "Trend slope/log10": r["trend"].get("slope_per_log10"),
                                "Status": level_label(r.get("level", "GREEN")), "Flags": " | ".join(f["msg"] for f in r.get("flags", [])),
                                "Created (UTC)": c["created_at"]})
            elif c["kind"] == "in_vivo":
                viv.append({"Experiment ID": e["id"], "Calc ID": c["id"], "Agent": r["drug"], "Species": r["species"],
                            "Animal dose (mg/kg)": r["animal_dose_mg_kg"], "Km animal": r["km_animal"], "Km human": r["km_human"],
                            "HED (mg/kg)": r["hed_mg_kg"], "HED (mg/m2)": r["hed_mg_m2"], "Human BW (kg)": r["human_bw"],
                            "Total human dose (mg)": r["human_total_mg"], "NOAEL (mg/kg)": r.get("noael_mg_kg"),
                            "NOAEL-based arithmetic (mg/kg; not a recommended dose)": r.get("mrsd_mg_kg"), "Animal MTD (mg/kg)": r.get("animal_mtd_mg_kg"),
                            "User-supplied reference (mg/m2; unverified)": r.get("ref_max_mg_m2"), "Reference kind": r.get("ref_kind"), "Reference source": r.get("ref_source"),
                            "Warnings": " | ".join(f["msg"] for f in r.get("flags", []) if f.get("level") in ("RED", "AMBER")),
                            "Note": "Conversion arithmetic only; not a dosing instruction; cannot establish safety.", "Analysis ID": r.get("analysis_id"), "Created (UTC)": c["created_at"]})
            elif c["kind"] == "docking":
                for t in r.get("table", []):
                    dock.append({"Experiment ID": e["id"], "Calc ID": c["id"], "Target": r.get("target"), "Rank": t["rank"], "Rank group": t.get("rank_group"),
                                 "Ligand": t["ligand"], f"Score ({r.get('score_unit', 'kcal/mol')})": t["dg"], "Ki-equivalent (nM; conversion of score, NOT an affinity)": t.get("ki_nm"),
                                 "Heavy atoms": t.get("heavy_atoms"), "Ligand efficiency": t.get("le"), "Status vs threshold": t["class"],
                                 "Below threshold (user heuristic)": "YES" if str(t["class"]).startswith(("Below", "WEAK", "Non-binding")) else "no",
                                 "Analysis ID": r.get("analysis_id")})
        for k in it["reviews"]:
            for f in k["review"].get("findings", []):
                rev_rows.append({"Experiment ID": e["id"], "Review ID": k["id"], "Engine": k["engine"], "Score": k.get("score"),
                                 "Verdict": k.get("verdict"), "Finding ID": f.get("id"), "Severity": f["severity"], "Type": f.get("type"), "Category": f["category"],
                                 "Issue": f["issue"], "Evidence": "; ".join(evidence_to_str(x) for x in f.get("evidence", [])),
                                 "Rationale": f["rationale"], "Recommendation": f["recommendation"], "Confidence": f.get("confidence"), "Uncertainty": f.get("uncertainty"),
                                 "Researcher decision": f.get("decision"), "Decision note": f.get("decision_note"), "Created (UTC)": k["created_at"]})
            if k["engine"].startswith("LLM") and k.get("narrative"):
                rev_rows.append({"Experiment ID": e["id"], "Review ID": k["id"], "Engine": k["engine"], "Score": k.get("score"),
                                 "Verdict": k.get("verdict"), "Severity": "NARRATIVE", "Category": "", "Issue": strip_md(k["narrative"]),
                                 "Rationale": "", "Recommendation": "", "Created (UTC)": k["created_at"]})
    sheets["Experiments"] = pd.DataFrame(exp_rows)
    sheets["InVitro_Data"] = pd.DataFrame(vit_pts)
    sheets["InVitro_Metrics"] = pd.DataFrame(vit_met)
    sheets["InVivo_HED"] = pd.DataFrame(viv)
    sheets["Docking"] = pd.DataFrame(dock)
    sheets["Peer_Review"] = pd.DataFrame(rev_rows)
    sheets["Case_Notes"] = pd.DataFrame([{"Date (UTC)": n["created_at"], "Type": n["note_type"], "Title": n["title"],
                                          "Note": n.get("body")} for n in rep["notes"]])
    if rep["chat"]:
        sheets["Chat_Digest"] = pd.DataFrame([{"Date (UTC)": m["created_at"], "Role": m["role"], "Message": strip_md(m["content"])}
                                              for m in rep["chat"]])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in sheets.items():
            if df.empty:
                df = pd.DataFrame({"Info": ["No data for this section"]})
            df = df.apply(lambda col: col.map(_xl) if col.dtype == object else col)
            df.to_excel(xw, sheet_name=name[:31], index=False)
        head_fill = PatternFill("solid", fgColor="0B2236")
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = head_fill
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            for ci, col in enumerate(ws.columns, 1):
                mx = 8
                for cell in col:
                    if isinstance(cell.value, str):
                        cell.data_type = "s"  # never interpret user text as a formula
                        cell.alignment = Alignment(wrap_text=True, vertical="top")
                    mx = max(mx, min(len(str(cell.value)) if cell.value is not None else 0, 60))
                ws.column_dimensions[get_column_letter(ci)].width = mx + 2
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions
    return buf.getvalue()


# ---------------------------------------------------------------------------
# 3D STRUCTURE HELPERS (server-side PDB parsing + 3Dmol.js client-side rendering)
# ---------------------------------------------------------------------------
NON_LIGAND_RESN = {"HOH", "WAT", "DOD", "NA", "CL", "K", "MG", "ZN", "CA", "SO4", "PO4", "GOL", "EDO", "PEG", "ACT", "DMS",
                   "FMT", "MN", "FE", "CU", "NI", "CD", "IOD", "BR", "NO3", "TRS", "MES", "EPE", "BME", "PG4", "PGE", "1PE",
                   "CO", "HG", "SR", "CS", "RB", "LI", "NH4", "ACE", "NH2", "MPD", "IPA", "EOH"}
PDB_ID_RE = re.compile(r"^[0-9][A-Za-z0-9]{3}$")


def _element(line: str) -> str:
    el = line[76:78].strip() if len(line) >= 78 else ""
    if not el:
        name = line[12:16].strip()
        m = re.search(r"[A-Za-z]", name)
        el = m.group(0) if m else "C"
    return el.upper()


def parse_pdb_atoms(text: str) -> list[dict]:
    atoms = []
    for line in text.splitlines():
        if line.startswith(("ATOM  ", "HETATM")) and len(line) >= 54:
            try:
                atoms.append({
                    "rec": line[:6].strip(), "name": line[12:16].strip(), "resn": line[17:20].strip(),
                    "chain": line[21].strip() or "-", "resi": int(line[22:26]),
                    "x": float(line[30:38]), "y": float(line[38:46]), "z": float(line[46:54]), "el": _element(line)})
            except ValueError:
                continue
    return atoms


def detect_ligands(atoms: list[dict]) -> list[dict]:
    cnt: Counter = Counter()
    for a in atoms:
        if a["rec"] == "HETATM" and a["resn"] not in NON_LIGAND_RESN and a["el"] != "H":
            cnt[(a["resn"], a["chain"], a["resi"])] += 1
    out = [{"resn": k[0], "chain": k[1], "resi": k[2], "n_atoms": v} for k, v in cnt.items() if v >= 6]
    out.sort(key=lambda d: -d["n_atoms"])
    return out


def pocket_analysis(atoms: list[dict], lig_atoms: list[dict], cutoff: float = 5.0) -> pd.DataFrame:
    prot = [a for a in atoms if a["rec"] == "ATOM" and a["el"] != "H"]
    lig = [a for a in lig_atoms if a["el"] != "H"]
    if not prot or not lig:
        return pd.DataFrame()
    P = np.array([[a["x"], a["y"], a["z"]] for a in prot])
    L = np.array([[a["x"], a["y"], a["z"]] for a in lig])
    d = np.linalg.norm(P[:, None, :] - L[None, :, :], axis=2)
    pol_p = np.array([a["el"] in ("N", "O") for a in prot])
    pol_l = np.array([a["el"] in ("N", "O") for a in lig])
    rows: dict[tuple, dict] = {}
    for i, a in enumerate(prot):
        dmin = float(d[i].min())
        if dmin > cutoff:
            continue
        key = (a["chain"], a["resi"], a["resn"])
        r = rows.setdefault(key, {"Residue": f"{a['resn']}{a['resi']}", "Chain": a["chain"], "Min distance (Å)": 99.0,
                                  "Contacts ≤ 4 Å": 0, "Polar contact (Å)": None})
        r["Min distance (Å)"] = min(r["Min distance (Å)"], dmin)
        r["Contacts ≤ 4 Å"] += int((d[i] <= 4.0).sum())
        if pol_p[i] and pol_l.any():
            dp = float(d[i][pol_l].min())
            if dp <= 3.5 and (r["Polar contact (Å)"] is None or dp < r["Polar contact (Å)"]):
                r["Polar contact (Å)"] = dp
    df = pd.DataFrame(rows.values())
    if df.empty:
        return df
    df["Min distance (Å)"] = df["Min distance (Å)"].round(2)
    df["Polar contact (Å)"] = df["Polar contact (Å)"].map(lambda v: round(v, 2) if v is not None and not pd.isna(v) else None)
    df["H-bond candidate"] = df["Polar contact (Å)"].map(lambda v: "yes" if v is not None and not pd.isna(v) else "")
    return df.sort_values("Min distance (Å)").reset_index(drop=True)


@st.cache_data(show_spinner=False, ttl=86400)
def fetch_pdb(pdb_id: str) -> str:
    """Server-side RCSB download. Raises on failure (exceptions are not cached)."""
    if not PDB_ID_RE.match(pdb_id):
        raise ValueError("A PDB ID is 4 characters, e.g. 1M17.")
    url = f"https://files.rcsb.org/download/{pdb_id.upper()}.pdb"
    req = urllib.request.Request(url, headers={"User-Agent": f"{APP_NAME}/{APP_VERSION}"})
    with urllib.request.urlopen(req, timeout=20) as resp:  # noqa: S310 (fixed https host)
        raw = resp.read(MAX_STRUCTURE_BYTES + 1)
    if len(raw) > MAX_STRUCTURE_BYTES:
        raise ValueError("Structure file is too large.")
    return raw.decode("utf-8", "replace")


_VIEWER_TEMPLATE = r"""<!DOCTYPE html><html><head><meta charset="utf-8">
<script src="https://3Dmol.org/build/3Dmol-min.js"></script>
<style>
html,body{margin:0;padding:0;background:transparent;font-family:Inter,Arial,sans-serif;}
#wrap{position:relative;width:100%;height:__H__px;border-radius:14px;overflow:hidden;border:1px solid #cbd5e1;background:__BG__;}
#v{position:absolute;left:0;top:0;right:0;bottom:0;}
#info{position:absolute;left:10px;bottom:10px;max-width:62%;background:rgba(11,34,54,.85);color:#e7eff6;font-size:11px;line-height:1.45;
      padding:8px 11px;border-radius:9px;z-index:5;display:none;}
#msg{position:absolute;left:12px;top:12px;right:12px;background:#fee2e2;color:#7f1d1d;padding:9px 12px;border-radius:9px;font-size:12px;display:none;z-index:6;}
#leg{position:absolute;right:10px;top:10px;background:rgba(11,34,54,.78);color:#e7eff6;font-size:11px;padding:6px 10px;border-radius:9px;z-index:5;}
.dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:5px;}
</style></head><body>
<div id="wrap"><div id="v"></div><div id="info"></div><div id="msg"></div>
<div id="leg"><span class="dot" style="background:#4ade80"></span>ligand &nbsp;<span class="dot" style="background:#22d3ee"></span>pocket residues &nbsp;<span class="dot" style="background:#fb923c"></span>docked pose</div></div>
<script>
(function(){
const CFG = __CFG__;
const info=document.getElementById('info'), msg=document.getElementById('msg');
function fail(t){msg.textContent=t;msg.style.display='block';}
if(typeof $3Dmol==='undefined'){fail('3Dmol.js could not be loaded. The browser needs internet access to 3dmol.org (or host 3Dmol-min.js locally).');return;}
const viewer=$3Dmol.createViewer(document.getElementById('v'),{backgroundColor:CFG.bg});
const SKIP=new Set(CFG.skip);
let prot=null, lig=null, ligRes=null;
function colorSpec(){
  switch(CFG.color){
    case 'Chain': return {colorscheme:'chain'};
    case 'Secondary structure': return {colorscheme:'ssPyMol'};
    case 'B-factor': return {colorscheme:{prop:'b',gradient:'roygb',min:0,max:100}};
    case 'Uniform': return {color:'#9fb6c8'};
    default: return {color:'spectrum'};
  }
}
function detect(){
  if(CFG.lig_resn) return CFG.lig_resn.toUpperCase();
  const het=viewer.selectedAtoms({hetflag:true,model:prot}), cnt={};
  het.forEach(function(a){ if(!SKIP.has(a.resn)) cnt[a.resn]=(cnt[a.resn]||0)+1; });
  let best=null,n=5;
  Object.keys(cnt).forEach(function(k){ if(cnt[k]>n){n=cnt[k];best=k;} });
  return best;
}
function draw(){
  viewer.setStyle({},{}); viewer.removeAllSurfaces(); viewer.removeAllLabels();
  const col=colorSpec(), protSel={model:prot,hetflag:false};
  if(CFG.style==='Stick') viewer.setStyle(protSel,{stick:Object.assign({radius:0.1},col)});
  else if(CFG.style==='Line') viewer.setStyle(protSel,{line:col});
  else viewer.setStyle(protSel,{cartoon:Object.assign({},col,{opacity:(CFG.style==='Surface'?0.75:1)})});
  if(CFG.style==='Surface') viewer.addSurface($3Dmol.SurfaceType.VDW,{opacity:0.55,color:'#d7e3ee'},protSel);
  let ligSel=null;
  if(ligRes){ ligSel={model:prot,resn:ligRes}; viewer.setStyle(ligSel,{stick:{radius:0.24,colorscheme:'greenCarbon'}}); }
  if(lig){ ligSel={model:lig}; viewer.setStyle(ligSel,{stick:{radius:0.26,colorscheme:'orangeCarbon'}}); }
  let txt='';
  if(ligSel){
    const pocket={model:prot,hetflag:false,within:{distance:CFG.dist,sel:ligSel}};
    if(CFG.show_pocket) viewer.addStyle(pocket,{stick:{radius:0.14,colorscheme:'cyanCarbon'}});
    if(CFG.show_labels) viewer.addResLabels(pocket,{fontSize:10,fontColor:'white',showBackground:true,backgroundColor:'#0b2236',backgroundOpacity:0.7});
    if(CFG.show_surface) viewer.addSurface($3Dmol.SurfaceType.VDW,{opacity:0.5,color:'#e2e8f0'},pocket);
    const seen={}; viewer.selectedAtoms(pocket).forEach(function(a){seen[a.resn+a.resi+':'+a.chain]=1;});
    const keys=Object.keys(seen);
    txt='<b>'+(lig?'Docked pose':ligRes)+'</b> — '+keys.length+' residues within '+CFG.dist+' Å<br>'+keys.slice(0,36).join(', ')+(keys.length>36?' …':'');
    viewer.zoomTo(ligSel);
  } else { viewer.zoomTo(); txt='No ligand detected — specify a residue name in the sidebar controls or overlay a docked pose.'; }
  info.innerHTML=txt; info.style.display='block';
  if(CFG.spin) viewer.spin(true);
  viewer.render();
}
function afterLoad(){
  ligRes=detect();
  if(CFG.lig_text){ try{ lig=viewer.addModel(CFG.lig_text,CFG.lig_fmt); }catch(e){ fail('Could not parse the docked ligand file: '+e); } }
  draw();
}
if(CFG.pdb_text){ prot=viewer.addModel(CFG.pdb_text,'pdb'); afterLoad(); }
else if(CFG.pdb_id){
  $3Dmol.download('pdb:'+CFG.pdb_id,viewer,{},function(m){ prot=m; afterLoad(); });
  setTimeout(function(){ if(!prot) fail('Could not download '+CFG.pdb_id+' from RCSB (network blocked?). Upload or paste the PDB file instead.'); },15000);
} else { fail('No structure loaded.'); }
})();
</script></body></html>"""


def viewer_html(cfg: dict, height: int = 580) -> str:
    payload = json.dumps(cfg).replace("</", "<\\/")
    return (_VIEWER_TEMPLATE.replace("__CFG__", payload).replace("__H__", str(height)).replace("__BG__", cfg["bg"]))


# ---------------------------------------------------------------------------
# UI HELPERS
# ---------------------------------------------------------------------------
def flash(msg: str, kind: str = "success") -> None:
    st.session_state["_flash"] = (kind, msg)


def show_flash() -> None:
    f = st.session_state.pop("_flash", None)
    if f:
        getattr(st, f[0], st.info)(f[1])


def render_flags(flags: list[dict], ok_msg: str = "All automated checks passed.") -> None:
    if not flags:
        st.markdown(alert_box(ok_msg, "GREEN"), unsafe_allow_html=True)
        return
    for f in sorted(flags, key=lambda x: -SEVERITY_ORDER.get(x["level"], 0)):
        st.markdown(alert_box(f["msg"], f["level"]), unsafe_allow_html=True)


def render_hero(user: dict, case: dict | None) -> None:
    chip = f'<span class="onco-chip">📁 {esc(case["name"])} · {esc(case["status"])}</span>' if case else ""
    st.markdown(
        f'<div class="onco-hero"><div><h1>🧬 {esc(APP_NAME)}</h1>'
        f'<p>Calculation engine · strict peer reviewer · 3D structure viewer · lab-partner chat · publication exporter</p></div>'
        f'<div>{chip}</div></div>', unsafe_allow_html=True)


def score_color(score: int | None) -> str:
    if score is None:
        return "#64748b"
    return "#dc2626" if score < 65 else "#d97706" if score < 85 else "#059669"


def render_score_ring(score: int | None) -> None:
    sc = 0 if score is None else int(score)
    st.markdown(f'<div class="score-ring" style="background:conic-gradient({score_color(score)} {sc * 3.6}deg, var(--border) 0deg)">'
                f'<div><span class="n">{sc if score is not None else "—"}</span><span class="t">/ 100</span></div></div>',
                unsafe_allow_html=True)


def render_review_legacy(k: dict) -> None:
    rev = k.get("review") or {}
    c1, c2 = st.columns([1, 3])
    with c1:
        render_score_ring(k.get("score"))
    with c2:
        st.markdown(f"**{esc(k.get('verdict') or 'Review')}**", unsafe_allow_html=True)
        cnt = rev.get("counts") or {}
        st.markdown(" ".join(badge(f"{n} {s}", s) for s, n in cnt.items() if n) or badge("No rule findings", "GREEN"),
                    unsafe_allow_html=True)
        st.caption(f"{k['engine']} · {k['created_at']} UTC")
    for f in rev.get("findings", []):
        st.markdown(
            f'<div class="finding">{badge(f["severity"], f["severity"])} <span style="color:var(--muted);font-size:.8rem">'
            f'&nbsp;{esc(f["category"])}</span><div class="ttl">{esc(f["issue"])}</div>'
            f'<div class="why">{esc(f["rationale"])}</div><div class="fix">➜ <b>Required:</b> {esc(f["recommendation"])}</div></div>',
            unsafe_allow_html=True)
    if rev.get("strengths"):
        with st.expander("Strengths acknowledged"):
            for s in rev["strengths"]:
                st.markdown(f"- {s}")
    if rev.get("questions"):
        with st.expander("🎯 Reviewer challenge questions", expanded=True):
            for i, q in enumerate(rev["questions"], 1):
                st.markdown(f"**{i}.** {q}")
    if k.get("narrative") and k["engine"] != "Rule-based reviewer":
        st.markdown("---")
        st.markdown(k["narrative"])


def render_review_v2(k: dict, uid: int | None) -> None:
    rev = k["review"]
    st.markdown(alert_box("Structured review — NO SCORE. A checklist produced by deterministic rules and arithmetic on your submitted text and stored analyses; it is not a validated "
                          "assessment of scientific quality. 'Missing information' means a pattern was not found in your text (it may be described elsewhere) and is not a confirmed error. "
                          "You decide what to accept or reject.", "INFO"), unsafe_allow_html=True)
    cnt = rev.get("counts") or {}
    st.markdown(" ".join(badge(f"{n} {s.title()}", s) for s, n in cnt.items() if n) or badge("No findings", "GREEN"), unsafe_allow_html=True)
    st.caption(f"{rev.get('summary', '')} · {k['created_at']} UTC · analysis {str(rev.get('analysis_id', ''))[:8]}")
    with st.expander("Coverage of the 12 review dimensions (not a quality score)"):
        st.dataframe(pd.DataFrame(rev.get("dimension_coverage", [])).rename(columns={"dimension": "Dimension", "n_findings": "Findings", "status": "Status"}), hide_index=True)
    decisions: dict = {}
    if uid:
        with core_connect(DB_PATH) as conn:
            decisions = ReviewDecisionRepository(conn).get_map(uid, k["id"])
    kinds = {"confirmed_issue": "Confirmed issue", "missing_information": "Missing information", "observation": "Observation"}
    show = st.multiselect("Show finding types", list(kinds), default=list(kinds), format_func=lambda x: kinds[x], key=f"rvf_{k['id']}")
    labels = {"pending": "Pending", "accept": "Accept", "reject": "Reject", "defer": "Defer"}
    for f in rev.get("findings", []):
        if f["type"] not in show:
            continue
        ev_html = "".join(f'<div class="evidence">{esc(evidence_to_str(e))}</div>' for e in f.get("evidence", []))
        st.markdown(
            f'<div class="finding">{badge(f["severity"], f["severity"])} {badge(kinds[f["type"]], "INFO")} <span style="color:var(--muted);font-size:.8rem">'
            f'&nbsp;{esc(f["id"])} · {esc(f["category"])} · confidence {esc(f.get("confidence", ""))}</span><div class="ttl">{esc(f["issue"])}</div>{ev_html}'
            f'<div class="why">{esc(f["rationale"])}</div><div class="fix">➜ <b>Suggested:</b> {esc(f["recommendation"])}'
            f'<br><span style="color:var(--muted)">Uncertainty: {esc(f.get("uncertainty", ""))}</span></div></div>', unsafe_allow_html=True)
        if uid:
            cur, note = decisions.get(f["id"], ("pending", ""))
            c1, c2 = st.columns([2, 3])
            choice = c1.radio("Your decision", list(labels), index=list(labels).index(cur), format_func=lambda x: labels[x], horizontal=True, key=f"dec_{k['id']}_{f['id']}")
            new_note = c2.text_input("Note (why)", value=note, key=f"decn_{k['id']}_{f['id']}")
            if (choice, new_note) != (cur, note):
                with core_connect(DB_PATH) as conn:
                    ReviewDecisionRepository(conn).set(uid, k["id"], f["id"], choice, new_note)
                    AuditRepository(conn).log(uid, "review_decision", "critique", str(k["id"]), f"{f['id']}={choice}")
    if rev.get("questions"):
        with st.expander("🎯 Questions to consider", expanded=False):
            for i, q in enumerate(rev["questions"], 1):
                st.markdown(f"**{i}.** {q}")
    with st.expander("Limitations of this review & references"):
        st.markdown("\n".join(f"- {x}" for x in rev.get("limitations", [])))
        st.markdown("**References** (method provenance; not live-verified)\n" + "\n".join(f"- {x}" for x in rev.get("references", [])))
        st.caption(f"Input checksum (SHA-256): {rev.get('input_checksum', '')}")


def render_review_llm(k: dict) -> None:
    rev = k["review"]
    st.markdown(alert_box("Language-model narrative — NOT validated. Its evidence, citations and any numbers have not been verified. Only quotations marked «…» are checked against your text below.", "AMBER"),
                unsafe_allow_html=True)
    qc = rev.get("quote_check") or []
    if qc:
        ok = sum(1 for q in qc if q["found_verbatim"])
        st.markdown(f"**Quote check:** {ok} of {len(qc)} quoted passage(s) were found verbatim in your submission." + ("" if ok == len(qc) else " **Disregard the unverified ones:**"))
        for q in qc:
            if not q["found_verbatim"]:
                st.markdown(f"- ❌ «{q['quote']}»")
    else:
        st.caption("The model did not provide verifiable «quoted» passages; treat every statement as unsupported until you check it.")
    st.markdown(k.get("narrative") or "")


def render_review(k: dict, uid: int | None = None) -> None:
    ver = (k.get("review") or {}).get("version")
    if ver == "2":
        return render_review_v2(k, uid)
    if ver == "llm":
        return render_review_llm(k)
    st.markdown(alert_box("Produced by the legacy keyword reviewer (v1). Its 0–100 score is an unvalidated heuristic and its findings do not separate missing information from "
                          "confirmed errors. Re-run the structured review.", "AMBER"), unsafe_allow_html=True)
    render_review_legacy(k)


# ---------------------------------------------------------------------------
# AUTH PAGE
# ---------------------------------------------------------------------------
def render_auth() -> None:
    st.markdown(f'<div class="onco-hero"><div><h1>🧬 {esc(APP_NAME)}</h1>'
                f'<p>Secure, isolated workspaces for oncology research — sign in or create your account.</p></div></div>',
                unsafe_allow_html=True)
    _, mid, _ = st.columns([1, 1.8, 1])
    with mid:
        t_in, t_up = st.tabs(["🔐 Sign in", "✨ Create account"])
        with t_in:
            with st.form("login_form"):
                u = st.text_input("Username", key="login_user")
                p = st.text_input("Password", type="password", key="login_pw")
                go = st.form_submit_button("Sign in", type="primary")
            if go:
                user, msg = authenticate(u, p)
                if user:
                    for k in ("active_case_id", "_pending_case", "_pending_exp", "report_pkg", "struct"):
                        st.session_state.pop(k, None)
                    st.session_state["user"] = user
                    st.rerun()
                else:
                    st.error(msg)
        with t_up:
            with st.form("signup_form"):
                c1, c2 = st.columns(2)
                su = c1.text_input("Username *", help="3–32 chars: letters, digits, . _ -")
                fn = c2.text_input("Full name *")
                em = c1.text_input("E-mail (optional)")
                ins = c2.text_input("Institution (optional)")
                pw = c1.text_input("Password *", type="password", help="≥ 10 characters, letters + at least one digit")
                pw2 = c2.text_input("Confirm password *", type="password")
                go2 = st.form_submit_button("Create account", type="primary")
            if go2:
                ok, msg = register_user(su, fn, em, ins, pw, pw2)
                (st.success if ok else st.error)(msg)
        st.markdown('<div class="footer-note">Passwords are salted and hashed with bcrypt. Each account has a fully isolated '
                    'workspace. Do not enter identifiable patient data.</div>', unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# SIDEBAR
# ---------------------------------------------------------------------------
def render_sidebar(user: dict) -> dict | None:
    uid = user["id"]
    if "_pending_case" in st.session_state:
        st.session_state["active_case_id"] = st.session_state.pop("_pending_case")
    with st.sidebar:
        st.markdown(f"### 🧬 OncoResearch")
        st.caption(f"Signed in as **{user['full_name']}** (@{user['username']})")
        st.toggle("🌙 Dark mode", key="dark_mode")
        st.divider()
        cases = list_cases(uid)
        case = None
        if cases:
            ids = [c["id"] for c in cases]
            names = {c["id"]: f"{c['name']} · {c['status']}" for c in cases}
            if st.session_state.get("active_case_id") not in ids:
                st.session_state["active_case_id"] = ids[0]
            st.selectbox("📁 Active case", ids, format_func=lambda i: names[i], key="active_case_id")
            case = next(c for c in cases if c["id"] == st.session_state["active_case_id"])
        else:
            st.info("Create your first case to begin.")
        with st.expander("➕ New case", expanded=not cases):
            with st.form("new_case_form", clear_on_submit=True):
                n = st.text_input("Case / project name *")
                ct = st.selectbox("Case type", CASE_TYPES)
                cc = st.selectbox("Cancer type", CANCER_TYPES)
                sm = st.text_area("Summary", height=80)
                st.caption("Use de-identified codes only (e.g. 'PT-0042'). Never enter names, DOB, MRN or other PHI.")
                ok = st.form_submit_button("Create case", type="primary")
            if ok:
                try:
                    cid = create_case(uid, n, ct, cc, sm)
                    st.session_state["_pending_case"] = cid
                    flash(f"Case “{n.strip()}” created.")
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))
        st.divider()
        st.text_input("Anthropic API key (optional)", type="password", key="api_key",
                      help="Enables LLM peer review and LLM-powered chat. Kept in this browser session only — never written to the database. "
                           "Without a key the built-in expert engine is used.")
        st.caption(("🟢 LLM engine active" if get_api_key() else "🟡 Offline expert engine active"))
        st.divider()
        if st.button("Sign out"):
            audit(uid, "logout", "user", str(uid))
            for k in list(st.session_state.keys()):
                if k != "dark_mode":
                    del st.session_state[k]
            st.rerun()
    return case


# ---------------------------------------------------------------------------
# MODULE 1 — RESEARCH WORKSPACE
# ---------------------------------------------------------------------------
def _idx(options: list, value: Any, default: int = 0) -> int:
    return options.index(value) if value in options else default


def render_workspace(user: dict, case: dict) -> None:
    uid, cid = user["id"], case["id"]
    exps = list_experiments(uid, cid)
    key = f"exp_sel_{cid}"
    pend = st.session_state.pop("_pending_exp", None)
    if pend is not None:
        st.session_state[key] = pend
    options = [0] + [e["id"] for e in exps]
    if st.session_state.get(key) not in options:
        st.session_state[key] = options[1] if len(options) > 1 else 0
    labels = {0: "➕ New experiment", **{e["id"]: f"#{e['id']} · {e['title']}" for e in exps}}
    sel = st.selectbox("Experiment", options, format_func=lambda i: labels[i], key=key)
    exp = next((e for e in exps if e["id"] == sel), None)
    t1, t2, t3, t4, t5 = st.tabs(["📝 Protocol & Statistics", "🧫 In Vitro (IC50/EC50)", "🐭 In Vivo (HED & Safety)",
                                   "🧪 Molecular Docking", "🧐 Peer Review"])
    with t1:
        ui_protocol(uid, cid, exp, sel)
    with t2:
        ui_invitro(uid, cid, exp)
    with t3:
        ui_invivo(uid, cid, exp)
    with t4:
        ui_docking(uid, cid, exp)
    with t5:
        ui_review(uid, cid, exp)


def ui_protocol(uid: int, cid: int, exp: dict | None, sel: int) -> None:
    s = (exp or {}).get("stats") or {}
    with st.form(f"proto_form_{sel}"):
        title = st.text_input("Research title *", value=(exp or {}).get("title", ""))
        c1, c2 = st.columns(2)
        cancer = c1.selectbox("Cancer type", CANCER_TYPES, index=_idx(CANCER_TYPES, (exp or {}).get("cancer_type"), 0))
        model_sys = c2.text_input("Model system (cell lines / PDX / strain)", value=(exp or {}).get("model_system") or "")
        types = st.multiselect("Study modalities", STUDY_TYPES, default=[t for t in (exp or {}).get("study_types", []) if t in STUDY_TYPES])
        hyp = st.text_area("Hypothesis *", height=110, value=(exp or {}).get("hypothesis") or "",
                           placeholder="In MCF-7 xenografts, compound X (25 mg/kg q2d) will reduce tumour volume by ≥ 50 % versus vehicle at day 21.")
        design = st.text_area("Experimental design *", height=210, value=(exp or {}).get("design") or "",
                              placeholder="Groups, n, cell lines, doses & time points, vehicle and positive controls, randomisation, blinding, "
                                          "readouts/assays, authentication & mycoplasma testing, ethics approval, endpoints, analysis plan …")
        st.markdown("**Statistical design** — used for power analysis and the peer-review engine")
        a, b, c, d = st.columns(4)
        n_pg = a.number_input("n per group", 0, 100000, int(s.get("n_per_group") or 0), step=1)
        n_gr = b.number_input("Number of groups", 1, 50, int(s.get("n_groups") or 2), step=1)
        n_cmp = c.number_input("Comparisons made", 1, 500, int(s.get("n_comparisons") or 1), step=1)
        alpha = d.selectbox("α", [0.05, 0.01, 0.001, 0.10], index=_idx([0.05, 0.01, 0.001, 0.10], s.get("alpha", 0.05)))
        e1, e2, e3, e4 = st.columns(4)
        m_c = e1.number_input("Control mean", value=float(s.get("mean_ctrl") or 0.0), format="%.4f")
        m_t = e2.number_input("Treated mean", value=float(s.get("mean_trt") or 0.0), format="%.4f")
        sd = e3.number_input("Pooled SD", min_value=0.0, value=float(s.get("sd") or 0.0), format="%.4f")
        p_rep = e4.number_input("Reported p (0 = none)", 0.0, 1.0, float(s.get("p_reported") or 0.0), step=0.001, format="%.4f")
        tests = ["Student t-test", "Welch t-test", "One-way ANOVA", "Two-way ANOVA", "Mann–Whitney / Kruskal–Wallis", "Log-rank", "Other / unspecified"]
        corrs = ["None", "Bonferroni", "Holm", "Dunnett / Tukey", "FDR (Benjamini–Hochberg)"]
        reps = ["Biological (independent animals / experiments)", "Technical (wells / same preparation)", "Mixed / unclear"]
        f1, f2, f3, f4 = st.columns(4)
        test = f1.selectbox("Statistical test", tests, index=_idx(tests, s.get("test")))
        corr = f2.selectbox("Multiplicity correction", corrs, index=_idx(corrs, s.get("correction")))
        rep_t = f3.selectbox("Unit of replication (n)", reps, index=_idx(reps, s.get("replicate_type")))
        pwr = f4.selectbox("Target power", [0.8, 0.9, 0.95], index=_idx([0.8, 0.9, 0.95], s.get("power_target", 0.8)))
        g1, g2, g3, g4 = st.columns(4)
        one = g1.checkbox("One-sided test", value=bool(s.get("one_sided")))
        rnd = g2.checkbox("Randomised", value=bool(s.get("randomized")))
        bld = g3.checkbox("Blinded assessment", value=bool(s.get("blinded")))
        outl = g4.checkbox("Outliers removed", value=bool(s.get("outliers_removed")))
        submitted = st.form_submit_button("💾 Save protocol" if exp else "💾 Create experiment", type="primary")
    if submitted:
        stats = {"n_per_group": int(n_pg), "n_groups": int(n_gr), "n_comparisons": int(n_cmp), "alpha": float(alpha),
                 "mean_ctrl": float(m_c), "mean_trt": float(m_t), "sd": float(sd), "p_reported": float(p_rep) or None,
                 "test": test, "correction": corr, "replicate_type": rep_t, "power_target": float(pwr), "one_sided": one,
                 "randomized": rnd, "blinded": bld, "outliers_removed": outl}
        try:
            new_id = save_experiment(uid, cid, exp["id"] if exp else None, title, cancer, model_sys, hyp, design, types, stats)
            st.session_state["_pending_exp"] = new_id
            flash("Protocol saved. Run calculations, then request a peer review.")
            st.rerun()
        except ValueError as exc:
            st.error(str(exc))
    with st.expander("⚡ Quick power & sample-size calculator (two-group comparison)"):
        q1, q2, q3, q4 = st.columns(4)
        qd = q1.number_input("Cohen's d", 0.1, 10.0, 1.0, 0.1, key=f"qd_{sel}")
        qn = q2.number_input("n per group", 2, 100000, 8, key=f"qn_{sel}")
        qa = q3.selectbox("α", [0.05, 0.01, 0.001], key=f"qa_{sel}")
        qk = q4.number_input("Comparisons", 1, 100, 1, key=f"qk_{sel}")
        pw = ttest_power(qd, int(qn), qa / qk)
        nr = required_n(qd, 0.8, qa / qk)
        m1, m2, m3 = st.columns(3)
        m1.markdown(metric_card("Power", f"{pw * 100:.0f} %", f"α = {qa / qk:.4g}", "GREEN" if pw >= 0.8 else "AMBER" if pw >= 0.5 else "RED"),
                    unsafe_allow_html=True)
        m2.markdown(metric_card("n for 80 % power", nr, "per group"), unsafe_allow_html=True)
        m3.markdown(metric_card("Family-wise error", f"{(1 - (1 - qa) ** qk) * 100:.1f} %", "uncorrected"), unsafe_allow_html=True)
    if exp:
        with st.expander("🗑️ Delete this experiment"):
            if st.checkbox("I understand this permanently deletes the experiment, its calculations and reviews", key=f"delchk_{exp['id']}"):
                if st.button("Delete experiment", key=f"delbtn_{exp['id']}"):
                    delete_experiment(uid, exp["id"])
                    audit(uid, "delete_experiment", "experiment", str(exp["id"]), exp.get("title", "")[:80])
                    st.session_state["_pending_exp"] = 0
                    flash("Experiment deleted.", "warning")
                    st.rerun()


def need_experiment(exp: dict | None) -> bool:
    if not exp:
        st.info("Save a protocol first (tab *Protocol & Statistics*) — calculations and reviews are stored against an experiment.")
        return True
    return False


# ---- charts ------------------------------------------------------------------
def dose_chart(res: dict):
    pts = pd.DataFrame([p for p in res["points"] if p["conc"] > 0])
    pts["sd"] = pts["sd"].fillna(0.0)
    pts["lo"] = pts["mean"] - pts["sd"]
    pts["hi"] = pts["mean"] + pts["sd"]
    cur = pd.DataFrame({"conc": res["curve"]["x"], "y": res["curve"]["y"]})
    xenc = alt.X("conc:Q", scale=alt.Scale(type="log"), title=f"Concentration ({res['unit']})")
    ylo = min(0.0, float(pts["lo"].min())) - 5
    yhi = max(110.0, float(pts["hi"].max())) + 5
    yenc = alt.Y("y:Q", scale=alt.Scale(domain=[ylo, yhi]), title="Response (% of control)")
    layers = ([alt.Chart(cur).mark_line(color="#0d9488", strokeWidth=3).encode(x=xenc, y=yenc)] if len(cur) else []) + [
        alt.Chart(pts).mark_rule(color="#5b6f82").encode(x=xenc, y=alt.Y("lo:Q", scale=alt.Scale(domain=[ylo, yhi])), y2="hi:Q"),
        alt.Chart(pts).mark_circle(size=80, color="#0b2236").encode(
            x=xenc, y=alt.Y("mean:Q", scale=alt.Scale(domain=[ylo, yhi])),
            tooltip=[alt.Tooltip("conc:Q", title="Conc"), alt.Tooltip("mean:Q", title="Mean %", format=".1f"),
                     alt.Tooltip("sd:Q", title="SD", format=".1f"), alt.Tooltip("n:Q", title="n")]),
    ]
    if res.get("ic50"):
        layers.append(alt.Chart(pd.DataFrame({"conc": [res["ic50"]]})).mark_rule(color="#dc2626", strokeDash=[5, 4]).encode(x=xenc))
    return alt.layer(*layers).properties(height=340, width="container")


# ---- in vitro ----------------------------------------------------------------
def default_iv_df() -> pd.DataFrame:
    conc = [0, 0.01, 0.1, 1, 3, 10, 30, 100]
    r1 = [100, 99, 96, 84, 63, 31, 12, 6]
    r2 = [99, 101, 98, 87, 60, 35, 10, 5]
    r3 = [97, 98, 95, 82, 66, 29, 14, 7]
    return pd.DataFrame({"Concentration": conc, "Rep 1": r1, "Rep 2": r2, "Rep 3": r3, "Rep 4": [np.nan] * 8}).astype(float)


def blank_iv_df() -> pd.DataFrame:
    return pd.DataFrame({"Concentration": [np.nan] * 8, "Rep 1": [np.nan] * 8, "Rep 2": [np.nan] * 8, "Rep 3": [np.nan] * 8, "Rep 4": [np.nan] * 8}).astype(float)


def parse_iv_table(df: pd.DataFrame, od_mode: bool, blank_od: float) -> tuple[list[float], list[list[float]]]:
    rows = []
    for _, row in df.iterrows():
        c = pd.to_numeric(row.get("Concentration"), errors="coerce")
        if pd.isna(c):
            continue
        vals = [float(v) for v in (pd.to_numeric(row.get(f"Rep {i}"), errors="coerce") for i in range(1, 5)) if not pd.isna(v)]
        rows.append((float(c), vals))
    if od_mode:
        veh = [v for c, vals in rows if c == 0 for v in vals]
        if not veh:
            raise ValueError("Raw-absorbance mode needs a vehicle-control row (concentration = 0).")
        vm = float(np.mean(veh))
        rows = [(c, [od_to_viability(v, vm, blank_od) for v in vals]) for c, vals in rows]
    return [c for c, _ in rows], [v for _, v in rows]


def render_provenance(sr: dict, key: str) -> None:
    """Method, quality checks, limitations, references and reproducibility metadata of a ScientificResult dict."""
    if sr.get("quality_checks"):
        st.markdown("**Quality checks**")
        st.dataframe(pd.DataFrame(sr["quality_checks"]).rename(columns={"name": "Check", "status": "Status", "detail": "Detail"}), hide_index=True)
    with st.expander("Method, assumptions, limitations & references"):
        st.markdown(f"**Method:** {sr['method']}  \n**Algorithm version:** {sr['algorithm_version']}")
        st.markdown("**Limitations**\n" + "\n".join(f"- {x}" for x in sr.get("limitations", [])))
        st.markdown("**References** (method provenance; not live-verified)\n" + "\n".join(f"- {x}" for x in sr.get("references", [])))
    with st.expander("Provenance (reproducibility)"):
        st.json({k: sr.get(k) for k in ("analysis_id", "module", "method", "status", "algorithm_version", "software_version",
                                         "input_checksum", "timestamp_utc", "environment", "parameters", "input_summary")})
        st.download_button("⬇️ Download analysis (JSON)", json.dumps(sr, ensure_ascii=False, indent=2), f"analysis_{sr['analysis_id']}.json",
                           "application/json", key=f"dl_sci_{key}_{sr['analysis_id']}")


def show_invitro_result(res: dict) -> None:
    ident = res.get("status") not in ("not_identifiable", "failed")
    if not ident:
        st.markdown(alert_box(f"{res['kind']} is NOT IDENTIFIABLE from these data — no estimate is reported. Do not use any number derived from this fit. "
                              "Reasons are listed below.", "RED"), unsafe_allow_html=True)
    ci = res.get("ic50_ci")
    sci = (res.get("scientific") or {}).get("result", {})
    cols = st.columns(4)
    cols[0].markdown(metric_card(f"Relative {res['kind']} ({res['unit']})", fnum(res.get("ic50"), 4) if res.get("ic50") is not None else "not identifiable",
                                 f"95 % CI {fnum(ci[0], 3)}–{fnum(ci[1], 3)} (approx.)" if ci else "no CI reported", res["level"]), unsafe_allow_html=True)
    cols[1].markdown(metric_card("Hill slope", fnum(res.get("hill"), 3) if res.get("hill") is not None else "—",
                                 f"R² {fnum(res.get('r2'), 3)} · RMSE {fnum(res.get('rmse'), 3)}" + (" · negative = inhibition" if res.get("status") else "")),
                     unsafe_allow_html=True)
    lvl = sci.get("absolute_level")
    cols[2].markdown(metric_card(f"Absolute {res['kind']}", fnum(res.get("ic50_abs"), 4) if res.get("ic50_abs") is not None else "—",
                                 f"curve reaches {lvl} on response scale" if lvl is not None else "response level"), unsafe_allow_html=True)
    cols[3].markdown(metric_card("Max effect", f"{fnum(res['trend']['max_effect_pct'], 3)} %",
                                 f"{res['trend']['direction']} trend · {fnum(res['trend'].get('slope_per_log10'), 3)} %/log"), unsafe_allow_html=True)
    render_flags(res.get("flags", []), "No data-quality or fit warnings were raised (this is not a guarantee of reliability).")
    st.altair_chart(dose_chart(res))
    tbl = pd.DataFrame(res["points"])[["conc", "mean", "sd", "n"]]
    tbl.columns = [f"Conc ({res['unit']})", "Mean response (%)", "SD", "n"]
    st.dataframe(tbl.round(3), hide_index=True)
    if res.get("scientific"):
        render_provenance(res["scientific"], "iv")
    else:
        st.caption("Stored with the legacy (v1.0) fitting engine: no provenance or identifiability assessment available. Re-run to analyse with the current engine.")


def persist_analysis(uid: int, cid: int, sr, dataset_name: str, dataset_content: dict) -> None:
    """Store dataset (deduplicated, versioned), analysis and an audit entry. A failure is shown, never swallowed."""
    try:
        with core_connect(DB_PATH) as conn:
            ds_id, _ = DatasetRepository(conn).add(uid, cid, dataset_name, dataset_content)
            AnalysisRepository(conn).save(uid, cid, sr, ds_id)
            AuditRepository(conn).log(uid, "analysis_saved", "analysis", sr.analysis_id, f"{sr.module} | {sr.method} | {sr.status}")
    except Exception as exc:  # noqa: BLE001
        st.warning(f"The analysis was computed but could not be archived in the reproducibility log: {type(exc).__name__}: {exc}")


def ui_invitro(uid: int, cid: int, exp: dict | None) -> None:
    if need_experiment(exp):
        return
    eid = exp["id"]
    with st.container(border=True):
        c1, c2, c3, c4 = st.columns([2, 1.3, 1, 1.3])
        label = c1.text_input("Assay label", value="Cell line · 72 h · MTT", key=f"iv_label_{eid}")
        kind = c2.radio("Parameter", ["IC50", "EC50"], horizontal=True, key=f"iv_kind_{eid}")
        unit = c3.selectbox("Unit", ["µM", "nM", "mM", "µg/mL", "ng/mL"], key=f"iv_unit_{eid}")
        mode = c4.radio("Data type", ["Viability (%)", "Raw absorbance"], key=f"iv_mode_{eid}")
        d1, d2, d3 = st.columns(3)
        constrain = d1.checkbox("Fix bottom = 0 and top = 100 (only if data are normalised)", key=f"iv_con_{eid}")
        fix_h = d2.checkbox("Fix Hill slope", key=f"iv_fixh_{eid}", help="Common practice when the data cannot constrain it; the value is then an assumption, not an estimate.")
        h_val = d2.number_input("Hill slope value (negative for IC50)", value=-1.0 if kind == "IC50" else 1.0, key=f"iv_hval_{eid}", disabled=not fix_h)
        abs_level = d3.number_input("Absolute-IC50 response level", value=50.0, key=f"iv_abs_{eid}", help="Response (on your scale) at which the absolute IC50/EC50 is read off the fitted curve.")
        blank = st.number_input("Blank OD (raw absorbance mode)", value=0.0, format="%.4f", key=f"iv_blank_{eid}", disabled=(mode == "Viability (%)"))
        st.caption("Enter replicate responses per concentration (add rows as needed). Concentration 0 = vehicle control (shown, not fitted). Blank replicate cells mean 'no replicate'. "
                   "Data are never normalised or altered by the software.")
        iv_ver = int(st.session_state.get(f"iv_ver_{eid}", 0))
        iv_example = bool(st.session_state.get(f"iv_ex_{eid}"))
        if st.button("Load a synthetic example (NOT real data)", key=f"iv_exbtn_{eid}"):
            st.session_state[f"iv_ex_{eid}"] = True
            st.session_state[f"iv_ver_{eid}"] = iv_ver + 1
            st.rerun()
        df = st.data_editor(default_iv_df() if iv_example else blank_iv_df(), num_rows="dynamic", hide_index=True, key=f"iv_editor_{eid}_{iv_ver}",
                            column_config={"Concentration": st.column_config.NumberColumn(f"Conc ({unit})", min_value=0.0, format="%.5g"),
                                           **{f"Rep {i}": st.column_config.NumberColumn(f"Rep {i}", format="%.4g") for i in range(1, 5)}})
        is_example = iv_example and df.reset_index(drop=True).equals(default_iv_df())
        if is_example:
            st.markdown(alert_box("These are SYNTHETIC EXAMPLE values, not measurements. Do not use the result as evidence.", "RED"), unsafe_allow_html=True)
        run = st.button("🧪 Fit curve & save", type="primary", key=f"iv_run_{eid}")
    if run:
        if is_example:
            label = label + " [SYNTHETIC EXAMPLE]"
        try:
            conc, reps = parse_iv_table(df, mode == "Raw absorbance", float(blank))
            sr = fit_four_pl(conc, reps, unit=unit, response_scale="% of control", response_type="inhibition" if kind == "IC50" else "stimulation",
                             absolute_level=float(abs_level), fix_bottom=0.0 if constrain else None, fix_top=100.0 if constrain else None,
                             fix_hill=float(h_val) if fix_h else None)
            res = to_ui_result(sr, conc, reps)
            save_calculation(uid, eid, "in_vitro", label, {"unit": unit, "mode": mode, "constrain": constrain, "fix_hill": float(h_val) if fix_h else None,
                                                           "blank_od": blank, "synthetic_example": bool(is_example), "data": df.replace({np.nan: None}).to_dict("records")}, res)
            persist_analysis(uid, cid, sr, f"exp{eid}:in_vitro:{label}", {"conc": conc, "responses": reps, "unit": unit, "mode": mode, "synthetic_example": bool(is_example)})
            flash(f"{kind} analysis stored — status: {sr.status.replace('_', ' ')}.", "success" if sr.status.startswith("ok") else "warning")
            st.rerun()
        except (ValueError, OncoError) as exc:
            st.error(str(exc))
    hist = list_calculations(uid, cid, eid, "in_vitro")
    if hist:
        st.markdown(f"##### Latest result — {esc(hist[0].get('label'))} <span style='color:var(--muted);font-size:.8rem'>({hist[0]['created_at']} UTC)</span>",
                    unsafe_allow_html=True)
        show_invitro_result(hist[0]["results"])
        if len(hist) > 1:
            with st.expander(f"Earlier analyses ({len(hist) - 1})"):
                for h in hist[1:]:
                    st.markdown(f"**{h.get('label')}** · {h['created_at']} UTC — {calc_one_liner('in_vitro', h['results'])}")


# ---- in vivo -----------------------------------------------------------------
HED_NOTICE = ("Research-support arithmetic only. Body-surface-area (Km) conversion is a published mathematical scaling method; it does not replace "
              "pharmacokinetic, pharmacodynamic, toxicological or clinical assessment, is not a dosing instruction, and cannot establish safety. "
              "This platform contains no dose limits: any reference value is supplied by you together with its source and is not verified here.")


def show_hed_result(r: dict) -> None:
    st.markdown(alert_box(HED_NOTICE, "AMBER"), unsafe_allow_html=True)
    cols = st.columns(4)
    cols[0].markdown(metric_card("HED (mg/kg)", fnum(r["hed_mg_kg"], 4), f"= {fnum(r['animal_dose_mg_kg'])} × {r['km_animal']}/{r['km_human']}", r["level"]), unsafe_allow_html=True)
    cols[1].markdown(metric_card("HED (mg/m²)", fnum(r["hed_mg_m2"], 4), "BSA basis"), unsafe_allow_html=True)
    cols[2].markdown(metric_card("Total for body weight", f"{fnum(r['human_total_mg'], 4)} mg", f"{fnum(r['human_bw'])} kg · arithmetic only"), unsafe_allow_html=True)
    cols[3].markdown(metric_card("NOAEL-based arithmetic", f"{fnum(r['mrsd_mg_kg'], 3)} mg/kg" if r.get("mrsd_mg_kg") else "—",
                                 f"NOAEL ÷ SF {fnum(r['safety_factor'])} · not a recommended dose" if r.get("mrsd_mg_kg") else "needs a NOAEL"), unsafe_allow_html=True)
    if r.get("ref_max_mg_m2") and r.get("ref_ratio") is not None:
        st.progress(min(max(r["ref_ratio"], 0.0), 1.0), text=f"Converted dose = {r['ref_ratio'] * 100:.0f} % of the reference YOU supplied ({r['ref_max_mg_m2']:g} mg/m²; "
                                                              f"{r.get('ref_kind') or 'reference'}; source: {r.get('ref_source') or '—'}). Not verified; not a safety statement.")
    else:
        st.caption("No reference value with a source was supplied, so no comparison with any dose limit was made.")
    render_flags(r["flags"], "No automated warning was raised. This does NOT establish that the dose is safe.")


def ui_invivo(uid: int, cid: int, exp: dict | None) -> None:
    if need_experiment(exp):
        return
    eid = exp["id"]
    st.markdown(alert_box(HED_NOTICE, "AMBER"), unsafe_allow_html=True)
    with st.container(border=True):
        a, b, c = st.columns(3)
        drug = a.text_input("Agent name (label only)", value="", placeholder="e.g. Compound X", key=f"vv_dn_{eid}")
        species = b.selectbox("Animal species", list(HEDM.SPECIES_KM.keys()), key=f"vv_sp_{eid}")
        dose = c.number_input("Animal dose (mg/kg) — enter your value", 0.0, 100000.0, 0.0, 0.5, format="%.3f", key=f"vv_dose_{eid}")
        d, e, f = st.columns(3)
        bw = d.number_input("Human reference body weight (kg)", 1.0, 300.0, 60.0, 1.0, key=f"vv_bw_{eid}", help="60 kg is the guidance default; the result discloses when it is used.")
        modality = e.radio("Modality", ["Small molecule", "Biologic (mAb / protein)"], key=f"vv_mod_{eid}")
        sf = f.number_input("Safety factor (NOAEL-based arithmetic)", 1.0, 100.0, 10.0, 1.0, key=f"vv_sf_{eid}")
        g, h = st.columns(2)
        noael = g.number_input("Animal NOAEL (mg/kg, 0 = unknown)", 0.0, 100000.0, 0.0, key=f"vv_noael_{eid}")
        amtd = h.number_input("Animal MTD (mg/kg, 0 = unknown)", 0.0, 100000.0, 0.0, key=f"vv_amtd_{eid}")
        with st.expander("Optional: compare with a reference value that YOU supply (with its source)", expanded=False):
            st.caption("The platform ships no dose limits. A comparison is made only if you give a value and where it comes from; the value is not verified here.")
            r1, r2, r3 = st.columns([1, 1.4, 2])
            ref_val = r1.number_input("Reference (mg/m²; 0 = none)", 0.0, 1e6, 0.0, key=f"vv_ref_{eid}")
            ref_kind = r2.selectbox("What the reference is", list(HEDM.REFERENCE_KINDS), key=f"vv_refk_{eid}")
            ref_src = r3.text_input("Source (citation / document / URL)", key=f"vv_refs_{eid}")
        label = st.text_input("Label", value=f"{drug or 'agent'} in {species.lower()}", key=f"vv_label_{eid}")
    use_ref = ref_val > 0 and len(ref_src.strip()) >= 10
    if ref_val > 0 and not use_ref:
        st.warning("A reference value needs a source of at least 10 characters. No comparison was made.")
    kw = dict(agent=drug, human_bw_kg=float(bw), modality="small_molecule" if modality.startswith("Small") else "biologic", noael_mg_kg=float(noael) or None,
              safety_factor=float(sf), animal_mtd_mg_kg=float(amtd) or None, reference_value_mg_m2=float(ref_val) if use_ref else None,
              reference_kind=ref_kind if use_ref else None, reference_source=ref_src if use_ref else None)
    sr, r = None, None
    if dose > 0:
        try:
            sr = HEDM.convert_dose(species, float(dose), **kw)
            r = HEDM.to_ui_result(sr)
        except OncoError as exc:
            st.warning(str(exc))
    else:
        st.info("Enter the animal dose you used (mg/kg) to see the conversion.")
    if r and sr:
        show_hed_result(r)
        if st.button("💾 Save this calculation to the experiment", type="primary", key=f"vv_save_{eid}"):
            save_calculation(uid, eid, "in_vivo", label, {"species": species, "animal_dose_mg_kg": float(dose), **kw}, r)
            persist_analysis(uid, cid, sr, f"exp{eid}:hed:{label}", {"species": species, "animal_dose_mg_kg": float(dose)})
            flash("Dose-conversion calculation saved.")
            st.rerun()
    with st.expander("Km reference table (FDA 2005 BSA conversion)"):
        km = pd.DataFrame([{"Species": k, "Typical weight (kg)": v[0], "Km": v[1], "Animal→human factor (Km/37)": round(v[1] / HEDM.HUMAN_KM, 3)}
                           for k, v in HEDM.SPECIES_KM.items()] + [{"Species": "Human (adult)", "Typical weight (kg)": 60, "Km": 37, "Animal→human factor (Km/37)": 1.0}])
        st.dataframe(km, hide_index=True)
        st.caption("HED (mg/kg) = animal dose (mg/kg) × Km_animal ÷ 37. Km values were transcribed from the FDA guidance and have not been independently re-verified here — check the source.")
    hist = list_calculations(uid, cid, eid, "in_vivo")
    if hist:
        with st.expander(f"Saved dose calculations ({len(hist)})"):
            for h_ in hist:
                st.markdown(f"**{h_.get('label')}** · {h_['created_at']} UTC<br>{esc(calc_one_liner('in_vivo', h_['results']))}", unsafe_allow_html=True)
            if hist[0]["results"].get("scientific"):
                render_provenance(hist[0]["results"]["scientific"], "hed")


# ---- docking -----------------------------------------------------------------
def show_docking_result(r: dict) -> None:
    unit, thr = r.get("score_unit", "kcal/mol"), r.get("weak_threshold", -6.0)
    st.markdown(alert_box("These are rankings of scores reported by another docking program. They are not measured binding affinities and do not show activity or selectivity.", "INFO"), unsafe_allow_html=True)
    cols = st.columns(4)
    cols[0].markdown(metric_card("Best-ranked ligand", r["best"], f"{r['best_dg']:.2f} {unit}", r["level"]), unsafe_allow_html=True)
    cols[1].markdown(metric_card("Ligands evaluated", r["n"], f"target: {r.get('target') or '—'}" + (f" · {r['n_dropped']} row(s) not evaluated" if r.get("n_dropped") else "")),
                     unsafe_allow_html=True)
    cols[2].markdown(metric_card(f"Below threshold ({thr:g})", r["n_weak"], "user-set heuristic", "AMBER" if r["n_weak"] else "GREEN"), unsafe_allow_html=True)
    rm = r.get("redock_rmsd")
    cols[3].markdown(metric_card("Re-docking RMSD (user-supplied)", f"{rm:.2f} Å" if rm is not None else "not supplied", "≤ 2.0 Å is the usual criterion",
                                 "AMBER" if rm is None else ("RED" if rm > 2 else "GREEN")), unsafe_allow_html=True)
    render_flags(r["flags"], "No warnings.")
    has_ki = any(t.get("ki_nm") is not None for t in r["table"])
    rows = [{"Rank": t["rank"], "Group": t.get("rank_group"), "Ligand": t["ligand"], f"Score ({unit})": t["dg"],
             "Δ to best": abs(t["dg"] - r["best_dg"]), "LE": t["le"], "Status vs threshold": t["class"],
             **({"Ki-equivalent (nM)*": t["ki_nm"]} if has_ki else {})} for t in r["table"]]
    df = pd.DataFrame(rows)
    fmt = {f"Score ({unit})": "{:.2f}", "Δ to best": "{:.2f}", "LE": "{:.2f}", "Ki-equivalent (nM)*": "{:,.1f}"}
    st.dataframe(df.style.apply(lambda row: ["background-color: rgba(217,119,6,.15)" if str(row["Status vs threshold"]).startswith(("Below", "WEAK", "Non-binding")) else "" for _ in row], axis=1)
                 .format({k: v for k, v in fmt.items() if k in df.columns}, na_rep="—"), hide_index=True)
    if has_ki:
        st.caption("*Ki-equivalent = exp(score/RT) at 298.15 K: a thermodynamic conversion of the score, not a measured or predicted Ki.")
    ch = pd.DataFrame({"Ligand": [t["ligand"] for t in r["table"]], "score": [t["dg"] for t in r["table"]],
                       "Status": ["Below threshold" if str(t["class"]).startswith(("Below", "WEAK", "Non-binding")) else "Meets threshold" for t in r["table"]]})
    bars = alt.Chart(ch).mark_bar(cornerRadiusEnd=4).encode(
        y=alt.Y("Ligand:N", sort=alt.SortField("score", order="ascending"), title=None), x=alt.X("score:Q", title=f"Reported score ({unit})"),
        color=alt.Color("Status:N", scale=alt.Scale(domain=["Meets threshold", "Below threshold"], range=["#0d9488", "#d97706"]), legend=None),
        tooltip=["Ligand", alt.Tooltip("score:Q", format=".2f"), "Status"])
    rule = alt.Chart(pd.DataFrame({"x": [thr]})).mark_rule(color="#64748b", strokeDash=[5, 4]).encode(x="x:Q")
    st.altair_chart((bars + rule).properties(height=max(120, 34 * len(ch)), width="container"))
    if r.get("scientific"):
        render_provenance(r["scientific"], "dk")
    else:
        st.caption("Stored with the legacy (v1.0) evaluator: no provenance available. Re-run to evaluate with the current module.")


def _blank_dk_df() -> pd.DataFrame:
    return pd.DataFrame({"ligand": [""] * 6, "score": [np.nan] * 6, "heavy_atoms": [np.nan] * 6})


def _example_dk_df() -> pd.DataFrame:
    return pd.DataFrame({"ligand": ["Example-01", "Example-02", "Example-03", "Example-04"], "score": [-9.3, -7.4, -5.4, -6.8], "heavy_atoms": [33.0, 28.0, 24.0, 27.0]})


def ui_docking(uid: int, cid: int, exp: dict | None) -> None:
    if need_experiment(exp):
        return
    eid = exp["id"]
    st.markdown("This tab **evaluates docking scores that you imported from another program**. It contains no docking engine, does not run docking, and does not turn scores into affinities.")
    ver = int(st.session_state.get(f"dk_ver_{eid}", 0))
    with st.container(border=True):
        c1, c2, c3 = st.columns(3)
        target = c1.text_input("Target / PDB", value="", placeholder="e.g. EGFR kinase (PDB 1M17)", key=f"dk_t_{eid}")
        score_name = c1.text_input("Score name", value="docking score", key=f"dk_sn_{eid}", help="e.g. 'Vina affinity (kcal/mol)'")
        unit = c2.selectbox("Score unit", ["kcal/mol", "a.u. / other"], key=f"dk_unit_{eid}")
        direction = c2.radio("Which direction is better?", ["More negative = better (e.g. Vina)", "Higher = better (e.g. GOLD fitness)"], key=f"dk_dir_{eid}")
        neg = direction.startswith("More negative")
        thr = c3.number_input("Screening threshold (heuristic)", value=-6.0 if neg else 0.0, key=f"dk_thr_{eid}", help="Convention, not a validated cut-off.")
        res_ = c3.number_input("Score resolution (rank groups)", min_value=0.0, value=1.0, key=f"dk_res_{eid}", help="Ligands closer than this are not distinguishable by score.")
        d1, d2, d3 = st.columns(3)
        use_ref = d1.checkbox("Compare to a reference ligand score", key=f"dk_useref_{eid}")
        ref = d1.number_input("Reference score", value=-8.0, key=f"dk_ref_{eid}", disabled=not use_ref)
        rmsd = d2.number_input("Re-docking RMSD (Å; 0 = not done)", 0.0, 50.0, 0.0, 0.1, key=f"dk_rmsd_{eid}", help="Accepted from you; not computed or verified here.")
        ki = d3.checkbox("Also show Ki-equivalent", key=f"dk_ki_{eid}", disabled=not (unit == "kcal/mol" and neg),
                         help="Thermodynamic conversion of the score. NOT a measured or predicted Ki.")
        with st.expander("📥 Import results (CSV / TSV)"):
            st.caption("Header row required. Ligand column: ligand/name/compound/id. Score column: score/affinity/dg/energy. Optional: heavy_atoms.")
            up = st.file_uploader("CSV file", type=["csv", "tsv", "txt"], key=f"dk_up_{eid}_{ver}")
            pasted = st.text_area("…or paste CSV text", height=90, key=f"dk_paste_{eid}_{ver}")
            if st.button("Use imported rows", key=f"dk_import_{eid}"):
                try:
                    text = _decode_upload(up, "csv") if up is not None else pasted
                    if text:
                        rows_, warns_ = parse_docking_csv(text)
                        st.session_state[f"dk_rows_{eid}"] = rows_
                        st.session_state[f"dk_ver_{eid}"] = ver + 1
                        if warns_:
                            flash("Imported with warnings: " + " ".join(warns_[:5]), "warning")
                        else:
                            flash(f"Imported {len(rows_)} row(s).")
                        st.rerun()
                except OncoError as exc:
                    st.error(str(exc))
        if st.button("Load a synthetic example (NOT real results)", key=f"dk_exbtn_{eid}"):
            st.session_state[f"dk_rows_{eid}"] = None
            st.session_state[f"dk_ex_{eid}"] = True
            st.session_state[f"dk_ver_{eid}"] = ver + 1
            st.rerun()
        imported = st.session_state.get(f"dk_rows_{eid}")
        if imported:
            base = pd.DataFrame(imported).rename(columns={"score": "score"})
        elif st.session_state.get(f"dk_ex_{eid}"):
            base = _example_dk_df()
        else:
            base = _blank_dk_df()
        ed = st.data_editor(base, num_rows="dynamic", hide_index=True, key=f"dk_ed_{eid}_{ver}",
                            column_config={"ligand": st.column_config.TextColumn("Ligand"),
                                           "score": st.column_config.NumberColumn(f"Score ({unit})", format="%.3f"),
                                           "heavy_atoms": st.column_config.NumberColumn("Heavy atoms", min_value=1, format="%d")})
    rows = ed.replace({np.nan: None}).to_dict("records")
    r, sr = None, None
    if any((x.get("ligand") or x.get("score") is not None) for x in rows):
        try:
            sr = evaluate_docking_scores(rows, target=target, score_name=score_name, score_unit="kcal/mol" if unit == "kcal/mol" else "a.u.",
                                         more_negative_is_better=neg, weak_threshold=float(thr), score_resolution=float(res_),
                                         reference_score=float(ref) if use_ref else None, redock_rmsd=float(rmsd) or None, include_ki_conversion=bool(ki))
            r = docking_to_ui(sr)
        except OncoError as exc:
            st.warning(str(exc))
    else:
        st.info("Enter or import ligand scores to evaluate.")
    if r and sr:
        is_example = (not imported) and bool(st.session_state.get(f"dk_ex_{eid}")) and ed.reset_index(drop=True).equals(_example_dk_df())
        if is_example:
            st.markdown(alert_box("These are SYNTHETIC EXAMPLE values, not docking results. Do not use them as evidence.", "RED"), unsafe_allow_html=True)
        show_docking_result(r)
        if st.button("💾 Save docking evaluation to the experiment", type="primary", key=f"dk_save_{eid}"):
            label = (target or "Docking run") + (" [SYNTHETIC EXAMPLE]" if is_example else "")
            save_calculation(uid, eid, "docking", label, {"rows": rows, "synthetic_example": is_example}, r)
            persist_analysis(uid, cid, sr, f"exp{eid}:docking:{target or 'run'}", {"rows": rows, "synthetic_example": is_example})
            flash("Docking evaluation saved" + (" (labelled as a synthetic example)." if is_example else "."))
            st.rerun()
    hist = list_calculations(uid, cid, eid, "docking")
    if hist:
        with st.expander(f"Saved docking evaluations ({len(hist)})"):
            for h_ in hist:
                st.markdown(f"**{h_.get('label')}** · {h_['created_at']} UTC — {calc_one_liner('docking', h_['results'])}")


# ---- peer review -------------------------------------------------------------
def ui_review(uid: int, cid: int, exp: dict | None) -> None:
    if need_experiment(exp):
        return
    eid = exp["id"]
    calcs = list_calculations(uid, cid, eid)
    st.markdown("The reviewer reads your hypothesis, protocol text, statistical plan and stored calculations and returns a **structured list of findings with quoted evidence**. "
                "It gives **no score**, does not judge scientific merit, never accesses external sources, and distinguishes *missing information* from *confirmed issues*. "
                "You decide which findings to accept.")
    c1, c2 = st.columns(2)
    if c1.button("🧐 Run structured review", type="primary", key=f"rv_rule_{eid}"):
        sr = review_experiment(exp, calcs)
        legacy = to_legacy_review(sr)
        persist_analysis(uid, cid, sr, f"exp{eid}:review", {"experiment": experiment_subset(exp), "facts": extract_calc_facts(calcs)})
        save_critique(uid, eid, legacy["engine"], None, legacy["verdict"], legacy, structured_review_to_text(sr))
        flash(f"Structured review saved — {sr.result['summary']}")
        st.rerun()
    if c2.button("🤖 Run LLM narrative review (unvalidated)", key=f"rv_llm_{eid}", disabled=not get_api_key(), help="Requires an API key in the sidebar. Output is not validated."):
        sr = review_experiment(exp, calcs)
        ctx = build_case_context(get_case(uid, cid), [exp], calcs, [], [])
        prompt = (f"Review this oncology research project.\n\n{ctx}\n\nAutomated findings to verify, challenge or extend (they are not authoritative):\n"
                  + "\n".join(f"- [{f['severity']}] ({f['type']}) {f['title']}" for f in sr.result["findings"][:25]))
        with st.spinner("Reading your protocol …"):
            text, err = llm_complete(REVIEW_SYSTEM, [{"role": "user", "content": prompt}], 2200)
        if text:
            source = "\n".join(str(exp.get(x) or "") for x in ("title", "hypothesis", "design", "model_system"))
            vq = verify_quotes(text, source)
            save_critique(uid, eid, f"LLM narrative ({LLM_MODEL}) — unvalidated", None, "LLM narrative — not validated",
                          {"version": "llm", "summary": text[:300], "findings": [], "counts": {}, "questions": [], "quote_check": vq}, text)
            flash("LLM narrative saved (unvalidated).")
            st.rerun()
        else:
            st.error(err or "LLM review failed.")
    ks = list_critiques(uid, cid, eid)
    if not ks:
        st.info("No review yet — run the structured review.")
        return
    render_review(ks[0], uid)
    if len(ks) > 1:
        with st.expander(f"Earlier reviews ({len(ks) - 1})"):
            for k in ks[1:]:
                st.markdown(f"**{k['created_at']} UTC · {k['engine']}** — " + (f"legacy score {k.get('score')}/100 (unvalidated) · " if k.get("score") is not None else "") + f"{k.get('verdict')}")
                if k["review"].get("findings"):
                    for f in k["review"]["findings"][:8]:
                        st.markdown(f"- [{f['severity']}] {f['issue']}")
                elif k.get("narrative"):
                    st.markdown(k["narrative"][:1500])


# ---------------------------------------------------------------------------
# MODULE 2 — 3D MOLECULAR & STRUCTURAL VIEWER
# ---------------------------------------------------------------------------
def _decode_upload(up, kind: str = "pdb") -> str | None:
    """Validate an uploaded structure/ligand file (extension, size, no binary content, PDB signature) before it is used."""
    try:
        return validate_upload(up.name, up.getvalue(), kind, MAX_STRUCTURE_BYTES)
    except SecurityError as exc:
        st.error(str(exc))
        return None


def render_viewer(user: dict, case: dict) -> None:
    uid, cid = user["id"], case["id"]
    st.markdown("Inspect protein–ligand binding pockets, active sites and spatial orientation. Rendering uses **3Dmol.js** "
                "(loaded in your browser); pocket analytics are computed server-side from the PDB coordinates.")
    src = st.radio("Structure source", ["RCSB PDB ID", "Upload PDB file", "Paste PDB text"], horizontal=True, key="v_src")
    if src == "RCSB PDB ID":
        c1, c2 = st.columns([3, 1])
        pid = c1.text_input("PDB ID", value="1M17", max_chars=4, key="v_pid", help="e.g. 1M17 (EGFR kinase with a bound inhibitor)").strip()
        if c2.button("Load structure", type="primary", key="v_load"):
            if not PDB_ID_RE.match(pid):
                st.error("A PDB ID has 4 characters, e.g. 1M17.")
            else:
                try:
                    st.session_state["struct"] = {"name": pid.upper(), "id": pid.upper(), "text": fetch_pdb(pid)}
                except Exception as exc:  # noqa: BLE001
                    st.session_state["struct"] = {"name": pid.upper(), "id": pid.upper(), "text": None}
                    st.warning(f"Server-side download failed ({type(exc).__name__}); the browser will try to fetch it directly. "
                               "Pocket analytics need the file text — upload it if the server is offline.")
    elif src == "Upload PDB file":
        up = st.file_uploader("PDB file", type=["pdb", "ent"], key="v_up")
        if up is not None:
            txt = _decode_upload(up)
            if txt:
                st.session_state["struct"] = {"name": up.name, "id": None, "text": txt}
    else:
        pasted = st.text_area("PDB text", height=140, key="v_paste")
        if st.button("Use pasted structure", key="v_usepaste") and pasted.strip():
            if len(pasted.encode("utf-8")) > MAX_STRUCTURE_BYTES:
                st.error("Pasted text exceeds the 15 MB limit.")
            else:
                st.session_state["struct"] = {"name": "pasted structure", "id": None, "text": pasted}
    struct = st.session_state.get("struct")
    if not struct:
        st.info("Load a structure to begin. Example: PDB **1M17** (EGFR kinase domain with erlotinib).")
        return
    text = struct.get("text")
    if text and not parse_pdb_atoms(text):
        st.error("No ATOM/HETATM records could be parsed from this structure.")
        return
    atoms = parse_pdb_atoms(text) if text else []
    ligs = detect_ligands(atoms) if atoms else []
    with st.expander("🎛️ Display & pocket controls", expanded=True):
        a, b, c = st.columns(3)
        style = a.selectbox("Protein style", ["Cartoon", "Surface", "Stick", "Line"], key="v_style")
        color = b.selectbox("Colouring", ["Spectrum", "Chain", "Secondary structure", "B-factor", "Uniform"], key="v_color")
        dist = c.slider("Pocket radius (Å)", 3.0, 10.0, 5.0, 0.5, key="v_dist")
        d, e, f, g = st.columns(4)
        show_pocket = d.checkbox("Pocket residues", True, key="v_pocket")
        show_labels = e.checkbox("Residue labels", True, key="v_labels")
        show_surface = f.checkbox("Pocket surface", False, key="v_psurf")
        spin = g.checkbox("Auto-rotate", False, key="v_spin")
        lig_resn = ""
        lig_choice = None
        if ligs:
            opts = {f"{l['resn']} · chain {l['chain']} {l['resi']} ({l['n_atoms']} atoms)": l for l in ligs}
            lig_choice = opts[st.selectbox("Bound ligand", list(opts.keys()), key="v_lig")]
            lig_resn = lig_choice["resn"]
        else:
            lig_resn = st.text_input("Ligand residue name (3-letter code, optional)", key="v_ligname", max_chars=3)
        st.markdown("**Overlay a docked pose** (optional)")
        h1, h2 = st.columns([1, 2])
        lfmt = h1.selectbox("Format", ["pdb", "sdf", "mol2", "xyz"], key="v_lfmt")
        lup = h2.file_uploader("Docked ligand file", type=["pdb", "sdf", "mol2", "xyz"], key="v_lup")
    lig_text = _decode_upload(lup, "ligand") if lup is not None else None
    if lup is not None and lup.name.lower().rsplit(".", 1)[-1] in ("pdb", "sdf", "mol2", "xyz"):
        lfmt = lup.name.lower().rsplit(".", 1)[-1]
    dark = bool(st.session_state.get("dark_mode"))
    cfg = {"pdb_text": text, "pdb_id": None if text else struct.get("id"), "style": style, "color": color, "dist": dist,
           "show_pocket": show_pocket, "show_labels": show_labels, "show_surface": show_surface, "spin": spin,
           "lig_resn": lig_resn or "", "lig_text": lig_text, "lig_fmt": lfmt, "skip": sorted(NON_LIGAND_RESN),
           "bg": "#0b1520" if dark else "#ffffff"}
    components.html(viewer_html(cfg, 600), height=620, scrolling=False)
    st.caption("Mouse: rotate (left-drag) · zoom (scroll) · translate (right-drag). Legend: green = bound ligand · orange = docked pose · cyan = pocket residues.")
    # ---- server-side pocket analytics ----
    if not atoms:
        return
    lig_atoms: list[dict] = []
    ref_label = ""
    if lig_text and lfmt == "pdb":
        lig_atoms = [a_ for a_ in parse_pdb_atoms(lig_text)]
        ref_label = "docked pose"
    elif lig_choice:
        lig_atoms = [a_ for a_ in atoms if a_["rec"] == "HETATM" and a_["resn"] == lig_choice["resn"] and a_["chain"] == lig_choice["chain"]
                     and a_["resi"] == lig_choice["resi"]]
        ref_label = f"{lig_choice['resn']} {lig_choice['chain']}{lig_choice['resi']}"
    elif lig_text:
        st.info("Pocket analytics for docked poses are computed for PDB-format ligand files; the 3D overlay above works for all formats.")
    if lig_atoms:
        df = pocket_analysis(atoms, lig_atoms, dist)
        st.markdown(f"#### Binding-pocket analysis — {esc(ref_label)}", unsafe_allow_html=True)
        if df.empty:
            st.warning("No protein residues found within the selected radius — check the ligand coordinates/frame of reference.")
        else:
            m1, m2, m3 = st.columns(3)
            m1.markdown(metric_card("Pocket residues", len(df), f"within {dist:g} Å"), unsafe_allow_html=True)
            m2.markdown(metric_card("H-bond candidates", int((df["H-bond candidate"] == "yes").sum()), "N/O pairs ≤ 3.5 Å"), unsafe_allow_html=True)
            m3.markdown(metric_card("Closest contact", f"{df['Min distance (Å)'].min():.2f} Å",
                                    "possible steric clash" if df["Min distance (Å)"].min() < 2.2 else "no clash",
                                    "AMBER" if df["Min distance (Å)"].min() < 2.2 else "GREEN"), unsafe_allow_html=True)
            st.dataframe(df, hide_index=True)
            if st.button("📌 Save pocket analysis to the case timeline", key="v_savepocket"):
                top = ", ".join(f"{r['Residue']}({r['Chain']})" for _, r in df.head(25).iterrows())
                add_note(uid, cid, "Structural analysis", f"Pocket analysis: {struct['name']} / {ref_label}",
                         f"{len(df)} residues within {dist:g} Å; H-bond candidates: {int((df['H-bond candidate'] == 'yes').sum())}; "
                         f"closest contact {df['Min distance (Å)'].min():.2f} Å.\nNearest residues: {top}")
                flash("Pocket analysis added to the case timeline.")
                st.rerun()


# ---------------------------------------------------------------------------
# MODULE 3 — AI CO-PILOT CHAT
# ---------------------------------------------------------------------------
QUICK_PROMPTS = ["Challenge my experimental design", "Explain my dose conversion and its limitations", "Is my study adequately powered?",
                 "Interpret my IC50 result critically", "What are the weakest docking candidates?", "What should I do next?"]


def _llm_messages(hist: list[dict], new_q: str) -> list[dict]:
    msgs: list[dict] = []
    for m in hist[-14:] + [{"role": "user", "content": new_q}]:
        if msgs and msgs[-1]["role"] == m["role"]:
            msgs[-1]["content"] += "\n\n" + m["content"]
        else:
            msgs.append({"role": m["role"], "content": m["content"]})
    while msgs and msgs[0]["role"] != "user":
        msgs.pop(0)
    return msgs


def render_copilot(user: dict, case: dict) -> None:
    uid, cid = user["id"], case["id"]
    exps = list_experiments(uid, cid)
    calcs = list_calculations(uid, cid)
    crits = list_critiques(uid, cid)
    notes = list_notes(uid, cid)
    hist = list_chat(uid, cid)
    h1, h2 = st.columns([4, 1])
    h1.markdown(f"**Lab partner & scientific opponent** — conversation is private to you and stored per case "
                f"(*{esc(case['name'])}*). Engine: {'**LLM** (' + esc(LLM_MODEL) + ')' if get_api_key() else '**built-in expert engine** (add an API key in the sidebar for LLM mode)'}.",
                unsafe_allow_html=True)
    if h2.button("🗑️ Clear chat", key=f"clr_{cid}") and hist:
        clear_chat(uid, cid)
        st.rerun()
    qcols = st.columns(3)
    for i, qp in enumerate(QUICK_PROMPTS):
        if qcols[i % 3].button(qp, key=f"qp_{cid}_{i}"):
            st.session_state["_quick_q"] = qp
    for m in hist:
        with st.chat_message("user" if m["role"] == "user" else "assistant"):
            st.markdown(m["content"])
    q = st.chat_input("Ask your lab partner — dosing, statistics, design flaws, interpretation …", key=f"chat_in_{cid}")
    q = q or st.session_state.pop("_quick_q", None)
    if not q:
        if not hist:
            st.caption("Try one of the quick prompts above, or ask: *“Explain how my mouse dose was converted to a human-equivalent dose and what assumptions it makes.”*")
        return
    with st.chat_message("user"):
        st.markdown(q)
    add_chat(uid, cid, "user", q)
    with st.chat_message("assistant"):
        with st.spinner("Thinking like a sceptical collaborator …"):
            reply, engine, err = None, "", None
            if get_api_key():
                ctx = build_case_context(case, exps, calcs, crits, notes)
                reply, err = llm_complete(COPILOT_SYSTEM + "\n\nPROJECT CONTEXT (this user's workspace only):\n" + ctx,
                                          _llm_messages(hist, q), 1500)
                engine = f"LLM · {LLM_MODEL}"
            if not reply:
                reply = local_copilot_reply(q, case, exps, calcs, crits)
                engine = "Built-in expert engine"
                if err and err != "no_key":
                    reply = f"> ⚠️ {err} — answered by the built-in engine instead.\n\n" + reply
        st.markdown(reply)
        st.caption(engine)
    add_chat(uid, cid, "assistant", reply, engine)


# ---------------------------------------------------------------------------
# MODULE 4 — CASES & HISTORY
# ---------------------------------------------------------------------------
def render_cases(user: dict, case: dict) -> None:
    uid, cid = user["id"], case["id"]
    cases = list_cases(uid)
    st.markdown("##### All cases in your workspace")
    df = pd.DataFrame([{"ID": c["id"], "Case": c["name"], "Type": c["case_type"], "Cancer": c.get("cancer_type"), "Status": c["status"],
                        "Updated (UTC)": c["updated_at"]} for c in cases])
    st.dataframe(df, hide_index=True)
    st.caption("Switch the active case from the sidebar.")
    left, right = st.columns([1, 1.25])
    with left:
        with st.container(border=True):
            st.markdown("##### ✏️ Case details")
            with st.form(f"edit_case_{cid}"):
                n = st.text_input("Name", value=case["name"])
                ct = st.selectbox("Case type", CASE_TYPES, index=_idx(CASE_TYPES, case["case_type"]))
                cc = st.selectbox("Cancer type", CANCER_TYPES, index=_idx(CANCER_TYPES, case.get("cancer_type")))
                stt = st.selectbox("Status", CASE_STATUS, index=_idx(CASE_STATUS, case["status"]))
                sm = st.text_area("Summary", value=case.get("summary") or "", height=110)
                if st.form_submit_button("Save changes", type="primary"):
                    update_case(uid, cid, n, ct, cc, stt, sm)
                    flash("Case updated.")
                    st.rerun()
            with st.expander("🗑️ Delete this case"):
                st.warning("Permanently deletes the case with all experiments, calculations, reviews, notes and chat history.")
                if st.checkbox("I understand", key=f"delcase_chk_{cid}") and st.button("Delete case", key=f"delcase_{cid}"):
                    delete_case(uid, cid)
                    audit(uid, "delete_case", "case", str(cid), case["name"][:80])
                    st.session_state.pop("active_case_id", None)
                    flash("Case deleted.", "warning")
                    st.rerun()
        with st.container(border=True):
            st.markdown("##### 📝 Add a note")
            with st.form(f"note_form_{cid}", clear_on_submit=True):
                nt = st.selectbox("Type", NOTE_TYPES)
                ttl = st.text_input("Title *")
                body = st.text_area("Details", height=110)
                if st.form_submit_button("Add to timeline", type="primary"):
                    try:
                        add_note(uid, cid, nt, ttl, body)
                        flash("Note added.")
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))
    with right:
        st.markdown("##### 🕑 Case timeline (newest first)")
        events = case_timeline(uid, cid)
        exps = {e["id"]: e["title"] for e in list_experiments(uid, cid)}
        f1, f2 = st.columns(2)
        types = f1.multiselect("Event types", ["Experiment", "Calculation", "Peer review", "Note", "Chat"],
                               default=["Experiment", "Calculation", "Peer review", "Note"], key=f"tl_types_{cid}")
        exp_filter = f2.selectbox("Experiment", [0] + list(exps.keys()), format_func=lambda i: "All experiments" if i == 0 else exps[i],
                                  key=f"tl_exp_{cid}")
        if exp_filter == 0:
            shown = [e for e in events if e["type"] in types]
        else:
            shown = [e for e in events if e["type"] in types and e.get("exp_id") == exp_filter]
        if not shown:
            st.info("No events match the filters yet.")
        icons = {"Experiment": "🧬", "Calculation": "🧮", "Peer review": "🧐", "Note": "📝", "Chat": "💬"}
        for i, ev in enumerate(shown[:150]):
            extra = ""
            if ev["type"] == "Calculation" and ev.get("level"):
                extra = " " + badge(level_label(ev["level"]), ev["level"])
            if ev["type"] == "Peer review" and ev.get("score") is not None:
                extra = " " + badge(f"{ev['score']}/100", "RED" if ev["score"] < 65 else "AMBER" if ev["score"] < 85 else "GREEN")
            st.markdown(f'<div class="tl-item"><div class="meta">{esc(ev["ts"])} UTC · {esc(ev["type"])}</div>'
                        f'<div class="ttl">{icons.get(ev["type"], "•")} {esc(ev["title"])}{extra}</div></div>', unsafe_allow_html=True)
            if ev.get("body"):
                with st.expander("Details", expanded=False):
                    st.text(ev["body"][:3000])
                    if ev["type"] == "Note" and st.button("Delete note", key=f"dn_{ev['note_id']}_{i}"):
                        delete_note(uid, ev["note_id"])
                        st.rerun()


# ---------------------------------------------------------------------------
# MODULE 5 — REPORTS & EXPORTERS
# ---------------------------------------------------------------------------
def _slug(s: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", s).strip("_")[:50] or "report"


def render_reports(user: dict, case: dict) -> None:
    uid, cid = user["id"], case["id"]
    exps = list_experiments(uid, cid)
    if not exps:
        st.info("Add at least one experiment to this case to compile a report.")
        return
    st.markdown("Compile inputs, automated calculations, AI critiques and case notes into an executive-level report, then download it "
                "as **Word**, **PDF** or **Excel** with one click.")
    with st.container(border=True):
        names = {e["id"]: f"#{e['id']} · {e['title']}" for e in exps}
        chosen = st.multiselect("Experiments to include", list(names.keys()), default=list(names.keys()), format_func=lambda i: names[i])
        c1, c2 = st.columns(2)
        inc_notes = c1.checkbox("Include case notes", True)
        inc_chat = c2.checkbox("Include Co-Pilot discussion digest (last 12 messages)", False)
        go = st.button("📄 Compile report", type="primary")
    if go:
        if not chosen:
            st.error("Select at least one experiment.")
        else:
            with st.spinner("Compiling report and rendering Word / PDF / Excel …"):
                sel_exps = [e for e in exps if e["id"] in chosen]
                calcs = [c for c in list_calculations(uid, cid) if c["experiment_id"] in chosen]
                crits = [k for k in list_critiques(uid, cid) if k["experiment_id"] in chosen]
                with core_connect(DB_PATH) as conn:
                    for k in crits:
                        if k["review"].get("version") == "2":
                            dm = ReviewDecisionRepository(conn).get_map(uid, k["id"])
                            for f in k["review"]["findings"]:
                                f["decision"], f["decision_note"] = dm.get(f["id"], ("pending", ""))
                rep = build_report_data(user, case, sel_exps, calcs, crits, list_notes(uid, cid) if inc_notes else [],
                                        list_chat(uid, cid), inc_chat)
                try:
                    pkg = {"case_id": cid, "rep": rep, "docx": build_docx(rep), "pdf": build_pdf(rep), "xlsx": build_xlsx(rep),
                           "stamp": utcnow()}
                    st.session_state["report_pkg"] = pkg
                    audit(uid, "report_compiled", "case", str(cid), f"{len(sel_exps)} experiment(s)")
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Report generation failed: {type(exc).__name__}: {exc}")
    pkg = st.session_state.get("report_pkg")
    if not pkg or pkg["case_id"] != cid:
        return
    rep = pkg["rep"]
    base = f"{_slug(case['name'])}_{pkg['stamp'][:10]}"
    st.success(f"Report compiled {pkg['stamp']} UTC.")
    d1, d2, d3 = st.columns(3)
    if d1.download_button("⬇️ Word (.docx)", pkg["docx"], f"{base}.docx",
                          "application/vnd.openxmlformats-officedocument.wordprocessingml.document", key="dl_docx", type="primary"):
        audit(uid, "report_downloaded", "case", str(cid), "docx")
    if d2.download_button("⬇️ PDF (.pdf)", pkg["pdf"], f"{base}.pdf", "application/pdf", key="dl_pdf", type="primary"):
        audit(uid, "report_downloaded", "case", str(cid), "pdf")
    if d3.download_button("⬇️ Excel (.xlsx)", pkg["xlsx"], f"{base}.xlsx",
                          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_xlsx", type="primary"):
        audit(uid, "report_downloaded", "case", str(cid), "xlsx")
    st.markdown("---")
    st.markdown("#### Preview — Executive summary")
    for p in rep["executive"]:
        st.markdown(p)
    if rep["key_rows"]:
        st.dataframe(pd.DataFrame(rep["key_rows"], columns=["Experiment", "Metric", "Value", "Status"]), hide_index=True)
    st.caption(DISCLAIMER)


# ---------------------------------------------------------------------------
# STATISTICAL ANALYSIS (backed by modules/statistics; every test is a separate, independently tested implementation)
# ---------------------------------------------------------------------------
def _fmt(v: Any) -> str:
    if isinstance(v, float):
        return fnum(v, 6)
    if isinstance(v, list):
        return ", ".join(fnum(x, 5) if isinstance(x, float) else str(x) for x in v)
    return "—" if v is None else str(v)


def render_scientific_result(sr: dict, key: str) -> None:
    status = sr["status"]
    lvl = {"ok": "GREEN", "ok_with_warnings": "AMBER"}.get(status, "RED")
    st.markdown(f"#### {esc(sr['method'])} &nbsp; {badge(status.replace('_', ' ').upper(), lvl)}", unsafe_allow_html=True)
    rows = flatten_scalars(sr["result"])
    if rows:
        st.dataframe(pd.DataFrame([(k, _fmt(v)) for k, v in rows], columns=["Quantity", "Value"]), hide_index=True)
    for k, v in sr["result"].items():
        if k == "comparisons" and v:
            st.markdown("**Comparisons**")
            st.dataframe(pd.DataFrame(v), hide_index=True)
        if k == "adjusted":
            st.dataframe(pd.DataFrame({"raw p": sr["result"]["raw"], "adjusted p": v}), hide_index=True)
    if sr.get("uncertainty"):
        urows = flatten_scalars(sr["uncertainty"])
        if urows:
            st.markdown("**Uncertainty**")
            st.dataframe(pd.DataFrame([(k, _fmt(v)) for k, v in urows], columns=["Quantity", "Value"]), hide_index=True)
    for w in sr.get("warnings", []):
        st.markdown(alert_box(w, "AMBER"), unsafe_allow_html=True)
    render_provenance(sr, key)


def render_statistics(user: dict, case: dict) -> None:
    uid, cid = user["id"], case["id"]
    st.markdown("Each test below is a **separate implementation** reporting its exact name, degrees of freedom, effect size and confidence interval where defined. "
                "Paste your own data (one value per entry; separators: space, comma, semicolon or newline; `NA` = missing). **No example data are pre-filled.**")
    key = st.selectbox("Method", list(STATISTICAL_TESTS.keys()), format_func=lambda k: STATISTICAL_TESTS[k][0], key=f"st_key_{cid}")
    kind = STATISTICAL_TESTS[key][1]
    if kind in ("multi", "multi_control"):
        k = int(st.slider("Number of groups", 2, 6, 3, key=f"st_k_{cid}"))
        names = [f"Group {chr(65 + i)}" for i in range(k)]
        if kind == "multi_control":
            names[0] = "Control"
    elif kind == "xy":
        names = ["x", "y"]
    elif kind == "paired":
        names = ["Condition 1 (x)", "Condition 2 (y)"]
    elif kind == "two":
        names = ["Group A (x)", "Group B (y)"]
    elif kind == "pvalues":
        names = ["p-values"]
    else:
        names = ["Data"]
    cols = st.columns(min(len(names), 3))
    texts = {n: cols[i % len(cols)].text_area(n, height=110, key=f"st_{cid}_{key}_{i}", placeholder="e.g. 4.8 5.1 4.9 5.3") for i, n in enumerate(names)}
    o1, o2, o3, o4 = st.columns(4)
    alt_ok = key in ("student_t", "welch_t", "mann_whitney", "paired_t", "wilcoxon", "dunnett")
    alternative = o1.selectbox("Alternative hypothesis", ["two-sided", "less", "greater"], key=f"st_alt_{cid}", disabled=not alt_ok,
                               help="Use one-sided only if the direction was fixed BEFORE seeing the data.")
    confidence = o2.slider("Confidence level", 0.80, 0.99, 0.95, 0.01, key=f"st_conf_{cid}")
    adjust = o3.selectbox("Adjustment", ["holm", "bonferroni", "benjamini-hochberg"], key=f"st_adj_{cid}", disabled=(key != "adjust_p"))
    drop = o4.checkbox("Drop missing values (reported)", key=f"st_drop_{cid}", help="If off, any missing value is an error. Dropped values are always reported.")
    if st.button("▶ Run analysis", type="primary", key=f"st_run_{cid}"):
        opts = {"alternative": alternative if alt_ok else "two-sided", "confidence": float(confidence), "drop_missing": bool(drop), "adjust_method": adjust}
        try:
            sr = run_statistical_test(key, texts, **opts)
            persist_analysis(uid, cid, sr, f"stats:{key}", make_stat_dataset(key, texts, opts))
            st.session_state[f"last_stat_{cid}"] = sr.to_dict()
        except OncoError as exc:
            st.session_state.pop(f"last_stat_{cid}", None)
            st.error(str(exc))
    last = st.session_state.get(f"last_stat_{cid}")
    if last:
        render_scientific_result(last, "stat")
    # ---- reproducibility log --------------------------------------------------
    with st.expander("🔁 Analysis log & re-run check (reproducibility)"):
        with core_connect(DB_PATH) as conn:
            items = AnalysisRepository(conn).list(uid, cid)
        if not items:
            st.caption("No archived analyses for this case yet.")
            return
        st.dataframe(pd.DataFrame(items)[["created_at", "module", "method", "status", "software_version", "validation_status", "input_checksum"]], hide_index=True)
        stat_items = [i for i in items if i["module"] == "statistics"]
        if stat_items:
            choice = st.selectbox("Re-run an archived statistical analysis", [i["id"] for i in stat_items], key=f"rr_{cid}",
                                  format_func=lambda i: next(f"{x['created_at']} · {x['method']}" for x in stat_items if x["id"] == i))
            if st.button("Re-run from archived inputs and compare", key=f"rrb_{cid}"):
                with core_connect(DB_PATH) as conn:
                    stored = AnalysisRepository(conn).get(uid, choice)
                    ds = DatasetRepository(conn).get(uid, stored["dataset_id"]) if stored and stored.get("dataset_id") else None
                if not stored or not ds:
                    st.error("The archived dataset is missing, so this analysis cannot be re-run. It is NOT claimed to be reproducible.")
                else:
                    try:
                        cmp = compare_with_stored(stored["full_result"], rerun_statistical(ds["content"]))
                        if cmp["reproduced"]:
                            st.success("Reproduced: the re-run gives the same scientific content (numeric tolerance 1e-9).")
                        else:
                            st.error("NOT reproduced — differences: " + "; ".join(cmp["differences"][:8]))
                        if cmp["environment_differences"]:
                            st.warning(f"Environment differs from the original run: {cmp['environment_differences']}")
                    except OncoError as exc:
                        st.error(str(exc))


# ---------------------------------------------------------------------------
# VALIDATION CENTER
# ---------------------------------------------------------------------------
_VC_LEVEL = {"passed": "GREEN", "failed": "RED", "not_tested": "AMBER", "inconclusive": "AMBER", "not_applicable": "INFO"}


def _show_validation(records: list) -> None:
    cnt = VC.summarize(records)
    cols = st.columns(5)
    for c, (k, v) in zip(cols, cnt.items()):
        c.markdown(metric_card(k.replace("_", " ").title(), v, "", _VC_LEVEL[k] if v else ""), unsafe_allow_html=True)
    st.dataframe(pd.DataFrame([{"Category": r.category, "Check": r.name, "Status": r.status.replace("_", " ").upper(), "Detail": r.detail} for r in records]),
                 hide_index=True)


def render_validation(user: dict, case: dict) -> None:
    uid, cid = user["id"], case["id"]
    st.markdown("Runs are **executed here and now**; a check is reported *passed* only if it ran and succeeded. Skipped tests, missing suites, timeouts and missing "
                "archived inputs are reported as *not tested* / *inconclusive*, never as passed. "
                "Passing software tests is **not** experimental or clinical validation.")
    root = os.path.dirname(os.path.abspath(__file__))
    a, b = st.columns(2)
    run_suites = a.button("▶ A/B — Run software & scientific test suites", type="primary", key=f"vc_suites_{cid}",
                          help="Executes the test suites in a separate process against a temporary database. May take up to a minute.")
    run_data = b.button("▶ C/D — Check dataset integrity & reproducibility for this case", type="primary", key=f"vc_data_{cid}")
    records: list = []
    if run_suites:
        with st.spinner("Running test suites …"):
            records = VC.run_test_suites(root)
    if run_data:
        with core_connect(DB_PATH) as conn:
            records = VC.check_dataset_integrity(conn, uid, cid) + VC.check_reproducibility(conn, uid, cid)
    if records:
        run_id = VC.new_run_id()
        with core_connect(DB_PATH) as conn:
            VC.save_records(conn, uid, cid, run_id, records)
            AuditRepository(conn).log(uid, "validation_run", "validation", run_id, str(VC.summarize(records)))
        st.session_state[f"vc_last_{cid}"] = records
    last = st.session_state.get(f"vc_last_{cid}")
    if last:
        st.markdown("#### Latest run")
        _show_validation(last)
        for r in last:
            if r.status in ("failed", "inconclusive") and r.extra.get("output_tail"):
                with st.expander(f"Runner output — {r.name}"):
                    st.code(r.extra["output_tail"])
    with st.expander("History of validation runs (this case)"):
        with core_connect(DB_PATH) as conn:
            rows = conn.execute("SELECT created_at,category,name,status,software_version,detail FROM validation_records WHERE user_id=? AND case_id=? "
                                "ORDER BY id DESC LIMIT 200", (uid, cid)).fetchall()
        if rows:
            st.dataframe(pd.DataFrame([dict(r) for r in rows]), hide_index=True)
        else:
            st.caption("No validation runs recorded for this case yet.")
    st.caption("Not covered by this center: real Streamlit/browser rendering, external services (RCSB, LLM), and any experimental or clinical validation.")


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def _bootstrap() -> bool:
    init_db()
    return True


def main() -> None:
    st.set_page_config(page_title=APP_NAME, page_icon="🧬", layout="wide", initial_sidebar_state="expanded")
    _bootstrap()
    inject_css("dark" if st.session_state.get("dark_mode") else "light")
    user = st.session_state.get("user")
    if user:
        now_ts = time.time()
        if session_evaluate(st.session_state.get("_last_active"), now_ts, SESSION_POLICY) == "expired":
            audit(user["id"], "session_timeout", "user", str(user["id"]), f"idle > {SESSION_POLICY.idle_timeout_minutes} min")
            for k in list(st.session_state.keys()):
                if k != "dark_mode":
                    del st.session_state[k]
            flash(f"You were signed out after {SESSION_POLICY.idle_timeout_minutes} minutes of inactivity.", "warning")
            user = None
        else:
            st.session_state["_last_active"] = now_ts
    if not user:
        show_flash()
        render_auth()
        return
    case = render_sidebar(user)
    render_hero(user, case)
    show_flash()
    if not case:
        st.markdown(alert_box("Welcome! Create your first case from the sidebar (➕ New case) to open your private workspace.", "INFO"),
                    unsafe_allow_html=True)
        return
    try:
        tabs = st.tabs(["🔬 Research Workspace", "📊 Statistics", "🧊 3D Structure Viewer", "🤖 AI Co-Pilot", "🗂️ Cases & History", "📄 Reports & Export",
                        "✅ Validation Center"])
        with tabs[0]:
            render_workspace(user, case)
        with tabs[1]:
            render_statistics(user, case)
        with tabs[2]:
            render_viewer(user, case)
        with tabs[3]:
            render_copilot(user, case)
        with tabs[4]:
            render_cases(user, case)
        with tabs[5]:
            render_reports(user, case)
        with tabs[6]:
            render_validation(user, case)
    except PermissionError as exc:
        st.error(str(exc))
    st.markdown(f'<div class="footer-note">{esc(DISCLAIMER)}<br>{esc(APP_NAME)} v{APP_VERSION}</div>', unsafe_allow_html=True)


if __name__ == "__main__":
    main()
