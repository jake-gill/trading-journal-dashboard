#!/usr/bin/env python3
"""
Local live trading journal dashboard.

Reads Futures_Trade_Journal_Main.xlsx without third-party packages, serves the
HTML dashboard, and stores new HTML-entered trades in a local JSON ledger.
"""

from __future__ import annotations

import csv
import base64
import binascii
import copy
import io
import json
import mimetypes
import os
import posixpath
import re
import subprocess
import time
import uuid
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, quote, unquote, urlparse
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from zipfile import BadZipFile, ZipFile
import xml.etree.ElementTree as ET


BASE_DIR = Path(__file__).resolve().parent
ENV_PATH = BASE_DIR / ".env"


def load_env_file(path: Path = ENV_PATH) -> None:
    if not path.exists():
        return
    try:
        lines = path.read_text(encoding="utf-8-sig").splitlines()
    except OSError:
        return
    for raw_line in lines:
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        if line.startswith("export "):
            line = line[7:].strip()
        if "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        if not re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", key):
            continue
        if os.environ.get(key):
            continue
        value = value.strip()
        if (value.startswith('"') and value.endswith('"')) or (value.startswith("'") and value.endswith("'")):
            value = value[1:-1]
        os.environ[key] = value


load_env_file()
PRIMARY_WORKBOOK_PATH = BASE_DIR / "Futures_Trade_Journal_Main.xlsx"
READABLE_WORKBOOK_COPY_PATH = BASE_DIR / "[C] Futures_Trade_Journal_Main_readcopy.xlsx"
LEGACY_WORKBOOK_PATH = BASE_DIR / "Futures_Trade_Journal.xlsx"
SNAPSHOT_WORKBOOK_PATH = BASE_DIR / "[C] Futures_Trade_Journal_Main_snapshot.xlsx"
WORKBOOK_PATH = PRIMARY_WORKBOOK_PATH
WORKBOOK_CANDIDATES = [
    ("Main workbook", PRIMARY_WORKBOOK_PATH),
    ("Readable main copy", READABLE_WORKBOOK_COPY_PATH),
    ("Main snapshot", SNAPSHOT_WORKBOOK_PATH),
    ("Legacy workbook", LEGACY_WORKBOOK_PATH),
]
HTML_PATH = BASE_DIR / "[C] Trading Journal Live.html"
ENTRIES_PATH = BASE_DIR / "[C] journal_entries.json"
ATTACHMENTS_DIR = BASE_DIR / "attachments"
DAILY_LOGS_DIR = BASE_DIR / "01 Daily Logs"
HOST = "127.0.0.1"
PORT = 8765
OPENAI_MODEL = os.environ.get("TRADING_JOURNAL_OPENAI_MODEL", os.environ.get("OPENAI_MODEL", "gpt-4.1-mini"))
OPENAI_API_URL = "https://api.openai.com/v1/responses"
MAX_OPENAI_PROMPT_TRADES = 40
SPRINT_TRADE_CAP = 2
SPRINT_MAX_LOSS = -500
DEFAULT_SPRINTS = [
    {
        "id": "sprint-1",
        "name": "Sprint 1",
        "start": "2026-05-12",
        "end": "2026-05-25",
    },
    {
        "id": "sprint-2",
        "name": "Sprint 2",
        "start": "2026-05-26",
        "end": "2026-06-08",
    },
]
ACCOUNT_STATUS_OPTIONS = [
    "Purchased",
    "Evaluation",
    "Funded",
    "Payout Requested",
    "Payout Paid",
    "Failed",
    "Archived",
]
DEFAULT_SETUP_TAGS = [
    "iFVG",
    "SMT",
    "AMD",
    "DOL",
    "Liquidity Sweep",
    "FVG",
    "External SMT",
    "Internal SMT",
    "HTF Bias",
    "Continuation",
    "Reversal",
]
DEFAULT_MISTAKE_TAGS = [
    "Rule Break",
    "Partial Rules",
    "FOMO",
    "Revenge",
    "Frustration",
    "Did Not Wait",
    "Hope Entry",
    "Chased",
    "Late Entry",
    "Early Entry",
    "No Confirmation",
    "Low R:R",
    "Large Size",
    "Missing Notes",
    "Low Process Grade",
    "No Confluence Audit",
    "Moved Stop",
    "Overtraded",
]

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}

POINT_VALUE = {
    "ES": 50,
    "MES": 5,
    "NQ": 20,
    "MNQ": 2,
    "YM": 5,
    "MYM": 0.5,
    "RTY": 50,
    "M2K": 5,
    "CL": 1000,
    "GC": 100,
    "SI": 5000,
    "OTHER": 1,
}

CONFLUENCE_COLUMNS = {
    "W": "HTF Bias",
    "X": "AMD",
    "Y": "DOL",
    "Z": "LQ Swept",
    "AA": "FVG Manip",
    "AB": "Ext SMT",
    "AC": "Int SMT",
    "AD": "Valid FVG",
    "AE": "LTF FVG",
    "AF": "iFVG",
}

EMOTIONAL_FLAG_COLUMN = "AG"
CONFLUENCE_COUNT_COLUMN = "AH"

TRADE_LOG_COLUMNS = [
    "A",
    "B",
    "C",
    "D",
    "E",
    "F",
    "G",
    "H",
    "I",
    "J",
    "K",
    "L",
    "M",
    "N",
    "O",
    "P",
    "Q",
    "R",
    "S",
    "T",
    "U",
    "V",
    "W",
    "X",
    "Y",
    "Z",
    "AA",
    "AB",
    "AC",
    "AD",
    "AE",
    "AF",
    "AG",
    "AH",
]

TRADE_LOG_HEADERS = {
    "A": "Date",
    "B": "Instrument",
    "C": "# Contracts",
    "D": "Direction",
    "E": "Entry Price",
    "F": "Stop Price",
    "G": "Target Price",
    "H": "Risk (pts)",
    "I": "Reward (pts)",
    "J": "Planned R:R",
    "K": "Rules Followed?",
    "L": "Emotional State",
    "M": "Grade",
    "N": "Exit Price",
    "O": "Result (pts)",
    "P": "$/Point",
    "Q": "Result ($)",
    "R": "R Multiple",
    "S": "Outcome",
    "T": "Notes",
    "U": "Structure Template",
    "V": "Workbook Spare",
    "W": "HTF Bias",
    "X": "AMD",
    "Y": "DOL",
    "Z": "LQ Swept",
    "AA": "FVG Manip",
    "AB": "Ext SMT",
    "AC": "Int SMT",
    "AD": "Valid FVG",
    "AE": "LTF FVG",
    "AF": "iFVG",
    "AG": "Emo?",
    "AH": "Count",
}

TRADE_LOG_EXPORT_HEADERS = [TRADE_LOG_HEADERS[col] for col in TRADE_LOG_COLUMNS]

GRADE_SCORE = {
    "A+": 9,
    "A": 8,
    "B+": 7,
    "B": 6,
    "C+": 5,
    "C": 4,
    "D": 2,
    "F": 0,
}

GRADE_BANDS = [
    (92, "A+"),
    (84, "A"),
    (76, "B+"),
    (68, "B"),
    (58, "C+"),
    (48, "C"),
    (35, "D"),
    (0, "F"),
]

CONFLUENCE_COUNT_SCORE = {
    10: 92,
    9: 88,
    8: 82,
    7: 76,
    6: 70,
    5: 62,
    4: 53,
    3: 43,
    2: 33,
    1: 24,
    0: 15,
}

CORE_CONFLUENCES = ("DOL", "Valid FVG")
TRIGGER_CONFLUENCES = ("LQ Swept", "FVG Manip", "LTF FVG", "iFVG")
SMT_CONFLUENCES = ("Ext SMT", "Int SMT")

ENTRY_CONFIRMATION_TERMS = (
    "entry:",
    "ifvg",
    "inverse",
    "fvg",
    "liquidity",
    "sweep",
    "swept",
    "smt",
    "displacement",
    "engulf",
    "rejection",
    "gap",
    "bias",
    "draw",
    "dol",
    "pdh",
    "pdl",
    "external",
    "internal",
)

ENTRY_RISK_TERMS = (
    "stop",
    "target",
    "risk",
    "r:r",
    " rr",
    "invalid",
    "invalidation",
)

STRONG_NEGATIVE_ENTRY_TERMS = (
    "fomo",
    "revenge",
    "chase",
    "chasing",
    "chased",
    "hoping",
    "hope ",
    "impulsive",
    "forced",
    "shouldn't",
    "shouldnt",
    "didn't wait",
    "didnt wait",
    "not waiting",
    "no confirmation",
    "without confirmation",
    "entered early",
    "entered late",
)

WEAK_NEGATIVE_ENTRY_TERMS = (
    "late",
    "early",
    "missed",
    "hesitated",
    "hesitation",
    "overtrade",
    "over-trade",
    "over trading",
)


def split_ref(ref: str) -> tuple[str, int]:
    match = re.match(r"([A-Z]+)(\d+)", ref or "")
    if not match:
        return "", 0
    return match.group(1), int(match.group(2))


def column_to_number(col: str) -> int:
    total = 0
    for ch in col:
        total = total * 26 + ord(ch) - 64
    return total


def number_to_column(number: int) -> str:
    letters = ""
    while number > 0:
        number, remainder = divmod(number - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def resolve_zip_target(base_file: str, target: str) -> str:
    if target.startswith("/"):
        resolved = target.lstrip("/")
    else:
        resolved = posixpath.normpath(posixpath.join(posixpath.dirname(base_file), target))
    return resolved.replace("\\", "/")


CELL_REF_PATTERN = re.compile(r"(?<![A-Za-z0-9_])(\$?)([A-Z]{1,3})(\$?)(\d+)")


def translate_shared_formula(formula: str, base_ref: str, target_ref: str) -> str:
    base_col, base_row = split_ref(base_ref)
    target_col, target_row = split_ref(target_ref)
    if not formula or not base_col or not target_col:
        return formula

    col_delta = column_to_number(target_col) - column_to_number(base_col)
    row_delta = target_row - base_row

    def replace_ref(match: re.Match[str]) -> str:
        col_abs, col, row_abs, row_text = match.groups()
        new_col = col
        new_row = row_text
        if not col_abs:
            new_col = number_to_column(max(1, column_to_number(col) + col_delta))
        if not row_abs:
            new_row = str(max(1, int(row_text) + row_delta))
        return f"{col_abs}{new_col}{row_abs}{new_row}"

    return CELL_REF_PATTERN.sub(replace_ref, formula)


def excel_date(value: Any) -> str | None:
    try:
        serial = float(value)
    except (TypeError, ValueError):
        return None
    return (datetime(1899, 12, 30) + timedelta(days=serial)).date().isoformat()


def to_float(value: Any) -> float | None:
    if value in (None, ""):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def non_negative_float(value: Any, default: float | None = None) -> float | None:
    number = to_float(value)
    if number is None:
        return default
    return max(0.0, number)


def to_boolish(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    text = str(value).strip().lower()
    return text in {"1", "true", "yes", "y", "checked"}


def normalize_text(value: Any) -> str:
    return str(value).strip() if value not in (None, "") else ""


def text_has_any(text: str, terms: tuple[str, ...]) -> bool:
    return any(term in text for term in terms)


def infer_confluences_from_entry_text(text: str) -> dict[str, bool]:
    lower = text.lower()
    has_fvg = "fvg" in lower or "fair value gap" in lower
    has_ltf = bool(re.search(r"\b(15s|30s|1m|2m|3m|5m|ltf)\b", lower))
    return {
        "HTF Bias": any(term in lower for term in ("htf", "higher timeframe", "bias", "1hr", "4hr", "daily")),
        "AMD": any(term in lower for term in ("amd", "accumulat", "manipulat", "distribut", "pre-market", "premarket")),
        "DOL": any(term in lower for term in ("dol", "draw", "liquidity target", "irl", "erl", "pdh", "pdl")),
        "LQ Swept": any(term in lower for term in ("sweep", "swept", "liquidity grab", "liquidity grabbed", "stop hunt")),
        "FVG Manip": has_fvg and any(term in lower for term in ("manipulat", "into", "tap", "reject", "respect")),
        "Ext SMT": "external" in lower and "smt" in lower,
        "Int SMT": "internal" in lower and "smt" in lower,
        "Valid FVG": has_fvg,
        "LTF FVG": has_fvg and has_ltf,
        "iFVG": "ifvg" in lower or "inverse" in lower,
    }


def grade_from_score(score: float) -> str:
    for minimum, grade in GRADE_BANDS:
        if score >= minimum:
            return grade
    return "F"


def calculate_process_grade(
    *,
    confluences: dict[str, Any] | None,
    notes: Any = "",
    structure_template: Any = "",
    setup: Any = "",
    trade_logs: list[dict[str, Any]] | None = None,
    rules: Any = "",
    emotion: Any = "",
    emotional_flag: Any = False,
    planned_rr: Any = None,
) -> dict[str, Any]:
    selected = {
        name: bool((confluences or {}).get(name, False))
        for name in CONFLUENCE_COLUMNS.values()
    }
    log_notes = " ".join(normalize_text(log.get("notes")) for log in (trade_logs or []))
    entry_text = " ".join(
        part
        for part in (
            normalize_text(notes),
            normalize_text(structure_template),
            normalize_text(setup),
            normalize_text(log_notes),
        )
        if part
    )
    lower = entry_text.lower()
    inferred = infer_confluences_from_entry_text(entry_text)
    evidence = {
        name: bool(selected.get(name) or inferred.get(name))
        for name in CONFLUENCE_COLUMNS.values()
    }
    selected_count = sum(1 for present in selected.values() if present)
    inferred_only_count = sum(
        1 for name, present in inferred.items() if present and not selected.get(name)
    )
    evidence_count = sum(1 for present in evidence.values() if present)
    score = CONFLUENCE_COUNT_SCORE.get(evidence_count, 15)
    reasons: list[str] = [f"{evidence_count}/10 confluences evidenced"]

    if selected_count == 0 and inferred_only_count:
        score -= 4
        reasons.append("confluences inferred from notes, not checked")

    missing_core = [name for name in CORE_CONFLUENCES if not evidence.get(name)]
    if missing_core:
        score -= 5 * len(missing_core)
        reasons.append("missing " + ", ".join(missing_core))

    if not any(evidence.get(name) for name in TRIGGER_CONFLUENCES):
        score -= 6
        reasons.append("missing entry trigger confluence")

    if any(evidence.get(name) for name in SMT_CONFLUENCES):
        score += 2

    if len(entry_text) >= 80:
        score += 4
    elif entry_text:
        score -= 3
        reasons.append("entry notes are thin")
    else:
        score -= 8
        reasons.append("no typed entry rationale")

    if lower and text_has_any(lower, ENTRY_CONFIRMATION_TERMS):
        score += 4
    if lower and text_has_any(lower, ENTRY_RISK_TERMS):
        score += 2

    if lower and text_has_any(lower, STRONG_NEGATIVE_ENTRY_TERMS):
        score -= 18
        reasons.append("entry text contains a process warning")
    elif lower and text_has_any(lower, WEAK_NEGATIVE_ENTRY_TERMS):
        score -= 8
        reasons.append("entry text contains a timing warning")

    rules_text = normalize_text(rules).lower()
    if rules_text == "no":
        score -= 20
        reasons.append("rules not followed")
    elif rules_text == "partial":
        score -= 10
        reasons.append("rules partially followed")

    emotion_text = normalize_text(emotion).lower()
    emotional_break = (
        to_boolish(emotional_flag)
        or any(term in emotion_text for term in ("fomo", "revenge", "frustrated"))
    )
    if emotional_break:
        score -= 15
        reasons.append("emotional execution flag")
    elif "anxious" in emotion_text:
        score -= 5

    rr_value = to_float(planned_rr)
    if rr_value is not None:
        if rr_value < 1:
            score -= 10
            reasons.append("planned R:R below 1")
        elif rr_value < 1.5:
            score -= 6
            reasons.append("planned R:R below 1.5")
        elif rr_value >= 2:
            score += 3

    score = max(0, min(100, round(score)))
    return {
        "grade": grade_from_score(score),
        "score": score,
        "selectedCount": selected_count,
        "inferredCount": inferred_only_count,
        "evidenceCount": evidence_count,
        "reasons": reasons,
    }


def normalize_attachment(value: Any) -> dict[str, Any]:
    if not isinstance(value, dict):
        return {"name": "", "type": "", "size": 0, "url": "", "path": "", "dataUrl": ""}
    data_url = normalize_text(value.get("dataUrl"))
    if data_url and not data_url.startswith("data:"):
        data_url = ""
    url = normalize_text(value.get("url"))
    if url and not (url.startswith("/api/attachments/") or url.startswith("/api/workbook-image") or url.startswith("http")):
        url = ""
    try:
        size = int(float(value.get("size") or 0))
    except (TypeError, ValueError):
        size = 0
    return {
        "name": normalize_text(value.get("name"))[:180],
        "type": normalize_text(value.get("type"))[:80],
        "size": max(0, size),
        "url": url,
        "path": normalize_text(value.get("path"))[:260],
        "dataUrl": data_url,
        "source": normalize_text(value.get("source"))[:40],
    }


def attachment_extension(content_type: str, name: str = "") -> str:
    suffix = Path(name).suffix.lower()
    if suffix in {".png", ".jpg", ".jpeg", ".webp", ".gif"}:
        return suffix
    guessed = mimetypes.guess_extension(content_type) or ".png"
    if guessed == ".jpe":
        guessed = ".jpg"
    return guessed if guessed in {".png", ".jpg", ".jpeg", ".webp", ".gif"} else ".png"


def persist_attachment_payload(raw: dict[str, Any]) -> dict[str, Any]:
    payload = dict(raw)
    attachment = payload.get("attachment")
    if not isinstance(attachment, dict):
        return payload
    data_url = normalize_text(attachment.get("dataUrl"))
    if not data_url:
        return payload
    match = re.match(r"^data:([^;,]+);base64,(.+)$", data_url, flags=re.S)
    if not match:
        raise ValueError("Attachment must be a base64 image data URL.")
    content_type = match.group(1).lower()
    if not content_type.startswith("image/"):
        raise ValueError("Attachment must be an image.")
    try:
        data = base64.b64decode(match.group(2), validate=True)
    except (binascii.Error, ValueError) as exc:
        raise ValueError("Attachment image could not be decoded.") from exc
    if len(data) > 6 * 1024 * 1024:
        raise ValueError("Attachment limit is 6 MB.")
    trade_id = normalize_text(payload.get("id")) or f"html-{uuid.uuid4().hex[:10]}"
    payload["id"] = trade_id
    ATTACHMENTS_DIR.mkdir(exist_ok=True)
    original_name = normalize_text(attachment.get("name")) or "chart"
    ext = attachment_extension(content_type, original_name)
    filename = f"{trade_id}-{uuid.uuid4().hex[:8]}{ext}"
    file_path = ATTACHMENTS_DIR / filename
    file_path.write_bytes(data)
    payload["attachment"] = {
        "name": original_name[:180],
        "type": content_type[:80],
        "size": len(data),
        "url": f"/api/attachments/{quote(filename)}",
        "path": f"attachments/{filename}",
        "source": "local",
    }
    return payload


def raw_log_has_content(raw: dict[str, Any]) -> bool:
    price_fields = ("entry", "stop", "target", "exit")
    label = normalize_text(raw.get("label"))
    custom_label = bool(label and not re.fullmatch(r"trade\s+\d+", label, flags=re.I))
    return custom_label or bool(normalize_text(raw.get("notes"))) or any(
        raw.get(field) not in (None, "") for field in price_fields
    )


def normalize_trade_log(
    value: Any,
    index: int,
    defaults: dict[str, Any],
    *,
    require_content: bool = True,
) -> dict[str, Any] | None:
    if not isinstance(value, dict):
        return None
    if require_content and not raw_log_has_content(value):
        return None

    direction = normalize_text(value.get("direction") or defaults.get("direction") or "Long")
    entry = to_float(value.get("entry") if value.get("entry") not in (None, "") else defaults.get("entry"))
    stop = to_float(value.get("stop") if value.get("stop") not in (None, "") else defaults.get("stop"))
    target = to_float(value.get("target") if value.get("target") not in (None, "") else defaults.get("target"))
    exit_price = to_float(value.get("exit") if value.get("exit") not in (None, "") else defaults.get("exit"))
    accounts = non_negative_float(value.get("accounts"), defaults.get("accounts") or 1) or 1
    contracts = non_negative_float(value.get("contracts"), defaults.get("contracts"))
    point_value = defaults.get("pointValue") or 1

    risk = abs(entry - stop) if entry is not None and stop is not None else None
    reward = abs(target - entry) if entry is not None and target is not None else None
    planned_rr = reward / risk if reward is not None and risk not in (None, 0) else None
    result_pts = None
    if entry is not None and exit_price is not None:
        result_pts = exit_price - entry if direction == "Long" else entry - exit_price

    exposure = (contracts or 0) * accounts if contracts is not None else None
    pnl = (
        result_pts * point_value * exposure
        if result_pts is not None and exposure is not None
        else None
    )
    r_multiple = result_pts / risk if result_pts is not None and risk not in (None, 0) else None
    outcome = ""
    if result_pts is not None:
        outcome = "WIN" if result_pts > 0 else "LOSS" if result_pts < 0 else "BE"

    return {
        "id": normalize_text(value.get("id")) or f"log-{index + 1}",
        "label": normalize_text(value.get("label")) or f"Trade {index + 1}",
        "accounts": accounts,
        "contracts": contracts,
        "exposure": exposure,
        "direction": direction,
        "entry": entry,
        "stop": stop,
        "target": target,
        "exit": exit_price,
        "risk": risk,
        "reward": reward,
        "plannedRR": planned_rr,
        "resultPts": result_pts,
        "pointValue": point_value,
        "pnl": pnl,
        "r": r_multiple,
        "outcome": outcome,
        "notes": normalize_text(value.get("notes")),
    }


def normalize_trade_logs(raw: dict[str, Any], defaults: dict[str, Any]) -> list[dict[str, Any]]:
    provided = raw.get("tradeLogs")
    logs: list[dict[str, Any]] = []
    if isinstance(provided, list):
        for index, item in enumerate(provided):
            log = normalize_trade_log(item, index, defaults)
            if log:
                logs.append(log)

    if logs:
        return logs

    summary_log = {
        "label": "Trade 1",
        "accounts": defaults.get("accounts") or 1,
        "contracts": defaults.get("contracts"),
        "direction": defaults.get("direction"),
        "entry": defaults.get("entry"),
        "stop": defaults.get("stop"),
        "target": defaults.get("target"),
        "exit": defaults.get("exit"),
        "notes": "",
    }
    fallback = normalize_trade_log(summary_log, 0, defaults, require_content=False)
    return [fallback] if fallback else []


def weighted_average(values: list[tuple[float, float]]) -> float | None:
    weighted_total = sum(value * weight for value, weight in values)
    weight_total = sum(weight for _, weight in values)
    return weighted_total / weight_total if weight_total else None


def parse_iso(value: str | None) -> date | None:
    if not value:
        return None
    try:
        return datetime.strptime(value[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def daily_log_date(value: str | None = None) -> str:
    parsed = parse_iso(value)
    return (parsed or date.today()).isoformat()


def daily_log_path(day: str) -> Path:
    candidates = [
        DAILY_LOGS_DIR / f"{day} Pre-Market Permission Gate & Trading Review.md",
        DAILY_LOGS_DIR / f"[C] {day} Pre-Market Permission Gate & Trading Review.md",
    ]
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return candidates[0]


def default_pre_market_gate(day: str) -> str:
    return f"""---
type: trading-review
project: Day Trading
date: {day}
---

# Pre-Market Permission Gate - {day}

If any gate is red, no live trade today. Paper review, replay, or workbook cleanup is allowed.

## Gate

| Gate | Green Standard | Answer | Green / Red |
| ---- | -------------- | ------ | ----------- |
| Sleep / body | Clear enough to execute without impulse. |  |  |
| Emotional state | Calm, neutral, or patient. |  |  |
| Money pressure | Not trying to make back money. |  |  |
| Allowed setup | One specific setup named before entry. |  |  |
| Invalidation | Exact reason the setup is wrong. |  |  |
| Max loss | Written dollar amount accepted before entry. |  |  |
| Stop condition | Exact rule that ends the session. |  |  |
| Account mindset | Protecting the account, not proving yourself. |  |  |

## Trade Permission

| Question | Answer |
| -------- | ------ |
| Is live trading allowed today? |  |
| If yes, what is the only setup? |  |
| If no, what replaces live trading? |  |
| What would force immediate lockout? |  |

## Red Gate Replacement

- [ ] Replay one prior setup.
- [ ] Backfill workbook fields.
- [ ] Review yesterday's mistakes.
- [ ] Mark today as Protected in [[03 Trading Psychology/[C] 14-Day Rule Enforcement Sprint]].

## In-Session Limits

- [ ] Max 2 trades.
- [ ] Fixed stop before entry.
- [ ] No adding to a loser.
- [ ] No moving stop farther away.
- [ ] No trade after FOMO, revenge, anger, boredom, or "I need it back."
- [ ] If target or max loss is hit, log off.

## End-of-Session Requirement

- [ ] Trades logged in [[02 Projects/Day Trading/[C] Trading Journal Live.html]].
- [ ] Review completed.
- [ ] Sprint tracker updated in [[03 Trading Psychology/[C] 14-Day Rule Enforcement Sprint]].
"""


def default_trade_review(day: str) -> str:
    return f"""# Trading Review - {day}

## Pre-Market Permission Gate

| Gate | Answer |
| ---- | ------ |
| State |  |
| Allowed setup |  |
| Max loss |  |
| Stop condition |  |
| Am I trying to make money back? |  |
| Trade allowed? |  |

## Session

| Trade | Rule Followed? | Emotion | Result | Notes |
| ----- | -------------- | ------- | ------ | ----- |
| 1 |  |  |  |  |

## Damage-Control Check

- [ ] Stopped after max 2 trades.
- [ ] If the gate was red, no live trade was taken.
- [ ] No revenge trade.
- [ ] No adding to a loser.
- [ ] Every trade logged in the dashboard.
- [ ] [[03 Trading Psychology/[C] 14-Day Rule Enforcement Sprint]] updated.
- [ ] Pattern logged in [[03 Trading Psychology/[C] Trading Psychology Journal]] if rules were broken.

## Review

| Question | Answer |
| -------- | ------ |
| Best decision |  |
| Worst decision |  |
| Emotional trigger |  |
| Cost of the trigger |  |
| Tomorrow's fix |  |
| Sprint status |  |
"""


def split_daily_log(day: str, text: str) -> tuple[str, str]:
    match = re.search(r"(?m)^# Trading Review\s*-\s*\d{4}-\d{2}-\d{2}\s*$", text)
    if not match:
        return text.rstrip() or default_pre_market_gate(day).rstrip(), default_trade_review(day).rstrip()
    return text[: match.start()].rstrip(), text[match.start():].rstrip()


def read_daily_log(day_value: str | None = None) -> dict[str, Any]:
    day = daily_log_date(day_value)
    path = daily_log_path(day)
    exists = path.exists()
    content = path.read_text(encoding="utf-8") if exists else ""
    pre_market, trade_review = split_daily_log(
        day,
        content or f"{default_pre_market_gate(day).rstrip()}\n\n{default_trade_review(day).rstrip()}\n",
    )
    return {
        "ok": True,
        "date": day,
        "exists": exists,
        "path": str(path),
        "relativePath": str(path.relative_to(BASE_DIR)),
        "modified": datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds")
        if exists
        else "",
        "preMarket": pre_market,
        "tradeReview": trade_review,
        "content": f"{pre_market.rstrip()}\n\n{trade_review.rstrip()}\n",
    }


def write_daily_log(payload: dict[str, Any]) -> dict[str, Any]:
    day = daily_log_date(normalize_text(payload.get("date")))
    pre_market = normalize_text(payload.get("preMarket")) or default_pre_market_gate(day).rstrip()
    trade_review = normalize_text(payload.get("tradeReview")) or default_trade_review(day).rstrip()
    content = f"{pre_market.rstrip()}\n\n{trade_review.rstrip()}\n"
    DAILY_LOGS_DIR.mkdir(parents=True, exist_ok=True)
    path = daily_log_path(day)
    path.write_text(content, encoding="utf-8")
    return read_daily_log(day)


class XlsxReader:
    def __init__(self, path: Path):
        self.path = path
        self.shared_strings: list[str] = []
        self.sheet_targets: dict[str, str] = {}
        self._load_book_index()

    def _load_book_index(self) -> None:
        with ZipFile(self.path) as zf:
            if "xl/sharedStrings.xml" in zf.namelist():
                root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                for si in root.findall("m:si", NS):
                    pieces = [t.text or "" for t in si.findall(".//m:t", NS)]
                    self.shared_strings.append("".join(pieces))

            workbook = ET.fromstring(zf.read("xl/workbook.xml"))
            rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            relmap = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}

            for sheet in workbook.find("m:sheets", NS):
                name = sheet.attrib["name"]
                rid = sheet.attrib[
                    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
                ]
                target = relmap[rid]
                if target.startswith("/"):
                    target = target.lstrip("/")
                elif not target.startswith("xl/"):
                    target = "xl/" + target
                self.sheet_targets[name] = target

    def read_sheet(self, name: str) -> dict[int, dict[str, Any]]:
        cell_rows, _ = self.read_sheet_cells(name)
        return {
            row_index: {
                col: cell["value"]
                for col, cell in cells.items()
            }
            for row_index, cells in cell_rows.items()
        }

    def read_sheet_cells(
        self, name: str
    ) -> tuple[dict[int, dict[str, dict[str, Any]]], dict[str, Any]]:
        target = self.sheet_targets[name]
        rows: dict[int, dict[str, dict[str, Any]]] = {}
        metadata: dict[str, Any] = {
            "dimension": "",
            "mergedRanges": [],
            "comments": [],
            "dataValidations": [],
            "conditionalFormatting": [],
        }
        shared_formulas: dict[str, dict[str, str]] = {}
        with ZipFile(self.path) as zf:
            root = ET.fromstring(zf.read(target))
            dimension = root.find("m:dimension", NS)
            if dimension is not None:
                metadata["dimension"] = dimension.attrib.get("ref", "")
            merged = root.find("m:mergeCells", NS)
            if merged is not None:
                metadata["mergedRanges"] = [
                    item.attrib.get("ref", "")
                    for item in merged.findall("m:mergeCell", NS)
                    if item.attrib.get("ref")
                ]
            validations = root.find("m:dataValidations", NS)
            if validations is not None:
                for validation in validations.findall("m:dataValidation", NS):
                    formula1 = validation.find("m:formula1", NS)
                    formula2 = validation.find("m:formula2", NS)
                    metadata["dataValidations"].append(
                        {
                            "type": validation.attrib.get("type", ""),
                            "operator": validation.attrib.get("operator", ""),
                            "sqref": validation.attrib.get("sqref", ""),
                            "formula1": formula1.text if formula1 is not None else "",
                            "formula2": formula2.text if formula2 is not None else "",
                            "allowBlank": validation.attrib.get("allowBlank", ""),
                        }
                    )
            metadata["conditionalFormatting"] = [
                {
                    "sqref": item.attrib.get("sqref", ""),
                    "ruleCount": len(item.findall("m:cfRule", NS)),
                }
                for item in root.findall("m:conditionalFormatting", NS)
            ]
            metadata["comments"] = self._read_sheet_comments(zf, target)
            sheet_data = root.find("m:sheetData", NS)
            if sheet_data is None:
                return rows, metadata

            for row in sheet_data.findall("m:row", NS):
                row_index = int(row.attrib["r"])
                rows[row_index] = {}
                for cell in row.findall("m:c", NS):
                    ref = cell.attrib.get("r", "")
                    col, _ = split_ref(ref)
                    rows[row_index][col] = {
                        "value": self._cell_value(cell),
                        "formula": self._cell_formula(cell, shared_formulas),
                        "type": cell.attrib.get("t", ""),
                        "style": cell.attrib.get("s", ""),
                    }
        return rows, metadata

    def _read_sheet_comments(self, zf: ZipFile, target: str) -> list[dict[str, str]]:
        sheet_rels = (
            f"{posixpath.dirname(target)}/_rels/{posixpath.basename(target)}.rels"
        )
        if sheet_rels not in zf.namelist():
            return []
        rels = ET.fromstring(zf.read(sheet_rels))
        comment_paths = [
            resolve_zip_target(target, rel.attrib.get("Target", ""))
            for rel in rels
            if rel.attrib.get("Type", "").endswith("/comments")
        ]
        comments: list[dict[str, str]] = []
        for comment_path in comment_paths:
            if comment_path not in zf.namelist():
                continue
            root = ET.fromstring(zf.read(comment_path))
            authors = [
                author.text or ""
                for author in root.findall("m:authors/m:author", NS)
            ]
            for comment in root.findall("m:commentList/m:comment", NS):
                ref = comment.attrib.get("ref", "")
                author_id = int(comment.attrib.get("authorId", "0") or 0)
                text = "".join(
                    piece.text or ""
                    for piece in comment.findall(".//m:t", NS)
                ).strip()
                if not ref and not text:
                    continue
                comments.append(
                    {
                        "cell": ref,
                        "author": authors[author_id] if author_id < len(authors) else "",
                        "text": text,
                    }
                )
        return sorted(
            comments,
            key=lambda item: (
                split_ref(item.get("cell", ""))[1],
                column_to_number(split_ref(item.get("cell", ""))[0]),
            ),
        )

    def read_sheet_images(self, name: str) -> dict[int, list[dict[str, Any]]]:
        target = self.sheet_targets.get(name)
        if not target:
            return {}
        images_by_row: dict[int, list[dict[str, Any]]] = defaultdict(list)
        sheet_rels = (
            f"{posixpath.dirname(target)}/_rels/{posixpath.basename(target)}.rels"
        )
        with ZipFile(self.path) as zf:
            if sheet_rels not in zf.namelist():
                return images_by_row
            rels = ET.fromstring(zf.read(sheet_rels))
            drawing_paths = [
                resolve_zip_target(target, rel.attrib.get("Target", ""))
                for rel in rels
                if rel.attrib.get("Type", "").endswith("/drawing")
            ]
            for drawing_path in drawing_paths:
                if drawing_path not in zf.namelist():
                    continue
                drawing_rels = (
                    f"{posixpath.dirname(drawing_path)}/_rels/{posixpath.basename(drawing_path)}.rels"
                )
                if drawing_rels not in zf.namelist():
                    continue
                rel_root = ET.fromstring(zf.read(drawing_rels))
                relmap = {rel.attrib["Id"]: rel.attrib.get("Target", "") for rel in rel_root}
                root = ET.fromstring(zf.read(drawing_path))
                for anchor in list(root):
                    from_el = anchor.find("xdr:from", NS)
                    if from_el is None:
                        continue
                    row_el = from_el.find("xdr:row", NS)
                    col_el = from_el.find("xdr:col", NS)
                    if row_el is None or row_el.text is None:
                        continue
                    blip = anchor.find(".//a:blip", NS)
                    if blip is None:
                        continue
                    rid = blip.attrib.get(
                        "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed",
                        "",
                    )
                    media_target = relmap.get(rid)
                    if not media_target:
                        continue
                    media_path = resolve_zip_target(drawing_path, media_target)
                    if media_path not in zf.namelist() or not media_path.startswith("xl/media/"):
                        continue
                    row_index = int(row_el.text) + 1
                    col_index = int(col_el.text or "0") + 1 if col_el is not None else 0
                    media_name = posixpath.basename(media_path)
                    info = zf.getinfo(media_path)
                    item_index = len(images_by_row[row_index])
                    image = {
                        "name": media_name,
                        "type": mimetypes.guess_type(media_name)[0] or "application/octet-stream",
                        "size": info.file_size,
                        "source": "workbook",
                        "row": row_index,
                        "column": number_to_column(col_index) if col_index else "",
                        "url": (
                            f"/api/workbook-image?sheet={quote(name)}"
                            f"&row={row_index}&index={item_index}"
                            f"&v={int(self.path.stat().st_mtime)}"
                        ),
                        "_mediaPath": media_path,
                    }
                    images_by_row[row_index].append(image)
        return images_by_row

    def read_sheet_image_bytes(
        self, name: str, row_index: int, image_index: int
    ) -> tuple[bytes, str, str] | None:
        images = self.read_sheet_images(name).get(row_index, [])
        if image_index < 0 or image_index >= len(images):
            return None
        image = images[image_index]
        media_path = image.get("_mediaPath")
        if not media_path:
            return None
        with ZipFile(self.path) as zf:
            if media_path not in zf.namelist():
                return None
            return zf.read(media_path), image["type"], image["name"]

    def _cell_formula(
        self, cell: ET.Element, shared_formulas: dict[str, dict[str, str]]
    ) -> str:
        formula = cell.find("m:f", NS)
        if formula is None:
            return ""

        ref = cell.attrib.get("r", "")
        formula_type = formula.attrib.get("t", "")
        shared_index = formula.attrib.get("si", "")
        text = formula.text or ""
        if formula_type == "shared" and shared_index:
            if text:
                shared_formulas[shared_index] = {"formula": text, "baseRef": ref}
                return text
            shared = shared_formulas.get(shared_index)
            if shared:
                return translate_shared_formula(
                    shared["formula"], shared["baseRef"], ref
                )
            return f"[shared formula #{shared_index}]"
        if text:
            return text
        if formula.attrib:
            detail = " ".join(f"{key}={value}" for key, value in formula.attrib.items())
            return f"[formula {detail}]"
        return "[formula]"

    def _cell_value(self, cell: ET.Element) -> Any:
        value = cell.find("m:v", NS)
        inline = cell.find("m:is", NS)
        cell_type = cell.attrib.get("t")

        if cell_type == "s" and value is not None:
            index = int(value.text or "0")
            return self.shared_strings[index] if index < len(self.shared_strings) else ""
        if cell_type == "inlineStr" and inline is not None:
            return "".join(t.text or "" for t in inline.findall(".//m:t", NS))
        if cell_type == "b" and value is not None:
            return value.text == "1"
        if value is not None:
            return value.text
        return None


def trade_from_row(row_index: int, row: dict[str, Any]) -> dict[str, Any] | None:
    date_text = excel_date(row.get("A"))
    if not date_text:
        return None

    direction = normalize_text(row.get("D"))
    entry = to_float(row.get("E"))
    stop = to_float(row.get("F"))
    target = to_float(row.get("G"))
    exit_price = to_float(row.get("N"))
    result_pts = to_float(row.get("O"))
    risk = to_float(row.get("H"))
    reward = to_float(row.get("I"))
    planned_rr = to_float(row.get("J"))

    if risk is None and entry is not None and stop is not None:
        risk = abs(entry - stop)
    if reward is None and entry is not None and target is not None:
        reward = abs(target - entry)
    if planned_rr is None and risk not in (None, 0) and reward is not None:
        planned_rr = reward / risk
    if result_pts is None and direction and entry is not None and exit_price is not None:
        result_pts = exit_price - entry if direction == "Long" else entry - exit_price

    r_multiple = to_float(row.get("R"))
    if r_multiple is None and result_pts is not None and risk not in (None, 0):
        r_multiple = result_pts / risk

    outcome = normalize_text(row.get("S")).upper()
    if not outcome and result_pts is not None:
        outcome = "WIN" if result_pts > 0 else "LOSS" if result_pts < 0 else "BE"

    point_value = to_float(row.get("P"))
    instrument = normalize_text(row.get("B")).upper()
    contracts = to_float(row.get("C"))
    pnl = to_float(row.get("Q"))
    if pnl is None and result_pts is not None and contracts is not None:
        value = point_value or POINT_VALUE.get(instrument)
        if value:
            pnl = result_pts * value * contracts

    confluences = {
        name: to_boolish(row.get(col)) for col, name in CONFLUENCE_COLUMNS.items()
    }
    raw_fields = {
        TRADE_LOG_HEADERS[col]: row.get(col)
        for col in TRADE_LOG_COLUMNS
        if row.get(col) not in (None, "")
    }
    confluence_count = to_float(row.get(CONFLUENCE_COUNT_COLUMN))
    if confluence_count is None:
        confluence_count = sum(1 for present in confluences.values() if present)
    accounts_taken = 1
    exposure = contracts * accounts_taken if contracts is not None else None
    trade_logs = [
        {
            "id": f"xlsx-{row_index}-log-1",
            "label": "Trade 1",
            "accounts": accounts_taken,
            "contracts": contracts,
            "exposure": exposure,
            "direction": direction,
            "entry": entry,
            "stop": stop,
            "target": target,
            "exit": exit_price,
            "risk": risk,
            "reward": reward,
            "plannedRR": planned_rr,
            "resultPts": result_pts,
            "pointValue": point_value,
            "pnl": pnl,
            "r": r_multiple,
            "outcome": outcome,
            "notes": "",
        }
    ]
    notes = normalize_text(row.get("T"))
    structure_template = normalize_text(row.get("U"))
    grade_info = calculate_process_grade(
        confluences=confluences,
        notes=notes,
        structure_template=structure_template,
        trade_logs=trade_logs,
        rules=row.get("K"),
        emotion=row.get("L"),
        emotional_flag=row.get(EMOTIONAL_FLAG_COLUMN),
        planned_rr=planned_rr,
    )
    raw_fields["Grade"] = grade_info["grade"]

    return {
        "id": f"xlsx-{row_index}",
        "source": "workbook",
        "row": row_index,
        "date": date_text,
        "instrument": instrument,
        "contracts": contracts,
        "accountsTaken": accounts_taken,
        "tradeLogCount": 1,
        "direction": direction,
        "entry": entry,
        "stop": stop,
        "target": target,
        "exit": exit_price,
        "risk": risk,
        "reward": reward,
        "plannedRR": planned_rr,
        "rules": normalize_text(row.get("K")),
        "emotion": normalize_text(row.get("L")),
        "grade": grade_info["grade"],
        "gradeScore": grade_info["score"],
        "gradeDetail": grade_info,
        "resultPts": result_pts,
        "pointValue": point_value,
        "pnl": pnl,
        "r": r_multiple,
        "outcome": outcome,
        "notes": notes,
        "structureTemplate": structure_template,
        "workbookSpare": normalize_text(row.get("V")),
        "confluences": confluences,
        "emotionalFlag": row.get(EMOTIONAL_FLAG_COLUMN),
        "confluenceCount": confluence_count,
        "workbookFields": raw_fields,
        "tradeLogs": trade_logs,
    }


def compute_local_trade(raw: dict[str, Any]) -> dict[str, Any]:
    instrument = normalize_text(raw.get("instrument") or "MNQ").upper()
    direction = normalize_text(raw.get("direction") or "Long")
    entry = to_float(raw.get("entry"))
    stop = to_float(raw.get("stop"))
    target = to_float(raw.get("target"))
    exit_price = to_float(raw.get("exit"))
    contracts = to_float(raw.get("contracts"))
    point_value = POINT_VALUE.get(instrument, 1)
    raw_accounts = non_negative_float(raw.get("accountsTaken"))
    defaults = {
        "accounts": raw_accounts or 1,
        "contracts": contracts,
        "direction": direction,
        "entry": entry,
        "stop": stop,
        "target": target,
        "exit": exit_price,
        "pointValue": point_value,
    }
    trade_logs = normalize_trade_logs(raw, defaults)
    completed_logs = [log for log in trade_logs if log.get("resultPts") is not None]
    exposure_total = sum(
        log.get("exposure") or 0 for log in trade_logs if log.get("exposure") is not None
    )
    account_values = [
        log.get("accounts") for log in trade_logs if log.get("accounts") is not None
    ]
    accounts_taken = raw_accounts or (max(account_values) if account_values else 1)
    weighted_logs = [
        (log, log.get("exposure") or 0)
        for log in trade_logs
        if log.get("exposure") not in (None, 0)
    ]
    if exposure_total:
        contracts = exposure_total

    if weighted_logs:
        entry = weighted_average([
            (log["entry"], weight)
            for log, weight in weighted_logs
            if log.get("entry") is not None
        ]) or entry
        stop = weighted_average([
            (log["stop"], weight)
            for log, weight in weighted_logs
            if log.get("stop") is not None
        ]) or stop
        target = weighted_average([
            (log["target"], weight)
            for log, weight in weighted_logs
            if log.get("target") is not None
        ]) or target
        exit_price = weighted_average([
            (log["exit"], weight)
            for log, weight in weighted_logs
            if log.get("exit") is not None
        ]) or exit_price
        risk = weighted_average([
            (log["risk"], weight)
            for log, weight in weighted_logs
            if log.get("risk") is not None
        ])
        reward = weighted_average([
            (log["reward"], weight)
            for log, weight in weighted_logs
            if log.get("reward") is not None
        ])
        result_pts = weighted_average([
            (log["resultPts"], weight)
            for log, weight in weighted_logs
            if log.get("resultPts") is not None
        ])
    else:
        risk = abs(entry - stop) if entry is not None and stop is not None else None
        reward = abs(target - entry) if entry is not None and target is not None else None
        result_pts = None

    planned_rr = reward / risk if reward is not None and risk not in (None, 0) else None
    if result_pts is None and entry is not None and exit_price is not None:
        result_pts = exit_price - entry if direction == "Long" else entry - exit_price
    log_r_values = [log.get("r") for log in completed_logs if log.get("r") is not None]
    r_multiple = sum(log_r_values) if log_r_values else (
        result_pts / risk if result_pts is not None and risk not in (None, 0) else None
    )
    log_pnl_values = [log.get("pnl") for log in completed_logs if log.get("pnl") is not None]
    pnl = sum(log_pnl_values) if log_pnl_values else (
        result_pts * point_value * contracts
        if result_pts is not None and contracts is not None
        else None
    )
    outcome = ""
    if completed_logs or result_pts is not None:
        compare_value = pnl if pnl is not None else result_pts
        outcome = "WIN" if compare_value > 0 else "LOSS" if compare_value < 0 else "BE"

    confluences = {
        name: bool((raw.get("confluences") or {}).get(name, False))
        for name in CONFLUENCE_COLUMNS.values()
    }
    attachment = normalize_attachment(raw.get("attachment"))
    flag_raw = normalize_text(raw.get("emotionalFlag")).lower()
    emotional_flag = (
        flag_raw == "true"
        if flag_raw in {"true", "false"}
        else any(
            term in normalize_text(raw.get("emotion")).lower()
            for term in ("fomo", "revenge", "frustrated")
        )
    )
    notes = normalize_text(raw.get("notes"))
    structure_template = normalize_text(raw.get("structureTemplate"))
    setup = normalize_text(raw.get("setup"))
    mistake_tags = normalize_tag_items(raw.get("mistakeTags"), [])
    grade_info = calculate_process_grade(
        confluences=confluences,
        notes=notes,
        structure_template=structure_template,
        setup=setup,
        trade_logs=trade_logs,
        rules=raw.get("rules"),
        emotion=raw.get("emotion"),
        emotional_flag=emotional_flag,
        planned_rr=planned_rr,
    )
    workbook_fields = {
        "Date": normalize_text(raw.get("date")) or date.today().isoformat(),
        "Instrument": instrument,
        "# Contracts": contracts,
        "Accounts Taken": accounts_taken,
        "Trade Logs": len(trade_logs),
        "Direction": direction,
        "Entry Price": entry,
        "Stop Price": stop,
        "Target Price": target,
        "Risk (pts)": risk,
        "Reward (pts)": reward,
        "Planned R:R": planned_rr,
        "Rules Followed?": normalize_text(raw.get("rules")),
        "Emotional State": normalize_text(raw.get("emotion")),
        "Grade": grade_info["grade"],
        "Exit Price": exit_price,
        "Result (pts)": result_pts,
        "$/Point": point_value,
        "Result ($)": pnl,
        "R Multiple": r_multiple,
        "Outcome": outcome,
        "Notes": notes,
        "Structure Template": structure_template,
        "Workbook Spare": normalize_text(raw.get("workbookSpare")),
        "HTF Bias": confluences.get("HTF Bias", False),
        "AMD": confluences.get("AMD", False),
        "DOL": confluences.get("DOL", False),
        "LQ Swept": confluences.get("LQ Swept", False),
        "FVG Manip": confluences.get("FVG Manip", False),
        "Ext SMT": confluences.get("Ext SMT", False),
        "Int SMT": confluences.get("Int SMT", False),
        "Valid FVG": confluences.get("Valid FVG", False),
        "LTF FVG": confluences.get("LTF FVG", False),
        "iFVG": confluences.get("iFVG", False),
        "Emo?": emotional_flag,
        "Count": sum(1 for present in confluences.values() if present),
    }

    return {
        "id": raw.get("id") or f"html-{uuid.uuid4().hex[:10]}",
        "source": "html",
        "createdAt": raw.get("createdAt") or datetime.now().isoformat(timespec="seconds"),
        "date": normalize_text(raw.get("date")) or date.today().isoformat(),
        "instrument": instrument,
        "contracts": contracts,
        "accountsTaken": accounts_taken,
        "tradeLogCount": len(trade_logs),
        "direction": direction,
        "entry": entry,
        "stop": stop,
        "target": target,
        "exit": exit_price,
        "risk": risk,
        "reward": reward,
        "plannedRR": planned_rr,
        "rules": normalize_text(raw.get("rules")),
        "emotion": normalize_text(raw.get("emotion")),
        "grade": grade_info["grade"],
        "gradeScore": grade_info["score"],
        "gradeDetail": grade_info,
        "resultPts": result_pts,
        "pointValue": point_value,
        "pnl": pnl,
        "r": r_multiple,
        "outcome": outcome,
        "notes": notes,
        "structureTemplate": structure_template,
        "workbookSpare": normalize_text(raw.get("workbookSpare")),
        "setup": setup,
        "mistakeTags": mistake_tags,
        "screenshot": normalize_text(raw.get("screenshot")),
        "attachment": attachment,
        "confluences": confluences,
        "emotionalFlag": emotional_flag,
        "confluenceCount": sum(1 for present in confluences.values() if present),
        "workbookFields": workbook_fields,
        "tradeLogs": trade_logs,
        **({
            "confident_no_setup_justification": normalize_text(raw.get("confident_no_setup_justification"))
        } if normalize_text(raw.get("confident_no_setup_justification")) else {}),
        **({
            "first_rule_break_repermission": normalize_text(raw.get("first_rule_break_repermission"))
        } if normalize_text(raw.get("first_rule_break_repermission")) else {}),
        **({
            "cap_override_justification": normalize_text(raw.get("cap_override_justification"))
        } if normalize_text(raw.get("cap_override_justification")) else {}),
        **({
            "cap_4plus_override_justification": normalize_text(raw.get("cap_4plus_override_justification"))
        } if normalize_text(raw.get("cap_4plus_override_justification")) else {}),
        **({
            "cap_4plus_cooldown_completed_at": normalize_text(raw.get("cap_4plus_cooldown_completed_at"))
        } if normalize_text(raw.get("cap_4plus_cooldown_completed_at")) else {}),
    }


def load_entries() -> list[dict[str, Any]]:
    return [compute_local_trade(item) for item in load_raw_entries()]


def load_ledger_payload() -> dict[str, Any]:
    if not ENTRIES_PATH.exists():
        return {"trades": [], "accounts": []}
    try:
        payload = json.loads(ENTRIES_PATH.read_text(encoding="utf-8-sig"))
    except (json.JSONDecodeError, OSError):
        return {"trades": [], "accounts": []}
    if not isinstance(payload, dict):
        return {"trades": [], "accounts": []}
    trades = payload.get("trades", [])
    accounts = payload.get("accounts", [])
    payload["trades"] = trades if isinstance(trades, list) else []
    payload["accounts"] = accounts if isinstance(accounts, list) else []
    return payload


def write_ledger_payload(payload: dict[str, Any]) -> None:
    safe_payload = dict(payload) if isinstance(payload, dict) else {}
    trades = safe_payload.get("trades", [])
    accounts = safe_payload.get("accounts", [])
    safe_payload["trades"] = trades if isinstance(trades, list) else []
    safe_payload["accounts"] = accounts if isinstance(accounts, list) else []
    ENTRIES_PATH.write_text(json.dumps(safe_payload, indent=2), encoding="utf-8")


def load_raw_entries() -> list[dict[str, Any]]:
    return load_ledger_payload()["trades"]


def write_entries(entries: list[dict[str, Any]]) -> None:
    payload = load_ledger_payload()
    payload["trades"] = entries
    write_ledger_payload(payload)


def default_sprint_settings() -> dict[str, Any]:
    return {
        "activeSprintId": "rolling",
        "comparisonIds": ["sprint-1", "sprint-2"],
        "sprints": [dict(item) for item in DEFAULT_SPRINTS],
    }


def normalize_sprint(raw: dict[str, Any] | None, fallback: dict[str, Any]) -> dict[str, Any]:
    payload = raw if isinstance(raw, dict) else {}
    sprint_id = normalize_text(payload.get("id") or fallback.get("id"))
    name = normalize_text(payload.get("name") or fallback.get("name")) or sprint_id or "Sprint"
    start = normalize_date_text(payload.get("start") or fallback.get("start"))
    end = normalize_date_text(payload.get("end") or fallback.get("end"))
    if start and end and end < start:
        end = start
    return {
        "id": sprint_id,
        "name": name,
        "start": start,
        "end": end,
    }


def normalize_sprint_settings(raw: dict[str, Any] | None) -> dict[str, Any]:
    defaults = default_sprint_settings()
    payload = raw if isinstance(raw, dict) else {}
    raw_sprints = payload.get("sprints", [])
    raw_sprints = raw_sprints if isinstance(raw_sprints, list) else []
    by_id = {
        normalize_text(item.get("id")): item
        for item in raw_sprints
        if isinstance(item, dict) and normalize_text(item.get("id"))
    }

    sprints: list[dict[str, Any]] = []
    seen: set[str] = set()
    for fallback in defaults["sprints"]:
        sprint = normalize_sprint(by_id.get(fallback["id"]), fallback)
        if sprint["id"]:
            sprints.append(sprint)
            seen.add(sprint["id"])
    for item in raw_sprints:
        if not isinstance(item, dict):
            continue
        sprint_id = normalize_text(item.get("id"))
        if not sprint_id or sprint_id in seen:
            continue
        sprint = normalize_sprint(item, {"id": sprint_id, "name": item.get("name") or sprint_id, "start": "", "end": ""})
        if sprint["start"] and sprint["end"]:
            sprints.append(sprint)
            seen.add(sprint["id"])

    ids = {item["id"] for item in sprints}
    active = normalize_text(payload.get("activeSprintId") or defaults["activeSprintId"])
    if active != "rolling" and active not in ids:
        active = "rolling"
    comparison_ids = payload.get("comparisonIds")
    if not isinstance(comparison_ids, list):
        comparison_ids = defaults["comparisonIds"]
    comparison_ids = [normalize_text(item) for item in comparison_ids if normalize_text(item) in ids]
    if len(comparison_ids) < 2:
        comparison_ids = [item["id"] for item in sprints[:2]]

    return {
        "activeSprintId": active,
        "comparisonIds": comparison_ids[:2],
        "sprints": sprints,
    }


def load_sprint_settings() -> dict[str, Any]:
    return normalize_sprint_settings(load_ledger_payload().get("sprintSettings"))


def write_sprint_settings(raw: dict[str, Any]) -> dict[str, Any]:
    settings = normalize_sprint_settings(raw)
    payload = load_ledger_payload()
    payload["sprintSettings"] = settings
    write_ledger_payload(payload)
    return settings


def normalize_tag_items(value: Any, fallback: list[str] | None = None) -> list[str]:
    if isinstance(value, list):
        raw_items = value
    elif isinstance(value, str):
        raw_items = re.split(r"[\n,;]+", value)
    else:
        raw_items = fallback or []

    tags: list[str] = []
    seen: set[str] = set()
    for item in raw_items:
        tag = normalize_text(item)[:48]
        key = tag.lower()
        if not tag or key in seen:
            continue
        tags.append(tag)
        seen.add(key)
        if len(tags) >= 80:
            break
    return tags


def default_tag_settings() -> dict[str, list[str]]:
    return {
        "setupTags": list(DEFAULT_SETUP_TAGS),
        "mistakeTags": list(DEFAULT_MISTAKE_TAGS),
    }


def normalize_tag_settings(raw: dict[str, Any] | None) -> dict[str, list[str]]:
    defaults = default_tag_settings()
    payload = raw if isinstance(raw, dict) else {}
    return {
        "setupTags": normalize_tag_items(payload.get("setupTags"), defaults["setupTags"]),
        "mistakeTags": normalize_tag_items(payload.get("mistakeTags"), defaults["mistakeTags"]),
    }


def load_tag_settings() -> dict[str, list[str]]:
    return normalize_tag_settings(load_ledger_payload().get("tagSettings"))


def write_tag_settings(raw: dict[str, Any]) -> dict[str, list[str]]:
    settings = normalize_tag_settings(raw)
    payload = load_ledger_payload()
    payload["tagSettings"] = settings
    write_ledger_payload(payload)
    return settings


def account_stat_number(*values: Any) -> float | None:
    for value in values:
        number = non_negative_float(value)
        if number is not None:
            return number
    return None


def normalize_account_stat_row(raw: dict[str, Any] | None, index: int = 0) -> dict[str, Any] | None:
    payload = raw if isinstance(raw, dict) else {}
    firm = normalize_text(payload.get("firm"))
    cost = account_stat_number(payload.get("costPerAccount"), payload.get("cost"))
    bought = account_stat_number(payload.get("bought"), payload.get("accountsBought"))
    failed = account_stat_number(payload.get("failed"), payload.get("accountsFailed"))
    passed = account_stat_number(payload.get("passed"), payload.get("accountsPassed"))
    if not any(value not in (None, "") for value in [firm, cost, bought, failed, passed]):
        return None
    row_id = normalize_text(payload.get("id")) or f"acct-stat-{uuid.uuid4().hex[:8]}"
    sort_order = to_float(payload.get("sortOrder"))
    return {
        "id": row_id,
        "firm": firm,
        "costPerAccount": cost,
        "bought": bought,
        "failed": failed,
        "passed": passed,
        "sortOrder": int(sort_order if sort_order is not None else index),
    }


def account_stats_summary(rows: list[dict[str, Any]], payouts: dict[str, Any]) -> dict[str, Any]:
    total_spent = 0.0
    total_failed = 0.0
    total_lost_to_fails = 0.0
    total_passed = 0.0
    total_bought = 0.0
    computed_rows = []
    for row in rows:
        cost = float(row.get("costPerAccount") or 0)
        bought = float(row.get("bought") or 0)
        failed = float(row.get("failed") or 0)
        passed = float(row.get("passed") or 0)
        total_spent_row = cost * bought
        lost_to_fails = cost * failed
        total_spent += total_spent_row
        total_bought += bought
        total_failed += failed
        total_lost_to_fails += lost_to_fails
        total_passed += passed
        computed_rows.append(
            {
                **row,
                "totalSpent": total_spent_row,
                "lostToFails": lost_to_fails,
            }
        )

    gross_payout = float(payouts.get("grossPayout") or 0)
    tax_rate = float(payouts.get("taxReserveRate") if payouts.get("taxReserveRate") is not None else 0.3)
    tax_reserve = gross_payout * tax_rate
    net_payout_after_tax = gross_payout - tax_reserve
    total_fees_paid = -total_spent
    return {
        "rows": computed_rows,
        "totals": {
            "bought": total_bought,
            "totalSpent": total_spent,
            "failed": total_failed,
            "lostToFails": total_lost_to_fails,
            "passed": total_passed,
        },
        "payouts": {
            "totalPayoutsReceived": float(payouts.get("totalPayoutsReceived") or 0),
            "grossPayout": gross_payout,
            "taxReserveRate": tax_rate,
            "taxReserve": tax_reserve,
            "netPayoutAfterTax": net_payout_after_tax,
        },
        "net": {
            "totalFeesPaid": total_fees_paid,
            "grossPayout": gross_payout,
            "netPayoutAfterTax": net_payout_after_tax,
            "trueNetPnl": total_fees_paid + net_payout_after_tax,
        },
    }


def normalize_account_stats(
    raw: dict[str, Any] | None,
    fallback: dict[str, Any] | None = None,
) -> dict[str, Any]:
    payload = raw if isinstance(raw, dict) else {}
    base = fallback if isinstance(fallback, dict) else {}
    raw_rows = payload.get("rows")
    if not isinstance(raw_rows, list):
        raw_rows = base.get("rows") if isinstance(base.get("rows"), list) else []
    rows = []
    for index, item in enumerate(raw_rows[:40]):
        row = normalize_account_stat_row(item, index)
        if row:
            rows.append(row)
    rows.sort(key=lambda item: (item.get("sortOrder") or 0, item.get("firm") or ""))

    raw_payouts = payload.get("payouts") if isinstance(payload.get("payouts"), dict) else {}
    base_payouts = base.get("payouts") if isinstance(base.get("payouts"), dict) else {}
    payouts = {
        "totalPayoutsReceived": account_stat_number(
            raw_payouts.get("totalPayoutsReceived"),
            base_payouts.get("totalPayoutsReceived"),
        ) or 0,
        "grossPayout": account_stat_number(
            raw_payouts.get("grossPayout"),
            base_payouts.get("grossPayout"),
        ) or 0,
        "taxReserveRate": account_stat_number(
            raw_payouts.get("taxReserveRate"),
            base_payouts.get("taxReserveRate"),
        ) or 0.3,
    }
    summary = account_stats_summary(rows, payouts)
    now = datetime.now().isoformat(timespec="seconds")
    return {
        "source": normalize_text(payload.get("source") or base.get("source")) or "workbook",
        "updatedAt": normalize_text(payload.get("updatedAt") or base.get("updatedAt")) or now,
        "rows": rows,
        "payouts": payouts,
        "summary": summary,
    }


def workbook_account_stats_seed(workbook_mirror: dict[str, Any] | None) -> dict[str, Any]:
    sheets = workbook_mirror.get("sheets", {}) if isinstance(workbook_mirror, dict) else {}
    sheet = sheets.get("Account Stats") if isinstance(sheets, dict) else None
    if not isinstance(sheet, dict):
        return normalize_account_stats({"source": "workbook", "rows": [], "payouts": {}})
    rows_by_index = {
        int(row.get("index")): row
        for row in sheet.get("rows", [])
        if isinstance(row, dict) and str(row.get("index", "")).isdigit()
    }

    def cell(row_index: int, col: str) -> Any:
        row = rows_by_index.get(row_index) or {}
        cells = row.get("cells") if isinstance(row.get("cells"), dict) else {}
        return cells.get(col)

    account_rows = []
    for row_index in range(5, 13):
        raw = {
            "id": f"workbook-row-{row_index}",
            "firm": cell(row_index, "A"),
            "costPerAccount": cell(row_index, "B"),
            "bought": cell(row_index, "C"),
            "failed": cell(row_index, "E"),
            "passed": cell(row_index, "G"),
            "sortOrder": row_index - 5,
        }
        normalized = normalize_account_stat_row(raw, row_index - 5)
        if normalized:
            account_rows.append(normalized)
    return normalize_account_stats(
        {
            "source": "workbook",
            "rows": account_rows,
            "payouts": {
                "totalPayoutsReceived": cell(16, "D"),
                "grossPayout": cell(17, "D"),
                "taxReserveRate": 0.3,
            },
        }
    )


def load_account_stats(workbook_mirror: dict[str, Any] | None = None) -> dict[str, Any]:
    seed = workbook_account_stats_seed(workbook_mirror)
    saved = load_ledger_payload().get("accountStats")
    if isinstance(saved, dict):
        stats = normalize_account_stats(saved, seed)
        stats["saved"] = True
    else:
        stats = copy.deepcopy(seed)
        stats["saved"] = False
    stats["workbookSeed"] = copy.deepcopy(seed)
    return stats


def write_account_stats(raw: dict[str, Any]) -> dict[str, Any]:
    stats = normalize_account_stats({**(raw if isinstance(raw, dict) else {}), "source": "local"})
    stats["updatedAt"] = datetime.now().isoformat(timespec="seconds")
    payload = load_ledger_payload()
    payload["accountStats"] = {
        "source": stats["source"],
        "updatedAt": stats["updatedAt"],
        "rows": stats["rows"],
        "payouts": stats["payouts"],
    }
    write_ledger_payload(payload)
    stats["saved"] = True
    return stats


def save_entry(raw: dict[str, Any]) -> dict[str, Any]:
    entries = load_raw_entries()
    payload = dict(raw)
    payload["id"] = normalize_text(payload.get("id")) or f"html-{uuid.uuid4().hex[:10]}"
    payload = persist_attachment_payload(payload)
    trade = compute_local_trade(payload)
    entries.append(trade)
    write_entries(entries)
    return trade


def update_entry(trade_id: str, raw: dict[str, Any]) -> dict[str, Any] | None:
    entries = load_raw_entries()
    updated: dict[str, Any] | None = None
    for index, entry in enumerate(entries):
        computed = compute_local_trade(entry)
        if computed["id"] != trade_id:
            continue
        payload = dict(raw)
        payload["id"] = trade_id
        payload["createdAt"] = computed.get("createdAt")
        payload = persist_attachment_payload(payload)
        updated = compute_local_trade(payload)
        entries[index] = updated
        break
    if updated is None:
        return None
    write_entries(entries)
    return updated


def delete_entry(trade_id: str) -> bool:
    entries = load_raw_entries()
    kept = [entry for entry in entries if compute_local_trade(entry)["id"] != trade_id]
    if len(kept) == len(entries):
        return False
    write_entries(kept)
    return True


def normalize_date_text(value: Any) -> str:
    text = normalize_text(value)
    if not text:
        return ""
    parsed = parse_iso(text)
    return parsed.isoformat() if parsed else text


def normalize_account(raw: dict[str, Any] | None, existing: dict[str, Any] | None = None) -> dict[str, Any]:
    payload = raw if isinstance(raw, dict) else {}
    prior = existing if isinstance(existing, dict) else {}
    now = datetime.now().isoformat(timespec="seconds")
    account_id = normalize_text(payload.get("id") or prior.get("id")) or f"acct-{uuid.uuid4().hex[:10]}"
    created_at = normalize_text(payload.get("createdAt") or prior.get("createdAt")) or now
    updated_at = normalize_text(payload.get("updatedAt") or prior.get("updatedAt")) or now
    status = normalize_text(payload.get("status")) or "Purchased"
    starting_balance = non_negative_float(payload.get("startingBalance"))
    current_balance = non_negative_float(payload.get("currentBalance"))
    equity_delta = (
        current_balance - starting_balance
        if current_balance is not None and starting_balance is not None
        else None
    )
    purchase_fee = non_negative_float(payload.get("purchaseFee")) or 0
    payout_total = non_negative_float(payload.get("payoutTotal")) or 0
    account = {
        "id": account_id,
        "createdAt": created_at,
        "updatedAt": updated_at,
        "provider": normalize_text(payload.get("provider")),
        "name": normalize_text(payload.get("name") or payload.get("accountName")),
        "accountNumber": normalize_text(payload.get("accountNumber")),
        "status": status,
        "phase": normalize_text(payload.get("phase")),
        "accountSize": non_negative_float(payload.get("accountSize")),
        "purchaseDate": normalize_date_text(payload.get("purchaseDate")),
        "purchaseFee": purchase_fee,
        "startingBalance": starting_balance,
        "currentBalance": current_balance,
        "drawdownLimit": non_negative_float(payload.get("drawdownLimit")),
        "payoutTotal": payout_total,
        "lastPayoutDate": normalize_date_text(payload.get("lastPayoutDate")),
        "lastPayoutAmount": non_negative_float(payload.get("lastPayoutAmount")),
        "closedDate": normalize_date_text(payload.get("closedDate")),
        "notes": normalize_text(payload.get("notes")),
        "equityDelta": equity_delta,
        "netCashFlow": payout_total + (equity_delta or 0) - purchase_fee,
    }
    if not account["name"]:
        account["name"] = account["accountNumber"] or account["provider"] or "Untitled account"
    return account


def load_accounts() -> list[dict[str, Any]]:
    return [normalize_account(item) for item in load_ledger_payload()["accounts"]]


def write_accounts(accounts: list[dict[str, Any]]) -> None:
    payload = load_ledger_payload()
    payload["accounts"] = accounts
    write_ledger_payload(payload)


def save_account(raw: dict[str, Any]) -> dict[str, Any]:
    accounts = load_accounts()
    account = normalize_account(raw)
    accounts.append(account)
    write_accounts(accounts)
    return account


def update_account(account_id: str, raw: dict[str, Any]) -> dict[str, Any] | None:
    accounts = load_accounts()
    updated: dict[str, Any] | None = None
    for index, account in enumerate(accounts):
        if account.get("id") != account_id:
            continue
        payload = dict(raw)
        payload["id"] = account_id
        payload["createdAt"] = account.get("createdAt")
        payload["updatedAt"] = datetime.now().isoformat(timespec="seconds")
        updated = normalize_account(payload, account)
        accounts[index] = updated
        break
    if updated is None:
        return None
    write_accounts(accounts)
    return updated


def delete_account(account_id: str) -> bool:
    accounts = load_accounts()
    kept = [account for account in accounts if account.get("id") != account_id]
    if len(kept) == len(accounts):
        return False
    write_accounts(kept)
    return True


def account_status_rank(account: dict[str, Any]) -> int:
    status = normalize_text(account.get("status")).lower()
    if "failed" in status or "archived" in status:
        return 2
    if "payout" in status or "funded" in status:
        return 0
    return 1


def summarize_accounts(accounts: list[dict[str, Any]]) -> dict[str, Any]:
    total = len(accounts)
    failed = sum(1 for account in accounts if "failed" in normalize_text(account.get("status")).lower())
    archived = sum(1 for account in accounts if "archived" in normalize_text(account.get("status")).lower())
    funded = sum(
        1
        for account in accounts
        if re.search(r"funded|payout", normalize_text(account.get("status")).lower())
    )
    active = max(0, total - failed - archived)
    fees = sum(float(account.get("purchaseFee") or 0) for account in accounts)
    payouts = sum(float(account.get("payoutTotal") or 0) for account in accounts)
    equity_delta = sum(float(account.get("equityDelta") or 0) for account in accounts)
    account_size = sum(float(account.get("accountSize") or 0) for account in accounts if account_status_rank(account) != 2)
    return {
        "total": total,
        "active": active,
        "funded": funded,
        "failed": failed,
        "archived": archived,
        "fees": fees,
        "payouts": payouts,
        "equityDelta": equity_delta,
        "netCashFlow": payouts + equity_delta - fees,
        "activeAccountSize": account_size,
    }


def trade_export_row(trade: dict[str, Any]) -> dict[str, Any]:
    fields = trade.get("workbookFields") or {}
    return {
        header: fields.get(header, "")
        for header in TRADE_LOG_EXPORT_HEADERS
    }


def build_trade_csv(trades: list[dict[str, Any]]) -> str:
    buffer = io.StringIO()
    writer = csv.DictWriter(buffer, fieldnames=TRADE_LOG_EXPORT_HEADERS, lineterminator="\n")
    writer.writeheader()
    for trade in trades:
        writer.writerow(trade_export_row(trade))
    return buffer.getvalue()


def markdown_line(value: Any) -> str:
    return normalize_text(value).replace("|", "\\|")


WORKBOOK_STALE_THRESHOLD_DAYS = 7


def workbook_status(label: str, path: Path, status: str, error: str = "") -> dict[str, Any]:
    if path.exists():
        mtime = path.stat().st_mtime
        modified_iso = datetime.fromtimestamp(mtime).isoformat(timespec="seconds")
        stale_days = max(0, int((datetime.now().timestamp() - mtime) // 86400))
    else:
        modified_iso = ""
        stale_days = 0
    return {
        "label": label,
        "path": str(path),
        "name": path.name,
        "exists": path.exists(),
        "modified": modified_iso,
        "staleDays": stale_days,
        "status": status,
        "error": error,
    }


def refresh_readable_workbook_copy() -> str:
    if not PRIMARY_WORKBOOK_PATH.exists():
        return ""
    try:
        primary_mtime = PRIMARY_WORKBOOK_PATH.stat().st_mtime
        copy_mtime = READABLE_WORKBOOK_COPY_PATH.stat().st_mtime if READABLE_WORKBOOK_COPY_PATH.exists() else 0
    except OSError as exc:
        return str(exc)
    if copy_mtime >= primary_mtime and READABLE_WORKBOOK_COPY_PATH.exists():
        return ""
    try:
        result = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                "Copy-Item -LiteralPath $args[0] -Destination $args[1] -Force",
                str(PRIMARY_WORKBOOK_PATH),
                str(READABLE_WORKBOOK_COPY_PATH),
            ],
            cwd=BASE_DIR,
            capture_output=True,
            text=True,
            timeout=20,
            check=False,
        )
    except Exception as exc:  # noqa: BLE001
        return str(exc)
    if result.returncode != 0:
        return (result.stderr or result.stdout or "Copy-Item failed.").strip()
    return ""


def resolve_workbook_reader() -> tuple[XlsxReader | None, list[dict[str, Any]]]:
    statuses: list[dict[str, Any]] = []
    refresh_error = refresh_readable_workbook_copy()
    for label, path in WORKBOOK_CANDIDATES:
        if not path.exists():
            statuses.append(workbook_status(label, path, "missing"))
            continue
        try:
            reader = XlsxReader(path)
        except (OSError, BadZipFile, KeyError, ET.ParseError) as exc:
            error = str(exc)
            if label == "Readable main copy" and refresh_error:
                error = f"{error}; refresh failed: {refresh_error}"
            statuses.append(workbook_status(label, path, "unreadable", error))
            continue
        statuses.append(workbook_status(label, path, "active"))
        return reader, statuses
    return None, statuses


def detect_sheet_sections(rendered_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    sections: list[dict[str, Any]] = []
    seen: set[str] = set()
    for row in rendered_rows:
        values = [normalize_text(value) for value in row.get("cells", {}).values()]
        values = [value for value in values if value]
        if not values or len(values) > 3:
            continue
        label = values[0]
        if len(label) > 110 or re.fullmatch(r"[-$0-9.,:%\s]+", label):
            continue
        key = label.lower()
        if key in seen:
            continue
        seen.add(key)
        sections.append({"row": row["index"], "label": label})
        if len(sections) >= 18:
            break
    return sections


def load_workbook_trades(reader: XlsxReader | None = None) -> list[dict[str, Any]]:
    if reader is None:
        reader, _ = resolve_workbook_reader()
    if reader is None:
        return []
    rows = reader.read_sheet("Trade Log")
    images_by_row = reader.read_sheet_images("Trade Log")
    trades = []
    last_row = max(rows) if rows else 204
    for row_index in range(4, last_row + 1):
        trade = trade_from_row(row_index, rows.get(row_index, {}))
        if trade:
            row_images = [
                {key: value for key, value in image.items() if not key.startswith("_")}
                for image in images_by_row.get(row_index, [])
            ]
            if row_images:
                trade["attachments"] = row_images
                trade["attachment"] = row_images[0]
                trade["screenshot"] = row_images[0]["url"]
            trades.append(trade)
    return trades


def column_sort_key(col: str) -> int:
    return column_to_number(col)


def build_workbook_mirror(reader: XlsxReader | None = None) -> dict[str, Any]:
    if reader is None:
        reader, _ = resolve_workbook_reader()
    if reader is None:
        return {"sheetOrder": [], "sheets": {}}
    sheets: dict[str, Any] = {}
    for name in reader.sheet_targets:
        rows, metadata = reader.read_sheet_cells(name)
        columns = sorted(
            {col for row in rows.values() for col in row},
            key=column_sort_key,
        )
        rendered_rows = []
        formula_rows = []
        for row_index in sorted(rows):
            cells = rows[row_index]
            row_values = {}
            row_formulas = {}
            for col in columns:
                cell = cells.get(col)
                if not cell:
                    continue
                value = cell.get("value")
                formula = cell.get("formula")
                if value not in (None, ""):
                    row_values[col] = value
                if formula:
                    row_formulas[col] = formula
                    formula_rows.append(
                        {
                            "cell": f"{col}{row_index}",
                            "formula": formula,
                            "value": value,
                        }
                    )
            if row_values or row_formulas:
                rendered_rows.append(
                    {
                        "index": row_index,
                        "cells": row_values,
                        "formulas": row_formulas,
                    }
                )
        sheets[name] = {
            "name": name,
            "columns": columns,
            "rows": rendered_rows,
            "rowCount": len(rendered_rows),
            "dimension": metadata.get("dimension", ""),
            "mergedRanges": metadata.get("mergedRanges", []),
            "comments": metadata.get("comments", []),
            "dataValidations": metadata.get("dataValidations", []),
            "conditionalFormatting": metadata.get("conditionalFormatting", []),
            "formulaCount": len(formula_rows),
            "formulas": formula_rows,
            "sections": detect_sheet_sections(rendered_rows),
        }
    return {"sheetOrder": list(reader.sheet_targets.keys()), "sheets": sheets}


def build_workbook_bundle() -> dict[str, Any]:
    reader, statuses = resolve_workbook_reader()
    source = next((item for item in statuses if item["status"] == "active"), None)
    warning = ""
    primary = statuses[0] if statuses else None
    if primary and primary["status"] != "active":
        warning = f"{primary['name']} is {primary['status']}; using {source['name'] if source else 'no workbook'}."
    return {
        "reader": reader,
        "source": source,
        "candidates": statuses,
        "warning": warning,
        "trades": load_workbook_trades(reader),
        "mirror": build_workbook_mirror(reader),
    }


def trade_sort_key(trade: dict[str, Any]) -> tuple[str, int, str]:
    return (
        trade.get("date") or "",
        int(trade.get("row") or 100000),
        trade.get("id") or "",
    )


def completed(trades: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return [t for t in trades if t.get("outcome")]


def is_rule_break(trade: dict[str, Any]) -> bool:
    return normalize_text(trade.get("rules")).lower() in {"no", "partial"}


def is_fomo_revenge(trade: dict[str, Any]) -> bool:
    text = f"{trade.get('emotion','')} {trade.get('notes','')}".lower()
    return "fomo" in text or "revenge" in text


def is_bad_grade(trade: dict[str, Any]) -> bool:
    grade = normalize_text(trade.get("grade")).upper()
    return grade.startswith("D") or grade.startswith("F")


def coach_trade(trade: dict[str, Any]) -> dict[str, Any]:
    tags: list[str] = []
    note = trade.get("notes", "").lower()
    emotion = trade.get("emotion", "").lower()
    grade = normalize_text(trade.get("grade")).upper()
    tags.extend(normalize_tag_items(trade.get("mistakeTags"), []))

    for label, pattern in [
        ("FOMO", r"fomo|impulsive|chase|late"),
        ("Revenge", r"revenge|get my money back|re-enter"),
        ("Size Risk", r"size|contract|added|too big"),
        ("Stop Issue", r"stop|sl|dll|loss limit"),
        ("No Inversion", r"no inversion|no inverse|without.*inverse"),
        ("SMT", r"smt"),
        ("FVG", r"fvg|imbalance"),
        ("HTF", r"htf|4hr|1hr|15m"),
    ]:
        if re.search(pattern, f"{note} {emotion}"):
            tags.append(label)

    if is_rule_break(trade):
        verdict = "Rule break"
        coaching = "The trade belongs in the damage ledger. It may have had a chart reason, but permission failed."
        priority = "high"
    elif is_fomo_revenge(trade):
        verdict = "Emotional risk"
        coaching = "The trigger matters more than the setup. Close the loop before another entry."
        priority = "high"
    elif trade.get("outcome") == "LOSS" and grade in {"A+", "A", "B+"}:
        verdict = "Accepted loss"
        coaching = "If the checklist was real, this is a business expense, not a reason to re-enter."
        priority = "medium"
    elif trade.get("outcome") == "WIN" and normalize_text(trade.get("rules")).lower() == "yes":
        verdict = "Model aligned"
        coaching = "Keep this as the reference sample: setup, permission, execution, exit."
        priority = "low"
    else:
        verdict = "Review"
        coaching = "Tag the setup and emotion cleanly so the next period has better signal."
        priority = "medium"

    if trade.get("plannedRR") is not None and trade["plannedRR"] < 1.2:
        tags.append("Low R:R")
    if trade.get("contracts") is not None and trade["contracts"] >= 15:
        tags.append("Large Size")

    return {
        "verdict": verdict,
        "coaching": coaching,
        "priority": priority,
        "tags": sorted(set(tags)),
    }


def local_trade_review(trade: dict[str, Any]) -> dict[str, Any]:
    rules = normalize_text(trade.get("rules")).lower()
    emotion = normalize_text(trade.get("emotion")).lower()
    grade = normalize_text(trade.get("grade")).upper()
    setup = normalize_text(trade.get("setup") or trade.get("structureTemplate"))
    notes = normalize_text(trade.get("notes"))
    confluence_count = int(to_float(trade.get("confluenceCount")) or 0)
    score = 100
    checklist: list[str] = []

    if rules == "no":
        score -= 35
        checklist.append("Rules were not followed; classify this as a permission failure before judging the setup.")
    elif rules == "partial":
        score -= 15
        checklist.append("Rules were only partially followed; isolate which gate was bent.")
    else:
        checklist.append("Rules were marked clean; keep the review focused on execution quality.")

    if is_fomo_revenge(trade):
        score -= 25
        checklist.append("FOMO or revenge language is present; the next trade needs a hard pause before entry.")
    if grade.startswith(("D", "F")):
        score -= 25
        checklist.append("D/F process grade should end the session regardless of P&L.")
    if trade.get("plannedRR") is not None and trade["plannedRR"] < 1.2:
        score -= 10
        checklist.append("Planned R:R was thin; require stronger asymmetry or smaller size.")
    if not notes and not setup:
        score -= 8
        checklist.append("Notes/setup context is light; add the thesis, liquidity event, and invalidation.")
    if confluence_count < 2:
        score -= 6
        checklist.append("Confluence count is low; confirm this was still an A/B setup.")

    score = max(0, min(100, score))
    if score < 55:
        headline = "Permission and process review"
        next_action = "Do not use this as an edge sample until the trigger, rule gate, and stop behavior are written clearly."
    elif trade.get("outcome") == "LOSS":
        headline = "Clean loss or execution leak"
        next_action = "Keep the trade in the sample only if the plan and permission were real; otherwise tag the leak."
    elif trade.get("outcome") == "WIN":
        headline = "Winning sample quality check"
        next_action = "Archive the setup traits that were repeatable, not just the P&L outcome."
    else:
        headline = "Open trade review"
        next_action = "Finish exit, result, screenshot, and post-trade notes before scoring the sample."

    summary = (
        f"{normalize_text(trade.get('direction')) or '-'} {normalize_text(trade.get('instrument')) or '-'} "
        f"on {normalize_text(trade.get('date')) or '-'} closed {normalize_text(trade.get('outcome')) or 'OPEN'} "
        f"with {trade.get('r') if trade.get('r') is not None else '-'}R and ${trade.get('pnl') if trade.get('pnl') is not None else '-'} P&L. "
        f"Rules: {normalize_text(trade.get('rules')) or '-'}, emotion: {normalize_text(trade.get('emotion')) or '-'}, grade: {grade or '-'}."
    )

    return {
        "provider": "local",
        "model": "rules",
        "score": score,
        "headline": headline,
        "summary": summary,
        "nextAction": next_action,
        "checklist": checklist[:6],
        "generatedAt": datetime.now().isoformat(timespec="seconds"),
    }


def extract_openai_text(payload: dict[str, Any]) -> str:
    if payload.get("output_text"):
        return normalize_text(payload.get("output_text"))
    pieces: list[str] = []
    for item in payload.get("output", []):
        for content in item.get("content", []):
            text = content.get("text")
            if text:
                pieces.append(str(text))
    return "\n\n".join(pieces).strip()


def call_openai_review(prompt: str) -> dict[str, Any] | None:
    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        return None
    body = json.dumps(
        {
            "model": OPENAI_MODEL,
            "input": [
                {
                    "role": "system",
                    "content": (
                        "You are a strict futures day-trading journal reviewer. "
                        "Focus on permission, risk, repeatability, and the next process action. "
                        "Do not give financial advice or trade calls."
                    ),
                },
                {"role": "user", "content": prompt},
            ],
            "temperature": 0.2,
            "max_output_tokens": 650,
        }
    ).encode("utf-8")
    request = Request(
        OPENAI_API_URL,
        data=body,
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    with urlopen(request, timeout=20) as response:  # noqa: S310 - user-owned local app endpoint.
        result = json.loads(response.read().decode("utf-8"))
    text = extract_openai_text(result)
    if not text:
        return None
    return {
        "provider": "openai",
        "model": OPENAI_MODEL,
        "text": text,
        "generatedAt": datetime.now().isoformat(timespec="seconds"),
    }


def friendly_openai_error(exc: Exception) -> str:
    if isinstance(exc, HTTPError):
        detail = ""
        try:
            body = exc.read().decode("utf-8", errors="replace")
            parsed = json.loads(body)
            detail = normalize_text((parsed.get("error") or {}).get("message"))
        except Exception:  # noqa: BLE001
            detail = ""
        if exc.code == 429:
            return (
                "OpenAI quota/rate limit hit. Check billing, usage limits, or wait and try again. "
                f"(HTTP 429{': ' + detail if detail else ''})"
            )
        if exc.code == 401:
            return "OpenAI authentication failed. Check OPENAI_API_KEY in .env. (HTTP 401)"
        if exc.code == 403:
            return "OpenAI rejected the request. Check project/model access and billing permissions. (HTTP 403)"
        return f"OpenAI request failed with HTTP {exc.code}{': ' + detail if detail else ''}."
    if isinstance(exc, URLError):
        return f"OpenAI network connection failed: {normalize_text(exc.reason)}."
    return normalize_text(exc) or "OpenAI request failed."


def build_ai_test() -> dict[str, Any]:
    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        return {
            "ok": False,
            "openaiReady": False,
            "provider": "local",
            "model": "rules",
            "error": "OPENAI_API_KEY is not loaded.",
            "generatedAt": datetime.now().isoformat(timespec="seconds"),
        }
    body = json.dumps(
        {
            "model": OPENAI_MODEL,
            "input": [
                {
                    "role": "system",
                    "content": "You are testing a local trading journal integration. Reply with one short status line.",
                },
                {"role": "user", "content": "Confirm the trading journal AI review connection is live."},
            ],
            "temperature": 0,
            "max_output_tokens": 32,
        }
    ).encode("utf-8")
    request = Request(
        OPENAI_API_URL,
        data=body,
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urlopen(request, timeout=15) as response:  # noqa: S310 - user-owned local app endpoint.
            result = json.loads(response.read().decode("utf-8"))
        text = extract_openai_text(result) or "OpenAI connection returned an empty response."
        return {
            "ok": True,
            "openaiReady": True,
            "provider": "openai",
            "model": OPENAI_MODEL,
            "text": text,
            "generatedAt": datetime.now().isoformat(timespec="seconds"),
        }
    except Exception as exc:  # noqa: BLE001
        return {
            "ok": False,
            "openaiReady": True,
            "provider": "openai",
            "model": OPENAI_MODEL,
            "error": friendly_openai_error(exc),
            "generatedAt": datetime.now().isoformat(timespec="seconds"),
        }


def build_trade_review(trade: dict[str, Any]) -> dict[str, Any]:
    local = local_trade_review(trade)
    prompt = json.dumps(
        {
            "trade": trade,
            "localReview": local,
            "instructions": [
                "Write a concise paid-journal style review.",
                "Use sections: Read, Process, Risk, Next Action.",
                "Be direct and trader-specific.",
            ],
        },
        default=str,
        ensure_ascii=False,
    )
    try:
        openai_review = call_openai_review(prompt)
    except Exception as exc:  # noqa: BLE001
        openai_review = {
            "provider": "openai",
            "model": OPENAI_MODEL,
            "error": friendly_openai_error(exc),
            "generatedAt": datetime.now().isoformat(timespec="seconds"),
        }
    return {
        "ok": True,
        "review": openai_review or local,
        "localReview": local,
        "openaiReady": bool(os.environ.get("OPENAI_API_KEY")),
    }


def period_scope_items(state: dict[str, Any], period: dict[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    start = normalize_text(period.get("start"))
    end = normalize_text(period.get("end"))

    def in_range(day_text: str) -> bool:
        if not day_text:
            return False
        if start and day_text < start:
            return False
        if end and day_text > end:
            return False
        return True

    trades = [trade for trade in state.get("trades", []) if in_range(normalize_text(trade.get("date")))]
    daily = [day for day in state.get("daily", []) if in_range(normalize_text(day.get("date")))]
    return trades, daily


def local_period_review(period_key: str, state: dict[str, Any]) -> dict[str, Any]:
    periods = state.get("periods", {})
    period = periods.get(period_key) or periods.get("twoWeek") or {}
    trades, daily = period_scope_items(state, period)
    completed_trades = completed(trades)
    rule_breaks = int(period.get("ruleBreaks") or 0)
    emotional = int(period.get("fomoRevenge") or 0)
    bad_grades = int(period.get("badGrades") or 0)
    over_cap_days = int(period.get("overCapDays") or 0)
    red_days = int(period.get("redDays") or 0)
    compliance = period.get("compliance")
    score = 100
    score -= min(45, rule_breaks * 12)
    score -= min(45, emotional * 18)
    score -= min(35, bad_grades * 14)
    score -= min(35, over_cap_days * 18)
    score -= min(20, red_days * 4)
    if compliance is not None and compliance < 0.65:
        score -= 18
    score = max(0, min(100, round(score)))

    checklist: list[str] = []
    if rule_breaks:
        checklist.append(f"{rule_breaks} rule-break trade(s): review permission before setup quality.")
    if emotional:
        checklist.append(f"{emotional} FOMO/revenge trigger(s): the next plan needs an immediate lockout phrase.")
    if bad_grades:
        checklist.append(f"{bad_grades} D/F grade trigger(s): stop trading when the process grade fails.")
    if over_cap_days:
        checklist.append(f"{over_cap_days} over-cap day(s): enforce the {SPRINT_TRADE_CAP}-trade sprint cap.")
    if not checklist:
        checklist.append("No major process leaks flagged in this period; repeat the same permission standard.")

    lockout_reasons = list(state.get("lockout", {}).get("reasons") or []) if period_key == "today" else []
    if period_key != "today":
        lockout_reasons = [
            reason
            for day in daily
            for reason in day.get("reasons", [])
            if reason and ("rule" in reason.lower() or "fomo" in reason.lower() or "cap" in reason.lower() or "grade" in reason.lower())
        ][:6]

    if score < 45:
        headline = "Period is contaminated by permission leaks"
        next_action = "Treat this period as damage-control evidence. Before scaling, review the first rule break and define the exact stop signal."
    elif score < 75:
        headline = "Period needs process tightening"
        next_action = "Keep trading size static and repair the largest recurring mistake before adding new risk."
    else:
        headline = "Period is reviewable as an edge sample"
        next_action = "Archive the clean setups and repeat the entry standard without adding novelty."

    summary = (
        f"{normalize_text(period.get('label')) or 'Selected period'}: {period.get('trades', 0)} trades, "
        f"{period.get('completed', 0)} completed, ${period.get('pnl', 0):+,.0f} net, "
        f"{period.get('totalR', 0):+.2f}R, {rule_breaks} rule break(s), "
        f"{emotional} emotional trigger(s), {bad_grades} D/F grade(s)."
    )

    worst = sorted(completed_trades, key=lambda trade: trade.get("pnl") if trade.get("pnl") is not None else 10**9)[:3]
    return {
        "provider": "local",
        "model": "rules",
        "periodKey": period_key,
        "periodLabel": normalize_text(period.get("label")) or period_key,
        "score": score,
        "headline": headline,
        "summary": summary,
        "nextAction": next_action,
        "checklist": checklist[:6],
        "lockoutWarnings": lockout_reasons,
        "worstTrades": [
            {
                "id": trade.get("id"),
                "date": trade.get("date"),
                "pnl": trade.get("pnl"),
                "r": trade.get("r"),
                "rules": trade.get("rules"),
                "emotion": trade.get("emotion"),
                "grade": trade.get("grade"),
            }
            for trade in worst
        ],
        "generatedAt": datetime.now().isoformat(timespec="seconds"),
    }


def build_period_review(period_key: str) -> dict[str, Any]:
    state = build_state()
    periods = state.get("periods", {})
    if period_key not in periods:
        period_key = "twoWeek" if "twoWeek" in periods else next(iter(periods), "")
    period = periods.get(period_key, {})
    trades, daily = period_scope_items(state, period)
    local = local_period_review(period_key, state)
    prompt_trades = sorted(completed(trades), key=lambda trade: trade.get("date") or "")[-MAX_OPENAI_PROMPT_TRADES:]
    prompt = json.dumps(
        {
            "periodKey": period_key,
            "period": period,
            "localReview": local,
            "daily": daily[-20:],
            "trades": prompt_trades,
            "lockout": state.get("lockout"),
            "instructions": [
                "Write a concise period review for this futures trading journal.",
                "Use sections: Read, Process Leaks, Lockout Warning, Next Action.",
                "Judge trade quality by permission, risk containment, repeatability, and logging quality before P&L.",
                "Do not give financial advice or trade calls.",
            ],
        },
        default=str,
        ensure_ascii=False,
    )
    try:
        openai_review = call_openai_review(prompt)
    except Exception as exc:  # noqa: BLE001
        openai_review = {
            "provider": "openai",
            "model": OPENAI_MODEL,
            "error": friendly_openai_error(exc),
            "generatedAt": datetime.now().isoformat(timespec="seconds"),
        }
    return {
        "ok": True,
        "periodKey": period_key,
        "review": openai_review or local,
        "localReview": local,
        "openaiReady": bool(os.environ.get("OPENAI_API_KEY")),
    }


def setup_tags_for_trade(trade: dict[str, Any]) -> list[str]:
    tags: list[str] = []
    confluences = trade.get("confluences") if isinstance(trade.get("confluences"), dict) else {}
    for name, present in confluences.items():
        if present:
            tags.append(normalize_text(name))
    tags.extend(normalize_tag_items(trade.get("setup"), []))
    return normalize_tag_items(tags, [])


def mistake_tags_for_trade(trade: dict[str, Any]) -> list[str]:
    tags = normalize_tag_items(trade.get("mistakeTags"), [])
    tags.extend(normalize_tag_items((trade.get("coach") or {}).get("tags"), []))
    if is_rule_break(trade):
        tags.append("Rule Break")
    if normalize_text(trade.get("rules")).lower() == "partial":
        tags.append("Partial Rules")
    if is_fomo_revenge(trade):
        tags.append("FOMO/Revenge")
    if is_bad_grade(trade):
        tags.append("Low Process Grade")
    if trade.get("plannedRR") is not None and trade["plannedRR"] < 1.2:
        tags.append("Low R:R")
    return normalize_tag_items(tags, [])


def mentor_packet_queue(trades: list[dict[str, Any]], limit: int = 5) -> list[dict[str, Any]]:
    def score(trade: dict[str, Any]) -> tuple[int, float]:
        mistakes = mistake_tags_for_trade(trade)
        risk_score = len(mistakes)
        if is_rule_break(trade):
            risk_score += 3
        if is_fomo_revenge(trade):
            risk_score += 3
        if is_bad_grade(trade):
            risk_score += 2
        pnl = trade.get("pnl") if trade.get("pnl") is not None else 0
        return risk_score, -float(pnl)

    return sorted(completed(trades), key=score, reverse=True)[:limit]


def trade_note_excerpt(trade: dict[str, Any], limit: int = 420) -> str:
    text = normalize_text(
        trade.get("notes")
        or trade.get("structureTemplate")
        or "No notes captured."
    )
    return text if len(text) <= limit else f"{text[:limit].rstrip()}..."


def trade_chart_evidence(trade: dict[str, Any]) -> str:
    attachment = trade.get("attachment") if isinstance(trade.get("attachment"), dict) else {}
    if attachment.get("url"):
        return normalize_text(attachment.get("url"))
    if trade.get("screenshot"):
        return normalize_text(trade.get("screenshot"))
    return "Missing"


def build_mentor_packet_markdown(period_key: str) -> str:
    state = build_state()
    periods = state.get("periods", {})
    if period_key not in periods:
        period_key = "twoWeek" if "twoWeek" in periods else next(iter(periods), "")
    period = periods.get(period_key, {})
    trades, _daily = period_scope_items(state, period)
    review = local_period_review(period_key, state)
    queue = mentor_packet_queue(trades)
    label = normalize_text(period.get("label")) or period_key
    generated = datetime.now().isoformat(timespec="seconds")

    lines = [
        f"# Mentor Packet - {label}",
        "",
        f"- Generated: {generated}",
        f"- Range: {period.get('start') or 'Start'} to {period.get('end') or 'Now'}",
        f"- Trades: {period.get('trades', 0)}",
        f"- Net P&L: ${period.get('pnl', 0):+,.0f}",
        f"- Total R: {period.get('totalR', 0):+.2f}R",
        f"- Rule compliance: {period.get('compliance'):.0%}" if period.get("compliance") is not None else "- Rule compliance: -",
        "",
        "## Period Read",
        "",
        f"**{markdown_line(review.get('headline'))}**",
        "",
        markdown_line(review.get("summary")),
        "",
        f"Next action: {markdown_line(review.get('nextAction'))}",
        "",
        "## Review Checklist",
        "",
    ]
    lines.extend(f"- {markdown_line(item)}" for item in review.get("checklist", []))
    warnings = review.get("lockoutWarnings", [])
    lines.extend(["", "## Lockout Warnings", ""])
    if warnings:
        lines.extend(f"- {markdown_line(item)}" for item in warnings)
    else:
        lines.append("- No active lockout warning in this selected period.")

    lines.extend(["", "## Review Queue", ""])
    if not queue:
        lines.append("No completed trades in this period.")
    for index, trade in enumerate(queue, start=1):
        setup_tags = setup_tags_for_trade(trade)
        mistake_tags = mistake_tags_for_trade(trade)
        lines.extend([
            f"### {index}. {markdown_line(trade.get('date'))} {markdown_line(trade.get('instrument'))} {markdown_line(trade.get('direction'))}",
            "",
            f"- Trade ID: `{markdown_line(trade.get('id'))}`",
            f"- Result: {markdown_line(trade.get('outcome') or 'OPEN')} | ${trade.get('pnl') or 0:+,.0f} | {trade.get('r') or 0:+.2f}R",
            f"- Process: Rules {markdown_line(trade.get('rules') or '-')} | Emotion {markdown_line(trade.get('emotion') or '-')} | Grade {markdown_line(trade.get('grade') or '-')}",
            f"- Setup tags: {markdown_line(', '.join(setup_tags) or '-')}",
            f"- Mistake tags: {markdown_line(', '.join(mistake_tags) or '-')}",
            f"- Chart evidence: {markdown_line(trade_chart_evidence(trade))}",
            f"- Coach note: {markdown_line((trade.get('coach') or {}).get('coaching') or '-')}",
            "",
            trade_note_excerpt(trade),
            "",
        ])
    return "\n".join(lines).rstrip() + "\n"


def day_score(day_trades: list[dict[str, Any]]) -> tuple[int, str, list[str]]:
    count = len(day_trades)
    pnl = sum(t.get("pnl") or 0 for t in day_trades if t.get("pnl") is not None)
    total_r = sum(t.get("r") or 0 for t in day_trades if t.get("r") is not None)
    rule_breaks = sum(1 for t in day_trades if is_rule_break(t))
    emotional = sum(1 for t in day_trades if is_fomo_revenge(t))
    bad_grades = sum(1 for t in day_trades if is_bad_grade(t))

    score = 100
    reasons: list[str] = []
    if count > SPRINT_TRADE_CAP:
        score -= min(45, (count - SPRINT_TRADE_CAP) * 18 + 18)
        reasons.append(f"trade cap exceeded: {count}/{SPRINT_TRADE_CAP}")
    elif count == SPRINT_TRADE_CAP:
        reasons.append(f"trade cap reached: {SPRINT_TRADE_CAP}/{SPRINT_TRADE_CAP}")
    if rule_breaks:
        score -= min(45, rule_breaks * 18)
        reasons.append(f"{rule_breaks} rule break trade(s)")
    if emotional:
        score -= min(45, emotional * 25)
        reasons.append(f"{emotional} FOMO/revenge trigger(s)")
    if bad_grades:
        score -= min(30, bad_grades * 20)
        reasons.append(f"{bad_grades} D/F grade trigger(s)")
    if pnl <= SPRINT_MAX_LOSS:
        score -= 25
        reasons.append(f"sprint max loss hit: {pnl:.0f}")
    if total_r <= -2:
        score -= 20
        reasons.append("-2R or worse")

    score = max(0, min(100, round(score)))
    if score >= 85:
        verdict = "DISCIPLINED"
    elif score >= 65:
        verdict = "CONTROLLED"
    elif score >= 40:
        verdict = "SLOPPY"
    else:
        verdict = "SPIRAL"
    return score, verdict, reasons


def summarize_day(day: str, day_trades: list[dict[str, Any]]) -> dict[str, Any]:
    comp = completed(day_trades)
    outcomes = Counter(t.get("outcome") for t in comp)
    emotions = Counter(
        normalize_text(t.get("emotion")) for t in day_trades if normalize_text(t.get("emotion"))
    )
    grades = [normalize_text(t.get("grade")).upper() for t in day_trades if normalize_text(t.get("grade"))]
    grade_values = [(GRADE_SCORE.get(g, 3), g) for g in grades]
    score, verdict, reasons = day_score(day_trades)

    return {
        "date": day,
        "trades": len(day_trades),
        "completed": len(comp),
        "wins": outcomes.get("WIN", 0),
        "losses": outcomes.get("LOSS", 0),
        "breakevens": outcomes.get("BE", 0),
        "winRate": outcomes.get("WIN", 0) / len(comp) if comp else None,
        "pnl": sum(t.get("pnl") or 0 for t in day_trades if t.get("pnl") is not None),
        "r": sum(t.get("r") or 0 for t in day_trades if t.get("r") is not None),
        "ruleBreaks": sum(1 for t in day_trades if is_rule_break(t)),
        "rulesYes": sum(1 for t in day_trades if normalize_text(t.get("rules")).lower() == "yes"),
        "rulesKnown": sum(1 for t in day_trades if normalize_text(t.get("rules"))),
        "compliance": (
            sum(1 for t in day_trades if normalize_text(t.get("rules")).lower() == "yes")
            / len(day_trades)
            if day_trades
            else None
        ),
        "fomoRevenge": sum(1 for t in day_trades if is_fomo_revenge(t)),
        "badGrades": sum(1 for t in day_trades if is_bad_grade(t)),
        "topEmotion": emotions.most_common(1)[0][0] if emotions else "",
        "worstGrade": min(grade_values)[1] if grade_values else "",
        "bestGrade": max(grade_values)[1] if grade_values else "",
        "score": score,
        "verdict": verdict,
        "reasons": reasons,
    }


def group_daily(trades: list[dict[str, Any]]) -> list[dict[str, Any]]:
    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for trade in trades:
        if trade.get("date"):
            grouped[trade["date"]].append(trade)
    return [
        summarize_day(day, sorted(items, key=trade_sort_key))
        for day, items in sorted(grouped.items())
    ]


def summarize_range(
    label: str, trades: list[dict[str, Any]], daily: list[dict[str, Any]], start: date | None, end: date | None
) -> dict[str, Any]:
    def in_range(day_text: str) -> bool:
        current = parse_iso(day_text)
        if not current:
            return False
        if start and current < start:
            return False
        if end and current > end:
            return False
        return True

    scoped = [t for t in trades if in_range(t.get("date", ""))]
    comp = completed(scoped)
    daily_scoped = [d for d in daily if in_range(d["date"])]
    outcomes = Counter(t.get("outcome") for t in comp)
    pnl_values = [t.get("pnl") for t in scoped if t.get("pnl") is not None]
    r_values = [t.get("r") for t in scoped if t.get("r") is not None]
    rules_known = [t for t in scoped if normalize_text(t.get("rules"))]
    best = max(scoped, key=lambda t: t.get("pnl") if t.get("pnl") is not None else -10**9, default=None)
    worst = min(scoped, key=lambda t: t.get("pnl") if t.get("pnl") is not None else 10**9, default=None)

    return {
        "label": label,
        "start": start.isoformat() if start else "",
        "end": end.isoformat() if end else "",
        "trades": len(scoped),
        "completed": len(comp),
        "wins": outcomes.get("WIN", 0),
        "losses": outcomes.get("LOSS", 0),
        "breakevens": outcomes.get("BE", 0),
        "winRate": outcomes.get("WIN", 0) / len(comp) if comp else None,
        "pnl": sum(pnl_values),
        "totalR": sum(r_values),
        "avgR": sum(r_values) / len(r_values) if r_values else None,
        "compliance": (
            sum(1 for t in rules_known if normalize_text(t.get("rules")).lower() == "yes")
            / len(rules_known)
            if rules_known
            else None
        ),
        "ruleBreaks": sum(1 for t in scoped if is_rule_break(t)),
        "fomoRevenge": sum(1 for t in scoped if is_fomo_revenge(t)),
        "badGrades": sum(1 for t in scoped if is_bad_grade(t)),
        "greenDays": sum(1 for d in daily_scoped if d["pnl"] > 0),
        "redDays": sum(1 for d in daily_scoped if d["pnl"] < 0),
        "overCapDays": sum(1 for d in daily_scoped if d["trades"] > 3),
        "bestTrade": best,
        "worstTrade": worst,
    }


def insight_payload(trades: list[dict[str, Any]], daily: list[dict[str, Any]], periods: dict[str, dict[str, Any]]) -> dict[str, Any]:
    comp = completed(trades)
    rules_yes = [t for t in comp if normalize_text(t.get("rules")).lower() == "yes"]
    rules_no = [t for t in comp if normalize_text(t.get("rules")).lower() == "no"]
    fomo = [t for t in comp if "fomo" in f"{t.get('emotion','')} {t.get('notes','')}".lower()]
    revenge = [t for t in comp if "revenge" in f"{t.get('emotion','')} {t.get('notes','')}".lower()]

    def stat_line(label: str, items: list[dict[str, Any]]) -> str:
        if not items:
            return f"{label}: no trades logged."
        wins = sum(1 for t in items if t.get("outcome") == "WIN")
        pnl = sum(t.get("pnl") or 0 for t in items if t.get("pnl") is not None)
        total_r = sum(t.get("r") or 0 for t in items if t.get("r") is not None)
        return f"{label}: {len(items)} trades, {wins / len(items):.0%} win rate, {total_r:+.2f}R, ${pnl:+,.0f}."

    period_notes = {}
    for key, period in periods.items():
        notes = []
        if period["trades"] == 0:
            notes.append("No trades in this range yet.")
        else:
            if period["ruleBreaks"]:
                notes.append(f"{period['ruleBreaks']} rule break trade(s) are the first review target.")
            if period["fomoRevenge"]:
                notes.append(f"{period['fomoRevenge']} FOMO/revenge trigger(s) require lockout handling.")
            if period["overCapDays"]:
                notes.append(f"{period['overCapDays']} day(s) broke the 3-trade cap.")
            if period["compliance"] is not None and period["compliance"] >= 0.85:
                notes.append("Rule compliance is strong enough to judge the model cleanly.")
            if period["totalR"] < 0 and period["compliance"] and period["compliance"] < 0.75:
                notes.append("The period is not an edge test yet; discipline contaminated the sample.")
            if not notes:
                notes.append("No major process leaks flagged in this range.")
        period_notes[key] = notes

    recent = [t for t in comp[-12:]]
    recent_flags = Counter()
    for trade in recent:
        for tag in coach_trade(trade)["tags"]:
            recent_flags[tag] += 1

    return {
        "headline": "The model is not the main problem. Permission and lockout are.",
        "global": [
            stat_line("Rules followed", rules_yes),
            stat_line("Rules broken", rules_no),
            stat_line("FOMO", fomo),
            stat_line("Revenge", revenge),
        ],
        "recentFlags": recent_flags.most_common(6),
        "periods": period_notes,
        "nextRule": "No trade four. No re-entry after stop. D/F grade or FOMO tag closes the session.",
    }


def build_state() -> dict[str, Any]:
    workbook_bundle = build_workbook_bundle()
    workbook_trades = workbook_bundle["trades"]
    local_trades = load_entries()
    accounts = sorted(load_accounts(), key=lambda item: (account_status_rank(item), item.get("purchaseDate") or "", item.get("name") or ""))
    workbook_mirror = workbook_bundle["mirror"]
    trades = sorted(workbook_trades + local_trades, key=trade_sort_key)
    for trade in trades:
        trade["coach"] = coach_trade(trade)

    daily = group_daily(trades)
    today = date.today()
    week_start = today - timedelta(days=today.weekday())
    latest_trade_date = max((parse_iso(t["date"]) for t in trades if parse_iso(t.get("date"))), default=today)
    last14_start = latest_trade_date - timedelta(days=13)

    periods = {
        "today": summarize_range("Today", trades, daily, today, today),
        "week": summarize_range("Week", trades, daily, week_start, today),
        "twoWeek": summarize_range("Last 14 Trading Window", trades, daily, last14_start, latest_trade_date),
        "all": summarize_range("All Trades", trades, daily, None, None),
    }

    today_summary = next((d for d in daily if d["date"] == today.isoformat()), None)
    lockout_reasons = today_summary["reasons"] if today_summary else []
    locked = bool(
        today_summary
        and (
            today_summary["trades"] >= SPRINT_TRADE_CAP
            or today_summary["ruleBreaks"] > 0
            or today_summary["fomoRevenge"] > 0
            or today_summary["badGrades"] > 0
            or today_summary["pnl"] <= SPRINT_MAX_LOSS
        )
    )

    active_workbook = workbook_bundle["source"] or {}
    workbook_stale_days = int(active_workbook.get("staleDays", 0)) if active_workbook else 0
    return {
        "generatedAt": datetime.now().isoformat(timespec="seconds"),
        "today": today.isoformat(),
        "workbook": {
            "path": active_workbook.get("path", ""),
            "name": active_workbook.get("name", ""),
            "exists": bool(active_workbook),
            "modified": active_workbook.get("modified", ""),
            "staleDays": workbook_stale_days,
            "staleThresholdDays": WORKBOOK_STALE_THRESHOLD_DAYS,
            "primaryPath": str(PRIMARY_WORKBOOK_PATH),
            "candidates": workbook_bundle["candidates"],
            "warning": workbook_bundle["warning"],
            "tradeRows": len(workbook_trades),
        },
        "localLedger": {
            "path": str(ENTRIES_PATH),
            "entries": len(local_trades),
            "accounts": len(accounts),
        },
        "accounts": {
            "rows": accounts,
            "summary": summarize_accounts(accounts),
            "statusOptions": ACCOUNT_STATUS_OPTIONS,
        },
        "accountStats": load_account_stats(workbook_mirror),
        "ai": {
            "provider": "openai" if os.environ.get("OPENAI_API_KEY") else "local",
            "model": OPENAI_MODEL if os.environ.get("OPENAI_API_KEY") else "rules",
            "openaiReady": bool(os.environ.get("OPENAI_API_KEY")),
        },
        "trades": trades,
        "daily": daily,
        "periods": periods,
        "sprintSettings": load_sprint_settings(),
        "tagSettings": load_tag_settings(),
        "analysis": insight_payload(trades, daily, periods),
        "workbookMirror": workbook_mirror,
        "lockout": {
            "locked": locked,
            "status": "LOCKED" if locked else "CLEAR",
            "reasons": lockout_reasons,
            "tradeCap": SPRINT_TRADE_CAP,
            "maxLoss": SPRINT_MAX_LOSS,
        },
        "confluences": list(CONFLUENCE_COLUMNS.values()),
    }


class JournalHandler(BaseHTTPRequestHandler):
    server_version = "TradingJournalLive/1.0"

    def log_message(self, fmt: str, *args: Any) -> None:
        stamp = time.strftime("%H:%M:%S")
        print(f"[{stamp}] {self.address_string()} {fmt % args}")

    def send_json(self, payload: Any, status: int = 200) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_csv(self, text: str, filename: str) -> None:
        data = text.encode("utf-8-sig")
        self.send_response(200)
        self.send_header("Content-Type", "text/csv; charset=utf-8")
        self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_text(self, text: str, filename: str, content_type: str = "text/plain; charset=utf-8") -> None:
        data = text.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_binary(self, data: bytes, content_type: str, filename: str = "") -> None:
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Cache-Control", "public, max-age=3600")
        if filename:
            self.send_header("Content-Disposition", f'inline; filename="{filename}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def read_json_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length).decode("utf-8")
        payload = json.loads(body or "{}")
        if not isinstance(payload, dict):
            raise ValueError("Request body must be a JSON object.")
        return payload

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path in {"/", "/index.html"}:
            self.serve_file(HTML_PATH, "text/html; charset=utf-8")
            return
        if parsed.path == "/api/state":
            try:
                self.send_json(build_state())
            except Exception as exc:  # noqa: BLE001
                self.send_json({"error": str(exc)}, status=500)
            return
        if parsed.path == "/api/health":
            self.send_json({"ok": True, "time": datetime.now().isoformat(timespec="seconds")})
            return
        if parsed.path == "/api/daily-log":
            query = parse_qs(parsed.query)
            self.send_json(read_daily_log((query.get("date") or [""])[0]))
            return
        if parsed.path.startswith("/api/attachments/"):
            filename = Path(unquote(parsed.path[len("/api/attachments/"):])).name
            if not filename:
                self.send_error(404, "Attachment not found")
                return
            self.serve_file(ATTACHMENTS_DIR / filename, mimetypes.guess_type(filename)[0] or "application/octet-stream")
            return
        if parsed.path == "/api/workbook-image":
            query = parse_qs(parsed.query)
            sheet = (query.get("sheet") or ["Trade Log"])[0]
            try:
                row_index = int((query.get("row") or ["0"])[0])
                image_index = int((query.get("index") or ["0"])[0])
            except ValueError:
                self.send_json({"ok": False, "error": "Invalid image coordinates."}, status=400)
                return
            reader, _ = resolve_workbook_reader()
            if reader is None:
                self.send_json({"ok": False, "error": "Workbook is not available."}, status=404)
                return
            image = reader.read_sheet_image_bytes(sheet, row_index, image_index)
            if image is None:
                self.send_json({"ok": False, "error": "Workbook image not found."}, status=404)
                return
            data, content_type, filename = image
            self.send_binary(data, content_type, filename)
            return
        if parsed.path == "/api/export/trades.csv":
            state = build_state()
            query = parse_qs(parsed.query)
            source = (query.get("source") or ["all"])[0]
            trades = state["trades"]
            if source == "html":
                trades = [trade for trade in trades if trade.get("source") == "html"]
            filename = f"trading-journal-{source}-{date.today().isoformat()}.csv"
            self.send_csv(build_trade_csv(trades), filename)
            return
        if parsed.path == "/api/export/mentor-packet.md":
            query = parse_qs(parsed.query)
            period = normalize_text((query.get("period") or ["twoWeek"])[0])
            filename = f"mentor-packet-{period or 'twoWeek'}-{date.today().isoformat()}.md"
            self.send_text(build_mentor_packet_markdown(period or "twoWeek"), filename, "text/markdown; charset=utf-8")
            return
        self.send_error(404, "Not found")

    def do_OPTIONS(self) -> None:
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Cache-Control", "no-store")
        self.end_headers()

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/trades":
            try:
                payload = self.read_json_body()
                trade = save_entry(payload)
                self.send_json({"ok": True, "trade": trade}, status=201)
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        if parsed.path == "/api/accounts":
            try:
                payload = self.read_json_body()
                account = save_account(payload)
                self.send_json({"ok": True, "account": account}, status=201)
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        if parsed.path == "/api/reviews/trade":
            try:
                payload = self.read_json_body()
                trade_id = normalize_text(payload.get("tradeId"))
                trade = payload.get("trade") if isinstance(payload.get("trade"), dict) else None
                if trade_id:
                    state = build_state()
                    trade = next((item for item in state["trades"] if item.get("id") == trade_id), None)
                if not trade:
                    self.send_json({"ok": False, "error": "Trade not found."}, status=404)
                    return
                self.send_json(build_trade_review(trade))
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        if parsed.path == "/api/reviews/period":
            try:
                payload = self.read_json_body()
                period_key = normalize_text(payload.get("period") or payload.get("periodKey") or "twoWeek")
                self.send_json(build_period_review(period_key))
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        if parsed.path == "/api/ai/test":
            self.send_json(build_ai_test())
            return
        if parsed.path == "/api/daily-log":
            try:
                payload = self.read_json_body()
                self.send_json(write_daily_log(payload))
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        self.send_error(404, "Not found")

    def do_PUT(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/sprint-settings":
            try:
                payload = self.read_json_body()
                settings = write_sprint_settings(payload)
                self.send_json({"ok": True, "sprintSettings": settings})
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        if parsed.path == "/api/tag-settings":
            try:
                payload = self.read_json_body()
                settings = write_tag_settings(payload)
                self.send_json({"ok": True, "tagSettings": settings})
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        if parsed.path == "/api/account-stats":
            try:
                payload = self.read_json_body()
                stats = write_account_stats(payload)
                self.send_json({"ok": True, "accountStats": stats})
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        account_prefix = "/api/accounts/"
        if parsed.path.startswith(account_prefix):
            account_id = unquote(parsed.path[len(account_prefix):])
            try:
                payload = self.read_json_body()
                account = update_account(account_id, payload)
                if account is None:
                    self.send_json({"ok": False, "error": "Account not found."}, status=404)
                    return
                self.send_json({"ok": True, "account": account})
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        trade_prefix = "/api/trades/"
        if parsed.path.startswith(trade_prefix):
            trade_id = unquote(parsed.path[len(trade_prefix):])
            try:
                payload = self.read_json_body()
                trade = update_entry(trade_id, payload)
                if trade is None:
                    self.send_json({"ok": False, "error": "HTML ledger trade not found."}, status=404)
                    return
                self.send_json({"ok": True, "trade": trade})
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        self.send_error(404, "Not found")

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        account_prefix = "/api/accounts/"
        if parsed.path.startswith(account_prefix):
            account_id = unquote(parsed.path[len(account_prefix):])
            try:
                if not delete_account(account_id):
                    self.send_json({"ok": False, "error": "Account not found."}, status=404)
                    return
                self.send_json({"ok": True, "deleted": account_id})
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        trade_prefix = "/api/trades/"
        if parsed.path.startswith(trade_prefix):
            trade_id = unquote(parsed.path[len(trade_prefix):])
            try:
                if not delete_entry(trade_id):
                    self.send_json({"ok": False, "error": "HTML ledger trade not found."}, status=404)
                    return
                self.send_json({"ok": True, "deleted": trade_id})
            except Exception as exc:  # noqa: BLE001
                self.send_json({"ok": False, "error": str(exc)}, status=400)
            return
        self.send_error(404, "Not found")

    def serve_file(self, path: Path, content_type: str | None = None) -> None:
        if not path.exists():
            self.send_error(404, f"Missing file: {path.name}")
            return
        data = path.read_bytes()
        ctype = content_type or mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)


def main() -> None:
    ENTRIES_PATH.touch(exist_ok=True)
    if ENTRIES_PATH.stat().st_size == 0:
        ENTRIES_PATH.write_text(
            json.dumps({"trades": [], "accounts": [], "tagSettings": default_tag_settings()}, indent=2),
            encoding="utf-8",
        )
    server = ThreadingHTTPServer((HOST, PORT), JournalHandler)
    print(f"Trading Journal Live running at http://{HOST}:{PORT}")
    print(f"Workbook: {WORKBOOK_PATH}")
    print("Press Ctrl+C to stop.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping server.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
