"""Local JSON persistence for companies, ledgers, Vch Series, Vch No, and Busy format."""

import json
import os
import shutil
import sys
import threading
import uuid
from copy import deepcopy
from pathlib import Path
from typing import Callable

_CONFIG_LOCK = threading.RLock()

BASE_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
COMPANIES_FILE = BASE_DIR / "companies.json"
BUSY_FORMAT_FILE = BASE_DIR / "busy_format.json"
NAME_ALIASES_FILE = BASE_DIR / "name_aliases.json"
PARTY_ACCOUNTS_FILE = BASE_DIR / "party_accounts.json"

DEFAULT_NAME_ALIASES: dict[str, str] = {}

DEFAULT_PARTY_ACCOUNTS: list[dict[str, str]] = []

DEFAULT_COMPANIES: dict = {
    "Sample Company": {
        "banks": [
            "Bank Account",
        ],
        "vch_series": "Main",
        "use_vch_no": True,
        "enable_gst": False,
        "default_gst_nature": "Not Applicable",
        "enable_multicurrency": False,
        "currency": "Rs.",
        "conversion_rate": 1,
        "last_vch_no": {
            "Payment": "0",
            "Receipt": "0",
            "Contra": "0",
        },
        "ledgers": {
            "failed": "Failed Transactions",
            "cash": "Cash",
            "suspense": "Suspense A/c",
            "bank_charges": "Bank Charges A/c",
            "bank_interest": "Bank Interest A/c",
            "gst": "GST Payable A/c",
            "tds": "TDS Payable A/c",
        },
    }
}

# Matches Busy 21 Import Configuration (Columns A to M)
DEFAULT_BUSY_FORMAT: dict = {
    "date_format": "%d-%m-%Y",
    "include_header": False,
    "confirm_before_export": True,
    "columns": [
        {"source": "vch_series", "header": "VCH_SERIES", "enabled": True, "default": ""},
        {"source": "date", "header": "VCH/BILL_DATE", "enabled": True, "default": ""},
        {"source": "vch_no", "header": "VCH/BILL_NO", "enabled": True, "default": ""},
        {"source": "gst_nature", "header": "GST_NATURE", "enabled": True, "default": "Not Applicable"},
        {"source": "currency", "header": "CURRENCY", "enabled": True, "default": "Rs."},
        {"source": "curr_conversion_rate", "header": "CURR_CONVERSION_RATE", "enabled": True, "default": "1"},
        {"source": "long_narration", "header": "LONG_NARRATION", "enabled": True, "default": ""},
        {"source": "acc_name", "header": "ACC_NAME", "enabled": True, "default": ""},
        {"source": "amount_dr", "header": "AMOUNT_DR", "enabled": True, "default": ""},
        {"source": "amount_cr", "header": "AMOUNT_CR", "enabled": True, "default": ""},
        {"source": "amount_dr_main_curr", "header": "AMOUNT_DR_MAIN_CURR", "enabled": True, "default": ""},
        {"source": "amount_cr_main_curr", "header": "AMOUNT_CR_MAIN_CURR", "enabled": True, "default": ""},
        {"source": "narration", "header": "SHORT_NARRATION", "enabled": True, "default": ""},
        {"source": "instrument_no", "header": "INSTRUMENT_NO", "enabled": False, "default": ""},
    ],
}


def normalize_party_rule(item: dict) -> dict | None:
    """Normalize a single party account mapping rule; returns None if incomplete."""
    if not isinstance(item, dict):
        return None
    kw = str(item.get("keyword", "")).strip()
    acc = str(item.get("account_name", "")).strip()
    if not kw or not acc:
        return None
    cat = str(item.get("category", "Creditor")).strip() or "Creditor"
    return {
        "keyword": kw,
        "account_name": acc,
        "category": cat,
        "match_type": str(item.get("match_type", "keyword") or "keyword"),
        "exclude_keyword": str(item.get("exclude_keyword", "") or "").strip(),
        "enabled": item.get("enabled", True) is not False,
        "created_at": str(item.get("created_at", "") or ""),
        "updated_at": str(item.get("updated_at", "") or ""),
        "usage_count": int(item.get("usage_count", 0) or 0),
    }


def _normalize_company(cfg: dict) -> dict:
    """Ensure older saved company profiles have company_id, vch_series, GST, multi-currency, and last_vch_no."""
    if not str(cfg.get("company_id") or "").strip():
        cfg["company_id"] = str(uuid.uuid4())
    cfg.setdefault("vch_series", "Main")
    cfg.setdefault("use_vch_no", True)
    cfg.setdefault("enable_gst", False)
    cfg.setdefault("default_gst_nature", "Not Applicable")
    cfg.setdefault("enable_multicurrency", False)
    cfg.setdefault("currency", "Rs.")
    cfg.setdefault("conversion_rate", 1)
    last = cfg.setdefault("last_vch_no", {})
    for vt in ("Payment", "Receipt", "Contra"):
        last.setdefault(vt, "0")
    led = cfg.setdefault("ledgers", {})
    led.setdefault("failed", "Failed Transactions")
    led.setdefault("cash", "Cash")
    led.setdefault("suspense", "Suspense")
    led.setdefault("bank_charges", "Bank Charges")
    led.setdefault("bank_interest", led.get("interest") or "Bank Interest")
    led.setdefault("gst", "GST Paid")
    led.setdefault("tds", "TDS Paid")
    raw_pa = cfg.get("party_accounts")
    cleaned_pa: list[dict] = []
    for item in raw_pa if isinstance(raw_pa, list) else []:
        norm_rule = normalize_party_rule(item)
        if norm_rule is not None:
            cleaned_pa.append(norm_rule)
    cfg["party_accounts"] = cleaned_pa
    raw_masters = cfg.get("account_masters")
    seen_m: set[str] = set()
    cleaned_m: list[str] = []
    for m in raw_masters if isinstance(raw_masters, list) else []:
        s = str(m).strip()
        if s and s not in seen_m:
            seen_m.add(s)
            cleaned_m.append(s)
    cfg["account_masters"] = cleaned_m
    if isinstance(cfg.get("busy_format"), dict) and cfg["busy_format"].get("columns"):
        bf = cfg["busy_format"]
        bf.setdefault("date_format", "%d-%m-%Y")
        bf.setdefault("include_header", False)
        bf.setdefault("confirm_before_export", True)
    return cfg


def _atomic_write_json(path: Path, data: object) -> None:
    """Write JSON atomically via temp file + fsync + replace, keeping a .bak backup."""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_suffix(path.suffix + ".tmp")
    bak_path = path.with_suffix(path.suffix + ".bak")
    with tmp_path.open("w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
        f.flush()
        os.fsync(f.fileno())
    if path.exists():
        try:
            shutil.copy2(path, bak_path)
        except OSError:
            pass
    os.replace(tmp_path, path)


def _safe_load_json(path: Path, default: object) -> object:
    """Load JSON file, falling back to .bak if the primary file is corrupted."""
    for candidate in (path, path.with_suffix(path.suffix + ".bak")):
        if not candidate.exists():
            continue
        try:
            with candidate.open("r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            continue
    return deepcopy(default)


def load_companies() -> dict:
    """Load companies & ledgers from JSON, seeding default on first run."""
    with _CONFIG_LOCK:
        if not COMPANIES_FILE.exists():
            save_companies(DEFAULT_COMPANIES)
            return deepcopy(DEFAULT_COMPANIES)
        data = _safe_load_json(COMPANIES_FILE, DEFAULT_COMPANIES)
        if not isinstance(data, dict) or not data:
            return deepcopy(DEFAULT_COMPANIES)
        return {name: _normalize_company(cfg) for name, cfg in data.items()}


def save_companies(companies: dict) -> None:
    """Persist companies & ledgers to JSON."""
    with _CONFIG_LOCK:
        _atomic_write_json(COMPANIES_FILE, companies)


def update_companies(mutator: Callable[[dict], dict | None]) -> dict:
    """Thread-safe transactional read-modify-write for companies.json."""
    with _CONFIG_LOCK:
        companies = load_companies()
        res = mutator(companies)
        updated = res if isinstance(res, dict) else companies
        save_companies(updated)
        return load_companies()


def load_busy_format() -> dict:
    """Load Busy Excel column configuration, migrating older pre-snapshot schema if needed."""
    with _CONFIG_LOCK:
        if not BUSY_FORMAT_FILE.exists():
            save_busy_format(DEFAULT_BUSY_FORMAT)
            return deepcopy(DEFAULT_BUSY_FORMAT)
        fmt = _safe_load_json(BUSY_FORMAT_FILE, DEFAULT_BUSY_FORMAT)
        if not isinstance(fmt, dict):
            fmt = deepcopy(DEFAULT_BUSY_FORMAT)
        sources = {c.get("source") for c in fmt.get("columns", [])}
        # Upgrade older schema to full Busy 21 A-M schema
        if "long_narration" not in sources:
            save_busy_format(DEFAULT_BUSY_FORMAT)
            return deepcopy(DEFAULT_BUSY_FORMAT)
        return fmt


def save_busy_format(fmt: dict) -> None:
    """Persist Busy Excel column configuration to JSON."""
    with _CONFIG_LOCK:
        _atomic_write_json(BUSY_FORMAT_FILE, fmt)


def load_name_aliases() -> dict[str, str]:
    """Load keyword -> clean narration party name aliases."""
    with _CONFIG_LOCK:
        if not NAME_ALIASES_FILE.exists():
            save_name_aliases(DEFAULT_NAME_ALIASES)
            return deepcopy(DEFAULT_NAME_ALIASES)
        data = _safe_load_json(NAME_ALIASES_FILE, DEFAULT_NAME_ALIASES)
        if not isinstance(data, dict):
            return deepcopy(DEFAULT_NAME_ALIASES)
        return {str(k).strip(): str(v).strip() for k, v in data.items() if str(k).strip()}


def save_name_aliases(aliases: dict[str, str]) -> None:
    """Persist keyword -> clean narration party name aliases."""
    with _CONFIG_LOCK:
        cleaned = {str(k).strip(): str(v).strip() for k, v in aliases.items() if str(k).strip()}
        _atomic_write_json(NAME_ALIASES_FILE, cleaned)


def load_party_accounts() -> list[dict[str, str]]:
    """Load frequent party/account rules (Creditors, Debtors, Expenses)."""
    with _CONFIG_LOCK:
        if not PARTY_ACCOUNTS_FILE.exists():
            save_party_accounts(DEFAULT_PARTY_ACCOUNTS)
            return deepcopy(DEFAULT_PARTY_ACCOUNTS)
        data = _safe_load_json(PARTY_ACCOUNTS_FILE, DEFAULT_PARTY_ACCOUNTS)
        cleaned: list[dict[str, str]] = []
        for item in data if isinstance(data, list) else []:
            kw = str(item.get("keyword", "")).strip()
            acc = str(item.get("account_name", "")).strip()
            cat = str(item.get("category", "Creditor")).strip() or "Creditor"
            if kw and acc:
                cleaned.append({"keyword": kw, "account_name": acc, "category": cat})
        return cleaned


def save_party_accounts(accounts: list[dict[str, str]]) -> None:
    """Persist frequent party/account rules to JSON."""
    with _CONFIG_LOCK:
        cleaned: list[dict[str, str]] = []
        for item in accounts:
            kw = str(item.get("keyword", "")).strip()
            acc = str(item.get("account_name", "")).strip()
            cat = str(item.get("category", "Creditor")).strip() or "Creditor"
            if kw and acc:
                cleaned.append({"keyword": kw, "account_name": acc, "category": cat})
        _atomic_write_json(PARTY_ACCOUNTS_FILE, cleaned)
