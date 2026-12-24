"""SQLite-backed export history and activity log for Busy 21 Statement Desk."""

from __future__ import annotations

import calendar
import json
import re
import sqlite3
import sys
import threading
from contextlib import contextmanager
from datetime import date, datetime
from pathlib import Path
from typing import Optional

DATA_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
DB_PATH = DATA_DIR / "workbench_history.db"
SAVED_STATEMENTS_DIR = DATA_DIR / "saved_statements"


_INITIALIZED_DBS: set[Path] = set()
_DB_INIT_LOCK = threading.RLock()


def _connect(db_path: Path = DB_PATH) -> sqlite3.Connection:
    resolved = Path(db_path).resolve()
    conn = sqlite3.connect(str(resolved), timeout=15.0)
    conn.row_factory = sqlite3.Row
    with _DB_INIT_LOCK:
        if resolved in _INITIALIZED_DBS:
            return conn
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA synchronous=NORMAL")
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS export_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                company_name TEXT NOT NULL,
                bank_ledger TEXT NOT NULL,
                source_file TEXT NOT NULL,
                total_txns INTEGER NOT NULL,
                excluded_count INTEGER NOT NULL DEFAULT 0,
                exported_count INTEGER NOT NULL,
                opening_balance REAL,
                closing_balance REAL,
                projected_closing REAL,
                files_json TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS activity_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                created_at TEXT NOT NULL,
                action TEXT NOT NULL,
                company_name TEXT NOT NULL,
                details TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS saved_statements (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                saved_at TEXT NOT NULL,
                company_name TEXT NOT NULL,
                bank_ledger TEXT NOT NULL,
                original_filename TEXT NOT NULL,
                stored_rel_path TEXT NOT NULL,
                period_from TEXT NOT NULL DEFAULT '',
                period_to TEXT NOT NULL DEFAULT '',
                period_from_iso TEXT NOT NULL DEFAULT '',
                period_to_iso TEXT NOT NULL DEFAULT '',
                month_label TEXT NOT NULL DEFAULT '',
                is_partial INTEGER NOT NULL DEFAULT 0,
                txn_count INTEGER NOT NULL DEFAULT 0,
                opening_balance REAL,
                closing_balance REAL,
                notes TEXT NOT NULL DEFAULT ''
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS exported_txns (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                exported_at TEXT NOT NULL,
                company_name TEXT NOT NULL,
                bank_ledger TEXT NOT NULL,
                txn_key TEXT NOT NULL,
                UNIQUE(company_name, bank_ledger, txn_key)
            )
            """
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_exported_txns_co ON exported_txns (company_name, bank_ledger)"
        )
        cols = {r[1] for r in conn.execute("PRAGMA table_info(saved_statements)").fetchall()}
        for col_name, col_def in (
            ("period_from_iso", "TEXT NOT NULL DEFAULT ''"),
            ("period_to_iso", "TEXT NOT NULL DEFAULT ''"),
            ("month_label", "TEXT NOT NULL DEFAULT ''"),
            ("is_partial", "INTEGER NOT NULL DEFAULT 0"),
        ):
            if col_name not in cols:
                conn.execute(f"ALTER TABLE saved_statements ADD COLUMN {col_name} {col_def}")
        conn.commit()
        _INITIALIZED_DBS.add(resolved)
    return conn


@contextmanager
def db(db_path: Path = DB_PATH):
    """Context manager for safe SQLite connection lifecycle."""
    conn = _connect(db_path)
    try:
        yield conn
    finally:
        conn.close()


def record_exported_txns(
    company_name: str,
    bank_ledger: str,
    txn_keys: list[str],
    db_path: Path = DB_PATH,
) -> None:
    """Record exported transaction keys per company & bank so re-imports flag them automatically."""
    cleaned = [str(k).strip() for k in txn_keys if str(k).strip()]
    if not company_name or not cleaned:
        return
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with db(db_path) as conn:
        conn.executemany(
            """
            INSERT OR IGNORE INTO exported_txns (exported_at, company_name, bank_ledger, txn_key)
            VALUES (?, ?, ?, ?)
            """,
            [(now, company_name, bank_ledger or "", k) for k in cleaned],
        )
        conn.commit()


def get_exported_txn_keys(
    company_name: str,
    bank_ledger: str = "",
    db_path: Path = DB_PATH,
) -> set[str]:
    """Return set of previously exported txn_key values for this company (and bank if specified)."""
    if not company_name:
        return set()
    with db(db_path) as conn:
        if bank_ledger:
            rows = conn.execute(
                "SELECT txn_key FROM exported_txns WHERE company_name = ? AND bank_ledger = ?",
                (company_name, bank_ledger),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT txn_key FROM exported_txns WHERE company_name = ?",
                (company_name,),
            ).fetchall()
    return {str(r[0]) for r in rows}


def record_export(
    *,
    company_name: str,
    bank_ledger: str,
    source_file: str,
    total_txns: int,
    excluded_count: int,
    exported_count: int,
    opening_balance: Optional[float],
    closing_balance: Optional[float],
    projected_closing: Optional[float],
    files: list[dict],
    db_path: Path = DB_PATH,
) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = _connect(db_path)
    try:
        conn.execute(
            """
            INSERT INTO export_history (
                created_at, company_name, bank_ledger, source_file,
                total_txns, excluded_count, exported_count,
                opening_balance, closing_balance, projected_closing, files_json
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                now,
                company_name,
                bank_ledger,
                source_file,
                total_txns,
                excluded_count,
                exported_count,
                opening_balance,
                closing_balance,
                projected_closing,
                json.dumps(files),
            ),
        )
        conn.execute(
            "INSERT INTO activity_log (created_at, action, company_name, details) VALUES (?, ?, ?, ?)",
            (
                now,
                "Exported Busy Excel",
                company_name,
                f"{source_file}: {exported_count} exported, {excluded_count} already entered",
            ),
        )
        conn.commit()
    finally:
        conn.close()


def record_activity(
    action: str, company_name: str, details: str, db_path: Path = DB_PATH
) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = _connect(db_path)
    try:
        conn.execute(
            "INSERT INTO activity_log (created_at, action, company_name, details) VALUES (?, ?, ?, ?)",
            (now, action, company_name, details),
        )
        conn.commit()
    finally:
        conn.close()


def list_exports(
    limit: int = 30,
    db_path: Path = DB_PATH,
    company_name: Optional[str] = None,
) -> list[dict]:
    conn = _connect(db_path)
    try:
        if company_name:
            rows = conn.execute(
                "SELECT * FROM export_history WHERE company_name = ? ORDER BY id DESC LIMIT ?",
                (company_name, limit),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM export_history ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
    finally:
        conn.close()
    out = []
    for r in rows:
        item = dict(r)
        try:
            item["files"] = json.loads(item.pop("files_json", "[]"))
        except json.JSONDecodeError:
            item["files"] = []
        out.append(item)
    return out


def list_activities(
    limit: int = 30,
    db_path: Path = DB_PATH,
    company_name: Optional[str] = None,
) -> list[dict]:
    conn = _connect(db_path)
    try:
        if company_name:
            rows = conn.execute(
                "SELECT * FROM activity_log WHERE company_name = ? ORDER BY id DESC LIMIT ?",
                (company_name, limit),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM activity_log ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
    finally:
        conn.close()
    return [dict(r) for r in rows]


def _parse_dmy_or_iso(val: str) -> Optional[date]:
    s = (val or "").strip()
    if not s:
        return None
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def analyze_statement_period(period_from: str, period_to: str) -> tuple[str, str, str, bool]:
    """Return (month_label, from_iso, to_iso, is_partial) handling full, partial, and 1.5-month spans."""
    d1 = _parse_dmy_or_iso(period_from)
    d2 = _parse_dmy_or_iso(period_to)
    if not d1 or not d2:
        return ("Unassigned_Period", "", "", False)
    if d1 > d2:
        d1, d2 = d2, d1
    from_iso, to_iso = d1.isoformat(), d2.isoformat()
    last_day_d1 = calendar.monthrange(d1.year, d1.month)[1]
    last_day_d2 = calendar.monthrange(d2.year, d2.month)[1]

    if d1.year == d2.year and d1.month == d2.month:
        is_full = d1.day == 1 and d2.day >= last_day_d1 - 1
        m_lbl = d1.strftime("%b-%Y")
        if is_full:
            return (m_lbl, from_iso, to_iso, False)
        return (f"{m_lbl} (Partial {d1.day:02d}-{d2.day:02d})", from_iso, to_iso, True)

    start_full = d1.day == 1
    end_full = d2.day >= last_day_d2 - 1
    is_partial = not (start_full and end_full)
    span_lbl = f"{d1.strftime('%b-%Y')}_to_{d2.strftime('%b-%Y')}"
    if is_partial:
        span_lbl = f"{span_lbl} (Partial {d1.strftime('%d%b')}-{d2.strftime('%d%b')})"
    return (span_lbl, from_iso, to_iso, is_partial)


def save_statement_record(
    *,
    company_name: str,
    bank_ledger: str,
    original_filename: str,
    raw_bytes: bytes,
    period_from: str = "",
    period_to: str = "",
    txn_count: int = 0,
    opening_balance: Optional[float] = None,
    closing_balance: Optional[float] = None,
    notes: str = "",
    db_path: Path = DB_PATH,
    statements_dir: Path = SAVED_STATEMENTS_DIR,
) -> dict:
    """Save a soft copy renamed month-wise under the company's vault folder and index it in SQLite."""
    safe_co = re.sub(r"[^A-Za-z0-9_-]+", "_", company_name).strip("_") or "Company"
    safe_bank = re.sub(r"[^A-Za-z0-9_-]+", "_", bank_ledger or "Bank").strip("_") or "Bank"
    ext = Path(original_filename).suffix or ".pdf"
    month_label, from_iso, to_iso, is_partial = analyze_statement_period(period_from, period_to)
    safe_period = re.sub(r"[^A-Za-z0-9_-]+", "_", month_label).strip("_") or datetime.now().strftime("%Y%m%d")
    base_name = f"{safe_period}_{safe_bank}"

    co_dir = statements_dir / safe_co
    co_dir.mkdir(parents=True, exist_ok=True)
    counter = 1
    while True:
        suffix = "" if counter == 1 else f"_{counter}"
        target = co_dir / f"{base_name}{suffix}{ext}"
        try:
            with open(target, "xb") as f:
                f.write(raw_bytes)
            break
        except FileExistsError:
            counter += 1
    rel_path = f"{safe_co}/{target.name}"
    saved_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    conn = _connect(db_path)
    try:
        cur = conn.execute(
            """
            INSERT INTO saved_statements (
                saved_at, company_name, bank_ledger, original_filename, stored_rel_path,
                period_from, period_to, period_from_iso, period_to_iso, month_label, is_partial,
                txn_count, opening_balance, closing_balance, notes
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                saved_at,
                company_name,
                bank_ledger,
                target.name,
                rel_path,
                period_from,
                period_to,
                from_iso,
                to_iso,
                month_label,
                1 if is_partial else 0,
                int(txn_count or 0),
                opening_balance,
                closing_balance,
                notes,
            ),
        )
        new_id = cur.lastrowid
        conn.execute(
            "INSERT INTO activity_log (created_at, action, company_name, details) VALUES (?, ?, ?, ?)",
            (saved_at, "Saved statement soft copy", company_name, f"{month_label} -> {target.name}"),
        )
        conn.commit()
        row = conn.execute("SELECT * FROM saved_statements WHERE id = ?", (new_id,)).fetchone()
        return dict(row)
    finally:
        conn.close()


def check_statement_continuity(
    statements: list[dict],
) -> dict:
    """Check chronological date & opening/closing balance continuity across saved statements."""
    dated = [s for s in statements if s.get("period_from_iso") and s.get("period_to_iso")]
    if len(dated) < 2:
        return {
            "status": "info" if len(dated) == 1 else "empty",
            "issues": [],
            "summary": "Save 2 or more statements for a bank to verify inter-statement balance continuity.",
        }

    ordered = sorted(dated, key=lambda s: (s["period_from_iso"], s["period_to_iso"], s["id"]))
    issues: list[dict] = []
    for i in range(len(ordered) - 1):
        prev_s = ordered[i]
        next_s = ordered[i + 1]
        d_prev_end = _parse_dmy_or_iso(prev_s["period_to_iso"])
        d_next_start = _parse_dmy_or_iso(next_s["period_from_iso"])
        gap_days = (d_next_start - d_prev_end).days - 1 if (d_prev_end and d_next_start) else 0

        prev_close = prev_s.get("closing_balance")
        next_open = next_s.get("opening_balance")
        bal_diff = None
        if prev_close is not None and next_open is not None:
            bal_diff = round(float(next_open) - float(prev_close), 2)

        has_bal_mismatch = bal_diff is not None and abs(bal_diff) >= 0.05
        has_date_gap = gap_days > 0
        has_overlap = gap_days < 0

        if has_bal_mismatch or has_date_gap or has_overlap:
            parts = []
            if has_bal_mismatch:
                parts.append(
                    f"{prev_s['month_label'] or prev_s['original_filename']} closed at {prev_close:,.2f}, "
                    f"but {next_s['month_label'] or next_s['original_filename']} opened at {next_open:,.2f} "
                    f"(Diff: {bal_diff:+,.2f} — possible missing transactions between statements)"
                )
            if has_date_gap:
                parts.append(f"Date gap of {gap_days} day(s) between {prev_s['period_to']} and {next_s['period_from']}")
            if has_overlap:
                parts.append(f"Overlapping dates between {prev_s['period_to']} and {next_s['period_from']}")
            issues.append(
                {
                    "prev_id": prev_s["id"],
                    "next_id": next_s["id"],
                    "prev_label": prev_s.get("month_label") or prev_s["original_filename"],
                    "next_label": next_s.get("month_label") or next_s["original_filename"],
                    "balance_diff": bal_diff,
                    "gap_days": gap_days,
                    "message": " | ".join(parts),
                }
            )

    if issues:
        return {
            "status": "warning",
            "issues": issues,
            "summary": f"{len(issues)} continuity issue(s) found across {len(ordered)} statements.",
        }
    return {
        "status": "ok",
        "issues": [],
        "summary": f"All {len(ordered)} statements are continuous with matching closing-to-opening balances.",
    }


def list_saved_statements(
    company_name: Optional[str] = None,
    limit: int = 100,
    db_path: Path = DB_PATH,
) -> list[dict]:
    conn = _connect(db_path)
    try:
        if company_name:
            rows = conn.execute(
                "SELECT * FROM saved_statements WHERE company_name = ? ORDER BY id DESC LIMIT ?",
                (company_name, limit),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM saved_statements ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
    finally:
        conn.close()
    return [dict(r) for r in rows]


def get_saved_statement(
    stmt_id: int,
    db_path: Path = DB_PATH,
    statements_dir: Path = SAVED_STATEMENTS_DIR,
    company_name: Optional[str] = None,
) -> Optional[tuple[dict, Path]]:
    conn = _connect(db_path)
    try:
        row = conn.execute("SELECT * FROM saved_statements WHERE id = ?", (int(stmt_id),)).fetchone()
    finally:
        conn.close()
    if not row:
        return None
    rec = dict(row)
    if company_name and rec.get("company_name") != company_name:
        return None
    file_path = (statements_dir / rec["stored_rel_path"]).resolve()
    if statements_dir.resolve() not in file_path.parents or not file_path.is_file():
        return None
    return rec, file_path


def delete_saved_statement(
    stmt_id: int,
    db_path: Path = DB_PATH,
    statements_dir: Path = SAVED_STATEMENTS_DIR,
    company_name: Optional[str] = None,
) -> bool:
    conn = _connect(db_path)
    try:
        row = conn.execute("SELECT * FROM saved_statements WHERE id = ?", (int(stmt_id),)).fetchone()
        if not row:
            return False
        if company_name and row["company_name"] != company_name:
            return False
        file_path = (statements_dir / row["stored_rel_path"]).resolve()
        if statements_dir.resolve() in file_path.parents and file_path.is_file():
            file_path.unlink()
        conn.execute("DELETE FROM saved_statements WHERE id = ?", (int(stmt_id),))
        conn.commit()
        return True
    finally:
        conn.close()
