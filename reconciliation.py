"""Smart Bank Reconciliation engine for Busy 21 Statement Desk."""

from __future__ import annotations

import csv
import io
from collections import Counter
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Font

from bank_to_busy import (
    RawTransaction,
    _to_paise,
    extract_counterparty,
    extract_instrument_no,
    parse_amount,
    parse_date_obj,
)


@dataclass
class BusyLedgerEntry:
    idx: int
    txn_date: date
    particulars: str
    vch_no: str
    debit: float
    credit: float
    instrument_no: str


def _read_grid_from_bytes(raw_bytes: bytes, filename: str) -> list[list[object]]:
    ext = Path(filename).suffix.lower()
    if ext == ".csv":
        text = raw_bytes.decode("utf-8-sig", errors="replace")
        return list(csv.reader(io.StringIO(text)))
    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
        for ws in wb.worksheets:
            grid = [list(r) for r in ws.iter_rows(values_only=True)]
            if grid:
                return grid
        return []
    raise ValueError("Upload a Busy bank ledger in .xlsx, .xlsm, or .csv format.")


def detect_busy_ledger_columns(grid: list[list[object]]) -> tuple[int, dict[str, Optional[int]], list[str]]:
    """Find header row and map Date, Particulars, Debit, Credit, Vch No columns."""
    for row_idx, row in enumerate(grid[:30]):
        headers = [str(c).strip() if c is not None else "" for c in row]
        lowered = [h.lower() for h in headers]
        date_i = next((i for i, c in enumerate(lowered) if "date" in c), None)
        part_i = next(
            (
                i
                for i, c in enumerate(lowered)
                if any(k in c for k in ("particular", "account", "narration", "details")) and "type" not in c
            ),
            None,
        )
        dr_i = next((i for i, c in enumerate(lowered) if "debit" in c or c in ("dr", "dr.", "withdrawal")), None)
        cr_i = next((i for i, c in enumerate(lowered) if "credit" in c or c in ("cr", "cr.", "deposit")), None)
        vch_i = next((i for i, c in enumerate(lowered) if any(k in c for k in ("vch", "voucher", "no", "ref"))), None)
        if date_i is not None and (dr_i is not None or cr_i is not None):
            return (
                row_idx,
                {"date": date_i, "particulars": part_i, "debit": dr_i, "credit": cr_i, "vch_no": vch_i},
                headers,
            )
    raise ValueError(
        "Could not auto-detect Date and Debit/Credit columns in the Busy ledger file. "
        "Ensure the file has Date, Particulars, Debit, and Credit headers."
    )


def parse_busy_ledger_file(
    raw_bytes: bytes,
    filename: str,
    col_map_override: Optional[dict[str, Optional[int]]] = None,
) -> tuple[list[BusyLedgerEntry], dict]:
    """Parse Busy bank ledger export (.xlsx/.csv) into normalized BusyLedgerEntry list."""
    grid = _read_grid_from_bytes(raw_bytes, filename)
    if not grid:
        raise ValueError("Busy ledger file is empty.")

    header_row_idx, detected_map, headers = detect_busy_ledger_columns(grid)
    cmap = dict(detected_map)
    if col_map_override:
        for k, v in col_map_override.items():
            if v is not None and str(v).strip() != "":
                cmap[k] = int(v)

    entries: list[BusyLedgerEntry] = []
    skipped_rows = 0
    for row in grid[header_row_idx + 1 :]:
        cells = [str(c).strip() if c is not None else "" for c in row]
        if not any(cells):
            continue
        dt = parse_date_obj(cells[cmap["date"]]) if cmap["date"] is not None and cmap["date"] < len(cells) else None
        if dt is None:
            skipped_rows += 1
            continue
        part = cells[cmap["particulars"]] if cmap["particulars"] is not None and cmap["particulars"] < len(cells) else ""
        part_up = part.strip().upper()
        if part_up in ("OPENING BALANCE", "CLOSING BALANCE", "TOTAL", "GRAND TOTAL", "SUB TOTAL") or part_up.startswith(
            ("OPENING BALANCE ", "CLOSING BALANCE ", "TRANSACTION TOTAL")
        ):
            skipped_rows += 1
            continue
        dr = parse_amount(cells[cmap["debit"]]) if cmap["debit"] is not None and cmap["debit"] < len(cells) else 0.0
        cr = parse_amount(cells[cmap["credit"]]) if cmap["credit"] is not None and cmap["credit"] < len(cells) else 0.0
        if dr == 0.0 and cr == 0.0:
            skipped_rows += 1
            continue
        vch = cells[cmap["vch_no"]] if cmap["vch_no"] is not None and cmap["vch_no"] < len(cells) else ""
        entries.append(
            BusyLedgerEntry(
                idx=len(entries),
                txn_date=dt,
                particulars=part,
                vch_no=vch,
                debit=round(dr, 2),
                credit=round(cr, 2),
                instrument_no=extract_instrument_no(part, vch),
            )
        )

    return entries, {"headers": headers, "col_map": cmap, "skipped_rows": skipped_rows}


def _amounts_match(bank_t: RawTransaction, busy_e: BusyLedgerEntry, orientation: str = "opposite") -> bool:
    """Match Bank vs Busy amounts strictly under the chosen ledger orientation ('opposite' or 'same') in paise."""
    if orientation == "same":
        return abs(_to_paise(bank_t.debit) - _to_paise(busy_e.debit)) <= 5 and abs(_to_paise(bank_t.credit) - _to_paise(busy_e.credit)) <= 5
    # Default: Busy Bank Ledger (company's books): Bank Deposit = Busy Debit; Bank Withdrawal = Busy Credit.
    return abs(_to_paise(bank_t.debit) - _to_paise(busy_e.credit)) <= 5 and abs(_to_paise(bank_t.credit) - _to_paise(busy_e.debit)) <= 5


def _detect_best_orientation(bank_txns: list[RawTransaction], busy_entries: list[BusyLedgerEntry]) -> str:
    """Pick 'opposite' or 'same' globally by counting exact-date amount matches (ties -> 'opposite')."""
    if not bank_txns or not busy_entries:
        return "opposite"
    opp_score = 0
    same_score = 0
    busy_by_date: dict = {}
    for be in busy_entries:
        busy_by_date.setdefault(be.txn_date, []).append(be)
    for bt in bank_txns:
        for be in busy_by_date.get(bt.txn_date, ()):
            if _amounts_match(bt, be, "opposite"):
                opp_score += 1
                break
        for be in busy_by_date.get(bt.txn_date, ()):
            if _amounts_match(bt, be, "same"):
                same_score += 1
                break
    return "same" if same_score > opp_score else "opposite"


def merge_statement_transactions(txn_lists: list[list[RawTransaction]]) -> list[RawTransaction]:
    """Merge multiple bank statements chronologically, preserving intra-statement duplicates while deduplicating overlaps."""
    merged: list[RawTransaction] = []
    global_counts: Counter[tuple] = Counter()
    for lst in txn_lists:
        stmt_seen: Counter[tuple] = Counter()
        for t in lst:
            key = (
                t.txn_date.isoformat(),
                _to_paise(t.debit),
                _to_paise(t.credit),
                _to_paise(t.balance) if t.balance is not None else None,
                (t.narration or "")[:60],
            )
            stmt_seen[key] += 1
            if stmt_seen[key] > global_counts[key]:
                global_counts[key] = stmt_seen[key]
                merged.append(t)
    merged.sort(key=lambda t: t.txn_date)
    return merged


def reconcile_transactions(
    bank_txns: list[RawTransaction],
    busy_entries: list[BusyLedgerEntry],
    date_tolerance_days: int = 3,
    auto_filter_busy_period: bool = True,
    orientation: str = "opposite",
) -> dict:
    """Match bank statement transactions against Busy ledger entries by Date & Balance/Amount."""
    total_busy_in_file = len(busy_entries)
    covered_from = ""
    covered_to = ""
    filtered_busy = list(busy_entries)
    if bank_txns:
        min_dt = min(t.txn_date for t in bank_txns)
        max_dt = max(t.txn_date for t in bank_txns)
        covered_from = min_dt.strftime("%d-%m-%Y")
        covered_to = max_dt.strftime("%d-%m-%Y")
        if auto_filter_busy_period:
            filtered_busy = [e for e in busy_entries if min_dt <= e.txn_date <= max_dt]

    resolved_orientation = orientation if orientation in ("opposite", "same", "auto") else "opposite"
    if resolved_orientation == "auto":
        resolved_orientation = _detect_best_orientation(bank_txns, filtered_busy)

    used_busy: set[int] = set()
    used_bank: set[int] = set()
    exact_matches: list[dict] = []
    probable_matches: list[dict] = []

    # Index Busy entries by oriented paise pair for O(1) amount bucket lookup
    busy_buckets: dict[tuple[int, int], list[int]] = {}
    for li, be in enumerate(filtered_busy):
        b_key = (
            (_to_paise(be.debit), _to_paise(be.credit))
            if resolved_orientation == "same"
            else (_to_paise(be.credit), _to_paise(be.debit))
        )
        busy_buckets.setdefault(b_key, []).append(li)

    # Pass 1: Exact date + amount (ignoring ledger names)
    for bi, bt in enumerate(bank_txns):
        key = (_to_paise(bt.debit), _to_paise(bt.credit))
        for li in busy_buckets.get(key, ()):
            if li in used_busy:
                continue
            be = filtered_busy[li]
            if bt.txn_date == be.txn_date:
                used_bank.add(bi)
                used_busy.add(li)
                exact_matches.append(_build_match_record(bi, bt, li, be, "Exact date & amount"))
                break

    # Pass 2: Probable matches (amount match within date_tolerance_days)
    for bi, bt in enumerate(bank_txns):
        if bi in used_bank:
            continue
        key = (_to_paise(bt.debit), _to_paise(bt.credit))
        best_li = None
        best_gap = date_tolerance_days + 1
        for li in busy_buckets.get(key, ()):
            if li in used_busy:
                continue
            be = filtered_busy[li]
            gap = abs((bt.txn_date - be.txn_date).days)
            if gap <= date_tolerance_days and gap < best_gap:
                best_li = li
                best_gap = gap
        if best_li is not None:
            be = filtered_busy[best_li]
            used_bank.add(bi)
            used_busy.add(best_li)
            probable_matches.append(
                _build_match_record(bi, bt, best_li, be, f"Amount match (±{best_gap}d)")
            )

    unmatched_bank = [
        {
            "bank_idx": bi,
            "date": bt.txn_date.strftime("%d-%m-%Y"),
            "narration": bt.narration,
            "party": extract_counterparty(bt.narration),
            "ref": bt.instrument_no,
            "debit": round(bt.debit, 2),
            "credit": round(bt.credit, 2),
        }
        for bi, bt in enumerate(bank_txns)
        if bi not in used_bank
    ]
    unmatched_busy = [
        {
            "busy_idx": li,
            "date": be.txn_date.strftime("%d-%m-%Y"),
            "particulars": be.particulars,
            "vch_no": be.vch_no,
            "debit": round(be.debit, 2),
            "credit": round(be.credit, 2),
        }
        for li, be in enumerate(filtered_busy)
        if li not in used_busy
    ]

    bank_dr = round(sum(t.debit for t in bank_txns), 2)
    bank_cr = round(sum(t.credit for t in bank_txns), 2)
    busy_dr = round(sum(e.debit for e in filtered_busy), 2)
    busy_cr = round(sum(e.credit for e in filtered_busy), 2)
    bal_txns = [t for t in bank_txns if t.balance is not None]
    bank_open = round(bal_txns[0].balance - (bal_txns[0].credit - bal_txns[0].debit), 2) if bal_txns else None
    bank_close = round(bal_txns[-1].balance, 2) if bal_txns else None

    return {
        "exact_matches": exact_matches,
        "probable_matches": probable_matches,
        "unmatched_bank": unmatched_bank,
        "unmatched_busy": unmatched_busy,
        "summary": {
            "bank_count": len(bank_txns),
            "busy_count": len(filtered_busy),
            "busy_total_in_file": total_busy_in_file,
            "covered_from": covered_from,
            "covered_to": covered_to,
            "bank_opening": bank_open,
            "bank_closing": bank_close,
            "exact_count": len(exact_matches),
            "probable_count": len(probable_matches),
            "unmatched_bank_count": len(unmatched_bank),
            "unmatched_busy_count": len(unmatched_busy),
            "bank_total_debit": bank_dr,
            "bank_total_credit": bank_cr,
            "busy_total_debit": busy_dr,
            "busy_total_credit": busy_cr,
            "bank_net": round(bank_cr - bank_dr, 2),
            "busy_net": round(busy_dr - busy_cr, 2),
            "orientation": resolved_orientation,
        },
    }


def _build_match_record(
    bi: int, bt: RawTransaction, li: int, be: BusyLedgerEntry, reason: str
) -> dict:
    return {
        "bank_idx": bi,
        "busy_idx": li,
        "bank_date": bt.txn_date.strftime("%d-%m-%Y"),
        "busy_date": be.txn_date.strftime("%d-%m-%Y"),
        "bank_narration": bt.narration,
        "busy_particulars": be.particulars,
        "vch_no": be.vch_no,
        "bank_debit": round(bt.debit, 2),
        "bank_credit": round(bt.credit, 2),
        "busy_debit": round(be.debit, 2),
        "busy_credit": round(be.credit, 2),
        "reason": reason,
    }


def export_reconciliation_excel(recon: dict, output_path: Path) -> Path:
    """Export Bank Reconciliation Summary, Matched, Probable, and Unmatched sheets to .xlsx."""
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    s = recon["summary"]
    ws_sum.append(["Metric", "Value"])
    for cell in ws_sum[1]:
        cell.font = Font(bold=True)
    for label, val in [
        ("Bank Statement Transactions", s["bank_count"]),
        ("Busy Ledger Entries", s["busy_count"]),
        ("Exact Matches", s["exact_count"]),
        ("Probable Matches", s["probable_count"]),
        ("Unmatched Bank Entries", s["unmatched_bank_count"]),
        ("Unmatched Busy Entries", s["unmatched_busy_count"]),
        ("Bank Total Withdrawals (Dr)", s["bank_total_debit"]),
        ("Bank Total Deposits (Cr)", s["bank_total_credit"]),
        ("Busy Total Debit", s["busy_total_debit"]),
        ("Busy Total Credit", s["busy_total_credit"]),
    ]:
        ws_sum.append([label, val])

    def _add_sheet(title: str, headers: list[str], rows: list[list[object]]) -> None:
        ws = wb.create_sheet(title=title)
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in rows:
            ws.append(r)

    _add_sheet(
        "Matched",
        ["Bank Date", "Busy Date", "Bank Narration", "Busy Particulars", "Vch No", "Bank Dr", "Bank Cr", "Reason"],
        [
            [m["bank_date"], m["busy_date"], m["bank_narration"], m["busy_particulars"], m["vch_no"], m["bank_debit"], m["bank_credit"], m["reason"]]
            for m in recon["exact_matches"]
        ],
    )
    _add_sheet(
        "Probable Matches",
        ["Bank Date", "Busy Date", "Bank Narration", "Busy Particulars", "Vch No", "Bank Dr", "Bank Cr", "Reason"],
        [
            [m["bank_date"], m["busy_date"], m["bank_narration"], m["busy_particulars"], m["vch_no"], m["bank_debit"], m["bank_credit"], m["reason"]]
            for m in recon["probable_matches"]
        ],
    )
    _add_sheet(
        "Unmatched Bank",
        ["Date", "Narration", "Party", "Ref", "Debit", "Credit"],
        [
            [u["date"], u["narration"], u["party"], u["ref"], u["debit"], u["credit"]]
            for u in recon["unmatched_bank"]
        ],
    )
    _add_sheet(
        "Unmatched Busy",
        ["Date", "Particulars", "Vch No", "Debit", "Credit"],
        [
            [u["date"], u["particulars"], u["vch_no"], u["debit"], u["credit"]]
            for u in recon["unmatched_busy"]
        ],
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path
