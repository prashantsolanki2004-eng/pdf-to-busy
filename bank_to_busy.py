"""Bank Statement (PDF / Excel / CSV) to Busy Accounting .xlsx Converter."""

import csv
import hashlib
import io
import re
from collections import OrderedDict
from dataclasses import dataclass, replace
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Font
import pymupdf

from config_store import DEFAULT_BUSY_FORMAT, DEFAULT_COMPANIES, DEFAULT_NAME_ALIASES


FAILED_KEYWORDS = (
    "FAILED",
    "FAIL",
    "REVERSAL",
    "REV/",
    "REV-",
    "RETURN",
    "BOUNCE",
    "CHQ RET",
    "INSUFFICIENT",
    "UNSUCCESSFUL",
    "DECLINED",
)

CONTRA_CASH_KEYWORDS = (
    "ATM",
    "CASH WITHDRAWAL",
    "CASH WDL",
    "CDM",
    "CASH DEPOSIT",
)

CONTRA_TRANSFER_KEYWORDS = (
    "SELF TRANSFER",
    "OWN A/C",
    "OWN ACCOUNT",
)

BANK_ENTRY_RULES = [
    (
        (
            "BANK CHARGE",
            "SMS CHARGE",
            "SMS CHRG",
            "IMPS CHARGE",
            "NEFT CHARGE",
            "ATM CHARGE",
            "MIN BAL",
            "ANNUAL FEE",
            "CHRG:",
            "CHRG",
            "IMPS CHG",
            "NEFT CHG",
            "N CHG",
            "T CHG",
            "DCARDFEE",
            "CARD FEE",
            "ALERTS CHARGES",
            "PROCESSING FEE",
            "AMC ",
        ),
        "bank_charges",
    ),
    (("TDS",), "tds"),
    (("INT.PD", "INTEREST", "INT CR", "INT. CR"), "bank_interest"),
    (("GSTN", "ETAX GST", "E-TAX GST", "GST PAYMENT", "GST CHALLAN", "CGST", "SGST", "IGST", "GST"), "gst"),
]

AMBIGUOUS_CLASSIFICATION_KEYWORDS = {"RETURN", "REV-", "CASH DEPOSIT"}


def _compile_kw_regex(kw: str) -> re.Pattern[str]:
    """Compile a word-boundary regex for keyword matching (prevents substring false positives)."""
    cleaned = kw.strip().upper()
    pat = re.escape(cleaned)
    if cleaned and cleaned[0].isalnum():
        pat = r"(?<![A-Z0-9])" + pat
    if cleaned and cleaned[-1].isalnum() and cleaned != "DCARDFEE":
        pat = pat + r"(?![A-Z0-9])"
    return re.compile(pat)


_FAILED_PATTERNS = [(kw, _compile_kw_regex(kw)) for kw in FAILED_KEYWORDS]
_CONTRA_CASH_PATTERNS = [(kw, _compile_kw_regex(kw)) for kw in CONTRA_CASH_KEYWORDS]
_CONTRA_TRANSFER_PATTERNS = [(kw, _compile_kw_regex(kw)) for kw in CONTRA_TRANSFER_KEYWORDS]
_BANK_RULE_PATTERNS = [
    ([(kw, _compile_kw_regex(kw)) for kw in keywords], ledger_key)
    for keywords, ledger_key in BANK_ENTRY_RULES
]

DATE_FORMATS = (
    "%d-%m-%Y",
    "%d/%m/%Y",
    "%d.%m.%Y",
    "%Y-%m-%d",
    "%d-%b-%Y",
    "%d/%b/%Y",
    "%d-%m-%y",
    "%d/%m/%y",
    "%d.%m.%y",
    "%d %b %Y",
    "%d %b %y",
    "%d %B %Y",
    "%d-%b-%y",
)

DATE_LINE_RE = re.compile(
    r"^((?:\d{4}[-/]\d{1,2}[-/]\d{1,2})|(?:\d{1,2}[-/\s](?:\d{1,2}|[A-Za-z]{3})[-/\s]\d{2,4}))(?:\s+(.*))?$"
)
AMOUNT_TOKEN_RE = re.compile(
    r"(\d[\d,]*\.\d{2})\s*(?:\(?\s*(Dr|Cr)\s*\)?)?", re.IGNORECASE
)


@dataclass
class RawTransaction:
    txn_date: date
    narration: str
    debit: float
    credit: float
    balance: Optional[float]
    instrument_no: str = ""
    direction_guessed: bool = False


@dataclass
class ConversionResult:
    output_path: Path
    total_parsed: int
    exported_count: int
    payment_count: int
    receipt_count: int
    contra_count: int
    total_debit: float
    total_credit: float
    balance_status: str
    report_text: str
    updated_last_vch_no: dict[str, str]


def increment_vch_no(last_vch: str, offset: int) -> str:
    """Increment numeric or prefixed voucher numbers (e.g. '0'->'1', 'PMT-009'->'PMT-010')."""
    raw = str(last_vch or "").strip()
    if not raw:
        return str(offset)
    m = re.match(r"^(.*?)(\d+)$", raw)
    if not m:
        return f"{raw}{offset}"
    prefix, digits = m.group(1), m.group(2)
    next_num = int(digits) + offset
    width = len(digits) if digits.startswith("0") and len(digits) > 1 else 1
    return f"{prefix}{next_num:0{width}d}"


def parse_date_obj(raw: object) -> Optional[date]:
    """Parse date cell (datetime/date/Excel-serial/string) into datetime.date."""
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    if isinstance(raw, (int, float)) and 20000 <= float(raw) <= 70000:
        return (datetime(1899, 12, 30) + timedelta(days=int(float(raw)))).date()
    cleaned = str(raw or "").strip()
    if not cleaned:
        return None
    if re.fullmatch(r"\d{5}(?:\.\d+)?", cleaned):
        serial = float(cleaned)
        if 20000 <= serial <= 70000:
            return (datetime(1899, 12, 30) + timedelta(days=int(serial))).date()
    # Join wrapped hyphenated dates such as '03-Nov-\n2026'
    cleaned = re.sub(r"-\s*[\r\n]+\s*", "-", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned)
    # Strip trailing time if present (e.g. '01-11-2026 14:22:00')
    cleaned_date = cleaned.split()[0] if re.match(r"^\d{1,4}[-/]", cleaned) else cleaned
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(cleaned_date, fmt).date()
        except ValueError:
            continue
    return None


def parse_amount(raw: object) -> float:
    """Parse number/currency string like '1,23,456.78(Dr)' into positive float."""
    if raw is None or raw == "":
        return 0.0
    if isinstance(raw, (int, float)):
        return abs(float(raw))
    text = str(raw).strip().replace(",", "")
    if text in ("-", "--", "NIL", "nil", ""):
        return 0.0
    m = re.search(r"-?\d+(?:\.\d+)?", text)
    return abs(float(m.group(0))) if m else 0.0


def parse_signed_balance(raw: object) -> Optional[float]:
    """Parse a bank balance preserving Dr/negative signs (overdrafts/CC accounts)."""
    if raw is None or raw == "":
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    text = str(raw).strip().replace(",", "")
    if text in ("-", "--", "NIL", "nil", ""):
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", text)
    if not m:
        return None
    val = abs(float(m.group(0)))
    upper = text.upper()
    is_neg = (
        bool(re.search(r"(?<![A-Z])DR(?![A-Z])", upper))
        or text.startswith("-")
        or (text.startswith("(") and text.endswith(")") and "CR" not in upper)
        or m.group(0).startswith("-")
    )
    is_pos = bool(re.search(r"(?<![A-Z])CR(?![A-Z])", upper))
    if is_neg and not is_pos:
        return -val
    return val


def _to_paise(amount: float) -> int:
    """Convert rupee float to integer paise for exact arithmetic."""
    return int(round(amount * 100))


def _infer_direction_from_text_or_balance(
    val: float,
    explicit_marker: str,
    narr_upper: str,
    curr_bal: Optional[float],
    prev_bal: Optional[float],
) -> tuple[float, float, bool]:
    """Infer (debit, credit, direction_guessed) from explicit marker, running balance, or keywords."""
    marker = (explicit_marker or "").strip().upper()
    if marker in ("CR", "CREDIT", "C", "DEP", "DEPOSIT"):
        return 0.0, val, False
    if marker in ("DR", "DEBIT", "D", "W", "WDL", "WITHDRAWAL"):
        return val, 0.0, False

    if prev_bal is not None and curr_bal is not None and val > 0:
        delta_paise = _to_paise(curr_bal) - _to_paise(prev_bal)
        val_paise = _to_paise(val)
        if abs(delta_paise - val_paise) <= 5:
            return 0.0, val, False
        if abs(delta_paise + val_paise) <= 5:
            return val, 0.0, False

    # Word-boundary keyword fallback — flagged as guessed for user review
    if re.search(r"(?<![A-Z0-9])(CR|CREDIT|RECEIVED|RECD|DEPOSIT|INT\.PD|COLLECTION|REFUND)(?![A-Z0-9])", narr_upper):
        return 0.0, val, True
    return val, 0.0, True


def extract_instrument_no(narration: str, explicit_ref: str = "") -> str:
    """Extract cheque/UTR/UPI reference number."""
    ref = explicit_ref.strip()
    if ref and ref not in ("-", "--", "0"):
        return ref
    m = re.search(r"\b(\d{10,16})\b", narration)
    if m:
        return m.group(1)
    m_chq = re.search(r"\b(?:CHQ|CHEQUE|REF)\s*[:#/-]?\s*(\d{5,12})\b", narration, re.I)
    return m_chq.group(1) if m_chq else ""


NOISE_SEGMENTS = {
    "UPI", "NEFT", "RTGS", "IMPS", "ACH", "MB", "IB", "NB", "PCD", "POS", "ECOM",
    "P2A", "P2P", "P2M", "MOB", "TPFT", "MBBPAY", "MBP", "CLG", "INB", "MMT",
    "INF", "INFT", "GIB", "BIL", "VSI", "VPS", "IPS", "DR", "CR", "NACH", "CMS",
    "KKBK", "KKBKTRANS", "KKBKTRANSFER", "HDFC", "SBIN", "SBI", "ICIC", "ICICIB",
    "UTIB", "AXIS", "PUNB", "BARB", "CNRB", "YESB", "IDFB", "INDB", "UBIN",
    "PPIW", "AIRP", "PYTM", "TRANS", "SENT NEFT", "SENT RTGS", "SENT IMPS",
    "RECD IMPS", "RECD", "PAY VIA RAZO", "PAY VIA RAZORPAY", "PAIDVIAKOTAKAPP",
    "PAIDVIAKOTAKA", "PAYMENT", "ADVANCE", "SALARY", "BILLS", "OTHERS",
}

BANK_NAME_RE = re.compile(
    r"^(?:ICICI|HDFC|STATE|UNION|AXIS|KOTAK(?:\s+MAHINDRA)?|CANARA|PUNJAB|BARODA|"
    r"BANK\s+OF\s+(?:INDIA|BARODA|AMERICA)|STATE\s+BANK\s+OF\s+INDIA|"
    r"UNION\s+BANK\s+OF\s+INDIA|SOUTH\s+INDIAN\s+BANK|ALLAHABAD\s+BANK|"
    r"DEUTSCHE|STANDARD|HSBC|INDIAN)\s*(?:B(?:A(?:NK)?)?|C|LIMITED|LTD)*$"
)


def _is_noise_segment(raw_upper: str) -> bool:
    if not raw_upper or len(raw_upper) < 2:
        return True
    if raw_upper in NOISE_SEGMENTS:
        return True
    compact = re.sub(r"\s+", "", raw_upper)
    if compact in NOISE_SEGMENTS:
        return True
    if "@" in raw_upper or re.fullmatch(r"[\d\s:.,/-]+", raw_upper):
        return True
    # Masked or full IFSC / bank codes (including wrapped spaces like 'ABCD0000000')
    if re.fullmatch(r"[A-Z]{4}[X0][A-Z0-9]{2,}", compact):
        return True
    # Masked account ids & bank ref ids (e.g. X000000, IN00000000000000, UTIB00)
    if re.fullmatch(r"(?:X|IN|SL|UTIB|HDFC|SBIN|ICIC)\d{2,}", compact):
        return True
    # Truncated/full bank names (e.g. ICICI B, Deutsche B, Standard C, BANK OF BARODA)
    if BANK_NAME_RE.fullmatch(raw_upper) or re.fullmatch(
        r"(?:HDFCBANK|ICICIBANK|STATEBANKOFINDIA|CANARABANK|BANKOFBARODA|UNIONBANKOFINDIA|"
        r"SOUTHINDIANBANK|ALLAHABADBANK)(?:LTD|LIMITED)?",
        compact,
    ):
        return True
    if "UPI COLLECTION" in raw_upper or "CBS PAYABLE" in raw_upper:
        return True
    return False


def _clean_party_fragment(fragment: str) -> str:
    text = re.sub(r"\s+", " ", fragment).strip()
    text = re.sub(r"^(?:SENT|RECD)?IMPS\s*\d+\s*", "", text, flags=re.I)
    text = re.sub(
        r"^(?:NEFT|RTGS|IMPS|UPI|ACH|MB|IB|NB|POS|CLG|MMT|INF)\b[\s:/-]*",
        "",
        text,
        flags=re.I,
    )
    text = re.sub(
        r"^(?:RECEIVED\s+FROM|PAID\s+TO|SENT\s+TO|SENT\s+(?:NEFT|RTGS|IMPS)|RECD\s+IMPS|"
        r"DR\s+PG|CTY\s+CP|FROM|TO|BY|DR|CR)\s+",
        "",
        text,
        flags=re.I,
    )
    # Strip Ref#..., XX 0000, embedded UTR/reference codes (e.g. HDFC000000000000) and long digits
    text = re.sub(r"\bRef#[A-Z0-9]+\b", "", text, flags=re.I)
    text = re.sub(r"\bXX\s*\d{3,6}\b", "", text, flags=re.I)
    text = re.sub(r"\b[A-Z]{2,6}\d{5,}\b", "", text, flags=re.I)
    text = re.sub(r"\b\d{4,}\b", "", text)
    text = re.sub(r"\s+(?:SI|UPI|TRANS|PAIDVIAKOTAKAPP|PAIDVIAKOTAKA)\s*$", "", text, flags=re.I)
    return re.sub(r"\s+", " ", text).strip(" /-:.")


def _format_party_display(name: str) -> str:
    if "." in name and " " not in name:
        return name.lower()
    return name.title()


def extract_counterparty(
    narration: str, aliases: Optional[dict[str, str]] = None
) -> str:
    """Extract a clean company/person name from bank narrations without reference numbers."""
    text = re.sub(r"\s+", " ", narration).strip()
    upper = text.upper()

    # 1. Explicit user alias map (for bank-truncated names like ACME -> Acme Traders)
    if aliases:
        for key in sorted(aliases.keys(), key=len, reverse=True):
            k_clean = key.strip()
            if k_clean and k_clean.upper() in upper and aliases[key].strip():
                return aliases[key].strip()

    # 2. Delimited bank narrations (UPI/..., PCD/..., SentIMPS.../..., MB: Sent NEFT/...)
    if any(sep in text for sep in ("/", "-", ":")):
        parts = [p.strip() for p in re.split(r"[/\-:]", text) if p.strip()]
        for part in parts:
            if _is_noise_segment(part.upper()):
                continue
            cleaned = _clean_party_fragment(part)
            if not _is_noise_segment(cleaned.upper()):
                return _format_party_display(cleaned)

    # 3. Space-delimited narrations (e.g. NEFT BANK00000000000 ACME TRADERS)
    cleaned_line = _clean_party_fragment(text)
    if cleaned_line and not _is_noise_segment(cleaned_line.upper()):
        return _format_party_display(cleaned_line[:45].strip())

    fallback = re.sub(r"\b\d{4,}\b", "", text)
    fallback = re.sub(r"[/\-:]+", " ", fallback)
    fallback = re.sub(r"\s+", " ", fallback).strip()[:45].strip()
    return fallback.title() if fallback else "Unknown Party"


def _find_col_idx(headers: list[str], candidates: tuple[str, ...]) -> Optional[int]:
    lowered = [re.sub(r"\s+", " ", str(h or "")).lower().strip() for h in headers]
    for cand in candidates:
        for idx, col in enumerate(lowered):
            if cand in col:
                return idx
    return None


def _detect_columns(headers: list[str]) -> Optional[dict[str, Optional[int]]]:
    date_i = _find_col_idx(headers, ("txn date", "transaction date", "value date", "date"))
    narr_i = _find_col_idx(headers, ("narration", "particulars", "description", "remarks", "details"))
    debit_i = _find_col_idx(headers, ("debit", "withdrawal", "dr amt", "paid"))
    credit_i = _find_col_idx(headers, ("credit", "deposit", "cr amt", "received"))
    amt_i = _find_col_idx(headers, ("amount", "txn amt"))
    drcr_i = _find_col_idx(headers, ("dr/cr", "dr / cr", "type", "cr/dr"))
    bal_i = _find_col_idx(headers, ("balance", "closing"))
    ref_i = _find_col_idx(headers, ("chq", "cheque", "ref", "utr", "instrument"))

    if debit_i is not None and credit_i is not None and debit_i == credit_i:
        if drcr_i is None:
            drcr_i = debit_i
        debit_i = None
        credit_i = None

    if date_i is None or narr_i is None:
        return None
    if debit_i is None and credit_i is None and amt_i is None:
        return None
    return {
        "date": date_i,
        "narr": narr_i,
        "debit": debit_i,
        "credit": credit_i,
        "amt": amt_i,
        "drcr": drcr_i,
        "bal": bal_i,
        "ref": ref_i,
    }


SUMMARY_SKIP_WORDS = (
    "OPENING BALANCE",
    "CLOSING BALANCE",
    "TRANSACTION TOTAL",
    "ACCOUNT SUMMARY",
    "END OF STATEMENT",
    "COMMONLY USED NARRATIONS",
    "LEGENDS",
    "STATEMENT OF ACCOUNT",
    "CUSTOMER NAME",
    "YOUR BRANCH DETAILS",
    "PRIMARY HOLDER",
    "NOMINEE DETAILS",
    "TRANSACTION DETAILS FOR YOUR ACCOUNT",
)


def _rows_to_transactions(table_rows: list[list[object]]) -> list[RawTransaction]:
    """Convert raw 2D grid rows (from CSV, Excel, or PDF tables) to RawTransaction list."""
    col_map: Optional[dict[str, Optional[int]]] = None
    txns: list[RawTransaction] = []
    reached_summary = False

    for row in table_rows:
        cells = [str(c).strip() if c is not None else "" for c in row]
        if not any(cells):
            continue

        row_upper = " ".join(cells).upper()
        if any(marker in row_upper for marker in ("ACCOUNT SUMMARY", "END OF STATEMENT", "COMMONLY USED NARRATIONS", "LEGENDS USED")):
            reached_summary = True
            continue
        if reached_summary:
            # Skip non-transaction legend/summary rows after statement table ends,
            # unless a valid dated transaction row appears (e.g. Axis legends block on page 3 before rows? No, check date).
            pass

        if col_map is None:
            detected = _detect_columns(cells)
            if detected is not None:
                col_map = detected
                continue
            # Headerless 7-column bank tables (e.g. SBI): [TxnDate, ValueDate, Desc, Ref, Debit, Credit, Balance]
            if (
                len(cells) >= 7
                and parse_date_obj(cells[0]) is not None
                and parse_date_obj(cells[1]) is not None
                and (cells[4] in ("-", "") or parse_amount(cells[4]) > 0)
                and (cells[5] in ("-", "") or parse_amount(cells[5]) > 0)
                and parse_amount(cells[6]) > 0
            ):
                col_map = {
                    "date": 0,
                    "narr": 2,
                    "ref": 3,
                    "debit": 4,
                    "credit": 5,
                    "bal": 6,
                    "amt": None,
                    "drcr": None,
                }
            else:
                continue

        # Skip repeated table headers on multi-page PDFs
        if _detect_columns(cells) is not None:
            reached_summary = False
            continue

        raw_date = cells[col_map["date"]] if col_map["date"] < len(cells) else ""
        txn_date = parse_date_obj(raw_date)
        raw_narr = cells[col_map["narr"]] if col_map["narr"] < len(cells) else ""

        if txn_date is None:
            narr_upper = raw_narr.upper()
            has_nums = any(
                parse_amount(cells[col_map[k]]) > 0
                for k in ("debit", "credit", "amt", "bal")
                if col_map[k] is not None and col_map[k] < len(cells)
            )
            if (
                not reached_summary
                and not has_nums
                and txns
                and raw_narr
                and not any(w in narr_upper for w in SUMMARY_SKIP_WORDS)
            ):
                txns[-1].narration = f"{txns[-1].narration} {raw_narr}".strip()
            continue

        reached_summary = False

        debit = 0.0
        credit = 0.0
        direction_guessed = False
        bal: Optional[float] = None
        if col_map["bal"] is not None and col_map["bal"] < len(cells) and cells[col_map["bal"]]:
            bal = parse_signed_balance(cells[col_map["bal"]])

        if col_map["debit"] is not None or col_map["credit"] is not None:
            if col_map["debit"] is not None and col_map["debit"] < len(cells):
                debit = parse_amount(cells[col_map["debit"]])
            if col_map["credit"] is not None and col_map["credit"] < len(cells):
                credit = parse_amount(cells[col_map["credit"]])
        elif col_map["amt"] is not None and col_map["amt"] < len(cells):
            raw_amt = cells[col_map["amt"]]
            val = parse_amount(raw_amt)
            drcr = ""
            if col_map["drcr"] is not None and col_map["drcr"] < len(cells):
                drcr = cells[col_map["drcr"]].upper()
            elif "(CR)" in raw_amt.upper() or raw_amt.upper().endswith("CR"):
                drcr = "CR"
            elif "(DR)" in raw_amt.upper() or raw_amt.upper().endswith("DR"):
                drcr = "DR"
            elif raw_amt.strip().startswith("-"):
                drcr = "DR"
            prev_bal = txns[-1].balance if txns else None
            debit, credit, direction_guessed = _infer_direction_from_text_or_balance(
                val, drcr, raw_narr.upper(), bal, prev_bal
            )

        if debit == 0.0 and credit == 0.0:
            continue

        ref = ""
        if col_map["ref"] is not None and col_map["ref"] < len(cells):
            ref = cells[col_map["ref"]]

        txns.append(
            RawTransaction(
                txn_date=txn_date,
                narration=re.sub(r"\s+", " ", raw_narr).strip(),
                debit=debit,
                credit=credit,
                balance=bal,
                instrument_no=extract_instrument_no(raw_narr, ref),
                direction_guessed=direction_guessed,
            )
        )
    return _ensure_chronological_order(txns)


def _ensure_chronological_order(txns: list[RawTransaction]) -> list[RawTransaction]:
    """Ensure transactions are ordered oldest-first for running-balance and voucher numbering."""
    if len(txns) < 2:
        return txns
    if txns[0].txn_date > txns[-1].txn_date:
        return list(reversed(txns))
    if txns[0].txn_date == txns[-1].txn_date:
        fwd_ok = _verify_balances(txns, "fwd")[0].startswith("[PASS]")
        if not fwd_ok:
            rev = list(reversed(txns))
            if _verify_balances(rev, "rev")[0].startswith("[PASS]"):
                return rev
    return txns


def _parse_pdf_text_fallback(doc: pymupdf.Document) -> list[RawTransaction]:
    """Parse PDF bank statements when table borders aren't detected (supports multi-line rows)."""
    blocks: list[tuple[date, str]] = []
    skip_words = (
        "PAGE ", "STATEMENT OF ACCOUNT", "STATEMENT TYPE", "OPENING BALANCE",
        "CLOSING BALANCE", "CUSTOMER NAME", "YOUR BRANCH DETAILS", "PRIMARY HOLDER",
        "TRANSACTION DETAILS FOR YOUR ACCOUNT", "NOMINEE DETAILS",
    )
    for page in doc:
        for raw_line in page.get_text("text").splitlines():
            line = raw_line.strip()
            if not line:
                continue
            m = DATE_LINE_RE.match(line)
            if m:
                txn_date = parse_date_obj(m.group(1))
                if txn_date is not None:
                    blocks.append((txn_date, (m.group(2) or "").strip()))
                    continue
            if blocks and not any(sw in line.upper() for sw in skip_words):
                prev_date, prev_text = blocks[-1]
                blocks[-1] = (prev_date, f"{prev_text} {line}".strip())

    if len(blocks) >= 2 and blocks[0][0] > blocks[-1][0]:
        blocks.reverse()

    txns: list[RawTransaction] = []
    for txn_date, rest in blocks:
        # Strip optional repeated Value Date at start of rest (e.g. YES Bank: '2026-11-26 ...')
        rest = re.sub(r"^(?:\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})\s+", "", rest)
        amounts = list(AMOUNT_TOKEN_RE.finditer(rest))
        if not amounts:
            continue

        bal: Optional[float] = None
        if len(amounts) >= 2:
            bal_raw = amounts[-1].group(0)
            if amounts[-1].start() > 0 and rest[amounts[-1].start() - 1] in ("-", "("):
                bal_raw = rest[amounts[-1].start() - 1] + bal_raw
            bal = parse_signed_balance(bal_raw)
            amt_match = amounts[-2]
            narr_end = amt_match.start()
        else:
            amt_match = amounts[0]
            narr_end = amt_match.start()

        val = parse_amount(amt_match.group(1))
        marker = (amt_match.group(2) or "").upper()
        prev_bal = txns[-1].balance if txns else None
        debit, credit, direction_guessed = _infer_direction_from_text_or_balance(
            val, marker, rest[:narr_end].upper(), bal, prev_bal
        )

        narr = re.sub(r"\s+", " ", rest[:narr_end]).strip()
        txns.append(
            RawTransaction(
                txn_date=txn_date,
                narration=narr,
                debit=debit,
                credit=credit,
                balance=bal,
                instrument_no=extract_instrument_no(narr),
                direction_guessed=direction_guessed,
            )
        )
    return _ensure_chronological_order(txns)


def _extract_pdf_table_txns(doc: pymupdf.Document, strict: bool = False) -> list[RawTransaction]:
    """Extract transactions from PDF tables using either default or strict line detection."""
    grid: list[list[object]] = []
    kwargs = {"vertical_strategy": "lines_strict", "horizontal_strategy": "lines_strict"} if strict else {}
    for page in doc:
        for table in page.find_tables(**kwargs).tables:
            grid.extend(table.extract())
    return _rows_to_transactions(grid)


def _pdf_candidate_score(txns: list[RawTransaction]) -> tuple[int, int, int, int]:
    """Rank extracted PDF transaction lists, preferring balance-verified, zero-break, and fuller extracts."""
    if not txns:
        return (0, 0, 0, 0)
    status, _, _ = _verify_balances(txns, "check")
    breaks = _verify_running_balance(txns)
    bal_count = sum(1 for t in txns if t.balance is not None)
    return (1 if status.startswith("[PASS]") else 0, -len(breaks), len(txns), bal_count)


def _extract_pdf_word_columns(doc: pymupdf.Document) -> list[RawTransaction]:
    """Fallback for borderless/merged-row PDF tables (e.g. HDFC) using header X-boundaries + words."""
    col_bounds: Optional[list[tuple[float, float]]] = None
    header_cells: Optional[list[str]] = None
    grid: list[list[object]] = []

    for page in doc:
        page_header_y = 0.0
        for table in page.find_tables().tables:
            extracted = table.extract()
            if not extracted:
                continue
            first_row = [str(c).strip() if c is not None else "" for c in extracted[0]]
            if _detect_columns(first_row) is not None and table.rows:
                row_cells = table.rows[0].cells
                bounds: list[tuple[float, float]] = []
                max_y1 = 0.0
                for idx, cell in enumerate(row_cells):
                    if cell is not None:
                        bounds.append((float(cell[0]), float(cell[2])))
                        max_y1 = max(max_y1, float(cell[3]))
                    elif idx < len(table.cols):
                        col_box = table.cols[idx].bbox
                        bounds.append((float(col_box[0]), float(col_box[2])))
                    else:
                        bounds.append((0.0, 0.0))
                if len(bounds) == len(first_row):
                    col_bounds = bounds
                    header_cells = first_row
                    page_header_y = max_y1
                    if not grid:
                        grid.append(header_cells)
                    break

        if not col_bounds or not header_cells:
            continue

        words = page.get_text("words")
        if not words:
            continue
        # Sort by top y0, then x0; group into horizontal lines
        filtered = [w for w in words if w[1] > page_header_y + 1.0]
        filtered.sort(key=lambda w: (round(w[1], 1), w[0]))
        lines: list[list[tuple[float, float, str]]] = []
        for w in filtered:
            x0, y0, x1, _, text = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4])
            if not lines or abs(y0 - lines[-1][0][1]) > 3.0:
                lines.append([(x0, y0, x1, text)])
            else:
                lines[-1].append((x0, y0, x1, text))

        for line_words in lines:
            line_words.sort(key=lambda item: item[0])
            line_text = " ".join(item[3] for item in line_words).upper()
            if any(m in line_text for m in ("STATEMENT SUMMARY", "END OF STATEMENT", "GENERATED ON")):
                break
            row_vals = [""] * len(col_bounds)
            for x0, _, x1, text in line_words:
                x_mid = (x0 + x1) / 2.0
                matched_idx = None
                for ci, (bx0, bx1) in enumerate(col_bounds):
                    if bx0 - 2.0 <= x_mid <= bx1 + 2.0:
                        matched_idx = ci
                        break
                if matched_idx is None:
                    matched_idx = min(
                        range(len(col_bounds)),
                        key=lambda ci: abs(x_mid - (col_bounds[ci][0] + col_bounds[ci][1]) / 2.0),
                    )
                row_vals[matched_idx] = f"{row_vals[matched_idx]} {text}".strip()
            if any(row_vals):
                grid.append(row_vals)

    return _rows_to_transactions(grid) if grid else []


_READ_STMT_CACHE: OrderedDict[tuple[str, str], list[RawTransaction]] = OrderedDict()
_READ_STMT_CACHE_MAX = 12


def _read_csv_grid(input_path: Path) -> list[list[object]]:
    """Read CSV with encoding fallback (UTF-8-sig/UTF-8/CP1252/Latin-1) and delimiter sniffing."""
    raw_bytes = input_path.read_bytes()
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8-sig", errors="replace")
    sample = text[:4096]
    delimiter = ","
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        delimiter = dialect.delimiter
    except csv.Error:
        pass
    return list(csv.reader(io.StringIO(text), delimiter=delimiter))


def read_statement(input_path: Path, pdf_password: Optional[str] = None) -> list[RawTransaction]:
    """Load transactions from .csv, .xlsx, or .pdf bank statement (LRU-cached by file SHA256)."""
    ext = input_path.suffix.lower()
    if ext not in (".csv", ".xlsx", ".xlsm", ".pdf"):
        raise ValueError(f"Unsupported file type '{ext}'. Use PDF, Excel (.xlsx), or CSV.")

    file_hash = hashlib.sha256(input_path.read_bytes()).hexdigest()
    cache_key = (file_hash, pdf_password or "")
    cached = _READ_STMT_CACHE.get(cache_key)
    if cached is not None:
        _READ_STMT_CACHE.move_to_end(cache_key)
        return [replace(t) for t in cached]

    result: list[RawTransaction] = []
    if ext == ".csv":
        grid = _read_csv_grid(input_path)
        result = _rows_to_transactions(grid)
    elif ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(input_path, data_only=True)
        try:
            for sheet in wb.worksheets:
                grid = [list(row) for row in sheet.iter_rows(values_only=True)]
                txns = _rows_to_transactions(grid)
                if txns:
                    result = txns
                    break
        finally:
            wb.close()
    elif ext == ".pdf":
        with pymupdf.open(input_path) as doc:
            if doc.needs_pass:
                if not pdf_password:
                    raise ValueError("PDF_PASSWORD_REQUIRED: This PDF is password-protected. Enter the password to unlock it.")
                if not doc.authenticate(pdf_password):
                    raise ValueError("PDF_PASSWORD_INVALID: Incorrect PDF password. Please check and try again.")
            candidates: list[list[RawTransaction]] = []
            for extractor in (
                lambda: _extract_pdf_table_txns(doc, strict=False),
                lambda: _extract_pdf_table_txns(doc, strict=True),
                lambda: _extract_pdf_word_columns(doc),
                lambda: _parse_pdf_text_fallback(doc),
            ):
                cand = extractor()
                if _pdf_candidate_score(cand)[0] == 1:
                    result = cand
                    break
                candidates.append(cand)
            else:
                result = max(candidates, key=_pdf_candidate_score)

    _READ_STMT_CACHE[cache_key] = [replace(t) for t in result]
    while len(_READ_STMT_CACHE) > _READ_STMT_CACHE_MAX:
        _READ_STMT_CACHE.popitem(last=False)
    return result


def _extract_masters_from_grid(grid: list[list[object]]) -> list[str]:
    """Extract unique Busy ledger names from a List of Accounts sheet grid, ignoring balances."""
    header_row_idx: Optional[int] = None
    name_col_idx: int = 0
    header_aliases = {"name", "account name", "ledger name", "acc_name"}
    for idx, row in enumerate(grid[:20]):
        cells = [str(c).strip().lower() for c in row]
        for col_i, cell_val in enumerate(cells):
            if cell_val in header_aliases:
                header_row_idx = idx
                name_col_idx = col_i
                break
        if header_row_idx is not None:
            break

    start_row = (header_row_idx + 1) if header_row_idx is not None else 0
    skip_exact = {"total", "grand total", "list of accounts", "name", "alias", "parent group"}
    masters: list[str] = []
    seen: set[str] = set()
    for row in grid[start_row:]:
        if name_col_idx >= len(row):
            continue
        raw_val = row[name_col_idx]
        if raw_val is None:
            continue
        name = str(raw_val).strip()
        if not name:
            continue
        low = name.lower()
        if low in skip_exact:
            continue
        # Ignore pure numeric strings (e.g. stray figure columns)
        if re.fullmatch(r"[-+]?[\d,]+(?:\.\d+)?", name):
            continue
        if name not in seen:
            seen.add(name)
            masters.append(name)
    return masters


def parse_account_masters_file(raw_bytes: bytes, filename: str) -> list[str]:
    """Parse Busy List of Accounts (.xlsx, .xlsm, .csv) and return unique ledger names only."""
    ext = Path(filename).suffix.lower()
    grid: list[list[object]] = []
    if ext == ".csv":
        text = None
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                text = raw_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError("Unable to decode CSV file encoding.")
        grid = list(csv.reader(io.StringIO(text)))
    elif ext in {".xlsx", ".xlsm"}:
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
        try:
            ws = wb.active
            for row in ws.iter_rows(values_only=True):
                grid.append(list(row))
        finally:
            wb.close()
    else:
        raise ValueError(f"Unsupported master file '{ext}'. Export Busy List of Accounts as .xlsx or .csv.")

    masters = _extract_masters_from_grid(grid)
    if not masters:
        raise ValueError("No ledger names found in the uploaded file. Ensure the 'Name' column has accounts.")
    return masters


def detect_transaction_mode(narration: str) -> str:
    """Infer payment/receipt mode from bank narration."""
    upper = (narration or "").upper()
    if "UPI" in upper:
        return "UPI"
    if "IMPS" in upper:
        return "IMPS"
    if "NEFT" in upper:
        return "NEFT"
    if "RTGS" in upper:
        return "RTGS"
    if any(k in upper for k in ("ATW", "ATM", "CASH", "CDM")):
        return "Cash / ATM"
    if any(k in upper for k in ("PCD", "POS", "DEBIT CARD", "CREDIT CARD")):
        return "Card / POS"
    if any(k in upper for k in ("CHRG", "CHARGE", "FEE", "GST", "SMS")):
        return "Bank Charges"
    if any(k in upper for k in ("CLG", "CHQ", "CHEQUE")):
        return "Cheque / Clearing"
    return "Transfer"


def classify_transaction_detailed(
    narration: str,
    debit: float,
    credit: float,
    ledgers: dict[str, str],
    party_accounts: Optional[list[dict[str, str]]] = None,
) -> tuple[str, str, str, str]:
    """Return (voucher_type, target_ledger, reason, confidence) using company rules."""
    upper = narration.upper()

    for kw, pat in _FAILED_PATTERNS:
        if pat.search(upper):
            vtype = "Payment" if debit > 0 else "Receipt"
            conf = "medium" if kw in AMBIGUOUS_CLASSIFICATION_KEYWORDS else "high"
            return vtype, ledgers["failed"], f"Failed / reversal keyword ({kw})", conf

    for kw, pat in _CONTRA_CASH_PATTERNS:
        if pat.search(upper):
            conf = "medium" if kw in AMBIGUOUS_CLASSIFICATION_KEYWORDS else "high"
            return "Contra", ledgers["cash"], f"Cash / ATM contra rule ({kw})", conf

    for kw, pat in _CONTRA_TRANSFER_PATTERNS:
        if pat.search(upper):
            return "Contra", ledgers["suspense"], "Internal transfer contra rule", "medium"

    vtype = "Payment" if debit > 0 else "Receipt"
    for kw_patterns, ledger_key in _BANK_RULE_PATTERNS:
        matched = next((kw for kw, pat in kw_patterns if pat.search(upper)), None)
        if matched:
            resolved = ledgers.get(ledger_key)
            if not resolved and ledger_key == "bank_interest":
                resolved = ledgers.get("interest")
            if not resolved:
                resolved = {"gst": "GST Paid", "tds": "TDS Paid", "bank_interest": "Bank Interest"}.get(
                    ledger_key, ledgers.get("suspense", "Suspense")
                )
            return vtype, resolved, f"Bank entry rule ({matched})", "high"

    for rule in party_accounts or []:
        kw = str(rule.get("keyword", "")).strip().upper()
        acc = str(rule.get("account_name", "")).strip()
        if kw and acc and kw in upper:
            return vtype, acc, f"Frequent account ({kw})", "high"

    return vtype, ledgers["suspense"], "No matching rule (Suspense)", "low"


def classify_transaction(
    narration: str,
    debit: float,
    credit: float,
    ledgers: dict[str, str],
    party_accounts: Optional[list[dict[str, str]]] = None,
) -> tuple[str, str]:
    """Return (voucher_type, target_ledger) using company-specific ledgers."""
    vtype, target_ledger, _, _ = classify_transaction_detailed(
        narration, debit, credit, ledgers, party_accounts=party_accounts
    )
    return vtype, target_ledger


def build_narration(
    vtype: str,
    narration: str,
    aliases: Optional[dict[str, str]] = None,
    is_withdrawal: bool = True,
) -> str:
    """Format standardized Busy narration."""
    party = extract_counterparty(narration, aliases=aliases)
    if vtype == "Payment":
        return f'Being amount paid to "{party}"'
    if vtype == "Receipt":
        return f'Being amount received from "{party}"'
    return "Being cash withdrawn" if is_withdrawal else "Being cash deposited into bank"


def _verify_running_balance(txns: list[RawTransaction]) -> list[int]:
    """Return 0-based indices in txns where running balance does not reconcile in integer paise."""
    breaks: list[int] = []
    prev_bal_paise: Optional[int] = None
    for idx, t in enumerate(txns):
        if t.balance is None:
            prev_bal_paise = None
            continue
        curr_paise = _to_paise(t.balance)
        if prev_bal_paise is not None:
            expected_paise = prev_bal_paise + _to_paise(t.credit) - _to_paise(t.debit)
            if abs(expected_paise - curr_paise) > 5:
                breaks.append(idx)
        prev_bal_paise = curr_paise
    return breaks


def _verify_balances(txns: list[RawTransaction], label: str) -> tuple[str, Optional[float], Optional[float]]:
    bal_txns = [t for t in txns if t.balance is not None]
    if len(bal_txns) < 2:
        return f"[INFO] {label}: Balance column unavailable for automatic cross-check.", None, None
    first = bal_txns[0]
    last = bal_txns[-1]
    opening_paise = _to_paise(first.balance) - (_to_paise(first.credit) - _to_paise(first.debit))
    closing_paise = _to_paise(last.balance)
    total_dr_paise = sum(_to_paise(t.debit) for t in txns)
    total_cr_paise = sum(_to_paise(t.credit) for t in txns)
    expected_closing_paise = opening_paise + total_cr_paise - total_dr_paise
    diff_paise = abs(expected_closing_paise - closing_paise)
    opening = round(opening_paise / 100.0, 2)
    closing = round(closing_paise / 100.0, 2)
    breaks = _verify_running_balance(txns)
    if diff_paise <= 5 and not breaks:
        return f"[PASS] {label}: Opening {opening:,.2f} -> Closing {closing:,.2f}", opening, closing
    break_note = f"; {len(breaks)} running-balance break(s)" if breaks else ""
    return (
        f"[WARNING] {label}: Expected {expected_closing_paise / 100.0:,.2f}, "
        f"Statement Closing {closing:,.2f} (Diff: {diff_paise / 100.0:,.2f}{break_note})",
        opening,
        closing,
    )


def prepare_vouchers(
    input_path: Path,
    company_name: str,
    bank_ledger: str,
    company_config: Optional[dict] = None,
    busy_format: Optional[dict] = None,
    from_date: Optional[date] = None,
    to_date: Optional[date] = None,
    vch_series: Optional[str] = None,
    use_vch_no: Optional[bool] = None,
    last_vch_no: Optional[dict[str, str]] = None,
    name_aliases: Optional[dict[str, str]] = None,
    ledger_overrides: Optional[dict[str, str]] = None,
    narration_overrides: Optional[dict[str, str]] = None,
    already_entered_indices: Optional[set[int]] = None,
    pdf_password: Optional[str] = None,
    mapping_db_path: Optional[Path] = None,
    busy_before: Optional[float] = None,
) -> dict:
    """Parse statement, filter by date, classify ledgers, and build voucher preview rows."""
    cfg = company_config or DEFAULT_COMPANIES["Sample Company"]
    ledgers = cfg["ledgers"]
    aliases = DEFAULT_NAME_ALIASES if name_aliases is None else name_aliases
    series = vch_series if vch_series is not None else cfg.get("vch_series", "Main")
    numbered = use_vch_no if use_vch_no is not None else cfg.get("use_vch_no", True)
    base_vch_no = dict(cfg.get("last_vch_no", {"Payment": "0", "Receipt": "0", "Contra": "0"}))
    if last_vch_no:
        base_vch_no.update(last_vch_no)

    fmt = busy_format or DEFAULT_BUSY_FORMAT
    date_fmt = fmt.get("date_format", "%d-%m-%Y")
    include_header = fmt.get("include_header", False)
    use_gst = bool(cfg.get("enable_gst", False))
    use_mc = bool(cfg.get("enable_multicurrency", False))
    gst_nature_val = cfg.get("default_gst_nature", "Not Applicable") or "Not Applicable"
    curr_val = cfg.get("currency", "Rs.") or "Rs."
    try:
        conv_rate = float(cfg.get("conversion_rate", 1) or 1)
    except (TypeError, ValueError):
        conv_rate = 1.0
    rate_out: object = int(conv_rate) if conv_rate.is_integer() else round(conv_rate, 6)

    active_cols = []
    for c in fmt.get("columns", []):
        if not c.get("enabled", True):
            continue
        src = c.get("source")
        if src == "gst_nature" and not use_gst:
            continue
        if src in ("currency", "curr_conversion_rate", "amount_dr_main_curr", "amount_cr_main_curr") and not use_mc:
            continue
        active_cols.append(c)
    if not active_cols:
        raise ValueError("No Busy export columns are enabled in format configuration.")

    all_txns = read_statement(input_path, pdf_password=pdf_password)
    if not all_txns:
        raise ValueError(
            "No transactions could be extracted from the file. "
            "Check that it has Date, Narration/Particulars, and Debit/Credit columns."
        )
    if len(all_txns) >= 2 and all_txns[0].txn_date > all_txns[-1].txn_date:
        all_txns.reverse()

    full_balance_msg, opening_bal, closing_bal = _verify_balances(all_txns, "Full Statement")
    all_balance_breaks = _verify_running_balance(all_txns)

    occ_counts: dict[tuple, int] = {}
    indexed_all: list[tuple[int, str, RawTransaction]] = []
    for orig_idx, t in enumerate(all_txns):
        base_k = (t.txn_date.isoformat(), f"{t.debit:.2f}", f"{t.credit:.2f}", t.narration.strip())
        occ = occ_counts.get(base_k, 0)
        occ_counts[base_k] = occ + 1
        tkey = hashlib.sha1(
            f"{base_k[0]}|{base_k[1]}|{base_k[2]}|{base_k[3]}|{occ}".encode("utf-8")
        ).hexdigest()[:16]
        indexed_all.append((orig_idx, tkey, t))

    filtered_indexed = [
        (orig_idx, tkey, t)
        for orig_idx, tkey, t in indexed_all
        if (from_date is None or t.txn_date >= from_date)
        and (to_date is None or t.txn_date <= to_date)
    ]
    if not filtered_indexed:
        raise ValueError("No transactions found within the selected date range.")
    filtered = [t for _, _, t in filtered_indexed]
    filtered_breaks = set(_verify_running_balance(filtered))

    sheets_data: dict[str, list[dict]] = {"Payment": [], "Receipt": [], "Contra": []}
    vch_counts: dict[str, int] = {"Payment": 0, "Receipt": 0, "Contra": 0}
    updated_vch_no: dict[str, str] = {
        vt: str(base_vch_no.get(vt, "0") or "0") for vt in ("Payment", "Receipt", "Contra")
    }
    failed_count = 0
    suspense_count = 0

    from ledger_mapper import MappingEngine

    party_accounts = cfg.get("party_accounts") or []
    master_set = {str(m).strip() for m in (cfg.get("account_masters") or []) if str(m).strip()}
    overrides = {str(k): str(v).strip() for k, v in (ledger_overrides or {}).items() if str(v).strip()}
    narr_ov = {str(k): str(v).strip() for k, v in (narration_overrides or {}).items() if str(v).strip()}
    already_set = {int(i) for i in (already_entered_indices or set())}
    engine = MappingEngine(
        company_name=company_name,
        company_config=cfg,
        name_aliases=aliases,
        **({"db_path": mapping_db_path} if mapping_db_path is not None else {}),
    )

    dup_keys: dict[tuple, list[int]] = {}
    txn_parties: list[str] = []
    for orig_idx, _, t in filtered_indexed:
        party_d = extract_counterparty(t.narration, aliases=aliases)
        txn_parties.append(party_d)
        key = (t.txn_date.isoformat(), round(t.debit, 2), round(t.credit, 2), party_d.lower())
        dup_keys.setdefault(key, []).append(orig_idx)
    duplicate_indices = {i for idxs in dup_keys.values() if len(idxs) > 1 for i in idxs}

    transactions_meta: list[dict] = []
    excluded_count = 0
    excluded_debit_paise = 0
    excluded_credit_paise = 0
    export_debit_paise = 0
    export_credit_paise = 0

    for pos_idx, (txn_idx, txn_key, t) in enumerate(filtered_indexed):
        vtype, base_ledger, base_reason, _ = classify_transaction_detailed(
            t.narration, t.debit, t.credit, ledgers, party_accounts=party_accounts
        )
        party = txn_parties[pos_idx]
        mode = detect_transaction_mode(t.narration)
        suggestion = engine.suggest(
            orig_narration=t.narration,
            party=party,
            debit=t.debit,
            credit=t.credit,
            base_vtype=vtype,
            base_ledger=base_ledger,
            base_reason=base_reason,
        )

        # Auto-apply only high/exact unambiguous suggestions; uncertain/ambiguous stay Suspense until approved
        override_val = overrides.get(str(txn_idx)) or overrides.get(txn_key)
        if override_val:
            target_ledger = override_val
            reason = "Approved manual selection"
            confidence_score = 100
            confidence_status = "Manual Override"
            layer = "Manual"
            ambiguous = False
            in_masters = (not master_set) or (target_ledger in master_set)
        elif suggestion.confidence_score >= 85 and not suggestion.ambiguous and suggestion.in_masters:
            target_ledger = suggestion.suggested_ledger
            reason = suggestion.reason
            confidence_score = suggestion.confidence_score
            confidence_status = suggestion.confidence_status
            layer = suggestion.layer
            ambiguous = False
            in_masters = suggestion.in_masters
        else:
            target_ledger = base_ledger
            reason = suggestion.reason
            confidence_score = suggestion.confidence_score
            confidence_status = suggestion.confidence_status
            layer = suggestion.layer
            ambiguous = suggestion.ambiguous
            in_masters = (not master_set) or (target_ledger in master_set)

        is_entered = txn_idx in already_set
        busy_narr = narr_ov.get(str(txn_idx)) or narr_ov.get(txn_key) or build_narration(
            vtype, t.narration, aliases=aliases, is_withdrawal=(t.debit > 0)
        )

        transactions_meta.append(
            {
                "txn_idx": txn_idx,
                "txn_key": txn_key,
                "date": t.txn_date.strftime(date_fmt),
                "date_iso": t.txn_date.isoformat(),
                "original_narration": t.narration,
                "cleaned_narration": busy_narr,
                "party": party,
                "mode": mode,
                "instrument_no": t.instrument_no,
                "debit": round(t.debit, 2),
                "credit": round(t.credit, 2),
                "balance": round(t.balance, 2) if t.balance is not None else None,
                "direction_guessed": bool(t.direction_guessed),
                "balance_break": pos_idx in filtered_breaks,
                "vtype": vtype,
                "acc_name": target_ledger,
                "suggested_ledger": suggestion.suggested_ledger,
                "suggestion_in_masters": suggestion.in_masters,
                "confidence_score": confidence_score,
                "confidence_status": confidence_status,
                "confidence": confidence_status.lower(),
                "reason": reason,
                "layer": layer,
                "ambiguous": ambiguous,
                "alternatives": suggestion.alternatives,
                "is_duplicate": txn_idx in duplicate_indices,
                "already_entered": is_entered,
                "in_masters": in_masters,
            }
        )

        if is_entered:
            excluded_count += 1
            excluded_debit_paise += _to_paise(t.debit)
            excluded_credit_paise += _to_paise(t.credit)
            continue

        if target_ledger == ledgers["failed"]:
            failed_count += 1
        elif target_ledger == ledgers["suspense"]:
            suspense_count += 1

        export_debit_paise += _to_paise(t.debit)
        export_credit_paise += _to_paise(t.credit)
        amount = round(t.debit if t.debit > 0 else t.credit, 2)

        vch_counts[vtype] += 1
        if numbered:
            vch_no = increment_vch_no(base_vch_no.get(vtype, "0"), vch_counts[vtype])
            updated_vch_no[vtype] = vch_no
        else:
            vch_no = ""

        if vtype == "Payment":
            dr_ledger, cr_ledger = target_ledger, bank_ledger
            row1_editable, row2_editable = True, False
        elif vtype == "Receipt":
            dr_ledger, cr_ledger = bank_ledger, target_ledger
            row1_editable, row2_editable = False, True
        else:
            if t.debit > 0:
                dr_ledger, cr_ledger = target_ledger, bank_ledger
                row1_editable, row2_editable = True, False
            else:
                dr_ledger, cr_ledger = bank_ledger, target_ledger
                row1_editable, row2_editable = False, True

        main_amount = round(amount * conv_rate, 2)
        common = {
            "vch_series": series,
            "date": t.txn_date.strftime(date_fmt),
            "vch_no": vch_no,
            "gst_nature": gst_nature_val,
            "currency": curr_val,
            "curr_conversion_rate": rate_out,
            "long_narration": busy_narr,
            "narration": busy_narr,
            "instrument_no": t.instrument_no,
        }
        # Busy 21 double-entry Body Fields: Row 1 carries Header + Dr, Row 2 carries Cr only (blank opposite leg per Busy sample)
        sheets_data[vtype].append(
            {
                **common,
                "_date_obj": t.txn_date,
                "_txn_idx": txn_idx,
                "_editable_ledger": row1_editable,
                "acc_name": dr_ledger,
                "amount_dr": amount,
                "amount_cr": "",
                "amount_dr_main_curr": main_amount,
                "amount_cr_main_curr": "",
            }
        )
        sheets_data[vtype].append(
            {
                "vch_series": "",
                "date": "",
                "vch_no": "",
                "gst_nature": "",
                "currency": "",
                "curr_conversion_rate": "",
                "long_narration": "",
                "narration": "",
                "instrument_no": "",
                "_txn_idx": txn_idx,
                "_editable_ledger": row2_editable,
                "acc_name": cr_ledger,
                "amount_dr": "",
                "amount_cr": amount,
                "amount_dr_main_curr": "",
                "amount_cr_main_curr": main_amount,
            }
        )

    excluded_debit = round(excluded_debit_paise / 100.0, 2)
    excluded_credit = round(excluded_credit_paise / 100.0, 2)
    export_debit = round(export_debit_paise / 100.0, 2)
    export_credit = round(export_credit_paise / 100.0, 2)
    net_export_effect = round((export_credit_paise - export_debit_paise) / 100.0, 2)

    bal_filtered = [t for t in filtered if t.balance is not None]
    period_opening = (
        round((_to_paise(bal_filtered[0].balance) - (_to_paise(bal_filtered[0].credit) - _to_paise(bal_filtered[0].debit))) / 100.0, 2)
        if bal_filtered
        else None
    )
    period_closing = round(_to_paise(bal_filtered[-1].balance) / 100.0, 2) if bal_filtered else None
    expected_busy_closing = (
        round((_to_paise(busy_before) + (export_credit_paise - export_debit_paise)) / 100.0, 2)
        if busy_before is not None
        else None
    )
    busy_closing_diff = (
        round((_to_paise(period_closing) - _to_paise(expected_busy_closing)) / 100.0, 2)
        if (expected_busy_closing is not None and period_closing is not None)
        else None
    )
    direction_guessed_count = sum(1 for t in filtered if t.direction_guessed)

    return {
        "company_name": company_name,
        "bank_ledger": bank_ledger,
        "vch_series": series,
        "use_vch_no": numbered,
        "active_cols": active_cols,
        "include_header": include_header,
        "sheets_data": sheets_data,
        "vch_counts": vch_counts,
        "updated_last_vch_no": updated_vch_no,
        "total_parsed": len(all_txns),
        "exported_count": len(filtered) - excluded_count,
        "excluded_count": excluded_count,
        "excluded_debit": excluded_debit,
        "excluded_credit": excluded_credit,
        "export_debit": export_debit,
        "export_credit": export_credit,
        "net_export_effect": net_export_effect,
        "duplicate_count": len(duplicate_indices),
        "exported_txn_keys": [m["txn_key"] for m in transactions_meta if not m["already_entered"]],
        "transactions": transactions_meta,
        "failed_count": failed_count,
        "suspense_count": suspense_count,
        "total_debit": round(sum(_to_paise(t.debit) for t in filtered) / 100.0, 2),
        "total_credit": round(sum(_to_paise(t.credit) for t in filtered) / 100.0, 2),
        "opening_balance": opening_bal,
        "closing_balance": closing_bal,
        "period_opening": period_opening,
        "period_closing": period_closing,
        "busy_before": round(busy_before, 2) if busy_before is not None else None,
        "expected_busy_closing": expected_busy_closing,
        "busy_closing_diff": busy_closing_diff,
        "balance_status": full_balance_msg,
        "balance_breaks_count": len(all_balance_breaks),
        "balance_breaks": all_balance_breaks,
        "direction_guessed_count": direction_guessed_count,
        "min_date": all_txns[0].txn_date.strftime("%d-%m-%Y"),
        "max_date": all_txns[-1].txn_date.strftime("%d-%m-%Y"),
        "min_iso": all_txns[0].txn_date.strftime("%Y-%m-%d"),
        "max_iso": all_txns[-1].txn_date.strftime("%Y-%m-%d"),
        "from_date": from_date.strftime("%d-%m-%Y") if from_date else "",
        "to_date": to_date.strftime("%d-%m-%Y") if to_date else "",
    }


def _write_voucher_sheet(
    wb: openpyxl.Workbook,
    title: str,
    rows: list[dict],
    active_cols: list[dict],
    include_header: bool,
    date_format: str = "%d-%m-%Y",
) -> None:
    """Populate a Busy Excel worksheet with configured A-M columns."""
    excel_date_fmt = {
        "%d-%m-%Y": "dd-mm-yyyy",
        "%d/%m/%Y": "dd/mm/yyyy",
        "%Y-%m-%d": "yyyy-mm-dd",
    }.get(date_format, "dd-mm-yyyy")

    ws = wb.create_sheet(title=title)
    if include_header:
        ws.append([c["header"] for c in active_cols])
        for cell in ws[1]:
            cell.font = Font(bold=True)

    for idx, row_dict in enumerate(rows):
        is_voucher_head = idx % 2 == 0
        row_vals = []
        date_col_indices: list[int] = []
        for col_idx, c in enumerate(active_cols, start=1):
            if c["source"] == "date" and is_voucher_head and row_dict.get("_date_obj"):
                val = row_dict["_date_obj"]
                date_col_indices.append(col_idx)
            else:
                val = row_dict.get(c["source"], "")
                if is_voucher_head and val == "" and c.get("default"):
                    val = c["default"]
            row_vals.append(val)
        ws.append(row_vals)
        for col_idx in date_col_indices:
            ws.cell(ws.max_row, col_idx).number_format = excel_date_fmt

    for col_idx, col_cfg in enumerate(active_cols, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        max_len = max(
            [len(str(col_cfg["header"]))]
            + [len(str(ws.cell(r, col_idx).value or "")) for r in range(1, ws.max_row + 1)]
        )
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)


def convert_statement(
    input_path: Path,
    output_path: Path,
    company_name: str,
    bank_ledger: str,
    company_config: Optional[dict] = None,
    busy_format: Optional[dict] = None,
    from_date: Optional[date] = None,
    to_date: Optional[date] = None,
    vch_series: Optional[str] = None,
    use_vch_no: Optional[bool] = None,
    last_vch_no: Optional[dict[str, str]] = None,
    name_aliases: Optional[dict[str, str]] = None,
    voucher_types: Optional[tuple[str, ...]] = None,
    ledger_overrides: Optional[dict[str, str]] = None,
    narration_overrides: Optional[dict[str, str]] = None,
    already_entered_indices: Optional[set[int]] = None,
    pdf_password: Optional[str] = None,
    mapping_db_path: Optional[Path] = None,
) -> ConversionResult:
    """Parse statement, filter by date, classify ledgers, and export Busy .xlsx."""
    cfg = company_config or DEFAULT_COMPANIES["Sample Company"]
    base_vch_no = dict(cfg.get("last_vch_no", {"Payment": "0", "Receipt": "0", "Contra": "0"}))
    if last_vch_no:
        base_vch_no.update(last_vch_no)

    prep = prepare_vouchers(
        input_path=input_path,
        company_name=company_name,
        bank_ledger=bank_ledger,
        company_config=company_config,
        busy_format=busy_format,
        from_date=from_date,
        to_date=to_date,
        vch_series=vch_series,
        use_vch_no=use_vch_no,
        last_vch_no=last_vch_no,
        name_aliases=name_aliases,
        ledger_overrides=ledger_overrides,
        narration_overrides=narration_overrides,
        already_entered_indices=already_entered_indices,
        pdf_password=pdf_password,
        mapping_db_path=mapping_db_path,
    )
    sheets_data = prep["sheets_data"]
    active_cols = prep["active_cols"]
    vch_counts = prep["vch_counts"]
    target_types = voucher_types or ("Payment", "Receipt", "Contra")

    updated_vch_no = {
        vt: (
            prep["updated_last_vch_no"][vt]
            if vt in target_types
            else str(base_vch_no.get(vt, "0") or "0")
        )
        for vt in ("Payment", "Receipt", "Contra")
    }
    total_dr = prep["total_debit"]
    total_cr = prep["total_credit"]
    full_balance_msg = prep["balance_status"]

    wb = openpyxl.Workbook()
    default_sheet = wb.active

    for vtype in target_types:
        _write_voucher_sheet(
            wb,
            vtype,
            sheets_data[vtype],
            active_cols,
            prep["include_header"],
            date_format=(busy_format or DEFAULT_BUSY_FORMAT).get("date_format", "%d-%m-%Y"),
        )

    wb.remove(default_sheet)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

    range_str = (
        f"{from_date.strftime('%d-%m-%Y') if from_date else 'Start'} to "
        f"{to_date.strftime('%d-%m-%Y') if to_date else 'End'}"
    )
    vch_info = (
        f"Yes (End No -> P:{updated_vch_no['Payment']}, R:{updated_vch_no['Receipt']}, C:{updated_vch_no['Contra']})"
        if prep["use_vch_no"]
        else "Blank (Auto/No Vch No)"
    )
    report_lines = [
        f"Company:        {company_name} (VCH_SERIES: {prep['vch_series']})",
        f"Bank Ledger:    {bank_ledger}",
        f"VCH/BILL_NO:    {vch_info}",
        f"Date Filter:    {range_str}",
        f"Extracted Rows: {prep['exported_count']} vouchers (of {prep['total_parsed']} total in file)",
        f"  -> Payment sheet: {vch_counts['Payment']} vouchers ({len(sheets_data['Payment'])} Excel rows)",
        f"  -> Receipt sheet: {vch_counts['Receipt']} vouchers ({len(sheets_data['Receipt'])} Excel rows)",
        f"  -> Contra sheet:  {vch_counts['Contra']} vouchers ({len(sheets_data['Contra'])} Excel rows)",
        f"Filtered Totals: Debit {total_dr:,.2f} | Credit {total_cr:,.2f}",
        full_balance_msg,
        f"Saved Excel:    {output_path}",
    ]
    return ConversionResult(
        output_path=output_path,
        total_parsed=prep["total_parsed"],
        exported_count=prep["exported_count"],
        payment_count=vch_counts["Payment"],
        receipt_count=vch_counts["Receipt"],
        contra_count=vch_counts["Contra"],
        total_debit=total_dr,
        total_credit=total_cr,
        balance_status=full_balance_msg,
        report_text="\n".join(report_lines),
        updated_last_vch_no=updated_vch_no,
    )


def export_separate_workbooks(
    input_path: Path,
    output_dir: Path,
    base_stem: str,
    company_name: str,
    bank_ledger: str,
    company_config: Optional[dict] = None,
    busy_format: Optional[dict] = None,
    from_date: Optional[date] = None,
    to_date: Optional[date] = None,
    vch_series: Optional[str] = None,
    use_vch_no: Optional[bool] = None,
    last_vch_no: Optional[dict[str, str]] = None,
    name_aliases: Optional[dict[str, str]] = None,
    voucher_types: tuple[str, ...] = ("Payment", "Receipt", "Contra"),
    ledger_overrides: Optional[dict[str, str]] = None,
    narration_overrides: Optional[dict[str, str]] = None,
    already_entered_indices: Optional[set[int]] = None,
    pdf_password: Optional[str] = None,
    mapping_db_path: Optional[Path] = None,
) -> dict:
    """Export one single-sheet .xlsx per non-empty voucher type (Busy imports 1 type at a time)."""
    cfg = company_config or DEFAULT_COMPANIES["Sample Company"]
    base_vch_no = dict(cfg.get("last_vch_no", {"Payment": "0", "Receipt": "0", "Contra": "0"}))
    if last_vch_no:
        base_vch_no.update(last_vch_no)

    prep = prepare_vouchers(
        input_path=input_path,
        company_name=company_name,
        bank_ledger=bank_ledger,
        company_config=company_config,
        busy_format=busy_format,
        from_date=from_date,
        to_date=to_date,
        vch_series=vch_series,
        use_vch_no=use_vch_no,
        last_vch_no=last_vch_no,
        name_aliases=name_aliases,
        ledger_overrides=ledger_overrides,
        narration_overrides=narration_overrides,
        already_entered_indices=already_entered_indices,
        pdf_password=pdf_password,
        mapping_db_path=mapping_db_path,
    )
    output_dir.mkdir(parents=True, exist_ok=True)
    exported_files: list[dict] = []
    updated_vch_no = {
        vt: str(base_vch_no.get(vt, "0") or "0") for vt in ("Payment", "Receipt", "Contra")
    }

    for vtype in voucher_types:
        count = prep["vch_counts"].get(vtype, 0)
        if count == 0:
            continue
        wb = openpyxl.Workbook()
        default_sheet = wb.active
        _write_voucher_sheet(
            wb,
            vtype,
            prep["sheets_data"][vtype],
            prep["active_cols"],
            prep["include_header"],
            date_format=(busy_format or DEFAULT_BUSY_FORMAT).get("date_format", "%d-%m-%Y"),
        )
        wb.remove(default_sheet)
        out_path = output_dir / f"{base_stem}_{vtype}.xlsx"
        ver = 2
        while out_path.exists():
            out_path = output_dir / f"{base_stem}_{vtype}_v{ver}.xlsx"
            ver += 1
        wb.save(out_path)
        exported_files.append(
            {
                "voucher_type": vtype,
                "count": count,
                "filename": out_path.name,
                "path": str(out_path),
            }
        )
        if prep["use_vch_no"]:
            updated_vch_no[vtype] = prep["updated_last_vch_no"][vtype]

    if not exported_files:
        joined = ", ".join(voucher_types)
        raise ValueError(f"No {joined} vouchers found in the selected period.")

    return {
        "files": exported_files,
        "exported_count": sum(f["count"] for f in exported_files),
        "payment_count": prep["vch_counts"]["Payment"] if "Payment" in voucher_types else 0,
        "receipt_count": prep["vch_counts"]["Receipt"] if "Receipt" in voucher_types else 0,
        "contra_count": prep["vch_counts"]["Contra"] if "Contra" in voucher_types else 0,
        "updated_last_vch_no": updated_vch_no,
        "balance_status": prep["balance_status"],
        "exported_txn_keys": prep.get("exported_txn_keys", []),
    }
