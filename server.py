"""100% offline local HTTP server for Bank Statement -> Busy 21 Web Workbench."""

import base64
import json
import mimetypes
import os
import re
import secrets
import sys
import tempfile
import threading
import traceback
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

from bank_to_busy import (
    convert_statement,
    export_separate_workbooks,
    parse_account_masters_file,
    parse_date_obj,
    prepare_vouchers,
    read_statement,
)
from config_store import (
    load_busy_format,
    load_companies,
    load_name_aliases,
    load_party_accounts,
    save_busy_format,
    save_companies,
    save_name_aliases,
    save_party_accounts,
    update_companies,
)
from history_store import (
    DB_PATH,
    SAVED_STATEMENTS_DIR,
    check_statement_continuity,
    delete_saved_statement,
    get_exported_txn_keys,
    get_saved_statement,
    list_activities,
    list_exports,
    list_saved_statements,
    record_activity,
    record_export,
    record_exported_txns,
    save_statement_record,
)
from ledger_mapper import delete_approved_mapping, load_approved_mappings, record_approved_mapping
from reconciliation import (
    export_reconciliation_excel,
    merge_statement_transactions,
    parse_busy_ledger_file,
    reconcile_transactions,
)

BUNDLE_DIR = (
    Path(sys._MEIPASS)  # type: ignore[attr-defined]
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
DATA_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
WEB_DIR = BUNDLE_DIR / "web"
EXPORTS_DIR = DATA_DIR / "exports"
EXPORTS_DIR.mkdir(exist_ok=True)

ALLOWED_UPLOAD_EXTS = {".pdf", ".xlsx", ".xlsm", ".csv"}
ALLOWED_OPEN_EXTS = {".pdf", ".xlsx", ".xlsm", ".csv"}
MAX_REQUEST_BYTES = 50 * 1024 * 1024
DESK_TOKEN = secrets.token_urlsafe(32)


def _decode_statement_to_temp(filename: str, content_b64: str, tmp_dir: Path) -> Path:
    ext = Path(filename or "statement.csv").suffix.lower()
    if ext not in ALLOWED_UPLOAD_EXTS:
        raise ValueError(f"Unsupported file type '{ext}'. Allowed: PDF, XLSX, XLSM, CSV.")
    raw = base64.b64decode(content_b64)
    target = tmp_dir / f"upload{ext}"
    target.write_bytes(raw)
    return target


def _parse_optional_date(raw: str):
    cleaned = (raw or "").strip()
    if not cleaned:
        return None
    dt = parse_date_obj(cleaned)
    if dt is None:
        raise ValueError(f"Invalid date '{cleaned}'. Use DD-MM-YYYY or YYYY-MM-DD.")
    return dt


class WorkbenchHandler(BaseHTTPRequestHandler):
    """Handles static web UI assets and local conversion API calls."""

    def log_message(self, format: str, *args) -> None:
        return  # Keep console clean

    def _send_security_headers(self) -> None:
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header(
            "Content-Security-Policy",
            "default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'",
        )

    def _send_json(self, code: int, payload: dict) -> None:
        body = json.dumps(payload, ensure_ascii=False, default=str).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self._send_security_headers()
        self.end_headers()
        self.wfile.write(body)

    def _check_local_security(self, path: str, query: dict[str, list[str]], is_post: bool = False) -> bool:
        host = (self.headers.get("Host") or "").split(":")[0].lower()
        if host and host not in ("127.0.0.1", "localhost"):
            self._send_json(403, {"error": "Forbidden host."})
            return False
        origin = (self.headers.get("Origin") or "").strip()
        if origin:
            parsed_origin = urlparse(origin)
            if (parsed_origin.hostname or "").lower() not in ("127.0.0.1", "localhost"):
                self._send_json(403, {"error": "Forbidden origin."})
                return False
        if path.startswith("/api/"):
            if path.startswith("/api/download/"):
                tok = self.headers.get("X-Desk-Token") or (query.get("token") or [""])[0]
            else:
                tok = self.headers.get("X-Desk-Token") or ""
            if not secrets.compare_digest(tok, DESK_TOKEN):
                self._send_json(403, {"error": "Invalid or missing session token."})
                return False
            if is_post:
                ctype = (self.headers.get("Content-Type") or "").lower()
                if "application/json" not in ctype:
                    self._send_json(415, {"error": "Content-Type must be application/json."})
                    return False
        return True

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0:
            return {}
        if length > MAX_REQUEST_BYTES:
            raise ValueError("Request payload exceeds maximum allowed size (50 MB).")
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        query = parse_qs(parsed.query)
        if not self._check_local_security(path, query, is_post=False):
            return
        req_company = (query.get("company") or [""])[0].strip() or None

        if path == "/api/state":
            self._send_json(
                200,
                {
                    "companies": load_companies(),
                    "busy_format": load_busy_format(),
                    "name_aliases": load_name_aliases(),
                    "party_accounts": load_party_accounts(),
                    "exports_dir": str(EXPORTS_DIR),
                    "export_history": list_exports(30, company_name=req_company),
                    "activity_log": list_activities(30, company_name=req_company),
                    "saved_statements": list_saved_statements(company_name=req_company, limit=100),
                },
            )
            return

        if path == "/api/statements":
            self._send_json(
                200,
                {"saved_statements": list_saved_statements(company_name=req_company, limit=100)},
            )
            return

        if path == "/api/history":
            self._send_json(
                200,
                {
                    "export_history": list_exports(50, company_name=req_company),
                    "activity_log": list_activities(50, company_name=req_company),
                },
            )
            return

        if path.startswith("/api/download/"):
            fname = Path(path.removeprefix("/api/download/")).name
            file_path = (EXPORTS_DIR / fname).resolve()
            if file_path.parent != EXPORTS_DIR.resolve() or not file_path.is_file():
                self._send_json(404, {"error": "Export file not found."})
                return
            data = file_path.read_bytes()
            self.send_response(200)
            self.send_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
            self.send_header("Content-Length", str(len(data)))
            self._send_security_headers()
            self.end_headers()
            self.wfile.write(data)
            return

        rel = "index.html" if path == "/" else path.lstrip("/")
        target = (WEB_DIR / rel).resolve()
        if target.parent != WEB_DIR.resolve() and WEB_DIR.resolve() not in target.parents:
            self.send_error(403)
            return
        if not target.is_file():
            self.send_error(404)
            return

        mime, _ = mimetypes.guess_type(str(target))
        content = target.read_bytes()
        if rel == "index.html":
            html_text = content.decode("utf-8").replace(
                "<head>",
                f'<head>\n  <meta name="desk-token" content="{DESK_TOKEN}" />',
                1,
            )
            content = html_text.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", f"{mime or 'application/octet-stream'}; charset=utf-8")
        self.send_header("Content-Length", str(len(content)))
        self.send_header("Cache-Control", "no-store")
        self._send_security_headers()
        self.end_headers()
        self.wfile.write(content)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        query = parse_qs(parsed.query)
        if not self._check_local_security(path, query, is_post=True):
            return
        try:
            data = self._read_json()

            if path == "/api/companies":
                companies = data.get("companies")
                if not isinstance(companies, dict) or not companies:
                    raise ValueError("At least one company profile is required.")
                save_companies(companies)
                self._send_json(200, {"companies": load_companies()})
                return

            if path == "/api/company-settings":
                company_name = str(data.get("company") or "").strip()
                companies = load_companies()
                if not company_name or company_name not in companies:
                    raise ValueError("Select a valid company profile before saving configuration.")
                cfg = companies[company_name]
                bank = str(data.get("bank") or "").strip()
                if bank:
                    if bank not in cfg.get("banks", []):
                        cfg.setdefault("banks", []).append(bank)
                    cfg["default_bank"] = bank
                vch_series = str(data.get("vch_series") or "").strip()
                if vch_series:
                    cfg["vch_series"] = vch_series
                if "use_vch_no" in data:
                    cfg["use_vch_no"] = bool(data.get("use_vch_no"))
                last_vch = data.get("last_vch_no")
                if isinstance(last_vch, dict):
                    merged = dict(cfg.get("last_vch_no", {"Payment": "0", "Receipt": "0", "Contra": "0"}))
                    for vt in ("Payment", "Receipt", "Contra"):
                        if vt in last_vch:
                            merged[vt] = str(last_vch[vt] or "0").strip() or "0"
                    cfg["last_vch_no"] = merged
                export_mode = str(data.get("export_mode") or "").strip()
                if export_mode in ("separate", "single_type", "combined"):
                    cfg["export_mode"] = export_mode
                save_companies(companies)
                record_activity("Saved configuration", company_name, f"Bank: {bank or '-'}, Series: {cfg.get('vch_series', 'Main')}")
                self._send_json(200, {"companies": load_companies(), "saved_company": company_name})
                return

            if path == "/api/party-accounts/add-rule":
                company_name = str(data.get("company") or "").strip()
                keyword = str(data.get("keyword") or "").strip()
                account_name = str(data.get("account_name") or "").strip()
                category = str(data.get("category") or "Creditor").strip() or "Creditor"
                match_type = str(data.get("match_type") or "party").strip() or "party"
                exclude_kw = str(data.get("exclude_keyword") or "").strip()
                if not company_name or not keyword or not account_name:
                    raise ValueError("Company, keyword, and account name are required.")
                companies = load_companies()
                if company_name not in companies:
                    raise ValueError(f"Unknown company: {company_name}")
                from datetime import datetime
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                rules = list(companies[company_name].get("party_accounts") or [])
                rules = [r for r in rules if str(r.get("keyword", "")).strip().upper() != keyword.upper()]
                rules.append(
                    {
                        "keyword": keyword,
                        "account_name": account_name,
                        "category": category,
                        "match_type": match_type,
                        "exclude_keyword": exclude_kw,
                        "enabled": True,
                        "created_at": now_str,
                        "updated_at": now_str,
                        "usage_count": 1,
                    }
                )
                companies[company_name]["party_accounts"] = rules
                save_companies(companies)
                record_activity("Saved ledger rule", company_name, f'[{match_type}] "{keyword}" -> {account_name}')
                self._send_json(200, {"companies": load_companies()})
                return

            if path == "/api/mappings/approve":
                company_name = str(data.get("company") or "").strip()
                orig_narration = str(data.get("orig_narration") or "").strip()
                party_name = str(data.get("party_name") or "").strip()
                mode = str(data.get("mode") or "").strip()
                direction = str(data.get("direction") or "debit").strip()
                busy_ledger = str(data.get("busy_ledger") or "").strip()
                vtype = str(data.get("vtype") or "Payment").strip()
                record_approved_mapping(
                    company_name=company_name,
                    orig_narration=orig_narration,
                    party_name=party_name,
                    mode=mode,
                    direction=direction,
                    busy_ledger=busy_ledger,
                    vtype=vtype,
                )
                self._send_json(200, {"approved": True})
                return

            if path == "/api/mappings/history":
                company_name = str(data.get("company") or "").strip()
                self._send_json(200, {"mappings": load_approved_mappings(company_name)})
                return

            if path == "/api/mappings/delete":
                mapping_id = int(data.get("id") or 0)
                company_name = str(data.get("company") or "").strip()
                if not delete_approved_mapping(mapping_id, company_name=company_name):
                    raise ValueError("Mapping rule not found.")
                self._send_json(200, {"mappings": load_approved_mappings(company_name)})
                return

            if path == "/api/backup/export":
                import io as _io
                buf = _io.BytesIO()
                with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    for fname in ("companies.json", "busy_format.json", "name_aliases.json", "party_accounts.json"):
                        fpath = DATA_DIR / fname
                        if fpath.is_file():
                            zf.write(fpath, arcname=fname)
                    if DB_PATH.is_file():
                        zf.write(DB_PATH, arcname=DB_PATH.name)
                    if SAVED_STATEMENTS_DIR.is_dir():
                        for item in SAVED_STATEMENTS_DIR.rglob("*"):
                            if item.is_file():
                                zf.write(item, arcname=f"saved_statements/{item.relative_to(SAVED_STATEMENTS_DIR).as_posix()}")
                b64_zip = base64.b64encode(buf.getvalue()).decode("ascii")
                self._send_json(200, {"filename": "BusyStatementDesk_Backup.zip", "content_b64": b64_zip})
                return

            if path == "/api/backup/import":
                import io as _io
                content_b64 = str(data.get("content_b64") or "")
                if not content_b64:
                    raise ValueError("Upload a valid backup .zip file.")
                raw_zip = base64.b64decode(content_b64)
                restored = []
                with zipfile.ZipFile(_io.BytesIO(raw_zip), "r") as zf:
                    for member in zf.infolist():
                        if member.is_dir():
                            continue
                        rel = Path(member.filename)
                        if rel.is_absolute() or ".." in rel.parts:
                            continue
                        if member.filename in ("companies.json", "busy_format.json", "name_aliases.json", "party_accounts.json", "workbench_history.db"):
                            dest = (DATA_DIR / member.filename).resolve()
                            if dest.parent == DATA_DIR.resolve():
                                dest.write_bytes(zf.read(member.filename))
                                restored.append(member.filename)
                        elif member.filename.startswith("saved_statements/"):
                            sub = member.filename.removeprefix("saved_statements/")
                            dest = (SAVED_STATEMENTS_DIR / sub).resolve()
                            if SAVED_STATEMENTS_DIR.resolve() in dest.parents:
                                dest.parent.mkdir(parents=True, exist_ok=True)
                                dest.write_bytes(zf.read(member.filename))
                                restored.append(member.filename)
                self._send_json(200, {"restored_count": len(restored), "companies": load_companies()})
                return

            if path == "/api/statements/save":
                company_name = str(data.get("company") or "").strip()
                bank_ledger = str(data.get("bank") or "").strip()
                filename = str(data.get("filename") or "").strip()
                content_b64 = str(data.get("content_b64") or "")
                if not company_name or not filename or not content_b64:
                    raise ValueError("Select a company and upload a bank statement first.")
                raw_bytes = base64.b64decode(content_b64)
                rec = save_statement_record(
                    company_name=company_name,
                    bank_ledger=bank_ledger,
                    original_filename=filename,
                    raw_bytes=raw_bytes,
                    period_from=str(data.get("period_from") or ""),
                    period_to=str(data.get("period_to") or ""),
                    txn_count=int(data.get("txn_count") or 0),
                    opening_balance=data.get("opening_balance"),
                    closing_balance=data.get("closing_balance"),
                    notes=str(data.get("notes") or ""),
                )
                self._send_json(
                    200,
                    {
                        "saved": rec,
                        "saved_statements": list_saved_statements(company_name=company_name, limit=100),
                        "activity_log": list_activities(30, company_name=company_name),
                    },
                )
                return

            if path == "/api/statements/load":
                stmt_id = int(data.get("id") or 0)
                company_name = str(data.get("company") or "").strip() or None
                found = get_saved_statement(stmt_id, company_name=company_name)
                if not found:
                    raise ValueError("Saved statement file was not found.")
                rec, file_path = found
                self._send_json(
                    200,
                    {
                        "statement": rec,
                        "filename": rec["original_filename"],
                        "content_b64": base64.b64encode(file_path.read_bytes()).decode("ascii"),
                    },
                )
                return

            if path == "/api/statements/open":
                stmt_id = int(data.get("id") or 0)
                company_name = str(data.get("company") or "").strip() or None
                found = get_saved_statement(stmt_id, company_name=company_name)
                if not found:
                    raise ValueError("Saved statement file was not found.")
                _, file_path = found
                if file_path.suffix.lower() not in ALLOWED_OPEN_EXTS:
                    raise ValueError("Opening this file type is not permitted.")
                if os.name == "nt":
                    os.startfile(str(file_path))
                self._send_json(200, {"opened": str(file_path)})
                return

            if path == "/api/statements/delete":
                stmt_id = int(data.get("id") or 0)
                company_name = str(data.get("company") or "").strip() or None
                if not delete_saved_statement(stmt_id, company_name=company_name):
                    raise ValueError("Saved statement not found.")
                self._send_json(
                    200,
                    {"saved_statements": list_saved_statements(company_name=company_name, limit=100)},
                )
                return

            if path == "/api/statements/continuity":
                company_name = str(data.get("company") or "").strip()
                bank_ledger = str(data.get("bank") or "").strip()
                stmts = list_saved_statements(company_name or None, limit=200)
                if bank_ledger:
                    stmts = [s for s in stmts if s.get("bank_ledger") == bank_ledger]
                self._send_json(200, {"continuity": check_statement_continuity(stmts)})
                return

            if path == "/api/reconcile":
                stmt_name = str(data.get("statement_filename") or "").strip()
                stmt_b64 = str(data.get("statement_b64") or "")
                saved_ids = data.get("saved_statement_ids") or []
                if not saved_ids and data.get("saved_statement_id"):
                    saved_ids = [data.get("saved_statement_id")]
                ledger_name = str(data.get("ledger_filename") or "").strip()
                ledger_b64 = str(data.get("ledger_b64") or "")
                if not ledger_name or not ledger_b64:
                    raise ValueError("Upload a Busy bank ledger export (.xlsx/.csv) first.")

                company_filter = str(data.get("company") or "").strip() or None
                pdf_password = str(data.get("pdf_password") or "")
                col_map_override = data.get("col_map") if isinstance(data.get("col_map"), dict) else None
                raw_tol = data.get("date_tolerance_days", 3)
                tol = 3 if raw_tol is None or raw_tol == "" else int(raw_tol)
                orientation = str(data.get("orientation") or "opposite").strip().lower()

                selected_recs: list[dict] = []
                txn_lists: list = []
                with tempfile.TemporaryDirectory() as tmp:
                    if saved_ids:
                        for sid in saved_ids:
                            found = get_saved_statement(int(sid), company_name=company_filter)
                            if not found:
                                raise ValueError(f"Saved statement #{sid} was not found for this company.")
                            rec, fpath = found
                            selected_recs.append(rec)
                            txn_lists.append(read_statement(fpath, pdf_password=pdf_password))
                    elif stmt_name and stmt_b64:
                        stmt_path = _decode_statement_to_temp(stmt_name, stmt_b64, Path(tmp))
                        txn_lists.append(read_statement(stmt_path, pdf_password=pdf_password))
                    else:
                        raise ValueError("Select at least one saved statement or load a bank statement first.")

                    bank_txns = merge_statement_transactions(txn_lists)
                    busy_entries, meta = parse_busy_ledger_file(
                        base64.b64decode(ledger_b64), ledger_name, col_map_override=col_map_override
                    )

                recon = reconcile_transactions(
                    bank_txns,
                    busy_entries,
                    date_tolerance_days=tol,
                    auto_filter_busy_period=True,
                    orientation=orientation,
                )
                recon["ledger_meta"] = meta
                recon["continuity"] = check_statement_continuity(selected_recs) if selected_recs else None
                self._send_json(200, {"reconciliation": recon})
                return

            if path == "/api/reconcile/export":
                recon = data.get("reconciliation")
                if not isinstance(recon, dict) or "summary" not in recon:
                    raise ValueError("Run bank reconciliation before exporting.")
                company_name = str(data.get("company") or "Company").strip()
                safe_co = re.sub(r"[^A-Za-z0-9_-]+", "_", company_name).strip("_") or "Company"
                out_name = f"Reconciliation_{safe_co}.xlsx"
                out_path = EXPORTS_DIR / out_name
                export_reconciliation_excel(recon, out_path)
                record_activity("Exported reconciliation", company_name, out_name)
                self._send_json(
                    200,
                    {
                        "filename": out_name,
                        "path": str(out_path),
                        "download_url": f"/api/download/{quote(out_name)}?token={quote(DESK_TOKEN)}",
                    },
                )
                return

            if path == "/api/busy-format":
                fmt = data.get("busy_format")
                if not isinstance(fmt, dict) or not fmt.get("columns"):
                    raise ValueError("Invalid Busy format configuration.")
                company_name = str(data.get("company") or "").strip()
                if company_name:
                    companies = load_companies()
                    if company_name not in companies:
                        raise ValueError(f"Unknown company: {company_name}")
                    companies[company_name]["busy_format"] = fmt
                    save_companies(companies)
                    record_activity("Saved export format", company_name, f"Date: {fmt.get('date_format', '%d-%m-%Y')}, Header: {bool(fmt.get('include_header'))}")
                    self._send_json(200, {"busy_format": fmt, "companies": load_companies(), "saved_company": company_name})
                    return
                save_busy_format(fmt)
                self._send_json(200, {"busy_format": load_busy_format()})
                return

            if path == "/api/aliases":
                aliases = data.get("name_aliases")
                if not isinstance(aliases, dict):
                    raise ValueError("Invalid name aliases payload.")
                save_name_aliases(aliases)
                self._send_json(200, {"name_aliases": load_name_aliases()})
                return

            if path == "/api/party-accounts":
                company_name = str(data.get("company") or "").strip()
                accounts = data.get("party_accounts")
                if not company_name or not isinstance(accounts, list):
                    raise ValueError("Invalid party accounts payload.")
                companies = load_companies()
                if company_name not in companies:
                    raise ValueError(f"Unknown company: {company_name}")
                cleaned = []
                seen_kw: set[str] = set()
                for item in accounts:
                    kw = str(item.get("keyword", "")).strip()
                    acc = str(item.get("account_name", "")).strip()
                    cat = str(item.get("category", "Creditor")).strip() or "Creditor"
                    if kw and acc:
                        if kw.upper() in seen_kw:
                            raise ValueError(f"Duplicate mapping rule keyword: '{kw}'")
                        seen_kw.add(kw.upper())
                        cleaned.append(
                            {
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
                        )
                companies[company_name]["party_accounts"] = cleaned
                save_companies(companies)
                self._send_json(200, {"companies": load_companies()})
                return

            if path == "/api/import-masters":
                company_name = str(data.get("company") or "").strip()
                filename = str(data.get("filename") or "").strip()
                content_b64 = str(data.get("content_b64") or "")
                if not company_name or not filename or not content_b64:
                    raise ValueError("Select a company and a Busy List of Accounts file (.xlsx or .csv).")
                companies = load_companies()
                if company_name not in companies:
                    raise ValueError(f"Unknown company: {company_name}")
                raw_bytes = base64.b64decode(content_b64)
                masters = parse_account_masters_file(raw_bytes, filename)
                companies[company_name]["account_masters"] = masters
                save_companies(companies)
                self._send_json(
                    200,
                    {"companies": load_companies(), "imported_count": len(masters)},
                )
                return

            if path == "/api/open-exports":
                EXPORTS_DIR.mkdir(exist_ok=True)
                if os.name == "nt":
                    os.startfile(str(EXPORTS_DIR))
                self._send_json(200, {"opened": str(EXPORTS_DIR)})
                return

            if path == "/api/open-file":
                fname = Path(data.get("filename", "")).name
                target = (EXPORTS_DIR / fname).resolve()
                if (
                    not fname
                    or target.parent != EXPORTS_DIR.resolve()
                    or not target.is_file()
                    or target.suffix.lower() not in ALLOWED_OPEN_EXTS
                ):
                    raise ValueError("Exported Excel file was not found.")
                if os.name == "nt":
                    os.startfile(str(target))
                self._send_json(200, {"opened": str(target)})
                return

            if path in ("/api/preview", "/api/export"):
                filename = data.get("filename", "")
                content_b64 = data.get("content_b64", "")
                if not filename or not content_b64:
                    raise ValueError("Upload a PDF, Excel, or CSV bank statement first.")

                companies = load_companies()
                company = data.get("company", "")
                if company not in companies:
                    raise ValueError(f"Unknown company '{company}'.")
                comp_cfg = companies[company]
                bank = data.get("bank", "") or comp_cfg["banks"][0]
                from_dt = _parse_optional_date(data.get("from_date", ""))
                to_dt = _parse_optional_date(data.get("to_date", ""))
                if from_dt and to_dt and from_dt > to_dt:
                    raise ValueError("From Date cannot be after To Date.")

                busy_fmt = data.get("busy_format") or comp_cfg.get("busy_format") or load_busy_format()
                aliases = load_name_aliases()
                vch_series = (data.get("vch_series") or "").strip() or comp_cfg.get("vch_series", "Main")
                use_vch_no = bool(data.get("use_vch_no", comp_cfg.get("use_vch_no", True)))
                last_vch_no = data.get("last_vch_no") or comp_cfg.get("last_vch_no")
                ledger_overrides = data.get("ledger_overrides") or {}
                if not isinstance(ledger_overrides, dict):
                    ledger_overrides = {}
                narration_overrides = data.get("narration_overrides") or {}
                if not isinstance(narration_overrides, dict):
                    narration_overrides = {}
                raw_already = data.get("already_entered_indices") or []
                already_entered = {int(i) for i in raw_already if str(i).isdigit()}
                pdf_password = str(data.get("pdf_password") or "")

                raw_busy_before = data.get("busy_before")
                busy_before = (
                    float(raw_busy_before)
                    if raw_busy_before not in (None, "", "null")
                    else None
                )

                with tempfile.TemporaryDirectory() as tmp:
                    stmt_path = _decode_statement_to_temp(filename, content_b64, Path(tmp))

                    if path == "/api/preview":
                        prep = prepare_vouchers(
                            input_path=stmt_path,
                            company_name=company,
                            bank_ledger=bank,
                            company_config=comp_cfg,
                            busy_format=busy_fmt,
                            from_date=from_dt,
                            to_date=to_dt,
                            vch_series=vch_series,
                            use_vch_no=use_vch_no,
                            last_vch_no=last_vch_no,
                            name_aliases=aliases,
                            ledger_overrides=ledger_overrides,
                            narration_overrides=narration_overrides,
                            already_entered_indices=already_entered,
                            pdf_password=pdf_password,
                            busy_before=busy_before,
                        )
                        exported_keys = get_exported_txn_keys(company, bank)
                        for m in prep.get("transactions", []):
                            m["already_exported"] = m.get("txn_key") in exported_keys
                        self._send_json(200, {"preview": prep})
                        return

                    # /api/export
                    safe_bank = re.sub(r"[^A-Za-z0-9_-]+", "_", bank).strip("_") or "Bank"
                    safe_stem = re.sub(r"[^A-Za-z0-9_-]+", "_", Path(filename).stem).strip("_") or "statement"
                    period_suffix = ""
                    if from_dt or to_dt:
                        f_str = from_dt.strftime("%d-%m-%Y") if from_dt else "start"
                        t_str = to_dt.strftime("%d-%m-%Y") if to_dt else "end"
                        period_suffix = f"_{f_str}_to_{t_str}"
                    base_stem = f"{safe_stem}_{safe_bank}{period_suffix}_busy"

                    export_mode = data.get("export_mode", "separate")
                    req_vtype = data.get("voucher_type", "Payment")
                    if req_vtype not in ("Payment", "Receipt", "Contra"):
                        req_vtype = "Payment"

                    if export_mode == "combined":
                        out_path = EXPORTS_DIR / f"{base_stem}.xlsx"
                        ver = 2
                        while out_path.exists():
                            out_path = EXPORTS_DIR / f"{base_stem}_v{ver}.xlsx"
                            ver += 1
                        out_name = out_path.name
                        res = convert_statement(
                            input_path=stmt_path,
                            output_path=out_path,
                            company_name=company,
                            bank_ledger=bank,
                            company_config=comp_cfg,
                            busy_format=busy_fmt,
                            from_date=from_dt,
                            to_date=to_dt,
                            vch_series=vch_series,
                            use_vch_no=use_vch_no,
                            last_vch_no=last_vch_no,
                            name_aliases=aliases,
                            ledger_overrides=ledger_overrides,
                            narration_overrides=narration_overrides,
                            already_entered_indices=already_entered,
                            pdf_password=pdf_password,
                        )
                        exp_payload = {
                            "files": [
                                {
                                    "voucher_type": "Combined",
                                    "count": res.exported_count,
                                    "filename": out_name,
                                    "path": str(res.output_path),
                                    "download_url": f"/api/download/{quote(out_name)}?token={quote(DESK_TOKEN)}",
                                }
                            ],
                            "output_filename": out_name,
                            "output_path": str(res.output_path),
                            "download_url": f"/api/download/{quote(out_name)}?token={quote(DESK_TOKEN)}",
                            "payment_count": res.payment_count,
                            "receipt_count": res.receipt_count,
                            "contra_count": res.contra_count,
                            "exported_count": res.exported_count,
                            "updated_last_vch_no": res.updated_last_vch_no,
                            "balance_status": res.balance_status,
                        }
                    else:
                        vtypes = (
                            (req_vtype,)
                            if export_mode == "single_type"
                            else ("Payment", "Receipt", "Contra")
                        )
                        sep = export_separate_workbooks(
                            input_path=stmt_path,
                            output_dir=EXPORTS_DIR,
                            base_stem=base_stem,
                            company_name=company,
                            bank_ledger=bank,
                            company_config=comp_cfg,
                            busy_format=busy_fmt,
                            from_date=from_dt,
                            to_date=to_dt,
                            vch_series=vch_series,
                            use_vch_no=use_vch_no,
                            last_vch_no=last_vch_no,
                            name_aliases=aliases,
                            voucher_types=vtypes,
                            ledger_overrides=ledger_overrides,
                            narration_overrides=narration_overrides,
                            already_entered_indices=already_entered,
                            pdf_password=pdf_password,
                        )
                        for f in sep["files"]:
                            f["download_url"] = f"/api/download/{quote(f['filename'])}?token={quote(DESK_TOKEN)}"
                        first = sep["files"][0]
                        exp_payload = {
                            **sep,
                            "output_filename": first["filename"],
                            "output_path": first["path"],
                            "download_url": first["download_url"],
                        }

                    if data.get("save_last_vch", True):
                        comp_cfg["vch_series"] = vch_series
                        comp_cfg["use_vch_no"] = use_vch_no
                        if use_vch_no:
                            comp_cfg["last_vch_no"] = exp_payload["updated_last_vch_no"]
                        save_companies(companies)

                    record_exported_txns(
                        company_name=company,
                        bank_ledger=bank,
                        txn_keys=list(exp_payload.get("exported_txn_keys") or data.get("exported_txn_keys") or []),
                    )
                    record_export(
                        company_name=company,
                        bank_ledger=bank,
                        source_file=filename,
                        total_txns=int(data.get("total_txns", exp_payload["exported_count"] + len(already_entered))),
                        excluded_count=len(already_entered),
                        exported_count=exp_payload["exported_count"],
                        opening_balance=data.get("opening_balance"),
                        closing_balance=data.get("closing_balance"),
                        projected_closing=data.get("projected_closing"),
                        files=exp_payload.get("files", []),
                    )
                    exp_payload["companies"] = load_companies()
                    exp_payload["export_history"] = list_exports(30, company_name=company)
                    exp_payload["activity_log"] = list_activities(30, company_name=company)
                    self._send_json(200, exp_payload)
                    return

            self._send_json(404, {"error": f"Unknown endpoint: {path}"})
        except ValueError as exc:
            self._send_json(400, {"error": str(exc)})
        except Exception:
            traceback.print_exc()
            self._send_json(500, {"error": "Internal server error."})


class LocalHTTPServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = False


def start_server(port: int = 0, open_browser: bool = True) -> LocalHTTPServer:
    """Start local offline server on 127.0.0.1."""
    server = LocalHTTPServer(("127.0.0.1", port), WorkbenchHandler)
    actual_port = server.server_address[1]
    url = f"http://127.0.0.1:{actual_port}/"
    print(f"Busy Bank Statement Workbench running offline at {url}")
    if open_browser:
        threading.Timer(0.4, lambda: webbrowser.open(url)).start()
    return server


if __name__ == "__main__":
    srv = start_server(port=8765, open_browser=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        srv.shutdown()
