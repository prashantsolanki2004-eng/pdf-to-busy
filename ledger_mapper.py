"""Multi-layer Intelligent Ledger Mapping Engine for Busy 21 Statement Desk."""

from __future__ import annotations

import re
import sqlite3
from dataclasses import dataclass
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path
from typing import Optional

from history_store import DB_PATH as DEFAULT_DB_PATH


@dataclass
class MappingSuggestion:
    suggested_ledger: str
    confidence_score: int
    confidence_status: str  # Exact Match | High Confidence | Possible Match | Ambiguous | No Reliable Match
    reason: str
    layer: str
    ambiguous: bool
    alternatives: list[dict]
    in_masters: bool


def _norm(text: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]+", " ", (text or "").lower())).strip()


def _token_similarity(a: str, b: str) -> float:
    na, nb = _norm(a), _norm(b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    seq = SequenceMatcher(None, na, nb).ratio()
    ta, tb = set(na.split()), set(nb.split())
    jacc = len(ta & tb) / max(len(ta | tb), 1)
    return max(seq, 0.55 * seq + 0.45 * jacc)


def status_from_score(score: int, ambiguous: bool = False) -> str:
    if ambiguous and score < 95:
        return "Ambiguous"
    if score >= 95:
        return "Exact Match"
    if score >= 85:
        return "High Confidence"
    if score >= 65:
        return "Possible Match"
    return "No Reliable Match"


def _ensure_tables(db_path: Path) -> None:
    conn = sqlite3.connect(str(db_path))
    try:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS approved_mappings (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                company_name TEXT NOT NULL,
                orig_narration TEXT NOT NULL,
                norm_narration TEXT NOT NULL,
                party_name TEXT NOT NULL,
                mode TEXT NOT NULL,
                direction TEXT NOT NULL,
                busy_ledger TEXT NOT NULL,
                vtype TEXT NOT NULL,
                approved_at TEXT NOT NULL,
                usage_count INTEGER NOT NULL DEFAULT 1
            )
            """
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_approved_co ON approved_mappings (company_name, party_name)"
        )
        conn.commit()
    finally:
        conn.close()


def record_approved_mapping(
    *,
    company_name: str,
    orig_narration: str,
    party_name: str,
    mode: str,
    direction: str,
    busy_ledger: str,
    vtype: str,
    db_path: Path = DEFAULT_DB_PATH,
) -> None:
    """Persist a user-approved transaction mapping isolated by company."""
    if not company_name or not busy_ledger:
        return
    _ensure_tables(db_path)
    norm_n = _norm(orig_narration)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn = sqlite3.connect(str(db_path))
    try:
        existing = conn.execute(
            """
            SELECT id, usage_count FROM approved_mappings
            WHERE company_name = ? AND norm_narration = ? AND direction = ? AND busy_ledger = ?
            """,
            (company_name, norm_n, direction, busy_ledger),
        ).fetchone()
        if existing:
            conn.execute(
                "UPDATE approved_mappings SET usage_count = ?, approved_at = ? WHERE id = ?",
                (existing[1] + 1, now, existing[0]),
            )
        else:
            conn.execute(
                """
                INSERT INTO approved_mappings (
                    company_name, orig_narration, norm_narration, party_name,
                    mode, direction, busy_ledger, vtype, approved_at, usage_count
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 1)
                """,
                (
                    company_name,
                    orig_narration,
                    norm_n,
                    party_name.strip(),
                    mode,
                    direction,
                    busy_ledger.strip(),
                    vtype,
                    now,
                ),
            )
        conn.commit()
    finally:
        conn.close()


def delete_approved_mapping(
    mapping_id: int,
    company_name: str = "",
    db_path: Path = DEFAULT_DB_PATH,
) -> bool:
    """Delete a saved mapping rule from SQLite history."""
    _ensure_tables(db_path)
    conn = sqlite3.connect(str(db_path), timeout=15.0)
    try:
        if company_name:
            cur = conn.execute(
                "DELETE FROM approved_mappings WHERE id = ? AND company_name = ?",
                (int(mapping_id), company_name),
            )
        else:
            cur = conn.execute("DELETE FROM approved_mappings WHERE id = ?", (int(mapping_id),))
        conn.commit()
        return cur.rowcount > 0
    finally:
        conn.close()


def load_approved_mappings(company_name: str, db_path: Path = DEFAULT_DB_PATH) -> list[dict]:
    _ensure_tables(db_path)
    conn = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute(
            "SELECT * FROM approved_mappings WHERE company_name = ? ORDER BY usage_count DESC, id DESC",
            (company_name,),
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


class MappingEngine:
    """Preprocessed per-company 5-layer ledger suggestion engine."""

    def __init__(
        self,
        company_name: str,
        company_config: dict,
        name_aliases: Optional[dict[str, str]] = None,
        db_path: Path = DEFAULT_DB_PATH,
    ) -> None:
        self.company_name = company_name
        self.ledgers = company_config.get("ledgers", {})
        self.masters = [str(m).strip() for m in (company_config.get("account_masters") or []) if str(m).strip()]
        self.master_set = set(self.masters)
        self.master_lower = {m.lower(): m for m in self.masters}
        self.aliases = {str(k).strip().upper(): str(v).strip() for k, v in (name_aliases or {}).items() if str(k).strip()}

        raw_rules = company_config.get("party_accounts") or []
        self.rules: list[dict] = []
        for r in raw_rules:
            if r.get("enabled", True) is False:
                continue
            kw = str(r.get("keyword", "")).strip()
            acc = str(r.get("account_name", "")).strip()
            if not kw or not acc:
                continue
            keywords = [k.strip().upper() for k in kw.split(",") if k.strip()]
            excludes = [e.strip().upper() for e in str(r.get("exclude_keyword", "")).split(",") if e.strip()]
            self.rules.append(
                {
                    "keyword": kw,
                    "keywords": keywords,
                    "excludes": excludes,
                    "match_type": str(r.get("match_type", "keyword") or "keyword"),
                    "account_name": acc,
                    "category": str(r.get("category", "Creditor") or "Creditor"),
                }
            )

        self.history = load_approved_mappings(company_name, db_path=db_path)
        self.history_by_party: dict[str, list[dict]] = {}
        for h in self.history:
            p = (h.get("party_name") or "").strip().lower()
            if p:
                self.history_by_party.setdefault(p, []).append(h)

        # P1-8: Token index over Busy masters + per-instance suggestion memoization
        self.master_token_index: dict[str, list[str]] = {}
        for m in self.masters:
            for tok in set(_norm(m).split()):
                if len(tok) >= 2:
                    self.master_token_index.setdefault(tok, []).append(m)
        self._suggest_cache: dict[tuple, MappingSuggestion] = {}

    def _in_masters(self, ledger: str) -> bool:
        if not self.master_set:
            return True
        return ledger in self.master_set

    def suggest(
        self,
        *,
        orig_narration: str,
        party: str,
        debit: float,
        credit: float,
        base_vtype: str,
        base_ledger: str,
        base_reason: str,
    ) -> MappingSuggestion:
        upper_narr = (orig_narration or "").upper()
        norm_narr = _norm(orig_narration)
        direction = "debit" if debit > 0 else "credit"
        cache_key = (norm_narr, (party or "").strip().lower(), direction, base_ledger)
        cached = self._suggest_cache.get(cache_key)
        if cached is not None:
            return cached
        candidates: list[tuple[str, int, str, str]] = []  # (ledger, score, reason, layer)

        # Preserve deterministic system rules (Failed, Cash Contra, Bank Charges/Interest/GST/TDS)
        if base_ledger in (
            self.ledgers.get("failed"),
            self.ledgers.get("cash"),
            self.ledgers.get("bank_charges"),
            self.ledgers.get("bank_interest"),
            self.ledgers.get("interest"),
            self.ledgers.get("gst"),
            self.ledgers.get("tds"),
        ):
            candidates.append((base_ledger, 96, base_reason, "System Rule"))

        # Layer 1: Exact Mapping Rules (exact_narration / exact party)
        for rule in self.rules:
            if rule["excludes"] and any(ex in upper_narr for ex in rule["excludes"]):
                continue
            mtype = rule["match_type"]
            if mtype == "exact_narration" and any(_norm(k) == norm_narr for k in rule["keywords"]):
                candidates.append((rule["account_name"], 100, f"Exact narration rule ({rule['keyword']})", "Layer 1: Exact Rule"))
            elif mtype == "party" and any(k == party.strip().upper() for k in rule["keywords"]):
                candidates.append((rule["account_name"], 97, f"Exact party rule ({rule['keyword']})", "Layer 1: Exact Rule"))

        # Layer 2: Historical Approved Transactions (company-isolated)
        for h in self.history:
            if h["norm_narration"] == norm_narr:
                sc = 94 if h["direction"] == direction else 89
                candidates.append((h["busy_ledger"], sc, "Previously approved identical narration", "Layer 2: History"))
                break
        for h in self.history_by_party.get(party.strip().lower(), []):
            sc = 91 if h["direction"] == direction else 86
            candidates.append((h["busy_ledger"], sc, f"Previously approved party ({party})", "Layer 2: History"))

        # Layer 3: Narration Alias -> Busy Master match
        for ak, av in self.aliases.items():
            if ak in upper_narr or ak == party.strip().upper():
                if av.lower() in self.master_lower:
                    candidates.append((self.master_lower[av.lower()], 88, f"Alias '{ak}' -> Busy master", "Layer 3: Alias"))

        # Layer 4: Keyword Matching (word-boundary / partial, with exclusions)
        for rule in self.rules:
            if rule["excludes"] and any(ex in upper_narr for ex in rule["excludes"]):
                continue
            for kw in rule["keywords"]:
                if re.search(rf"\b{re.escape(kw)}\b", upper_narr):
                    candidates.append((rule["account_name"], 87, f"Keyword rule ({kw})", "Layer 4: Keyword"))
                    break
                if kw in upper_narr:
                    candidates.append((rule["account_name"], 81, f"Partial keyword rule ({kw})", "Layer 4: Keyword"))
                    break

        # Layer 5: Fuzzy Matching against Imported Busy Masters via token index (capped <= 83)
        if self.masters and party and party.lower() not in ("unknown party", "cash", "bank"):
            party_tokens = [t for t in _norm(party).split() if len(t) >= 2]
            candidate_masters: list[str] = []
            seen_cm: set[str] = set()
            for tok in party_tokens:
                for m in self.master_token_index.get(tok, ()):
                    if m not in seen_cm:
                        seen_cm.add(m)
                        candidate_masters.append(m)
            if not candidate_masters and len(self.masters) <= 250:
                candidate_masters = self.masters
            np = _norm(party)
            for m in candidate_masters:
                if SequenceMatcher(None, np, _norm(m)).quick_ratio() < 0.55:
                    continue
                sim = _token_similarity(party, m)
                if sim >= 0.65:
                    score = min(83, max(65, int(round(sim * 85))))
                    candidates.append((m, score, f"Fuzzy match with Busy master ({int(sim * 100)}%)", "Layer 5: Fuzzy"))

        # Deduplicate best score per ledger
        best_by_ledger: dict[str, tuple[int, str, str]] = {}
        for led, sc, rsn, lyr in candidates:
            prev = best_by_ledger.get(led)
            if prev is None or sc > prev[0]:
                best_by_ledger[led] = (sc, rsn, lyr)

        ranked = sorted(
            [(led, sc, rsn, lyr) for led, (sc, rsn, lyr) in best_by_ledger.items()],
            key=lambda x: (-x[1], x[0]),
        )

        if not ranked:
            fallback = base_ledger or self.ledgers.get("suspense", "Suspense")
            res = MappingSuggestion(
                suggested_ledger=fallback,
                confidence_score=0,
                confidence_status="No Reliable Match",
                reason="No matching rule, history, or Busy master — manual selection required",
                layer="None",
                ambiguous=False,
                alternatives=[],
                in_masters=self._in_masters(fallback),
            )
            self._suggest_cache[cache_key] = res
            return res

        top_led, top_sc, top_rsn, top_lyr = ranked[0]
        ambiguous = len(ranked) > 1 and top_sc < 95 and (top_sc - ranked[1][1]) <= 5
        alts = [
            {
                "ledger": led,
                "score": sc,
                "reason": rsn,
                "layer": lyr,
                "in_masters": self._in_masters(led),
            }
            for led, sc, rsn, lyr in ranked[:4]
        ]

        res = MappingSuggestion(
            suggested_ledger=top_led,
            confidence_score=top_sc,
            confidence_status=status_from_score(top_sc, ambiguous=ambiguous),
            reason=f"{top_rsn} (ambiguous — review alternatives)" if ambiguous else top_rsn,
            layer=top_lyr,
            ambiguous=ambiguous,
            alternatives=alts,
            in_masters=self._in_masters(top_led),
        )
        self._suggest_cache[cache_key] = res
        return res
