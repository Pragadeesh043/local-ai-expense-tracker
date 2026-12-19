"""Deterministic monthly review and durable, currency-scoped checklist progress."""
from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import asdict
from datetime import datetime, timezone
from decimal import Decimal, ROUND_HALF_UP
from hashlib import sha256
import json

from .ledger import Entry, Ledger, LedgerError


def _ids(entries: list[Entry]) -> list[int]:
    return [entry.id for entry in entries if entry.id is not None]


def _drivers(current: list[Entry], previous: list[Entry], by: str) -> list[dict]:
    def aggregate(entries):
        amounts: Counter[str] = Counter()
        rows = defaultdict(list)
        for entry in entries:
            if entry.kind == "expense":
                label = getattr(entry, by)
                key = label.casefold()
                amounts[key] += entry.cents
                rows[key].append(entry)
        return amounts, rows

    now, now_rows = aggregate(current)
    old, old_rows = aggregate(previous)
    results = []
    for key in now.keys() | old.keys():
        change = now[key] - old[key]
        if change:
            rows = now_rows[key] + old_rows[key]
            results.append({"label": getattr(rows[0], by), "current": now[key], "previous": old[key],
                            "change": change, "ids": _ids(rows)})
    return sorted(results, key=lambda item: (-abs(item["change"]), item["label"].casefold()))


def review_snapshot(entries: list[Entry], dashboard: dict, budgets: list[dict], currency: str) -> dict:
    current = dashboard["current"]
    previous = dashboard["previous"]
    month = current["month"]
    scoped = [entry for entry in entries if entry.currency == currency and entry.day[:7] <= month]
    first_month = min((entry.day[:7] for entry in scoped), default=month)
    periods = [row for row in dashboard["history"][-4:-1] if row["month"] >= first_month]
    current_rows = [entry for entry in scoped if entry.day.startswith(month)]
    previous_rows = [entry for entry in scoped if entry.day.startswith(previous["month"])]
    expenses = [entry for entry in current_rows if entry.kind == "expense"]
    duplicates = defaultdict(list)
    for entry in current_rows:
        key = (entry.day, entry.cents, entry.currency, entry.kind, " ".join(entry.name.casefold().split()))
        duplicates[key].append(entry)
    duplicate_groups = [{"label": group[0].name, "day": group[0].day, "cents": group[0].cents,
                         "ids": _ids(group)} for group in duplicates.values() if len(group) > 1]
    biggest = sorted(expenses, key=lambda e: (-e.cents, e.day, e.id or 0))[:5]
    overruns = [
        {**budget, "ids": _ids([entry for entry in expenses if entry.category == budget["category"]])}
        for budget in budgets if budget["remaining"] is not None and budget["remaining"] < 0
    ]
    average = int((Decimal(sum(row["spending"] for row in periods)) / len(periods)).quantize(
        Decimal("1"), rounding=ROUND_HALF_UP)) if periods else None
    prior_spending = previous["spending"] if periods else None
    change = current["spending"] - prior_spending if prior_spending is not None else None
    previous_pct = round(change * 100 / prior_spending, 1) if prior_spending else None
    fingerprint = sha256(json.dumps({
        "current": current,
        "periods": periods,
        "entries": [asdict(entry) for entry in sorted(
            (entry for entry in scoped if entry.day[:7] >= previous["month"]),
            key=lambda entry: (entry.day, entry.id or 0))],
        "budgets": budgets,
    }, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()
    return {
        "month": month, "currency": currency, "current": current, "previous": previous,
        "previous_spending": prior_spending, "previous_pct": previous_pct, "average": average,
        "average_months": len(periods), "comparison_ids": _ids(expenses + [
            entry for entry in previous_rows if entry.kind == "expense"]),
        "drivers": {"category": _drivers(current_rows, previous_rows, "category") if periods else [],
                    "merchant": _drivers(current_rows, previous_rows, "name") if periods else []},
        "largest": [asdict(entry) for entry in biggest],
        "others": _ids([entry for entry in expenses if entry.category == "OTHERS"]),
        "duplicates": duplicate_groups, "overruns": overruns, "fingerprint": fingerprint,
    }


class ReviewProgress:
    def __init__(self, ledger: Ledger):
        self.ledger = ledger
        with ledger.connect() as db:
            db.execute("""CREATE TABLE IF NOT EXISTS monthly_reviews (
                month TEXT NOT NULL, currency TEXT NOT NULL, ledger_complete INTEGER NOT NULL DEFAULT 0,
                passbook_checked INTEGER NOT NULL DEFAULT 0, reviewed_fingerprint TEXT, reviewed_at TEXT,
                PRIMARY KEY(month, currency)
            )""")

    @staticmethod
    def attach(db, month: str, currency: str, snapshot: dict) -> dict:
        row = db.execute("SELECT * FROM monthly_reviews WHERE month=? AND currency=?", (month, currency)).fetchone()
        manual = {"ledger_complete": bool(row and row["ledger_complete"]),
                  "passbook_checked": bool(row and row["passbook_checked"])}
        previous = row["reviewed_fingerprint"] if row else None
        status = "Not reviewed"
        if previous:
            status = ("Reviewed" if previous == snapshot["fingerprint"] and all(manual.values())
                      else "Review needs updating")
        return {**snapshot, "manual": manual, "status": status, "reviewed_at": row["reviewed_at"] if row else None}

    def save(self, month: str, currency: str, snapshot, fingerprint: str,
             complete: bool, passbook_checked: bool, mark_reviewed: bool) -> dict:
        with self.ledger.connect() as db:
            # Lock ledger and budget writers while checking the reviewed snapshot.
            db.execute("BEGIN IMMEDIATE")
            current = snapshot(db)
            if fingerprint != current["fingerprint"]:
                raise LedgerError("The ledger or budgets changed. Refresh the review before saving your checks.")
            if mark_reviewed and not (complete and passbook_checked):
                raise LedgerError("Confirm both manual checks before marking the month reviewed.")
            db.execute("""INSERT INTO monthly_reviews(month,currency,ledger_complete,passbook_checked)
                VALUES(?,?,?,?) ON CONFLICT(month,currency) DO UPDATE SET
                ledger_complete=excluded.ledger_complete, passbook_checked=excluded.passbook_checked""",
                       (month, currency, complete, passbook_checked))
            if mark_reviewed:
                db.execute("""UPDATE monthly_reviews SET reviewed_fingerprint=?, reviewed_at=?
                    WHERE month=? AND currency=?""",
                           (fingerprint, datetime.now(timezone.utc).isoformat(timespec="seconds"), month, currency))
            return self.attach(db, month, currency, current)
