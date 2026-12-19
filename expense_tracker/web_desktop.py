"""Local WebView2 application service. Only named, validated operations cross the bridge."""
from __future__ import annotations

import argparse
from contextlib import nullcontext
from dataclasses import asdict, replace
from datetime import date
import json
import logging
import os
from pathlib import Path
import re
import sys
from threading import Lock
from time import monotonic, sleep
from urllib.parse import urlsplit

from pydantic import BaseModel, ConfigDict, Field
from typing import Literal

from .agents import DesktopAgents
from .config import Settings
from .ledger import Entry, Ledger, LedgerError, as_cents
from .ledger_assistant import Query, _balance_query, matching_rows, run_query
from .ledger_report import breakdown, month_groups, monthly_balances, sync_report
from .llm import OllamaClient, OllamaError
from .monthly_review import ReviewProgress, review_snapshot
from .passbook import PasswordRequired, Row, import_approved, read_passbook, reconcile, safe_entry
from .schema import Category, PaymentMethod


def month_key(value: str) -> str:
    if not re.fullmatch(r"[1-9]\d{3}-(?:0[1-9]|1[0-2])", value):
        raise LedgerError("Choose a complete month.")
    return value


def currency_code(value: str) -> str:
    if not re.fullmatch(r"[A-Z]{3}", value):
        raise LedgerError("Choose a three-letter currency code.")
    return value


def shift_month(month: str, offset: int) -> str:
    year, current = map(int, month_key(month).split("-"))
    year, current = divmod(year * 12 + current - 1 + offset, 12)
    return f"{year:04d}-{current + 1:02d}"


def dashboard(entries: list[Entry], month: str, currency: str) -> dict:
    groups = month_groups([entry for entry in entries if entry.currency == currency])
    months = [shift_month(month, offset) for offset in range(-11, 1)]
    for value in months:
        groups.setdefault((value, currency), [])
    balances = monthly_balances(groups)

    def figures(value):
        item = balances[value, currency]
        return {"month": value, **asdict(item), "closing": item.closing,
                "savings": item.net_change / item.income if item.income else None}

    rows = groups[month, currency]
    return {"current": figures(month), "previous": figures(months[-2]), "history": [figures(m) for m in months],
            "categories": breakdown(rows, "category"), "merchants": breakdown(rows, "name"),
            "payments": breakdown(rows, "payment")}


class Budgets:
    def __init__(self, ledger: Ledger):
        self.ledger = ledger
        with ledger.connect() as db:
            db.execute("""CREATE TABLE IF NOT EXISTS category_budgets (
                currency TEXT NOT NULL, category TEXT NOT NULL, starting_month TEXT NOT NULL,
                cents INTEGER NOT NULL CHECK(cents >= 0), PRIMARY KEY(currency, category, starting_month)
            )""")

    def save(self, month: str, code: str, category: Category, amount: str) -> None:
        month, code = month_key(month), currency_code(code)
        cents = 0 if amount.strip() in {"0", "0.0", "0.00"} else as_cents(amount)
        with self.ledger.connect() as db:
            db.execute("INSERT OR REPLACE INTO category_budgets VALUES (?, ?, ?, ?)",
                       (code, category.value, month, cents))

    def read(self, entries: list[Entry], month: str, code: str, *, connection=None) -> list[dict]:
        with (self.ledger.connect() if connection is None else nullcontext(connection)) as db:
            limits = {r["category"]: r["cents"] for r in db.execute(
                """SELECT category, cents FROM category_budgets
                   WHERE currency=? AND starting_month<=? ORDER BY starting_month""", (code, month))}
        spent = dict(breakdown([e for e in entries if e.currency == code and e.day[:7] == month], "category"))
        return [{"category": c.value, "limit": limits.get(c.value) or None, "spent": spent.get(c.value, 0),
                 "remaining": limits[c.value] - spent.get(c.value, 0) if limits.get(c.value) else None}
                for c in Category]


_FOLLOW = re.compile(r"(?:(?:what|how) about|and|same for)\s+(.*)", re.I)


def follow_up(text: str, previous: Query | None, today: date, selected: str) -> Query | None:
    match = _FOLLOW.fullmatch(text.strip().removesuffix("?"))
    if not match:
        return None
    if previous is None:
        raise LedgerError("Ask a ledger question first so I know which filters to keep.")
    period = match[1].strip().casefold()
    if period in {"the selected month", "selected month", "dashboard month"}:
        month, year = date.fromisoformat(month_key(selected) + "-01").strftime("%B %Y").split()
        period = f"{month} {year}"
    bounds = _balance_query(f"balance {period}", today)
    if bounds is not None:
        if previous.action == "compare":
            raise LedgerError("Specify two periods for a new comparison.")
        return previous.model_copy(update={"start": bounds.start, "end": bounds.end})
    label = period.removeprefix("the ").removesuffix(" category")
    category = {"other": Category.OTHERS, "groceries": Category.GROCERY}.get(label)
    if category is None:
        category = next((value for value in Category if label == value.value.casefold()), None)
    if category is not None:
        return previous.model_copy(update={"category": category, "kind": "expense"})
    code = re.fullmatch(r"(?:in )?([a-z]{3})", period)
    if code:
        return previous.model_copy(update={"currency": code[1].upper()})
    raise LedgerError("Specify one change, such as last month, the food category, or in USD.")


class Input(BaseModel):
    model_config = ConfigDict(extra="forbid")


class Period(Input):
    month: str
    currency: str


class ReviewInput(Period):
    fingerprint: str = Field(pattern=r"^[0-9a-f]{64}$")
    ledger_complete: bool
    passbook_checked: bool
    mark_reviewed: bool = False


class BudgetInput(Period):
    category: Category
    amount: str = Field(max_length=24)


class TextInput(Input):
    text: str = Field(min_length=1, max_length=3000)


class AskInput(Period, TextInput):
    pass


class EntryInput(Input):
    model_config = ConfigDict(extra="forbid", strict=True)

    day: str
    kind: Literal["expense", "income"]
    cents: int
    currency: str
    name: str = Field(max_length=200)
    category: str = ""
    payment: str = ""
    note: str = Field(default="", max_length=3000)
    id: int | None = Field(default=None, gt=0)

    def entry(self):
        return Entry(self.kind, self.day, self.cents, self.currency, self.name,
                     self.category if self.kind == "expense" else "",
                     self.payment if self.kind == "expense" else "", self.note)


class SaveInput(Input):
    entries: list[EntryInput] = Field(min_length=1, max_length=20)
    draft: bool = False


class RowInput(Input):
    index: int = Field(ge=0)


class EditRow(RowInput):
    entry: EntryInput


class PairRow(RowInput):
    id: int | None = Field(default=None, gt=0)


class ImportRows(Input):
    approved: list[int] = Field(min_length=1, max_length=10000)
    confirmed: list[int] = Field(max_length=10000)


class Identity(Input):
    id: int = Field(gt=0)


class DesktopBridge:
    def __init__(self, settings: Settings, data: Path, source: Path, report: Path):
        self.settings, self.source, self.report = settings, source, report
        self.code = currency_code(settings.default_currency.strip().upper())
        self.ledger = Ledger(data / "transactions.sqlite3")
        self.budgets = Budgets(self.ledger)
        self.reviews = ReviewProgress(self.ledger)
        self.agents = DesktopAgents(settings)
        self.window = None
        self.previous: Query | None = None
        self.draft: list[Entry] | None = None
        self.undo: list[int] = []
        self.passbook: list[Row] = []
        self.snapshot: list[Entry] = []
        self.pairs: dict[int, int] = {}
        self.export_state = "Excel report ready."
        self.pending = False
        self.lock = Lock()
        self.initial_warning = ""
        try:
            self.ledger.import_once(source, settings.sheet_name, self.code)
        except LedgerError as exc:
            self.initial_warning = str(exc)
        self._export()
        self._operations = {
            "bootstrap": (Input, self._bootstrap), "dashboard": (Period, self._dashboard),
            "transactions": (Input, lambda _: [asdict(e) for e in self.ledger.entries()]),
            "review": (Period, self._review), "review_save": (ReviewInput, self._review_save),
            "budget_save": (BudgetInput, self._budget), "parse": (TextInput, self._parse),
            "save": (SaveInput, self._save), "delete": (Identity, self._delete),
            "undo": (Input, self._undo), "ask": (AskInput, self._ask),
            "clear_ask": (Input, self._clear_ask), "open_report": (Input, self._open_report),
            "retry": (Input, lambda _: self._export(force=True)), "status": (Input, self._status),
            "check_model": (Input, self._check_model), "import_workbook": (Input, self._workbook),
            "passbook_open": (Input, self._passbook_open), "passbook_edit": (EditRow, self._passbook_edit),
            "passbook_pair": (PairRow, self._passbook_pair), "passbook_save": (ImportRows, self._passbook_save),
            "passbook_close": (Input, self._passbook_close), "passbook_refresh": (Input, self._passbook_refresh),
        }

    def call(self, operation: str, payload: dict | None = None) -> dict:
        if not isinstance(operation, str) or operation not in self._operations:
            return {"ok": False, "error": "Unknown desktop operation."}
        schema, handle = self._operations[operation]
        with self.lock:
            try:
                return {"ok": True, "value": handle(schema.model_validate({} if payload is None else payload))}
            except (LedgerError, OllamaError) as exc:
                return {"ok": False, "error": str(exc)}
            except Exception as exc:
                logging.warning("Desktop operation %s failed (%s)", operation, type(exc).__name__)
                return {"ok": False, "error": "This operation could not be completed. Check the input and try again."}

    def _bootstrap(self, _):
        entries = self.ledger.entries()
        return {"currency": self.code, "month": date.today().isoformat()[:7], "model": self.settings.model,
                "currencies": sorted({self.code, *(e.currency for e in entries)}),
                "categories": [c.value for c in Category], "payments": [p.value for p in PaymentMethod],
                "report": str(self.report), "warning": self.initial_warning, **self._status(None)}

    def _dashboard(self, request):
        month, code = month_key(request.month), currency_code(request.currency)
        rows = self.ledger.entries()
        return {**dashboard(rows, month, code), "budgets": self.budgets.read(rows, month, code)}

    def _review_snapshot(self, db, month, code):
        entries = self.ledger.all_from(db)
        figures = dashboard(entries, month, code)
        return review_snapshot(entries, figures, self.budgets.read(entries, month, code, connection=db), code)

    def _review(self, request):
        month, code = month_key(request.month), currency_code(request.currency)
        with self.ledger.connect() as db:
            db.execute("BEGIN")
            return self.reviews.attach(db, month, code, self._review_snapshot(db, month, code))

    def _review_save(self, request):
        month, code = month_key(request.month), currency_code(request.currency)
        return self.reviews.save(
            month, code, lambda db: self._review_snapshot(db, month, code), request.fingerprint,
            request.ledger_complete, request.passbook_checked, request.mark_reviewed,
        )

    def _budget(self, request):
        self.budgets.save(request.month, request.currency, request.category, request.amount)

    def _parse(self, request):
        self.draft = None
        entries, warning = self.agents.log(request.text)
        self.draft = entries
        known = self.ledger.entries()
        duplicate = any(e.kind == v.kind and e.day == v.day and e.currency == v.currency and e.cents == v.cents
                        and e.name.casefold() == v.name.casefold() and v.note.strip().casefold() == request.text.strip().casefold()
                        for e in entries for v in known)
        return {"entries": [asdict(e) for e in entries],
                "warning": warning or ("A matching entry from this note already exists. Review before saving." if duplicate else "")}

    def _save(self, request):
        edits = [item.entry() for item in request.entries]
        ids = [item.id for item in request.entries if item.id is not None]
        if ids:
            if len(edits) != 1 or len(ids) != 1:
                raise LedgerError("Edit one transaction at a time.")
            previous = self._find(ids[0])
            self.ledger.update(previous, edits[0])
        else:
            if request.draft and self.draft is None:
                raise LedgerError("Parse the note again before saving.")
            if not request.draft and len(edits) != 1:
                raise LedgerError("Add one manual transaction at a time.")
            self.undo = self.ledger.add(edits)
        self.draft = None
        return self._export()

    def _find(self, entry_id):
        for entry in self.ledger.entries():
            if entry.id == entry_id:
                return entry
        raise LedgerError("That transaction no longer exists.")

    def _delete(self, request):
        self._find(request.id)
        self.ledger.remove([request.id])
        self.undo = [item for item in self.undo if item != request.id]
        return self._export()

    def _undo(self, _):
        if not self.undo:
            raise LedgerError("No recent save to undo.")
        self.ledger.remove(self.undo)
        self.undo = []
        return self._export()

    def _ask(self, request):
        code, month = currency_code(request.currency), month_key(request.month)
        rows = self.ledger.entries()
        plan = follow_up(request.text, self.previous, date.today(), month)
        if plan is None:
            answer, plan = self.agents.ask_result(request.text, rows, code, selected_month=month)
        else:
            answer = run_query(plan, rows, code)
        if plan:
            self.previous = plan
        matched = matching_rows(plan, rows) if plan else []
        return {"answer": answer, "filters": plan.model_dump(mode="json") if plan else None,
                "ids": [entry.id for entry in matched]}

    def _clear_ask(self, _):
        self.previous = None

    def _export(self, *, force=False):
        try:
            sync_report(self.ledger, self.report, self.code, force=force)
            self.pending = False
            self.export_state = "Excel report is up to date."
        except (PermissionError, OSError):
            self.pending = True
            self.export_state = "Excel update pending. Close the report in Excel to let the app retry."
        except LedgerError as exc:
            self.pending = False
            self.export_state = str(exc)
        return {"excel": self.export_state, "undo": bool(self.undo)}

    def _status(self, _):
        return self._export() if self.pending else {"excel": self.export_state, "undo": bool(self.undo)}

    def _open_report(self, _):
        if not self.report.is_file():
            raise LedgerError("The Excel report is unavailable. Retry the export in Settings.")
        os.startfile(self.report)

    def _check_model(self, _):
        return {"installed": self.settings.model in OllamaClient(
            self.settings.ollama_url, self.settings.model, self.settings.timeout_s, think=False).health()}

    def _pick(self, filters):
        import webview
        choice = self.window.create_file_dialog(webview.FileDialog.OPEN, file_types=(filters,), allow_multiple=False)
        return Path(choice[0]) if choice else None

    def _workbook(self, _):
        path = self._pick("Excel workbook (*.xlsx)")
        if path is None:
            return None
        if path.resolve() == self.report.resolve():
            raise LedgerError("Choose the original workbook, separate from the generated report.")
        count = self.ledger.import_once(path, self.settings.sheet_name, self.code)
        return {"count": count, **self._export()}

    def _password(self):
        import tkinter as tk
        from tkinter import simpledialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        try:
            return simpledialog.askstring("Encrypted passbook", "Enter the PDF password.", show="*", parent=root)
        finally:
            root.destroy()

    def _passbook_open(self, _):
        self._passbook_close(None)
        path = self._pick("PDF passbook (*.pdf)")
        if path is None:
            return []
        password = None
        while True:
            try:
                self.passbook = read_passbook(path, self.code, password)
                break
            except PasswordRequired:
                password = self._password()
                if password is None:
                    return []
        return self._passbook_refresh(None)

    def _passbook_payload(self):
        return [{"page": row.page, "day": row.day, "entry": asdict(row.entry) if row.entry else None,
                 "issues": row.issues, "skipped": row.skipped_page, "status": match.status,
                 "pair": self.pairs.get(i), "candidates": [
                     {"id": e.id, "day": e.day, "name": e.name, "cents": e.cents,
                      "currency": e.currency, "category": e.category} for e in match.candidates]}
                for i, (row, match) in enumerate(zip(self.passbook, reconcile(self.passbook, self.snapshot), strict=True))]

    def _passbook_refresh(self, _):
        self.snapshot = self.ledger.entries()
        self.pairs = {}
        return self._passbook_payload()

    def _row(self, index):
        if not 0 <= index < len(self.passbook) or self.passbook[index].skipped_page:
            raise LedgerError("That passbook row is unavailable.")
        return self.passbook[index]

    def _passbook_edit(self, request):
        row = self._row(request.index)
        entry = safe_entry(request.entry.entry())
        self.passbook[request.index] = replace(row, entry=entry, day=entry.day)
        self.pairs.pop(request.index, None)
        return self._passbook_payload()

    def _passbook_pair(self, request):
        self._row(request.index)
        if request.id is None:
            self.pairs.pop(request.index, None)
        else:
            match = reconcile(self.passbook, self.snapshot)[request.index]
            if request.id not in {e.id for e in match.candidates} or any(
                value == request.id for index, value in self.pairs.items() if index != request.index
            ):
                raise LedgerError("Choose an unused matching ledger transaction.")
            self.pairs[request.index] = request.id
        return self._passbook_payload()

    def _passbook_save(self, request):
        matches = reconcile(self.passbook, self.snapshot)
        approved = []
        for index in sorted(set(request.approved)):
            row = self._row(index)
            if index in self.pairs or row.entry is None:
                raise LedgerError("Remove paired or incomplete rows from approval.")
            if matches[index].status != "No match found" and index not in request.confirmed:
                raise LedgerError("Confirm each possible duplicate or row that needs review.")
            approved.append(row.entry)
        self.undo = import_approved(self.ledger, approved, self.snapshot)
        count = len(self.undo)
        self._passbook_close(None)
        return {"count": count, **self._export()}

    def _passbook_close(self, _):
        self.passbook, self.snapshot, self.pairs = [], [], {}


def require_webview2() -> None:
    if os.name != "nt":
        raise LedgerError("This desktop build requires Windows and Microsoft Edge WebView2 Runtime.")
    import winreg

    key = r"SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for flags in (winreg.KEY_READ | winreg.KEY_WOW64_32KEY, winreg.KEY_READ | winreg.KEY_WOW64_64KEY):
            try:
                with winreg.OpenKey(hive, key, 0, flags) as handle:
                    version, _ = winreg.QueryValueEx(handle, "pv")
                    if version and version != "0.0.0.0":
                        return
            except OSError:
                continue
    raise LedgerError("Install Microsoft Edge WebView2 Runtime to open this build. The previous desktop app can still be launched directly.")


def smoke_window(window, marker: Path) -> None:
    started = monotonic()
    try:
        if not window.events.loaded.wait(20):
            raise RuntimeError("The WebView2 page did not load.")
        while monotonic() - started < 35:
            if window.evaluate_js("document.querySelectorAll('.metric').length === 5 && document.querySelectorAll('canvas').length >= 1"):
                break
            sleep(.25)
        else:
            raise RuntimeError("The React dashboard did not render its charts.")
        window.evaluate_js("Array.from(document.querySelectorAll('nav button')).find(b => b.textContent.includes('Budgets')).click()")
        while monotonic() - started < 40:
            if window.evaluate_js("document.querySelectorAll('.budget').length === 7"):
                break
            sleep(.25)
        else:
            raise RuntimeError("The budget screen did not render.")
        window.evaluate_js("Array.from(document.querySelectorAll('nav button')).find(b => b.textContent.includes('Monthly review')).click()")

        def wait_for(script, message):
            deadline = monotonic() + 8
            while monotonic() < deadline:
                if window.evaluate_js(script):
                    return
                sleep(.15)
            raise RuntimeError(message)

        wait_for("!!document.querySelector('[data-review-ready]') && !!document.querySelector('#month-checklist')",
                 "The monthly review and checklist did not render.")
        window.evaluate_js("document.querySelectorAll('#month-checklist input')[0].click()")
        wait_for("document.querySelectorAll('#month-checklist input')[0].checked && !document.querySelectorAll('#month-checklist input')[1].disabled",
                 "The first checklist confirmation did not save.")
        window.evaluate_js("document.querySelectorAll('#month-checklist input')[1].click()")
        wait_for("Array.from(document.querySelectorAll('#month-checklist button')).some(b => b.textContent === 'Mark reviewed' && !b.disabled)",
                 "The completed checklist could not be marked reviewed.")
        window.evaluate_js("Array.from(document.querySelectorAll('#month-checklist button')).find(b => b.textContent === 'Mark reviewed').click()")
        wait_for("document.querySelector('#month-checklist .badge').textContent === 'Reviewed'",
                 "The checklist did not show its saved review status.")
        marker.write_text(json.dumps({"dashboard": True, "budgets": True, "review": True}), encoding="utf-8")
    except Exception as exc:
        marker.write_text(json.dumps({"error": f"{type(exc).__name__}: {exc}"}), encoding="utf-8")
    finally:
        window.destroy()


def main() -> None:
    import webview

    settings = Settings()
    parser = argparse.ArgumentParser(description="Expense Tracker WebView2 desktop")
    parser.add_argument("--data", type=Path, default=Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "Expense Tracker")
    parser.add_argument("--import-from", type=Path, default=settings.xlsx_path)
    parser.add_argument("--report", type=Path, default=Path.home() / "Documents" / "Expense Tracker" / "expenses.xlsx")
    parser.add_argument("--model", default=os.getenv("EXPENSE_MODEL") or "qwen3.5:4b")
    parser.add_argument("--smoke-result", type=Path, help=argparse.SUPPRESS)
    args = parser.parse_args()
    try:
        require_webview2()
    except LedgerError as exc:
        if os.name == "nt":
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, str(exc), "Expense Tracker", 0x10)
        raise SystemExit(str(exc)) from None
    data, source, report = (p.expanduser().resolve() for p in (args.data, args.import_from, args.report))
    endpoint = urlsplit(settings.ollama_url)
    if endpoint.scheme not in {"http", "https"} or endpoint.hostname not in {"localhost", "127.0.0.1", "::1"}:
        raise SystemExit("Set OLLAMA_URL to a local endpoint.")
    if source == report or report.suffix.lower() != ".xlsx":
        raise SystemExit("Choose a separate .xlsx report path.")
    root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    html = root / "frontend" / "dist" / "index.html"
    if not html.is_file():
        raise SystemExit("Build the frontend before launching the WebView2 app.")
    bridge = DesktopBridge(replace(settings, model=args.model), data, source, report)
    webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = False
    webview.settings["ALLOW_DOWNLOADS"] = False
    bridge.window = webview.create_window("Expense Tracker", url=str(html), width=1280,
                                          height=850, min_size=(840, 640), background_color="#0c1728")
    bridge.window.expose(bridge.call)
    callback = (lambda: smoke_window(bridge.window, args.smoke_result)) if args.smoke_result else None
    webview.start(callback, gui="edgechromium", http_server=True, private_mode=True)
