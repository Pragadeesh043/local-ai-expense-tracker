from dataclasses import replace
from datetime import date
from pathlib import Path
from runpy import run_path

from expense_tracker.config import Settings
from expense_tracker.ledger import Entry
from expense_tracker.ledger_assistant import Query, run_query
from expense_tracker.web_desktop import DesktopBridge, dashboard, follow_up


def app(tmp_path):
    return DesktopBridge(replace(Settings(), model="qwen3.5:4b"),
                         tmp_path, tmp_path / "missing.xlsx", tmp_path / "report.xlsx")


def expense(day, cents, code="INR", name="Cafe"):
    return Entry("expense", day, cents, code, name, "FOOD", "Cash")


def test_dashboard_preserves_negative_balance_across_empty_months():
    data = dashboard([expense("2026-01-04", 500), expense("2026-04-05", 700),
                      expense("2026-05-07", 900, "USD")], "2026-05", "INR")
    assert len(data["history"]) == 12
    assert data["current"]["opening"] == data["current"]["closing"] == -1200
    assert data["current"]["spending"] == 0
    assert data["previous"]["spending"] == 700
    assert data["categories"] == []


def test_recurring_budgets_keep_periods_and_currency_separate(tmp_path):
    desktop = app(tmp_path)
    desktop.ledger.add([expense("2026-11-04", 48000), expense("2026-11-04", 99000, "USD")])
    for when, amount in (("2026-09", "500"), ("2026-11", "300"), ("2027-01", "0")):
        response = desktop.call("budget_save", {"month": when, "currency": "INR", "category": "FOOD", "amount": amount})
        assert response["ok"], response
    def food(month, currency="INR"):
        result = desktop.call("dashboard", {"month": month, "currency": currency})
        return next(row for row in result["value"]["budgets"] if row["category"] == "FOOD")
    assert food("2026-10")["limit"] == 50000
    assert food("2026-11")["remaining"] == -18000
    assert food("2026-12")["remaining"] == 30000
    assert food("2027-01")["limit"] is None
    assert food("2026-11", "USD")["limit"] is None


def test_ask_follow_up_carries_effective_filters_and_row_ids(tmp_path, monkeypatch):
    desktop = app(tmp_path)
    ids = desktop.ledger.add([expense("2026-11-04", 500), expense("2026-12-04", 900)])
    def initial(question, rows, currency, **kwargs):
        plan = Query(action="list", category="FOOD", currency="INR", start=date(2026,12,1), end=date(2026,12,31))
        return run_query(plan, rows, currency), plan
    monkeypatch.setattr(desktop.agents, "ask_result", initial)
    request = {"text":"Food transactions in December", "month":"2026-11", "currency":"USD"}
    assert desktop.call("ask", request)["value"]["ids"] == [ids[1]]
    result = desktop.call("ask", {**request,"text":"What about the selected month?"})
    assert result["value"]["ids"] == [ids[0]]
    assert result["value"]["filters"]["currency"] == "INR"
    assert desktop.call("clear_ask")["ok"]
    assert not desktop.call("ask", {**request,"text":"What about last month?"})["ok"]
    assert follow_up("How much was lunch?", desktop.previous, date.today(), "2026-11") is None


def test_private_passbook_keeps_skipped_pages_and_requires_confirmation(tmp_path, monkeypatch):
    from expense_tracker import passbook
    fixture = run_path(str(Path(__file__).with_name("test_passbook.py")))
    pdf = tmp_path / "sample.pdf"
    pdf.write_bytes(fixture["text_pdf"]([fixture["PAGE1"], [(70, 80, "Unreadable")], fixture["PAGE2"]]))
    desktop = app(tmp_path)
    monkeypatch.setattr(desktop, "_pick", lambda _: pdf)
    monkeypatch.setattr(passbook, "_ocr", lambda *_: [])
    result = desktop.call("passbook_open")
    assert result["ok"], result
    rows = result["value"]
    assert rows[2]["skipped"] and rows[3]["page"] == 3
    assert fixture["SECRET"] not in repr(rows)
    assert desktop.ledger.entries() == []
    assert not desktop.call("passbook_save", {"approved":[3], "confirmed":[]})["ok"]
    assert desktop.call("passbook_save", {"approved":[0], "confirmed":[]})["ok"]
    assert len(desktop.ledger.entries()) == 1


def test_desktop_write_defers_locked_excel_and_can_undo(tmp_path, monkeypatch):
    from dataclasses import asdict
    from expense_tracker import web_desktop
    desktop=app(tmp_path)
    actual=web_desktop.sync_report
    def locked(*args,**kwargs):
        raise PermissionError
    monkeypatch.setattr(web_desktop,"sync_report",locked)
    assert desktop.call("save",{"entries":[asdict(expense("2026-11-04",500))]})["ok"]
    assert desktop.pending and len(desktop.ledger.entries())==1
    monkeypatch.setattr(web_desktop,"sync_report",actual)
    assert "up to date" in desktop.call("status")["value"]["excel"]
    assert desktop.call("undo")["ok"]
    assert desktop.ledger.entries()==[]
