from dataclasses import replace

from expense_tracker.config import Settings
from expense_tracker.ledger import Entry
from expense_tracker.web_desktop import DesktopBridge


def open_app(path):
    return DesktopBridge(replace(Settings(), model="qwen3.5:4b"), path, path / "none.xlsx", path / "report.xlsx")


def expense(day, cents, *, category="FOOD", merchant="Cafe", currency="INR"):
    return Entry("expense", day, cents, currency, merchant, category, "UPI")


def call(app, operation, **payload):
    result = app.call(operation, payload)
    assert result["ok"], result
    return result["value"]


def test_review_reuses_dashboard_and_scopes_findings(tmp_path):
    app = open_app(tmp_path)
    oct_id, nov_id, a, b, largest, _ = app.ledger.add([
        expense("2026-10-01", 600),
        expense("2026-11-01", 300, merchant="cafe"),
        expense("2026-12-03", 100, category="OTHERS", merchant="Kiosk"),
        expense("2026-12-03", 100, category="OTHERS", merchant=" kiosk "),
        expense("2026-12-09", 900),
        expense("2026-12-09", 50000, currency="USD"),
    ])
    period = {"month": "2026-12", "currency": "INR"}
    call(app, "budget_save", **period, category="FOOD", amount="5")
    snapshot = call(app, "review", **period)
    assert snapshot["current"] == call(app, "dashboard", **period)["current"]
    assert snapshot["current"]["closing"] == -2000
    assert snapshot["average"] == 450 and snapshot["average_months"] == 2
    assert snapshot["previous_spending"] == 300
    assert snapshot["comparison_ids"] == [largest, b, a, nov_id] and oct_id not in snapshot["comparison_ids"]
    assert snapshot["drivers"]["merchant"][0]["ids"] == [largest, nov_id]
    assert snapshot["largest"][0]["id"] == largest
    assert set(snapshot["others"]) == {a, b}
    assert set(snapshot["duplicates"][0]["ids"]) == {a, b}
    assert snapshot["overruns"][0]["ids"] == [largest]
    assert snapshot["overruns"][0]["remaining"] == -400
    assert len(app.ledger.entries()) == 6


def test_first_month_and_empty_months(tmp_path):
    app = open_app(tmp_path)
    app.ledger.add([expense("2026-08-01", 900)])
    first = call(app, "review", month="2026-08", currency="INR")
    assert first["average"] is None and first["previous_spending"] is None
    assert first["drivers"] == {"merchant": [], "category": []}
    later = call(app, "review", month="2026-11", currency="INR")
    assert later["current"]["opening"] == later["current"]["closing"] == -900
    assert later["average"] == 300 and later["average_months"] == 3
    assert later["previous_spending"] == 0 and later["previous_pct"] is None
    assert call(app, "review", month="2026-11", currency="USD")["average"] is None


def test_checklist_is_durable_and_reopens_relevant_review(tmp_path):
    app = open_app(tmp_path)
    expense_id, = app.ledger.add([expense("2026-12-15", 900)])
    period = {"month": "2026-12", "currency": "INR"}
    snapshot = call(app, "review", **period)
    payload = {**period, "fingerprint": snapshot["fingerprint"], "ledger_complete": True, "passbook_checked": False}
    assert not app.call("review_save", {**payload, "mark_reviewed": True})["ok"]
    call(app, "review_save", **payload)
    reopened = open_app(tmp_path)
    saved = call(reopened, "review", **period)
    assert saved["manual"] == {"ledger_complete": True, "passbook_checked": False}
    reviewed = call(reopened, "review_save", **{**payload, "passbook_checked": True}, mark_reviewed=True)
    assert reviewed["status"] == "Reviewed" and reviewed["reviewed_at"]
    reopened.ledger.add([expense("2026-12-18", 100, currency="USD"), expense("2027-01-01", 100)])
    assert call(reopened, "review", **period)["status"] == "Reviewed"
    call(reopened, "budget_save", **period, category="FOOD", amount="5")
    stale = call(reopened, "review", **period)
    assert stale["status"] == "Review needs updating"
    assert stale["manual"] == {"ledger_complete": True, "passbook_checked": True}
    response = reopened.call("review_save", {**payload, "passbook_checked": True, "mark_reviewed": True})
    assert not response["ok"] and "changed" in response["error"]
    assert call(reopened, "review_save", **{**payload, "fingerprint": stale["fingerprint"], "passbook_checked": True}, mark_reviewed=True)["status"] == "Reviewed"
    current = next(entry for entry in reopened.ledger.entries() if entry.id == expense_id)
    reopened.ledger.update(current, replace(current, cents=750))
    assert call(reopened, "review", **period)["status"] == "Review needs updating"
