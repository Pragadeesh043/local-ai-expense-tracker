import json
from datetime import date
from types import SimpleNamespace

import httpx
import pytest

from expense_tracker.agents import DesktopAgents
from expense_tracker.config import Settings
from expense_tracker.ledger import Entry, LedgerError
from expense_tracker.llm import OllamaError

DAY = date(2026, 11, 22)


class ScriptedModel:
    def __init__(self, *replies):
        self.replies = iter(replies)
        self.calls = []

    def bind(self, **kwargs):
        assert kwargs["format"]["type"] == "object"
        return self

    def invoke(self, messages):
        self.calls.append(messages)
        result = next(self.replies)
        if isinstance(result, Exception):
            raise result
        return SimpleNamespace(content=json.dumps(result) if not isinstance(result, str) else result)


def route(*assignments):
    return {"assignments": [{"kind": kind, "text": text} for kind, text in assignments]}


def worker(*entries):
    return {"entries": [
        {"assignment": index, "kind": kind, "name": name, "amount": amount, "currency": "INR",
         "date_text": "", "category": "OTHERS", "payment": "Unknown"}
        for index, kind, name, amount in entries
    ], "clarification": ""}


def test_mixed_note_delegates_and_restores_order():
    model = ScriptedModel(route(("income", "salary 75000 today"), ("expense", "cab 490 UPI yesterday")),
                          worker((1, "expense", "cab", 490)), worker((0, "income", "salary", 75000)))
    result, review = DesktopAgents(Settings(), model).log("salary 75000 today + cab 490 UPI yesterday", DAY)
    assert [(item.kind, item.cents, item.day, item.payment) for item in result] == [
        ("income", 7500000, "2026-11-22", ""), ("expense", 49000, "2026-11-21", "UPI")]
    assert not review
    assert "salary" not in model.calls[1][1][1]
    assert "cab" not in model.calls[2][1][1]


@pytest.mark.parametrize(("kind", "snippet", "name"), [("income", "salary 490", "salary"), ("expense", "cab 490", "cab")])
def test_single_kind_only_calls_one_specialist(kind, snippet, name):
    model = ScriptedModel(route((kind, snippet)), worker((0, kind, name, 490)))
    entries, review = DesktopAgents(Settings(), model).log(snippet, DAY)
    assert [entry.kind for entry in entries] == [kind]
    assert not review
    assert len(model.calls) == 2


def test_failed_worker_repairs_once_and_requires_review():
    model = ScriptedModel(route(("income", "salary 75000"), ("expense", "cab 490")),
                          "bad", "still bad", worker((0, "income", "salary", 75000)))
    entries, review = DesktopAgents(Settings(), model).log("salary 75000 + cab 490", DAY)
    assert len(entries) == 1
    assert "specialist failed" in review
    assert len(model.calls) == 4


def test_conflicting_entry_requires_review():
    model = ScriptedModel(route(("expense", "cab 490"), ("income", "salary 75000")),
                          worker((1, "expense", "cab", 490)), worker((1, "income", "salary", 75000)))
    entries, review = DesktopAgents(Settings(), model).log("cab 490 + salary 75000", DAY)
    assert [entry.kind for entry in entries] == ["income"]
    assert "conflicting" in review


def test_offline_queries_and_unreachable_ollama():
    agents = DesktopAgents(Settings(), ScriptedModel(ConnectionError()))
    assert "Closing balance" in agents.ask("Closing balance last month", [], "INR", DAY)
    assert agents.ask("12 * 5", [], "INR", DAY) == "12 * 5 = 60"
    with pytest.raises(OllamaError):
        agents.ask("How much did I spend on groceries?", [], "INR", DAY)


def test_invalid_route_preserves_note_by_raising():
    agents = DesktopAgents(Settings(), ScriptedModel("bad", "bad"))
    with pytest.raises(LedgerError):
        agents.log("cab 490", DAY)


def test_ollama_requests_disable_thinking_for_each_role(monkeypatch):
    replies = iter([route(("income", "salary 100"), ("expense", "cab 50")),
                    worker((1, "expense", "cab", 50)), worker((0, "income", "salary", 100)),
                    {"action": "totals", "kind": "expense"}])
    body = []

    def handler(request):
        body.append(json.loads(request.content))
        return httpx.Response(200, json={
            "model": "qwen3.5:4b", "done": True, "message": {"role": "assistant", "content": json.dumps(next(replies))},
        })

    from expense_tracker import agents as module
    real = module.ChatOllama

    def mock_model(**kwargs):
        kwargs["client_kwargs"]["transport"] = httpx.MockTransport(handler)
        return real(**kwargs)

    monkeypatch.setattr(module, "ChatOllama", mock_model)
    agents = DesktopAgents(Settings(model="qwen3.5:4b"))
    entries, _ = agents.log("salary 100 + cab 50", DAY)
    assert "50.00" in agents.ask("How much did I spend?", entries, "INR", DAY)
    assert [request["think"] for request in body] == [False] * 4

def test_ask_lists_every_other_transaction_for_current_and_selected_month():
    entries = [
        Entry("expense", "2026-11-01", 100, "INR", f"Other {i}", "OTHERS", "Cash")
        for i in range(40)
    ] + [
        Entry("expense", "2026-10-15", 100, "INR", "Past other", "OTHERS", "UPI"),
        Entry("expense", "2026-11-01", 100, "INR", "Food only", "FOOD", "Cash"),
    ]
    agents = DesktopAgents(Settings(), ScriptedModel())
    question = "show every transaction from the other category this month"
    result = agents.ask(question, entries, "INR", DAY)
    assert "40 matching transactions" in result
    assert result.count(" |  OTHERS") == 40
    assert "Food only" not in result and "Past other" not in result
    selected = agents.ask(question.replace("this month", "the selected month"), entries, "INR", DAY,
                          selected_month="2026-10")
    assert "Past other" in selected and "Other 0" not in selected


def test_ask_gives_analysis_specialist_app_context_and_app_help():
    model = ScriptedModel({"action": "app_help", "help_topic": "transactions"})
    agents = DesktopAgents(Settings(), model)
    result = agents.ask("Where do I edit an existing entry?", [], "INR", DAY, selected_month="2026-10")
    assert "select a row" in result.lower()
    assert "Dashboard month: 2026-10" in model.calls[0][0][1]
    assert "OTHERS" in model.calls[0][0][1]
