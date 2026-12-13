"""Local supervisor graph for the desktop Log and Ask screens."""
from __future__ import annotations

import json
from datetime import date
from decimal import Decimal
from typing import Literal, TypedDict

from langchain_ollama import ChatOllama
from langgraph.graph import END, START, StateGraph
from langsmith import tracing_context
from pydantic import BaseModel, ConfigDict, Field, ValidationError

from .config import Settings
from .ledger import Entry, LedgerError
from .ledger_assistant import Draft, NoteResult, Query, _AMOUNTS, _DATE_PATTERN, _NOTE_PROMPT, answer_question, validate_note_result
from .llm import OllamaError


class Assignment(BaseModel):
    model_config = ConfigDict(extra="forbid")

    kind: Literal["expense", "income", "uncertain"]
    text: str = Field(min_length=1)


class Routing(BaseModel):
    model_config = ConfigDict(extra="forbid")

    assignments: list[Assignment] = Field(max_length=20)


class WorkItem(Draft):
    assignment: int


class WorkerResult(BaseModel):
    model_config = ConfigDict(extra="forbid")

    entries: list[WorkItem] = Field(max_length=20)
    clarification: str


class State(TypedDict, total=False):
    screen: Literal["log", "ask"]
    text: str
    today: date
    currency: str
    selected_month: str | None
    ledger: list[Entry]
    assignments: dict[int, Assignment]
    results: dict[str, WorkerResult]
    warnings: list[str]
    query: Query
    note: tuple[list[Entry], str]
    answer: str
    worker_errors: list[str]


class InvalidResponse(LedgerError):
    pass


def make_model(settings: Settings) -> ChatOllama:
    return ChatOllama(
        model=settings.model, base_url=settings.ollama_url, temperature=0, reasoning=False,
        validate_model_on_init=False, client_kwargs={"timeout": settings.timeout_s, "trust_env": False},
    )


class DesktopAgents:
    def __init__(self, settings: Settings, model=None):
        self.settings = settings
        self.model = model if model is not None else make_model(settings)
        graph = StateGraph(State)
        graph.add_node("supervisor", self._route)
        graph.add_node("expense", self._expense)
        graph.add_node("income", self._income)
        graph.add_node("analysis", self._analysis)
        graph.add_node("review", self._review)
        graph.add_edge(START, "supervisor")
        graph.add_conditional_edges("supervisor", self._first)
        graph.add_conditional_edges("expense", self._after_expense)
        graph.add_edge("income", "review")
        graph.add_edge("review", END)
        graph.add_edge("analysis", END)
        self.graph = graph.compile()

    def _request(self, prompt, text, response_type, schema=None):
        schema = schema if schema is not None else response_type.model_json_schema()
        for attempt in range(2):
            instruction = prompt
            if attempt:
                instruction += "\nThe previous response did not match the schema. Return one valid JSON object."
            try:
                reply = self.model.bind(format=schema).invoke([("system", instruction), ("human", text)])
            except Exception as exc:
                raise OllamaError("The local Ollama request failed. Check that Ollama and the selected model are available.") from exc
            try:
                return response_type.model_validate(json.loads(reply.content))
            except (ValidationError, ValueError, TypeError):
                continue
        raise InvalidResponse("Ollama returned invalid structured data twice. Try a simpler request.")

    def log(self, text: str, today: date | None = None) -> tuple[list[Entry], str]:
        text = text.strip()
        if not 1 <= len(text) <= 3000:
            raise LedgerError("Enter a transaction note between 1 and 3,000 characters.")
        return self._invoke({
            "screen": "log", "text": text, "today": today or date.today(),
            "currency": self.settings.default_currency,
        })["note"]

    def ask(self, text: str, entries: list[Entry], currency: str, today: date | None = None, *, selected_month: str | None = None) -> str:
        return self.ask_result(text, entries, currency, today, selected_month=selected_month)[0]

    def ask_result(self, text: str, entries: list[Entry], currency: str, today: date | None = None,
                   *, selected_month: str | None = None) -> tuple[str, Query | None]:
        result = self._invoke({
            "screen": "ask", "text": text, "ledger": entries, "currency": currency, "selected_month": selected_month,
            "today": today or date.today(),
        })
        return result["answer"], result.get("query")

    def _invoke(self, state: State) -> State:
        with tracing_context(enabled=False):
            return self.graph.invoke(state)

    def _route(self, state: State) -> dict:
        if state["screen"] == "ask":
            return {}
        note = state["text"]
        route = self._request(
            f"Today is {state['today']}. Default currency: {state['currency']}. "
            "Route completed personal transactions to expense or income specialists. "
            "Return one assignment per transaction, in original order. Copy each transaction "
            "as a distinct exact substring, including its amount and any attached dates or payment words. "
            "Never invent text or include hypothetical transactions. Use uncertain only when it is unclear "
            "whether money was paid or received. Relative dates such as yesterday and amounts without an "
            "explicit currency are valid. Use expense for cab 490 UPI yesterday and income for salary 75000 today.",
            note, Routing,
        )
        cursor = 0
        assignments = {}
        warnings = []
        for index, item in enumerate(route.assignments):
            text = item.text.strip()
            position = note.find(text, cursor) if text else -1
            if position == -1:
                warnings.append("Check the original note. An assignment could not be matched in order.")
            else:
                cursor = position + len(text)
                if item.kind == "uncertain":
                    warnings.append("Check whether each item was an expense or income.")
                else:
                    assignments[index] = item
        return {"assignments": assignments, "results": {}, "warnings": warnings, "worker_errors": []}

    @staticmethod
    def _first(state: State) -> Literal["expense", "income", "analysis", "review"]:
        if state["screen"] == "ask":
            return "analysis"
        if any(item.kind == "expense" for item in state["assignments"].values()):
            return "expense"
        return DesktopAgents._after_expense(state)

    @staticmethod
    def _after_expense(state: State) -> Literal["income", "review"]:
        return "income" if any(item.kind == "income" for item in state["assignments"].values()) else "review"

    def _worker(self, state: State, kind: str) -> dict:
        jobs = {index: item.text for index, item in state["assignments"].items() if item.kind == kind}
        prompt = (
            _NOTE_PROMPT + f"\nYou are the {kind} specialist. Only return kind {kind}. "
            f"Today is {state['today']}. Default currency: {state['currency']}. "
            "The input maps assignment numbers to exact note snippets. Return one entry per "
            "assignment and include its integer assignment number. Report unclear assignments in clarification."
        )
        try:
            result = self._request(prompt, json.dumps(jobs, ensure_ascii=False), WorkerResult)
        except (InvalidResponse, OllamaError) as exc:
            warnings = [*state["warnings"], f"The {kind} specialist failed. Review any missing entries."]
            results = {**state["results"], kind: WorkerResult(entries=[], clarification="")}
            return {"warnings": warnings, "results": results, "worker_errors": [*state["worker_errors"], str(exc)]}
        return {"results": {**state["results"], kind: result}}

    def _expense(self, state: State) -> dict:
        return self._worker(state, "expense")

    def _income(self, state: State) -> dict:
        return self._worker(state, "income")

    def _review(self, state: State) -> dict:
        warnings = list(state["warnings"])
        assignments = state["assignments"]
        drafts = {}
        rejected = set()
        for kind, result in state["results"].items():
            if result.clarification.strip():
                warnings.append(result.clarification)
            for entry in result.entries:
                index = entry.assignment
                assigned = assignments.get(index)
                if assigned is None or assigned.kind != kind or entry.kind != kind:
                    warnings.append("Check the note. A specialist returned a conflicting entry.")
                    continue
                if index in drafts or index in rejected:
                    rejected.add(index)
                    drafts.pop(index, None)
                    warnings.append("Check the note. A specialist returned duplicate entries.")
                else:
                    amounts = {Decimal(value.replace(",", "")) for value in
                               _AMOUNTS.findall(_DATE_PATTERN.sub(" ", assigned.text))}
                    if entry.amount not in amounts:
                        warnings.append("Check the amount against its original transaction.")
                    drafts[index] = Draft.model_validate(entry.model_dump(exclude={"assignment"}))
        if assignments.keys() != drafts.keys():
            warnings.append("Some entries are missing. Review the draft against the original note.")
        if not drafts and state["worker_errors"]:
            raise LedgerError(state["worker_errors"][0])
        result = NoteResult(
            entries=[drafts[index] for index in sorted(drafts)],
            clarification=" ".join(dict.fromkeys(warnings)),
        )
        return {"note": validate_note_result(state["text"], self.settings, state["today"], result)}

    def _analysis(self, state: State) -> dict:
        result = {}

        def query(prompt, text, schema):
            plan = self._request(prompt, text, Query, schema)
            return plan.model_dump()

        class AnalysisClient:
            chat_json = staticmethod(query)

        result["answer"] = answer_question(
            state["text"], state["ledger"], state["currency"], AnalysisClient(), today=state["today"],
            selected_month=state.get("selected_month"), on_query=lambda plan: result.update(query=plan),
        )
        return result
