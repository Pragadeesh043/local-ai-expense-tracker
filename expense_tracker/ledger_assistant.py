"""Turn local model output into validated entries and read-only queries."""
from __future__ import annotations

import ast
import operator
import re
from calendar import month_name, monthrange
from collections import Counter
from collections.abc import Callable
from datetime import date
from decimal import Decimal, DecimalException, localcontext
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, ValidationError

from .config import Settings
from .dates import _NOTE_PATTERNS, parse_date_phrase, resolve_item_date
from .ledger import Entry, LedgerError, as_cents, money
from .ledger_report import breakdown, totals
from .llm import OllamaClient
from .schema import Category, PaymentMethod


class Draft(BaseModel):
    model_config = ConfigDict(extra="forbid")

    kind: Literal["expense", "income"]
    amount: Decimal
    date_text: str
    currency: str
    name: str
    category: Category
    payment: PaymentMethod


class NoteResult(BaseModel):
    model_config = ConfigDict(extra="forbid")

    entries: list[Draft] = Field(max_length=20)
    clarification: str


_NOTE_PROMPT = """Extract personal transactions from the user's note as JSON.
Use entries for the transactions, clarification for a short question if any transaction is ambiguous.
Return one entry per stated amount, in the input order, and never sum them. Income is money
received, and expense is money paid. A note can contain both. Skip hypothetical transactions.
For each entry, copy the date phrase verbatim into date_text, or use an empty string if unstated.
Copy the merchant or income source into name, or use N/A. Use the requested default currency
when the note gives no currency. Use the ISO code for explicitly stated currencies.
Use only allowed categories and payment methods. Use OTHERS and Unknown when unspecified.
UPI includes GPay, PhonePe and Paytm. Cab, bus, train and fuel are TRANSPORT. Restaurants and
lunch are FOOD. Use PARKING for parking fees. Use OTHERS and Unknown for income.
If dates are shared, copy the applicable date phrase into each relevant entry.
Never infer missing amounts or invent an entry. If no transactions are clear, return an empty list.
"""


_AMOUNTS = re.compile(r"(?<![\w.])(?:\d+(?:,\d+)*)(?:\.\d+)?(?![\w.])")
_DATE_PATTERN = re.compile(
    "|".join(f"(?:{pattern})" for pattern in _NOTE_PATTERNS)
    + r"|\b(?:today|tonight|this morning|this afternoon|this evening)\b",
    re.I,
)


def _segment_facts(note: str, today: date) -> dict[int, tuple[date | None, str]]:
    segments: dict[int, list[tuple[date | None, str]]] = {}
    for part in re.split(r"\s*\+\s*|[;\n]|\.\s+|\s+and\s+", note, flags=re.I):
        numbers = _AMOUNTS.findall(_DATE_PATTERN.sub(" ", part))
        if len(numbers) != 1:
            continue
        try:
            cents = as_cents(numbers[0])
        except LedgerError:
            continue
        day = parse_date_phrase(part, today)
        methods = {
            PaymentMethod.UPI.value: r"\b(?:upi|gpay|phonepe|paytm)\b",
            PaymentMethod.CASH.value: r"\bcash\b",
            PaymentMethod.CREDIT_CARD.value: r"\bcredit card\b",
            PaymentMethod.DEBIT_CARD.value: r"\bdebit card\b",
            PaymentMethod.NETBANKING.value: r"\bnet\s?banking\b",
        }
        matches = [method for method, pattern in methods.items() if re.search(pattern, part, re.I)]
        segments.setdefault(cents, []).append((day, matches[0] if len(matches) == 1 else ""))
    return {cents: facts[0] for cents, facts in segments.items() if len(facts) == 1}


def parse_note(
    note: str, settings: Settings, client: OllamaClient, today: date | None = None,
) -> tuple[list[Entry], str]:
    note = note.strip()
    if not 1 <= len(note) <= 3000:
        raise LedgerError("Enter a transaction note between 1 and 3,000 characters.")
    today = today or date.today()
    try:
        result = NoteResult.model_validate(client.chat_json(
            _NOTE_PROMPT + f"\nDefault currency: {settings.default_currency}.", note, NoteResult.model_json_schema(),
        ))
    except ValidationError as exc:
        raise LedgerError("Ollama returned an incomplete result. Try a shorter note or use Manual entry.") from exc

    return validate_note_result(note, settings, today, result)


def validate_note_result(
    note: str, settings: Settings, today: date, result: NoteResult,
) -> tuple[list[Entry], str]:
    entries: list[Entry] = []
    review = result.clarification.strip()[:350]
    segments = _segment_facts(note, today)
    remaining_note = note.casefold()
    explicit_dates = {match.group(0) for match in _DATE_PATTERN.finditer(remaining_note)}
    stated_dates = set()
    for draft in result.entries:
        phrase = draft.date_text.strip().casefold()
        cents = as_cents(draft.amount)
        segment_date, segment_payment = segments.get(cents, (None, ""))
        if phrase and phrase in note.casefold() and parse_date_phrase(phrase, today):
            stated_dates.add(phrase)
        elif phrase:
            review = review or "Check the dates. Ollama returned a date phrase that could not be verified."
        if draft.name.strip().casefold() not in {"n/a", ""} and draft.name.strip().casefold() not in note.casefold():
            review = review or "Check the merchant or income source."
        if draft.kind == "income" and draft.name.strip().casefold() in {"n/a", ""}:
            review = review or "Enter an income source before saving."
        code = draft.currency.strip().upper() or settings.default_currency.strip().upper()
        aliases = {"INR": r"₹|\brupees?\b|\brs\b", "USD": r"\$|\bus dollars?\b",
                   "EUR": r"€|\beuros?\b", "GBP": r"£|\bpounds?\b"}
        currency_mentioned = re.search(rf"\b{re.escape(code)}\b|{aliases.get(code, '(?!)')}", note, re.I)
        if code != settings.default_currency.strip().upper() and not currency_mentioned:
            review = review or "Check the currency. The note did not explicitly mention it."
        entries.append(Entry(
            draft.kind, (segment_date or resolve_item_date(phrase, note, today)).isoformat(), cents,
            code, draft.name.strip() or "N/A",
            draft.category.value if draft.kind == "expense" else "",
            (segment_payment or draft.payment.value) if draft.kind == "expense" else "", note,
        ))

    for phrase in sorted(stated_dates | explicit_dates, key=len, reverse=True):
        remaining_note = remaining_note.replace(phrase, " ")
    numbers = _AMOUNTS.findall(remaining_note)
    amounts: Counter[int] = Counter()
    for value in numbers:
        candidate = Decimal(value.replace(",", ""))
        if candidate and candidate <= 1_000_000_000_000:
            try:
                amounts[as_cents(candidate)] += 1
            except LedgerError:
                review = review or "Check the amounts. Your note contains a number with more than two decimal places."
    if amounts != Counter(item.cents for item in entries):
        review = review or "Check the amounts and number of entries against your original note."
    for code, token in (("USD", "$"), ("EUR", "€"), ("GBP", "£"), ("INR", "₹")):
        if token in note and not any(item.currency == code for item in entries):
            review = review or "Check the currency against the symbols in your note."
    if len(explicit_dates | stated_dates) > 1 and any(
        segments.get(item.cents, (None, ""))[0] is None for item in entries
    ):
        review = review or "Check each transaction date. Your note contains multiple dates."
    if re.search(r"\b(?:if|would|could|might|maybe|estimate|expected|will pay|will receive)\b|\?", note, re.I):
        review = review or "Confirm these are completed transactions before saving."
    if not entries:
        raise LedgerError(review or "No completed transactions were found. Include an amount and what it was for.")
    return entries, review


class Query(BaseModel):
    model_config = ConfigDict(extra="forbid")

    action: Literal["totals", "compare", "list", "top", "breakdown", "savings", "calculator", "app_help", "unsupported"]
    kind: Literal["expense", "income", "all"] = "all"
    start: date | None = None
    end: date | None = None
    compare_start: date | None = None
    compare_end: date | None = None
    currency: str = ""
    category: Category | None = None
    payment: PaymentMethod | None = None
    name: str = Field(default="", max_length=200)
    group: Literal["category", "name", "payment"] = "category"
    limit: int = Field(default=5, ge=1, le=30)
    percent: Decimal | None = None
    help_topic: Literal["log", "dashboard", "transactions", "ask", "excel", "settings"] = "transactions"
    expression: str = Field(default="", max_length=150)


_OPERATORS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}


def calculate(expression: str) -> Decimal:
    if not 1 <= len(expression) <= 150 or not re.fullmatch(r"[\d.()+*/\s-]+", expression):
        raise LedgerError("Use numbers, parentheses, and +, −, ×, or ÷.")
    try:
        tree = ast.parse(expression.strip(), mode="eval")
        if sum(1 for _ in ast.walk(tree)) > 45:
            raise LedgerError("That calculation is too long. Split it into smaller parts.")

        def value(node: ast.AST) -> Decimal:
            if isinstance(node, ast.Constant) and type(node.value) in (float, int):
                source = ast.get_source_segment(expression.strip(), node)
                return Decimal(source)
            if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                sign = -1 if isinstance(node.op, ast.USub) else 1
                return sign * value(node.operand)
            if isinstance(node, ast.BinOp) and type(node.op) in _OPERATORS:
                return _OPERATORS[type(node.op)](value(node.left), value(node.right))
            raise LedgerError("Use numbers, parentheses, and +, −, ×, or ÷.")

        with localcontext() as context:
            context.prec = 28
            answer = value(tree.body)
    except (SyntaxError, DecimalException) as exc:
        raise LedgerError("That calculation is invalid. Check the expression and any division by zero.") from exc
    return answer


def _calculation_answer(expression: str) -> str:
    result = calculate(expression)
    return f"{expression} = {result:,.12f}".rstrip("0").rstrip(".")


_MONTH_NAMES = {name.casefold(): index for index, name in enumerate(month_name) if index}
_BALANCE_QUESTION = re.compile(
    r"(?:(?:what(?:'s| is| was)|show(?: me)?)\s+)?(?:my\s+)?"
    r"(?:(?:opening|closing|net|current|running)\s+)?balance"
    r"(?:\s+(?:(?:in|for)\s+)?(?P<period>this month|last month|"
    + "|".join(_MONTH_NAMES) + r")(?:\s+(?P<year>\d{4}))?)?",
    re.I,
)


def _balance_query(question: str, today: date) -> Query | None:
    match = _BALANCE_QUESTION.fullmatch(question.removesuffix("?").strip())
    if not match:
        return None
    period = (match["period"] or "").lower()
    if not period:
        return Query(action="totals", end=today)
    year = int(match["year"]) if match["year"] else today.year
    if period == "last month":
        year, month = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    elif period == "this month":
        month = today.month
    else:
        month = _MONTH_NAMES[period]
    if year < 1900:
        raise LedgerError("Enter a year from 1900 onward.")
    return Query(action="totals", start=date(year, month, 1), end=date(year, month, monthrange(year, month)[1]))


_APP_HELP = {
    "log": "In Log, enter a note or choose Manual entry. Review ambiguous notes and use Undo last save to reverse the most recent saved batch.",
    "dashboard": "In Dashboard, select a month and currency. Closing balances carry forward by currency. Breakdown tabs show categories, merchants, payment methods, and cash flow.",
    "transactions": "In Transactions, choose a category or search by date, type, merchant, category, payment, note, or currency. Select a row to edit or delete it. Use Income only to show income.",
    "ask": "In Ask, request transaction lists, totals, comparisons, top transactions, breakdowns, savings estimates, or arithmetic. Ledger queries are read-only.",
    "excel": "Use Open Excel report in the sidebar. It exports the SQLite ledger into Dashboard, Expenses, Income, and Monthly Summary. If Excel locks the report, close the workbook or use Retry Excel update in Settings.",
    "settings": "Settings lets you check Ollama, import an existing workbook, retry Excel export, and toggle animations.",
}

_CATEGORY_NAMES = {category.value.casefold(): category for category in Category}
_CATEGORY_NAMES.update(other=Category.OTHERS, groceries=Category.GROCERY)
_CATEGORY_WORDS = "|".join(_CATEGORY_NAMES)
_PERIOD_WORDS = "|".join(("this month", "last month", *_MONTH_NAMES))
_DIRECT_LIST = re.compile(
    rf"(?:show(?: me)?|list|display)\s+(?:(?:me|my|the|all|every)\s+)*"
    rf"(?:(?P<prefix>{_CATEGORY_WORDS})\s+)?(?P<kind>transactions?|expenses?|income|entries)"
    rf"(?:\s+(?:from|in|under)\s+(?:the\s+)?(?P<category>{_CATEGORY_WORDS})(?:\s+category)?)?"
    rf"(?:\s+(?:(?:in|for|from)\s+)?(?P<period>{_PERIOD_WORDS})(?:\s+(?P<year>\d{{4}}))?)?",
    re.I,
)
_CATEGORY_PHRASE = re.compile(rf"\b(?:from|in|under)\s+(?:the\s+)?({_CATEGORY_WORDS})\s+category\b", re.I)


def _listing_query(question: str, today: date) -> Query | None:
    match = _DIRECT_LIST.fullmatch(question.removesuffix("?").strip())
    if not match:
        return None
    category = _CATEGORY_NAMES.get((match["category"] or match["prefix"] or "").casefold())
    requested_kind = match["kind"].casefold()
    kind = "expense" if category or requested_kind.startswith("expense") else "income" if requested_kind == "income" else "all"
    period = match["period"]
    bounds = _balance_query("balance " + period + (" " + match["year"] if match["year"] else ""), today) if period else None
    return Query(action="list", kind=kind, category=category,
                 start=bounds.start if bounds else None, end=bounds.end if bounds else None)


def answer_question(question: str, entries: list[Entry], currency: str, client: OllamaClient, *, today: date | None = None, selected_month: str | None = None, on_query: Callable[[Query], None] | None = None) -> str:
    def execute(plan: Query) -> str:
        result = run_query(plan, entries, currency)
        if on_query and plan.action not in {"calculator", "app_help", "unsupported"}:
            on_query(plan.model_copy(update={"currency": plan.currency.strip().upper() or currency}))
        return result

    question = question.strip()
    if not 1 <= len(question) <= 1500:
        raise LedgerError("Enter a question between 1 and 1,500 characters.")
    plain = question.replace("×", "*").replace("÷", "/").replace("−", "-").replace(",", "").removesuffix("?").strip()
    if re.fullmatch(r"[\d.()+*/\s-]+", plain):
        return _calculation_answer(plain)
    percent = re.fullmatch(r"(?:what(?:'s| is)\s+)?([\d.]+)%\s+of\s+(?:₹|\$|INR\s*|USD\s*)?([\d.]+)", plain, re.I)
    if percent:
        return _calculation_answer(f"{percent[2]} * {percent[1]} / 100")
    today = today or date.today()
    if selected_month and re.fullmatch(r"\d{4}-(?:0[1-9]|1[0-2])", selected_month):
        year, month = selected_month.split("-")
        question = re.sub(r"\b(?:(?:in|for|from)\s+)?(?:the\s+)?(?:selected|dashboard) month\b",
                          f"in {month_name[int(month)]} {year}", question, flags=re.I)
    direct = _listing_query(question, today)
    if direct is not None:
        return execute(direct)
    balance = _balance_query(question, today)
    if balance is not None:
        return execute(balance)
    prompt = (
        f"Convert the question into one supported ledger query. Today is {today:%Y-%m-%d}. "
        f"The selected currency is {currency}. Dashboard month: {selected_month or 'not selected'}. "
        f"Ledger currencies: {', '.join(sorted({item.currency for item in entries})) or 'none'}. "
        f"Expense categories: {', '.join(category.value for category in Category)}. "
        "The wording other category means OTHERS. Income has a source and no expense category. "
        "Each transaction has a date, type, merchant or source, amount, currency, category, and payment method. "
        "The ledger covers the whole app and a transaction query is read-only. All dates are inclusive. "
        "For questions about using the app, use app_help with help_topic set to log, dashboard, transactions, ask, excel, or settings. "
        "Use list for individual transaction rows, including every/all requests. Use breakdown for grouped totals. "
        "Use top only when the user requests a ranking or largest transactions. "
        "Resolve time periods into ISO dates, including comparison periods. Leave dates null only for all history. "
        "Use totals for income, spending or net, compare for two periods, top for biggest transactions, "
        "breakdown for groups, savings for a hypothetical reduction in filtered spending, "
        "and calculator for ordinary arithmetic. The calculator accepts only decimal numbers, "
        "parentheses, +, -, *, /. Use unsupported for requests outside those operations. "
        "Set kind to expense for spending, income for earnings, or all for opening and closing balances. "
        "For a percentage reduction, percent is a number from 0 to 100. "
        "Omit category, payment, and name when the question gives no such filter. "
        "For single-day queries set start and end to the same date. For example, How much did I spend yesterday? is a totals query with kind expense and no category, payment, or name filter."
    )
    schema = Query.model_json_schema()
    explicit_category = _CATEGORY_PHRASE.search(question)
    wants_rows = bool(re.match(r"^(?:show|list|display)\b", question, re.I) and
                      re.search(r"\b(?:transactions?|entries|expenses)\b", question, re.I) and
                      not re.search(r"\b(?:largest|smallest|top|biggest|breakdown|total|compare|how many)\b", question, re.I))
    if wants_rows:
        schema["properties"]["action"] = {"const": "list"}
    balance_question = bool(re.search(r"\b(?:opening|closing|net|current|running)\s+balance\b", question, re.I))
    if balance_question:
        schema["properties"]["action"] = {"enum": ["totals", "compare", "unsupported"]}
        prompt += " This question is about the accumulated ledger balance. Use totals or compare with kind all."
    reduction = re.search(r"(\d+(?:\.\d+)?)\s*%", question)
    if reduction and re.search(r"\b(?:save|saving|less|reduce|reduction|cut)\b", question, re.I) and re.search(
        r"\b(?:spend|spending|expenses?|food|dining|transport|groceries|grocery|entertainment|parking)\b", question, re.I
    ):
        schema["properties"]["action"] = {"const": "savings"}
        prompt += " This question is a savings query about recorded expenses. Use action savings and extract the date and expense filters."
    try:
        plan = Query.model_validate(client.chat_json(prompt, question, schema))
    except ValidationError as exc:
        raise LedgerError("Ollama could not interpret the question. Try one metric and an explicit date range.") from exc
    if schema["properties"]["action"].get("const") == "list":
        plan = plan.model_copy(update={"action": "list"})
    if explicit_category and plan.action not in {"app_help", "calculator", "unsupported"}:
        plan = plan.model_copy(update={"category": _CATEGORY_NAMES[explicit_category[1].casefold()], "kind": "expense"})
    if schema["properties"]["action"].get("const") == "savings":
        plan = plan.model_copy(update={"action": "savings", "percent": Decimal(reduction[1])})
    if balance_question:
        if plan.action not in {"totals", "compare"}:
            raise LedgerError("Specify the balance period, for example: Closing balance in November 2026.")
        plan = plan.model_copy(update={"kind": "all"})
    return execute(plan)


def _select_rows(plan: Query, entries: list[Entry], code: str, start: date | None, end: date | None) -> list[Entry]:
    if start and end and start > end:
        raise LedgerError("The start date must come before the end date.")
    first = start.isoformat() if start else "0001-01-01"
    last = end.isoformat() if end else "9999-12-31"
    kind = "expense" if plan.action in {"savings", "breakdown"} else plan.kind
    return [
        item for item in entries if item.currency == code and first <= item.day <= last
        and (kind == "all" or item.kind == kind)
        and (plan.category is None or item.category == plan.category.value)
        and (plan.payment is None or item.payment == plan.payment.value)
        and plan.name.casefold() in item.name.casefold()
    ]


def matching_rows(plan: Query, entries: list[Entry]) -> list[Entry]:
    rows = _select_rows(plan, entries, plan.currency, plan.start, plan.end)
    if plan.action == "top":
        return sorted(rows, key=lambda item: -item.cents)[:plan.limit]
    if plan.action == "compare":
        other = _select_rows(plan, entries, plan.currency, plan.compare_start, plan.compare_end)
        return list(dict.fromkeys([*rows, *other]))
    return rows


def run_query(plan: Query, entries: list[Entry], currency: str) -> str:
    if plan.action == "calculator":
        return _calculation_answer(plan.expression)
    if plan.action == "app_help":
        return _APP_HELP[plan.help_topic]
    if plan.action == "unsupported":
        raise LedgerError("Ask about transactions, totals, breakdowns, comparisons, or arithmetic.")
    code = plan.currency.strip().upper() or currency
    if not re.fullmatch(r"[A-Z]{3}", code):
        raise LedgerError("Specify a three-letter currency, such as INR.")
    kind = "expense" if plan.action in {"savings", "breakdown"} else plan.kind

    def select(start: date | None, end: date | None) -> tuple[list[Entry], str]:
        rows = _select_rows(plan, entries, code, start, end)
        period = f"{start or 'earliest'} through {end or 'latest'}" if start or end else "All recorded dates"
        return rows, period

    rows, period = select(plan.start, plan.end)
    filters = [value for value in (kind if kind != "all" else "", plan.category, plan.payment, plan.name) if value]
    scope = f"{period} · {code} · {len(rows)} matching transactions"
    if filters:
        scope += " · " + ", ".join(value.value if hasattr(value, "value") else value for value in filters)

    def opening_balance(start: date | None) -> int:
        if start is None:
            return 0
        first = start.isoformat()
        received, paid = totals([item for item in entries if item.currency == code and item.day < first])
        return received - paid

    income, spent = totals(rows)
    if plan.action == "list":
        ordered = sorted(rows, key=lambda item: (item.day, item.id or 0), reverse=True)
        result = "\n".join(
            "  |  ".join((item.day, item.kind.title(), item.name, item.category or "—",
                         item.payment or "—", f"{money(item.cents)} {item.currency}"))
            for item in ordered
        )
        if result:
            result = "Date  |  Type  |  Merchant / Source  |  Category  |  Payment  |  Amount\n" + result
    elif plan.action == "top":
        matches = sorted(rows, key=lambda item: -item.cents)[:plan.limit]
        result = "\n".join(f"{item.day}    {item.name}    {money(item.cents)} {code}" for item in matches)
    elif plan.action == "breakdown":
        result = "\n".join(f"{label}    {money(cents)} {code}" for label, cents in breakdown(rows, plan.group)[:plan.limit])
    elif plan.action == "savings":
        if plan.percent is None or not plan.percent.is_finite() or not 0 <= plan.percent <= 100:
            raise LedgerError("Specify a spending reduction between 0% and 100%.")
        saving = Decimal(spent) * plan.percent / 10000
        result = f"A {plan.percent}% reduction on {money(spent)} {code} would save {saving:,.2f} {code}."
    elif plan.action == "compare":
        if not all((plan.start, plan.end, plan.compare_start, plan.compare_end)):
            raise LedgerError("Specify both date ranges for the comparison.")
        other, other_period = select(plan.compare_start, plan.compare_end)
        old_income, old_spent = totals(other)
        if kind == "income":
            current, previous, label = income, old_income, "Income"
        elif kind == "expense":
            current, previous, label = spent, old_spent, "Spending"
        elif filters:
            current, previous, label = income - spent, old_income - old_spent, "Net change"
        else:
            current = opening_balance(plan.start) + income - spent
            previous = opening_balance(plan.compare_start) + old_income - old_spent
            label = "Closing balance"
        result = (
            f"{label}: {money(current)} {code}\n"
            f"{other_period}: {money(previous)} {code} ({len(other)} transactions)\n"
            f"Difference (first period minus second): {money(current - previous)} {code}"
        )
    elif kind == "income":
        result = f"Income: {money(income)} {code}"
    elif kind == "expense":
        result = f"Spending: {money(spent)} {code}"
    else:
        result = f"Income: {money(income)} {code}\nSpending: {money(spent)} {code}\nNet change: {money(income - spent)} {code}"
        if not filters:
            opening = opening_balance(plan.start)
            result += f"\nOpening balance: {money(opening)} {code}\nClosing balance: {money(opening + income - spent)} {code}"
    return scope + "\n\n" + (result or "No matching transactions.")

