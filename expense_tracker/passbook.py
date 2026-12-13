"""Read and reconcile bank passbooks locally without retaining statement text."""
from __future__ import annotations

from collections import Counter, defaultdict
from contextlib import closing
from dataclasses import dataclass, replace
from datetime import datetime
from io import BytesIO
from math import isfinite
from pathlib import Path
import csv
import re
import shutil
import subprocess

import pypdfium2 as pdfium
from pypdfium2 import raw

from .ledger import Entry, Ledger, LedgerError, as_cents


class PassbookError(LedgerError):
    pass


class PasswordRequired(PassbookError):
    pass


@dataclass(frozen=True)
class Token:
    x: float
    y: float
    right: float
    text: str
    confidence: float = 100


@dataclass(frozen=True)
class Row:
    page: int
    day: str
    entry: Entry | None
    issues: tuple[str, ...] = ()
    skipped_page: bool = False


@dataclass(frozen=True)
class Match:
    status: str
    candidates: tuple[Entry, ...] = ()


_DATE = re.compile(r"\d{1,2}[-/]\d{1,2}[-/]\d{4}")
_AMOUNT = re.compile(r"\d[\d,]*\.\d{2}")
_HEADERS = ("date", "particulars", "deposits", "withdrawals", "balance")


def _lines(tokens: list[Token]) -> list[list[Token]]:
    lines: list[list[Token]] = []
    for item in sorted(tokens, key=lambda token: token.y):
        if not lines or item.y - lines[-1][0].y > .004:
            lines.append([])
        lines[-1].append(item)
    return [sorted(line, key=lambda token: token.x) for line in lines]


def _words(line: list[Token]) -> list[Token]:
    words: list[Token] = []
    for token in line:
        if words and token.x - words[-1].right < .0018:
            previous = words[-1]
            words[-1] = Token(previous.x, previous.y, token.right, previous.text + token.text,
                              min(previous.confidence, token.confidence))
        else:
            words.append(token)
    return words


def _header(lines: list[list[Token]]) -> tuple[int, list[float]] | None:
    for index, line in enumerate(lines):
        names = {word.text.casefold().strip(":."): (word.x + word.right) / 2 for word in _words(line)}
        if all(name in names for name in _HEADERS):
            centers = [names[name] for name in _HEADERS]
            if centers == sorted(centers):
                # Particulars is left-aligned, while the numeric headings name separate columns.
                return index, [(left + right) / 2 for left, right in zip(centers, centers[1:])]
    return None


def _text(tokens: list[Token]) -> str:
    return " ".join(word.text for word in _words(tokens))


def _amount(tokens: list[Token]) -> int | None:
    value = _text(tokens).replace(" ", "").replace("₹", "")
    if not _AMOUNT.fullmatch(value):
        return None
    if value in {"0.00", "0,000.00"}:
        return 0
    try:
        return as_cents(value)
    except LedgerError:
        return None


def parse_page(tokens: list[Token], page: int, currency: str, previous: int | None) -> tuple[list[Row], int | None]:
    lines = _lines(tokens)
    header = _header(lines)
    if header is None:
        raise PassbookError(f"Page {page}: the expected passbook columns could not be read.")
    heading, cuts = header
    table = []
    for line in lines[heading + 1:]:
        columns: list[list[Token]] = [[] for _ in _HEADERS]
        for word in _words(line):
            center = (word.x + word.right) / 2
            columns[sum(center > cut for cut in cuts)].append(word)
        table.append(columns)
    dates = [index for index, columns in enumerate(table) if _DATE.match(_text(columns[0]).replace(" ", ""))]
    if not dates:
        raise PassbookError(f"Page {page}: no dated transaction rows could be read.")

    anchors = {index: order for order, index in enumerate(dates)}
    rows = []
    for index, columns in enumerate(table):
        label = " ".join(_text(col) for col in columns[:4]).casefold()
        balance = _amount(columns[4])
        if "opening balance" in label or "closing balance" in label:
            if balance is not None:
                previous = balance
            continue
        if index not in anchors:
            if any(_amount(col) is not None for col in columns[2:]):
                rows.append(Row(page, "", None, ("A numeric row has no readable date. Check the PDF.",)))
                previous = balance
            continue

        issues = []
        raw_day = _DATE.match(_text(columns[0]).replace(" ", ""))[0].replace("/", "-")
        try:
            day = datetime.strptime(raw_day, "%d-%m-%Y").date().isoformat()
        except ValueError:
            day = ""
            issues.append("The date could not be read.")
        incoming, outgoing = _amount(columns[2]), _amount(columns[3])
        if (columns[2] and incoming is None) or (columns[3] and outgoing is None):
            issues.append("A deposit or withdrawal could not be read.")
        elif bool(incoming) == bool(outgoing):
            issues.append("Expected one deposit or one withdrawal.")
        if balance is None or (previous is not None and balance != previous + (incoming or 0) - (outgoing or 0)):
            issues.append("Check the amounts against the running balance.")
        if any(word.confidence < 75 for column in (0, 2, 3, 4) for word in columns[column]):
            issues.append("OCR confidence is low for a date or amount.")
        previous = balance

        # Read only a payment indicator and review signals. Never copy narration into an Entry.
        start = max(0, (dates[dates.index(index) - 1] + index) // 2 + 1) if index != dates[0] else 0
        end = (index + dates[dates.index(index) + 1]) // 2 + 1 if index != dates[-1] else len(table)
        narration = " ".join(_text(part[1]) for part in table[start:end]).casefold()
        kind = "income" if incoming else "expense"
        if incoming or re.search(r"\b(?:transfer|refund|reversal|neft|imps|rtgs|self)\b", narration):
            issues.append("Confirm this is income or an expense. Skip transfers, refunds, or reversals unless you intend to record them.")
        entry = None
        amount = incoming or outgoing
        if day and amount and not (incoming and outgoing):
            entry = Entry(kind, day, amount, currency, "Bank deposit" if incoming else "Bank withdrawal",
                          "" if incoming else "OTHERS", "" if incoming else ("UPI" if "upi" in narration else "Unknown"))
        rows.append(Row(page, day, entry, tuple(issues)))
    return rows, previous


def _embedded(page) -> list[Token]:
    width, height = page.get_size()
    with closing(page.get_textpage()) as text:
        tokens = []
        for index in range(text.count_chars()):
            code = raw.FPDFText_GetUnicode(text, index)
            char = chr(code) if 0 < code <= 0x10ffff else ""
            if not char or char.isspace():
                continue
            try:
                left, bottom, right, top = text.get_charbox(index, loose=True)
            except pdfium.PdfiumError:
                continue
            if all(map(isfinite, (left, bottom, right, top))) and right > left:
                tokens.append(Token(left / width, 1 - (top + bottom) / (2 * height), right / width, char))
        return tokens


def _ocr(page, page_number: int) -> list[Token]:
    executable = shutil.which("tesseract")
    if not executable:
        standard = Path("C:/Program Files/Tesseract-OCR/tesseract.exe")
        executable = str(standard) if standard.is_file() else None
    if not executable:
        raise PassbookError(f"Page {page_number} needs OCR. Install Tesseract with English language data and reopen the PDF.")
    width, height = page.get_size()
    scale = min(300 / 72, 4000 / max(width, height))
    with closing(page.render(scale=scale)) as bitmap:
        with bitmap.to_pil() as image, BytesIO() as buffer:
            image.save(buffer, format="PNG")
            w, h = image.size
            try:
                result = subprocess.run(
                    [executable, "stdin", "stdout", "-l", "eng", "--psm", "11", "tsv"],
                    input=buffer.getvalue(), stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                    timeout=45, check=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
            except (OSError, subprocess.SubprocessError):
                raise PassbookError(f"Page {page_number}: local OCR failed. Check the Tesseract installation.") from None
    try:
        return [
            Token(int(row["left"]) / w, (int(row["top"]) + int(row["height"]) / 2) / h,
                  (int(row["left"]) + int(row["width"])) / w, row["text"], float(row["conf"]))
            for row in csv.DictReader(result.stdout.decode("utf-8", errors="replace").splitlines(), delimiter="\t")
            if row.get("text", "").strip() and row["level"] == "5"
        ]
    except (KeyError, TypeError, ValueError):
        raise PassbookError(f"Page {page_number}: local OCR produced unreadable output.") from None


def read_passbook(path: Path, currency: str, password: str | None = None) -> list[Row]:
    try:
        if path.stat().st_size > 50_000_000:
            raise PassbookError("Choose a passbook PDF smaller than 50 MB.")
        document = pdfium.PdfDocument(path.read_bytes(), password=password)
    except pdfium.PdfiumError as exc:
        if exc.err_code == raw.FPDF_ERR_PASSWORD:
            raise PasswordRequired("Enter the password for this PDF.") from None
        raise PassbookError("The PDF could not be opened.") from None
    except OSError:
        raise PassbookError("The PDF could not be read.") from None
    rows: list[Row] = []
    balance = None
    gap = False
    with document:
        if len(document) > 100:
            raise PassbookError("Choose a passbook with 100 pages or fewer.")
        for number in range(1, len(document) + 1):
            try:
                with closing(document[number - 1]) as page:
                    try:
                        found, balance = parse_page(_embedded(page), number, currency, balance)
                    except (PassbookError, pdfium.PdfiumError, ValueError, OverflowError):
                        found, balance = parse_page(_ocr(page, number), number, currency, balance)
            except (PassbookError, pdfium.PdfiumError, ValueError, OverflowError) as exc:
                detail = str(exc) if isinstance(exc, PassbookError) else f"Page {number}: the page could not be read."
                rows.append(Row(number, "", None, (detail,), skipped_page=True))
                balance = None
                gap = True
                continue
            if gap and found:
                found[0] = replace(found[0], issues=(*found[0].issues,
                                   "Running balance continuity could not be checked across a skipped page."))
                gap = False
            rows.extend(found)
    if not any(not row.skipped_page for row in rows):
        raise PassbookError(rows[0].issues[0] if rows else "No passbook transactions were found.")
    return rows


def _key(entry: Entry) -> tuple[str, int, str, str]:
    return entry.day, entry.cents, entry.currency, entry.kind


def reconcile(rows: list[Row], entries: list[Entry]) -> list[Match]:
    ledger = defaultdict(list)
    for entry in entries:
        ledger[_key(entry)].append(entry)
    frequency = Counter(_key(row.entry) for row in rows if row.entry is not None)
    matches = []
    for row in rows:
        candidates = tuple(ledger[_key(row.entry)]) if row.entry else ()
        if row.skipped_page:
            status = "Page skipped"
        elif row.issues or row.entry is None:
            status = "Needs review"
        elif not candidates:
            status = "No match found"
        else:
            item = row.entry
            unique = len(candidates) == 1 and frequency[_key(item)] == 1
            corroborated = unique and (
                (item.payment not in {"", "Unknown"} and item.payment == candidates[0].payment)
                or (item.name not in {"Bank deposit", "Bank withdrawal"} and item.name.casefold() == candidates[0].name.casefold())
            )
            status = "Likely already logged" if corroborated else "Possible match"
        matches.append(Match(status, candidates))
    return matches


def safe_entry(entry: Entry) -> Entry:
    # Intentionally leave raw narration and the generic note field out of passbook imports.
    if not re.fullmatch(r"[^\W\d_]+(?:[ .'-][^\W\d_]+)*", entry.name) or len(entry.name) > 60:
        raise PassbookError("Use a short merchant or source label with letters only. Leave account details out.")
    return replace(entry, note="", id=None)


def import_approved(ledger: Ledger, entries: list[Entry], reviewed_ledger: list[Entry]) -> list[int]:
    clean = [safe_entry(entry) for entry in entries]
    return ledger.add(clean, expected=reviewed_ledger)
