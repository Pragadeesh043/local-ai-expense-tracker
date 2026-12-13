import socket
from io import BytesIO
from types import SimpleNamespace
from zipfile import ZipFile

import pytest
from PIL import Image

from expense_tracker.ledger import Entry, Ledger, LedgerError
from expense_tracker.ledger_report import sync_report
from expense_tracker import passbook


HEADER = [(45, 80, "Date"), (150, 80, "Particulars"), (312, 80, "Deposits"),
          (403, 80, "Withdrawals"), (525, 80, "Balance")]
SECRET = "customer-reference-998877665544"
PAGE1 = [*HEADER, (150, 110, "Opening Balance"), (522, 110, "1,000.00"),
         (38, 140, "13-11-2026"), (115, 140, "UPI payment"), (420, 140, "4.85"), (522, 140, "995.15"),
         (115, 155, SECRET),
         (38, 171, "13-11-2026"), (115, 171, "UPI debit"), (420, 171, "4.85"), (522, 171, "990.30")]
PAGE2 = [*HEADER, (38, 140, "14-11-2026"), (115, 140, "UPI deposit"), (327, 140, "99.00"), (522, 140, "1,090.30")]


def text_pdf(pages):
    objects = [b"<< /Type /Catalog /Pages 2 0 R >>", None,
               b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    refs = []
    for rows in pages:
        number = len(objects) + 1
        refs.append(f"{number} 0 R")
        objects.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F 3 0 R >> >> /Contents {number + 1} 0 R >>".encode())
        stream = "\n".join(f"BT /F 10 Tf {x} {800-y} Td ({text}) Tj ET" for x, y, text in rows).encode()
        objects.append(f"<< /Length {len(stream)} >>\nstream\n".encode() + stream + b"\nendstream")
    objects[1] = f"<< /Type /Pages /Kids [{' '.join(refs)}] /Count {len(refs)} >>".encode()
    result = bytearray(b"%PDF-1.4\n")
    offsets = []
    for index, obj in enumerate(objects, 1):
        offsets.append(len(result))
        result.extend(f"{index} 0 obj\n".encode() + obj + b"\nendobj\n")
    xref = len(result)
    result.extend(f"xref\n0 {len(objects)+1}\n0000000000 65535 f \n".encode())
    for offset in offsets:
        result.extend(f"{offset:010d} 00000 n \n".encode())
    result.extend(f"trailer\n<< /Root 1 0 R /Size {len(objects)+1} >>\nstartxref\n{xref}\n%%EOF\n".encode())
    return bytes(result)


def test_text_pdf_reconciles_offline_without_private_text(tmp_path, monkeypatch):
    def deny(*args, **kwargs):
        raise AssertionError("Passbook import attempted a network connection")

    monkeypatch.setattr(socket.socket, "connect", deny)
    pdf = tmp_path / "passbook.pdf"
    pdf.write_bytes(text_pdf([[(40, 30, SECRET), *PAGE1], PAGE2]))
    original = pdf.read_bytes()
    rows = passbook.read_passbook(pdf, "INR")
    assert [row.entry.cents for row in rows] == [485, 485, 9900]
    assert [row.entry.day for row in rows] == ["2026-11-13", "2026-11-13", "2026-11-14"]
    assert not rows[0].issues and not rows[1].issues
    assert "running balance" in rows[2].issues[0]
    assert len(rows[2].issues) == 2
    assert SECRET not in repr(rows)
    ledger = Ledger(tmp_path / "ledger.sqlite3")
    pending = ledger.entries()
    assert pending == []  # Reviewing or cancelling does not write.
    passbook.import_approved(ledger, [rows[0].entry], pending)
    snapshot = ledger.entries()
    assert len(snapshot) == 1 and snapshot[0].note == ""
    matches = passbook.reconcile(rows, snapshot)
    assert [match.status for match in matches] == ["Possible match", "Possible match", "Needs review"]
    assert matches[0].candidates == matches[1].candidates == tuple(snapshot)
    with pytest.raises(LedgerError, match="changed"):
        passbook.import_approved(ledger, [rows[1].entry], pending)
    report = tmp_path / "report.xlsx"
    sync_report(ledger, report, "INR")
    with ZipFile(report) as workbook:
        assert all(SECRET.encode() not in workbook.read(name) for name in workbook.namelist())
    assert all(SECRET.encode() not in file.read_bytes() for file in tmp_path.iterdir() if file != pdf)
    assert original == pdf.read_bytes()


def test_raster_only_pdf_uses_local_ocr_pipe(tmp_path, monkeypatch):
    pdf = tmp_path / "scan.pdf"
    with Image.new("RGB", (600, 800), "white") as image:
        image.save(pdf, "PDF")

    def ocr(args, *, input, **kwargs):
        assert args[1:3] == ["stdin", "stdout"]
        assert kwargs["stderr"] == passbook.subprocess.DEVNULL
        with Image.open(BytesIO(input)) as image:
            w, h = image.size
        lines = ["level\tleft\ttop\twidth\theight\tconf\ttext"]
        for x, y, value in PAGE1:
            lines.append(f"5\t{int(x*w/600)}\t{int(y*h/800)}\t{int(len(value)*5*w/600)}\t{int(10*h/800)}\t99\t{value}")
        return SimpleNamespace(stdout="\n".join(lines).encode())

    monkeypatch.setattr(passbook.shutil, "which", lambda _: "tesseract.exe")
    monkeypatch.setattr(passbook.subprocess, "run", ocr)
    rows = passbook.read_passbook(pdf, "INR")
    assert [row.entry.cents for row in rows] == [485, 485]
    assert list(tmp_path.iterdir()) == [pdf]


def test_unsupported_page_and_encrypted_document_errors_are_safe(tmp_path, monkeypatch):
    import pypdfium2 as pdfium
    from pypdfium2 import raw

    pdf = tmp_path / "encrypted.pdf"
    pdf.write_bytes(text_pdf([[(40, 80, SECRET)]]))
    monkeypatch.setattr(passbook, "_ocr", lambda *_: [])

    with pytest.raises(passbook.PassbookError, match="Page 1") as error:
        passbook.read_passbook(pdf, "INR")
    assert SECRET not in str(error.value)

    def encrypted(*args, **kwargs):
        raise pdfium.PdfiumError(SECRET, raw.FPDF_ERR_PASSWORD)

    monkeypatch.setattr(pdfium, "PdfDocument", encrypted)
    with pytest.raises(passbook.PasswordRequired) as error:
        passbook.read_passbook(pdf, "INR")
    assert SECRET not in str(error.value)


def test_identifier_is_rejected_as_merchant_label():
    entry = Entry("income", "2026-11-13", 500, "INR", "someone@bank")
    with pytest.raises(passbook.PassbookError):
        passbook.safe_entry(entry)



def test_unreadable_page_keeps_rows_before_and_after(tmp_path, monkeypatch):
    pdf = tmp_path / "mixed-pages.pdf"
    pdf.write_bytes(text_pdf([PAGE1, [(40, 80, "Unreadable heading")], PAGE2]))
    def fail_ocr(page, number):
        raise passbook.PassbookError(f"Page {number} needs OCR.")
    monkeypatch.setattr(passbook, "_ocr", fail_ocr)
    rows = passbook.read_passbook(pdf, "INR")
    assert [row.page for row in rows] == [1, 1, 2, 3]
    assert rows[2].skipped_page and rows[2].entry is None
    assert "Page 2 needs OCR" in rows[2].issues[0]
    assert passbook.reconcile(rows, [])[2].status == "Page skipped"
    assert rows[3].entry.cents == 9900
    assert any("continuity" in issue for issue in rows[3].issues)


def test_embedded_pdfium_failure_uses_ocr_then_records_failure(tmp_path, monkeypatch):
    pdf = tmp_path / "native-error.pdf"
    pdf.write_bytes(text_pdf([PAGE1, PAGE2]))
    real = passbook._embedded
    count = 0

    def embedded(page):
        nonlocal count
        count += 1
        if count == 2:
            raise passbook.pdfium.PdfiumError("native page extraction error")
        return real(page)

    monkeypatch.setattr(passbook, "_embedded", embedded)
    monkeypatch.setattr(passbook, "_ocr", lambda *_: [])
    rows = passbook.read_passbook(pdf, "INR")
    assert [row.page for row in rows] == [1, 1, 2]
    assert rows[-1].skipped_page
    assert "native page extraction error" not in repr(rows)
