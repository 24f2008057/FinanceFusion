"""Readers that turn non-PDF statement files into one common shape."""

import csv
import io
import re
import xml.etree.ElementTree as ET
from datetime import datetime
from html.parser import HTMLParser

import openpyxl
import xlrd

DELIMITERS = [",", "\t", ";", "|", "~", "^"]


def _decode(content):
    """Turns bytes into text, trying the encodings bank files commonly use."""
    if content[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return content.decode("utf-16", errors="ignore")
    try:
        return content.decode("utf-8-sig")
    except UnicodeDecodeError:
        return content.decode("cp1252", errors="ignore")


class _TableParser(HTMLParser):
    """Collects table rows. Some banks save a web page and name it .xls."""

    def __init__(self):
        super().__init__()
        self.rows, self.row, self.cell = [], None, None

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.row = []
        elif tag in ("td", "th") and self.row is not None:
            self.cell = []

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.cell is not None:
            self.row.append(" ".join("".join(self.cell).split()))
            self.cell = None
        elif tag == "tr" and self.row is not None:
            self.rows.append(self.row)
            self.row = None

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)


def _xlsx_rows(content):
    wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
    return [list(r) for ws in wb.worksheets for r in ws.iter_rows(values_only=True)]


def _xls_rows(content):
    book = xlrd.open_workbook(file_contents=content)
    rows = []
    for sheet in book.sheets():
        for r in range(sheet.nrows):
            row = []
            for cell in sheet.row(r):
                if cell.ctype == xlrd.XL_CELL_DATE:
                    row.append(xlrd.xldate_as_datetime(cell.value, book.datemode))
                else:
                    row.append(cell.value)
            rows.append(row)
    return rows


def table_candidates(content):
    """Returns possible row layouts. The file's content decides, not its name."""
    if content[:2] == b"PK":
        return [_xlsx_rows(content)]
    if content[:4] == b"\xd0\xcf\x11\xe0":
        return [_xls_rows(content)]
    text = _decode(content)
    if re.search(r"<t(able|r)\b", text, flags=re.I):
        parser = _TableParser()
        parser.feed(text)
        return [parser.rows]
    lines = text.splitlines()
    return [list(csv.reader(lines, delimiter=d)) for d in DELIMITERS]


def _entry(date, amount, narration):
    """Negative amount means money left the account."""
    kind = "debit" if amount < 0 else "credit"
    return {"date": date, "narration": " ".join(narration.split()), "nums": {kind: (abs(amount), None)}}


def _number(text):
    return float(text.strip().replace(",", ""))


def _ofx_entries(text):
    out = []
    for block in re.split(r"<STMTTRN>", text, flags=re.I)[1:]:
        block = re.split(r"</STMTTRN>", block, flags=re.I)[0]

        def tag(name):
            m = re.search(rf"<{name}>([^<\r\n]*)", block, flags=re.I)
            return m.group(1).strip() if m else ""

        date = datetime.strptime(tag("DTPOSTED")[:8], "%Y%m%d")
        out.append(_entry(date, float(tag("TRNAMT").replace(",", ".")), f"{tag('NAME')} {tag('MEMO')}"))
    return out


def _qif_entries(text):
    out, record = [], {}
    for line in text.splitlines():
        line = line.strip()
        if line == "^":
            if "D" in record and "T" in record:
                day, month, year = (int(x) for x in re.split(r"[/\-.' ]+", record["D"])[:3])
                year += 2000 if year < 100 else 0
                narration = f"{record.get('P', '')} {record.get('M', '')}"
                out.append(_entry(datetime(year, month, day), _number(record["T"]), narration))
            record = {}
        elif line:
            record[line[0]] = line[1:]
    return out


def _mt940_entries(text):
    out = []
    pattern = re.compile(r"^:61:(\d{6})(?:\d{4})?(R?[CD])[A-Z]?(\d+,\d*)(.*?)(?=^:6[0-9][A-Z]?:|^-|\Z)", re.M | re.S)
    for m in pattern.finditer(text):
        date = datetime.strptime(m.group(1), "%y%m%d")
        amount = float(m.group(3).replace(",", "."))
        if m.group(2) in ("D", "RC"):
            amount = -amount
        note = m.group(4)
        narration = note.split(":86:", 1)[1] if ":86:" in note else note
        out.append(_entry(date, amount, narration.replace("\n", "")))
    return out


def _camt_entries(content):
    if b"<!DOCTYPE" in content[:2000].upper():
        return []
    root = ET.fromstring(content)
    for node in root.iter():
        node.tag = node.tag.split("}")[-1]
    out = []
    for ntry in root.iter("Ntry"):
        day = ntry.findtext("BookgDt/Dt") or ntry.findtext("BookgDt/DtTm")
        amount = float(ntry.findtext("Amt"))
        if ntry.findtext("CdtDbtInd") == "DBIT":
            amount = -amount
        narration = ntry.findtext("AddtlNtryInf") or " ".join(u.text or "" for u in ntry.iter("Ustrd"))
        out.append(_entry(datetime.strptime(day[:10], "%Y-%m-%d"), amount, narration))
    return out


def tagged_entries(content):
    """Reads OFX, QIF, MT940 and CAMT.053. Returns None for any other file."""
    if content[:2] == b"PK" or content[:4] == b"\xd0\xcf\x11\xe0":
        return None
    text = _decode(content)
    head = text[:3000]
    if "<OFX>" in text.upper():
        return _ofx_entries(text)
    if head.lstrip().startswith("!Type:") or head.lstrip().startswith("!Account"):
        return _qif_entries(text)
    if re.search(r"^:61:", text, flags=re.M):
        return _mt940_entries(text)
    if "BkToCstmrStmt" in head:
        return _camt_entries(content)
    return None
