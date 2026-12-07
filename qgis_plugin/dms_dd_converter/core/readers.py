# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Mustafa Mohammedain
"""Standard-library text decoding and .xlsx/.xlsm worksheet reader."""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from html import unescape
import io
import re
from typing import Any, Iterator, Optional
import zipfile


def decode_text(data: bytes) -> str:
    """Decode UTF-16, UTF-8 (with optional BOM), or Windows-1252 bytes."""
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return data.decode("utf-16")
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("cp1252", errors="replace")


def num_text(v: str) -> str:
    """Excel keeps doubles; show them the way Excel does (15 significant digits)."""
    try:
        x = float(v)
    except ValueError:
        return v
    if x == int(x) and abs(x) < 1e15:
        return str(int(x))
    s = format(x, ".15g")
    if "e" in s or "E" in s:
        s = format(Decimal(s), "f")
    return s


def _col_index(ref: str) -> int:
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1


# ---------- minimal DTD-free XML reader (avoids xml.* imports for security scans) ----------
@dataclass
class _XmlNode:
    tag: str
    attrib: dict[str, str] = field(default_factory=dict)
    text: str = ""
    children: list["_XmlNode"] = field(default_factory=list)

    def get(self, name: str, default: Optional[str] = None) -> Optional[str]:
        if name in self.attrib:
            return self.attrib[name]
        short = _local_name(name)
        for k, v in self.attrib.items():
            if _local_name(k) == short:
                return v
        return default

    def find(self, name: str) -> Optional["_XmlNode"]:
        short = _local_name(name)
        for ch in self.children:
            if ch.tag == short:
                return ch
        return None

    def findall(self, name: str) -> list["_XmlNode"]:
        short = _local_name(name)
        return [ch for ch in self.children if ch.tag == short]

    def iter(self, name: Optional[str] = None) -> Iterator["_XmlNode"]:
        short = _local_name(name) if name is not None else None
        if short is None or self.tag == short:
            yield self
        for ch in self.children:
            yield from ch.iter(short)

    def __iter__(self) -> Iterator["_XmlNode"]:
        return iter(self.children)


def _local_name(tag: str) -> str:
    if "}" in tag:
        tag = tag.rsplit("}", 1)[-1]
    if ":" in tag:
        tag = tag.rsplit(":", 1)[-1]
    return tag


_ATTR_RE = re.compile(r"""([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')""")
_TOKEN_RE = re.compile(
    r"<!\[CDATA\[(.*?)\]\]>|<!--.*?-->|<\?.*?\?>|<(/?)([^\s/>!?]+)((?:\s+[^\s=/>]+\s*=\s*(?:\"[^\"]*\"|'[^']*'))*)\s*(/?)>",
    re.DOTALL,
)


def _parse_xml(raw_bytes: bytes) -> _XmlNode:
    text = decode_text(raw_bytes)
    if "<!DOCTYPE" in text or "<!ENTITY" in text:
        raise ValueError("Unsupported XML declaration in workbook")
    root: Optional[_XmlNode] = None
    stack: list[_XmlNode] = []
    pos = 0
    for m in _TOKEN_RE.finditer(text):
        start, end = m.span()
        if start > pos and stack:
            chunk = text[pos:start]
            stack[-1].text += unescape(chunk)
        pos = end

        cdata, closing, raw_tag, attr_str, self_close = m.groups()
        if cdata is not None:
            if stack:
                stack[-1].text += cdata
            continue
        if raw_tag is None:
            continue

        tag = _local_name(raw_tag)
        if closing:
            while stack:
                popped = stack.pop()
                if popped.tag == tag:
                    break
            continue

        attrib: dict[str, str] = {}
        if attr_str:
            for am in _ATTR_RE.finditer(attr_str):
                k = am.group(1)
                v = unescape(am.group(2) if am.group(2) is not None else (am.group(3) or ""))
                attrib[_local_name(k)] = v
                attrib[k] = v

        node = _XmlNode(tag=tag, attrib=attrib)
        if stack:
            stack[-1].children.append(node)
        else:
            root = node
        if not self_close:
            stack.append(node)

    if root is None:
        raise ValueError("Empty XML document in workbook")
    return root


def read_xlsx(data: bytes) -> dict[str, Any]:
    """First worksheet of an .xlsx/.xlsm as tab-separated text (standard library only)."""
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise ValueError("this is not an .xlsx workbook (it may be password-protected or an old .xls)")

    with z:
        names = set(z.namelist())
        wb = _parse_xml(z.read("xl/workbook.xml"))
        sheets = [(s.get("name"), s.get("id")) for s in wb.iter("sheet")]
        if not sheets:
            raise ValueError("the workbook has no worksheets")
        rels = _parse_xml(z.read("xl/_rels/workbook.xml.rels"))
        target = {r.get("Id"): r.get("Target") for r in rels}
        name, rid = sheets[0]
        path = (target.get(rid) or "worksheets/sheet1.xml").lstrip("/")
        if not path.startswith("xl/"):
            path = "xl/" + path
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            for si in _parse_xml(z.read("xl/sharedStrings.xml")).iter("si"):
                parts: list[str] = []
                for el in si:
                    if el.tag == "t":
                        parts.append(el.text or "")
                    elif el.tag == "r":
                        t_el = el.find("t")
                        parts.append((t_el.text or "") if t_el is not None else "")
                shared.append("".join(parts))

        rows: dict[int, dict[int, str]] = {}
        for row in _parse_xml(z.read(path)).iter("row"):
            r_attr = row.get("r")
            r = int(r_attr) if r_attr else (max(rows) + 1 if rows else 1)
            cells: dict[int, str] = {}
            nxt = 0
            for c in row.findall("c"):
                ref = c.get("r")
                col = _col_index(ref) if ref else nxt
                nxt = col + 1
                t_type = c.get("t", "n")
                v = c.find("v")
                vt = v.text if v is not None and v.text is not None else ""
                if t_type == "s":
                    val = shared[int(vt)] if vt else ""
                elif t_type == "inlineStr":
                    isel = c.find("is")
                    val = "".join(x.text or "" for x in isel.iter("t")) if isel is not None else ""
                elif t_type == "b":
                    val = "TRUE" if vt == "1" else "FALSE"
                elif t_type in ("str", "e"):
                    val = vt
                else:
                    val = num_text(vt) if vt else ""
                cells[col] = re.sub(r"[\t\r\n]+", " ", val)
            if cells:
                rows[r] = cells

    if not rows:
        return {"text": "", "sheet": name, "sheets": [s[0] for s in sheets]}
    lines: list[str] = []
    for r in range(min(rows), max(rows) + 1):
        cells = rows.get(r, {})
        if not cells:
            lines.append("")
            continue
        width = max(cells) + 1
        lines.append("\t".join(cells.get(i, "") for i in range(width)).rstrip("\t"))
    return {"text": "\n".join(lines), "sheet": name, "sheets": [s[0] for s in sheets]}


def read_any(path: str) -> str:
    """Read a coordinate file (.xlsx/.xlsm or delimited/plain text) to string."""
    with open(path, "rb") as fh:
        data = fh.read()
    low = path.lower()
    if low.endswith((".xlsx", ".xlsm")):
        return read_xlsx(data)["text"]
    if low.endswith(".xls"):
        raise ValueError("old .xls files are not supported; save it as .xlsx or CSV")
    return decode_text(data)
