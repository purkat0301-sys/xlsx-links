"""Scan an .xlsx for external workbook links, hyperlinks, defined names and connections."""
from __future__ import annotations

import posixpath
import re
import zipfile
import zlib
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
}

REL_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
REL_EXT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink"
REL_EXT_PATH = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"
REL_OLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"


@dataclass(frozen=True)
class Finding:
    kind: str  # external-workbook, hyperlink, defined-name, connection, dde, ole
    target: str
    location: str  # part + optional cell/name
    internal: bool = False

    def line(self) -> str:
        where = f" ({self.location})" if self.location else ""
        return f"{self.kind}: {self.target}{where}"


class ScanError(Exception):
    pass


def _local(tag: str) -> str:
    if tag.startswith("{"):
        return tag.split("}", 1)[1]
    return tag


def _attr(el: ET.Element, name: str) -> str | None:
    if name in el.attrib:
        return el.attrib[name]
    for k, v in el.attrib.items():
        if _local(k) == name:
            return v
    return None


def _read(zf: zipfile.ZipFile, name: str) -> bytes:
    try:
        return zf.read(name)
    except KeyError as e:
        raise ScanError(f"missing part {name}") from e
    except (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError, RuntimeError, OSError) as e:
        raise ScanError(f"{name}: {e}") from e


def _parse(data: bytes) -> ET.Element:
    try:
        return ET.fromstring(data)
    except ET.ParseError as e:
        raise ScanError(f"xml: {e}") from e


def _rels_of(part: str) -> str:
    d, n = posixpath.split(part)
    return posixpath.join(d, "_rels", n + ".rels") if d else posixpath.join("_rels", n + ".rels")


def _join(part: str, target: str) -> str:
    # relationships targets are relative to the part's directory
    base = posixpath.dirname(part)
    return posixpath.normpath(posixpath.join(base, target))


def _load_rels(zf: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str, str]]:
    """id -> (type, target, target_mode)"""
    name = _rels_of(part)
    if name not in zf.namelist():
        return {}
    root = _parse(_read(zf, name))
    out: dict[str, tuple[str, str, str]] = {}
    for el in root:
        if _local(el.tag) != "Relationship":
            continue
        rid = el.attrib.get("Id") or ""
        typ = el.attrib.get("Type") or ""
        tgt = el.attrib.get("Target") or ""
        mode = el.attrib.get("TargetMode") or ""
        out[rid] = (typ, tgt, mode)
    return out


def _classify_hyperlink(target: str) -> tuple[str, bool]:
    t = target.strip()
    low = t.lower()
    if low.startswith("#") or (not re.match(r"^[a-z][a-z0-9+.-]*:", low) and not low.startswith("\\\\") and not re.match(r"^[a-zA-Z]:[\\/]", t)):
        # sheet-internal or same-workbook style
        if low.startswith("#") or "!" in t:
            return t, True
    return t, False


_FILEISH = re.compile(r"^(?:file:|[a-zA-Z]:[\\/]|\\\\|/)", re.I)


def is_fileish(target: str) -> bool:
    t = unquote(target.strip())
    return bool(_FILEISH.match(t)) or t.lower().startswith("file:")


def is_http(target: str) -> bool:
    return target.strip().lower().startswith(("http://", "https://"))


def scan(path: Path) -> list[Finding]:
    try:
        zf = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError, FileNotFoundError) as e:
        raise ScanError(f"{path}: not a readable zip ({e})") from e
    with zf:
        names = set(zf.namelist())
        if "xl/workbook.xml" not in names:
            raise ScanError(f"{path}: no xl/workbook.xml")
        found: list[Finding] = []
        found.extend(_workbook(zf))
        found.extend(_sheets(zf, names))
        found.extend(_external_links(zf, names))
        found.extend(_connections(zf, names))
        # de-duplicate while keeping order
        seen: set[tuple] = set()
        out: list[Finding] = []
        for f in found:
            key = (f.kind, f.target, f.location)
            if key in seen:
                continue
            seen.add(key)
            out.append(f)
        return out


def _workbook(zf: zipfile.ZipFile) -> list[Finding]:
    out: list[Finding] = []
    rels = _load_rels(zf, "xl/workbook.xml")
    root = _parse(_read(zf, "xl/workbook.xml"))
    for el in root.iter():
        loc = _local(el.tag)
        if loc == "definedName":
            name = el.attrib.get("name") or ""
            text = (el.text or "").strip()
            if "[" in text or _FILEISH.match(text) or text.lower().startswith("file:"):
                out.append(Finding("defined-name", text, name, internal=False))
        if loc == "externalReference":
            rid = _attr(el, "id") or ""
            typ, tgt, mode = rels.get(rid, ("", "", ""))
            out.append(Finding("external-workbook", tgt or rid, f"workbook.xml:{rid}", internal=False))
    return out


def _external_links(zf: zipfile.ZipFile, names: set[str]) -> list[Finding]:
    out: list[Finding] = []
    for part in sorted(n for n in names if n.startswith("xl/externalLinks/") and n.endswith(".xml") and "/_rels/" not in n):
        rels = _load_rels(zf, part)
        # the path usually lives in the .rels as externalLinkPath
        for rid, (typ, tgt, mode) in rels.items():
            if typ == REL_EXT_PATH or mode == "External" or typ.endswith("/externalLinkPath"):
                out.append(Finding("external-workbook", unquote(tgt), part, internal=False))
        # DDE / OLE in the link file
        root = _parse(_read(zf, part))
        for el in root.iter():
            loc = _local(el.tag)
            if loc in {"ddeLink", "ddeTopic"}:
                out.append(Finding("dde", _attr(el, "ddeService") or _attr(el, "name") or part, part, internal=False))
            if loc in {"oleLink"}:
                out.append(Finding("ole", _attr(el, "progId") or part, part, internal=False))
    return out


def _sheets(zf: zipfile.ZipFile, names: set[str]) -> list[Finding]:
    out: list[Finding] = []
    sheets = sorted(n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
    for part in sheets:
        rels = _load_rels(zf, part)
        root = _parse(_read(zf, part))
        for el in root.iter():
            if _local(el.tag) != "hyperlink":
                continue
            ref = el.attrib.get("ref") or ""
            loc_attr = el.attrib.get("location") or ""
            rid = _attr(el, "id") or ""
            display = el.attrib.get("display") or ""
            if rid and rid in rels:
                typ, tgt, mode = rels[rid]
                target, internal = _classify_hyperlink(unquote(tgt))
                if typ == REL_HYPERLINK or mode == "External" or typ.endswith("/hyperlink"):
                    out.append(Finding("hyperlink", target, f"{part}:{ref}", internal=internal))
                else:
                    out.append(Finding("hyperlink", target, f"{part}:{ref}", internal=internal))
            elif loc_attr:
                out.append(Finding("hyperlink", loc_attr, f"{part}:{ref}", internal=True))
            elif display:
                out.append(Finding("hyperlink", display, f"{part}:{ref}", internal=False))
        # ole objects in the sheet rels
        for rid, (typ, tgt, mode) in rels.items():
            if typ == REL_OLE or typ.endswith("/oleObject"):
                out.append(Finding("ole", unquote(tgt), part, internal=mode != "External"))
    return out


def _connections(zf: zipfile.ZipFile, names: set[str]) -> list[Finding]:
    out: list[Finding] = []
    if "xl/connections.xml" not in names:
        return out
    root = _parse(_read(zf, "xl/connections.xml"))
    for el in root.iter():
        if _local(el.tag) != "connection":
            continue
        name = el.attrib.get("name") or ""
        src = el.attrib.get("sourceFile") or el.attrib.get("odcFile") or ""
        # look at child dbPr / textPr / olapPr
        extra = []
        for child in el.iter():
            for attr in ("connection", "connectionId", "command", "url"):
                v = child.attrib.get(attr)
                if v:
                    extra.append(v)
        target = src or (extra[0] if extra else name) or "connection"
        loc = name or "xl/connections.xml"
        out.append(Finding("connection", target, loc, internal=False))
    return out
