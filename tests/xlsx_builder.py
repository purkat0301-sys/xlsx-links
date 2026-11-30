"""Build a minimal xlsx zip for tests (no Excel, no openpyxl)."""
from __future__ import annotations

import io
import zipfile
from pathlib import Path

CT = """<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
  <Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/>
</Types>
"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""

WB = """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
  {externals}
  {names}
</workbook>
"""

WB_RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  {extra}
</Relationships>
"""

SHEET = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>hello</t></is></c></row>
  </sheetData>
  {hyperlinks}
</worksheet>
"""

SHEET_RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {extra}
</Relationships>
"""

EXT_LINK = """<?xml version="1.0" encoding="UTF-8"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Data"/></sheetNames>
  </externalBook>
</externalLink>
"""

EXT_RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="{target}" TargetMode="External"/>
</Relationships>
"""

CONN = """<?xml version="1.0" encoding="UTF-8"?>
<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <connection id="1" name="SalesQuery" type="5" sourceFile="{src}">
    <dbPr connection="DSN=sales" command="SELECT 1"/>
  </connection>
</connections>
"""


def build(
    dest: Path,
    *,
    external: str | None = "file:///C:/Users/dana/Reports/budget.xlsx",
    hyperlinks: list[tuple[str, str, bool]] | None = None,
    defined_name: str | None = "[budget.xlsx]Data!$A$1",
    connection: str | None = "C:\\\\Users\\\\dana\\\\sales.mdb",
) -> Path:
    """hyperlinks: list of (cell, target, external)."""
    hyperlinks = hyperlinks if hyperlinks is not None else [
        ("A1", "https://example.com/report", True),
        ("A2", "file:///C:/Users/dana/notes.txt", True),
        ("A3", "Sheet1!B1", False),
    ]
    parts: dict[str, str] = {
        "[Content_Types].xml": CT,
        "_rels/.rels": ROOT_RELS,
    }
    externals_xml = ""
    names_xml = ""
    wb_extra = ""
    if external:
        externals_xml = '<externalReferences><externalReference r:id="rId2"/></externalReferences>'
        wb_extra += '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>'
        parts["xl/externalLinks/externalLink1.xml"] = EXT_LINK
        parts["xl/externalLinks/_rels/externalLink1.xml.rels"] = EXT_RELS.format(target=external)
    if defined_name:
        names_xml = f'<definedNames><definedName name="ExtBudget">{defined_name}</definedName></definedNames>'
    if connection:
        parts["xl/connections.xml"] = CONN.format(src=connection)
        wb_extra += '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/>'

    parts["xl/workbook.xml"] = WB.format(externals=externals_xml, names=names_xml)
    parts["xl/_rels/workbook.xml.rels"] = WB_RELS.format(extra=wb_extra)

    hl_xml = ""
    rel_xml = ""
    if hyperlinks:
        cells = []
        rels = []
        rid_i = 1
        for cell, target, external_hl in hyperlinks:
            if external_hl:
                rid = f"rId{rid_i}"
                rid_i += 1
                cells.append(f'<hyperlink ref="{cell}" r:id="{rid}"/>')
                rels.append(
                    f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{target}" TargetMode="External"/>'
                )
            else:
                cells.append(f'<hyperlink ref="{cell}" location="{target}"/>')
        hl_xml = "<hyperlinks>" + "".join(cells) + "</hyperlinks>"
        rel_xml = "".join(rels)
    parts["xl/worksheets/sheet1.xml"] = SHEET.format(hyperlinks=hl_xml)
    parts["xl/worksheets/_rels/sheet1.xml.rels"] = SHEET_RELS.format(extra=rel_xml)

    dest.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in parts.items():
            zf.writestr(name, data)
    return dest
