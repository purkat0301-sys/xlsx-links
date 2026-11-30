from pathlib import Path

from xlsx_links.scan import scan, ScanError

EX = Path(__file__).resolve().parents[1] / "examples"


def test_example_report():
    found = scan(EX / "quarterly-report.xlsx")
    kinds = {f.kind for f in found}
    assert "external-workbook" in kinds
    assert "hyperlink" in kinds
    assert "defined-name" in kinds
    assert "connection" in kinds
    targets = " ".join(f.target for f in found)
    assert "budget.xlsx" in targets
    assert "example.com/report" in targets
    assert "notes.txt" in targets
    # internal sheet jump is marked internal
    internal = [f for f in found if f.internal]
    assert internal and any("Sheet1!B1" in f.target or "Sheet1!B1" == f.target for f in internal)


def test_clean_only_internal():
    found = scan(EX / "clean.xlsx")
    externalish = [f for f in found if not f.internal]
    assert externalish == []


def test_not_xlsx(tmp_path):
    p = tmp_path / "x.xlsx"
    p.write_bytes(b"not a zip")
    try:
        scan(p)
        assert False, "expected ScanError"
    except ScanError:
        pass
