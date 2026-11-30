import json
from pathlib import Path

from xlsx_links.cli import main

EX = Path(__file__).resolve().parents[1] / "examples"


def test_list(capsys):
    assert main([str(EX / "quarterly-report.xlsx")]) == 0
    out = capsys.readouterr().out
    assert "external-workbook" in out
    assert "hyperlink" in out


def test_fail_on_external():
    assert main([str(EX / "quarterly-report.xlsx"), "--fail-on", "external"]) == 1
    assert main([str(EX / "clean.xlsx"), "--fail-on", "external,file,http"]) == 0


def test_fail_on_http():
    assert main([str(EX / "quarterly-report.xlsx"), "--fail-on", "http"]) == 1


def test_fail_on_file():
    assert main([str(EX / "quarterly-report.xlsx"), "--fail-on", "file"]) == 1


def test_json(capsys):
    assert main([str(EX / "quarterly-report.xlsx"), "--format", "json"]) == 0
    data = json.loads(capsys.readouterr().out)
    kinds = {f["kind"] for f in data["files"][0]["findings"]}
    assert {"external-workbook", "hyperlink", "defined-name", "connection"} <= kinds


def test_kind_filter(capsys):
    assert main([str(EX / "quarterly-report.xlsx"), "--kind", "connection", "--format", "json"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert all(f["kind"] == "connection" for f in data["files"][0]["findings"])


def test_bad_fail_on():
    assert main([str(EX / "clean.xlsx"), "--fail-on", "banana"]) == 2


def test_missing():
    assert main(["/no/such.xlsx"]) == 2
