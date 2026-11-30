> **Need to know what an Excel workbook reaches out to before you share it? Start here.**
> xlsx-links lists external workbook links, hyperlinks, defined names that point at other files, query connections, and OLE/DDE links inside an `.xlsx`. It can fail a CI job when a file, `http://` or external workbook link is present.

<div align="center">

# xlsx-links

**See every place an .xlsx points outside itself.**

[![CI](https://github.com/purkat0301-sys/xlsx-links/actions/workflows/ci.yml/badge.svg)](https://github.com/purkat0301-sys/xlsx-links/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB.svg)](pyproject.toml)
[![Dependencies: 0](https://img.shields.io/badge/dependencies-0-brightgreen.svg)](pyproject.toml)

<img src="docs/scan.svg" alt="xlsx-links listing an external workbook, a web hyperlink, a local file hyperlink, a defined name and a query connection" width="900">

<sub>Real output on the made-up workbook in <a href="examples">examples/</a> (paths are invented). Made with <a href="https://github.com/purkat0301-sys/readme-shots">readme-shots</a>.</sub>

</div>

---

## Why

An `.xlsx` is a zip of XML. It can remember a path such as `C:\Users\dana\Reports\budget.xlsx`, a query against a local database, or a hyperlink to an internal site, even when the visible cells look harmless. Excel's "Edit Links" window shows some of this, one file at a time. xlsx-links prints a list you can keep in CI.

It does not change the file. For identifying *people* in metadata, see [xlsx-scrub](https://github.com/purkat0301-sys/xlsx-scrub).

## Quick start

```bash
pip install git+https://github.com/purkat0301-sys/xlsx-links

xlsx-links report.xlsx
xlsx-links report.xlsx --fail-on external,file,http
```

## What it reports

| Kind | Where it is read from |
|---|---|
| `external-workbook` | `xl/workbook.xml` external references and `xl/externalLinks/` path relationships |
| `hyperlink` | Worksheet hyperlinks (internal sheet jumps are marked `internal`) |
| `defined-name` | Defined names whose formula points at `[other.xlsx]...` or a file path |
| `connection` | `xl/connections.xml` query / source-file entries |
| `dde`, `ole` | DDE and OLE links when those parts are present |

`--fail-on` accepts `external`, `file`, `http`, `connection`, `dde`, `ole`, `defined-name`, `hyperlink`. `--kind` filters the listing. `--format json` is available.

Exit codes: `0` listed (or no failing kind), `1` a `--fail-on` kind was present, `2` usage or the file could not be read.

## Use it in CI

```yaml
- run: pip install git+https://github.com/purkat0301-sys/xlsx-links
- run: xlsx-links reports/*.xlsx --fail-on external,file
```

## Limitations

- Only Office Open XML `.xlsx` is read. `.xls`, `.xlsm` macros, and password-protected zips are not supported in 0.1.0.
- A path that appears only as ordinary cell text is not a link and is not reported.
- The tool lists targets; it does not open them and does not say whether the other file still exists.
- Tested on small made-up workbooks, not on a large corpus of real files.

## Compared with other options

Excel's Edit Links dialog is interactive. [openpyxl](https://openpyxl.readthedocs.io/) can read some of these parts from Python, and is useful as a library. xlsx-links is a zero-dependency CLI with an explicit `--fail-on` for CI. A similarly named repo, `xlsx-to-html-links`, converts spreadsheet links to HTML; it is a different job.

## Develop

```bash
python -m pip install -r requirements-dev.txt -e .
python -m pytest
python scripts/make_examples.py
```

Dependencies are pinned in `requirements-dev.txt`, and the workflow actions are pinned to commit SHAs. Plan: [ROADMAP.md](ROADMAP.md). Changes: [CHANGELOG.md](CHANGELOG.md). How it was checked: [docs/EVAL.md](docs/EVAL.md).

Related: [xlsx-scrub](https://github.com/purkat0301-sys/xlsx-scrub), [sheet-audit](https://github.com/purkat0301-sys/sheet-audit).

## License

MIT, see [LICENSE](LICENSE).
