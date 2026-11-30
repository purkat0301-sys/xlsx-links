"""Command line for xlsx-links."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .scan import ScanError, is_fileish, is_http, scan


KIND_FAIL = {
    "external": lambda f: f.kind == "external-workbook",
    "file": lambda f: (not f.internal) and is_fileish(f.target),
    "http": lambda f: (not f.internal) and is_http(f.target),
    "connection": lambda f: f.kind == "connection",
    "dde": lambda f: f.kind == "dde",
    "ole": lambda f: f.kind == "ole",
    "defined-name": lambda f: f.kind == "defined-name",
    "hyperlink": lambda f: f.kind == "hyperlink" and not f.internal,
}


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(
        prog="xlsx-links",
        description="List external workbook links, hyperlinks, defined names and query connections in an .xlsx.",
    )
    p.add_argument("--version", action="version", version=f"xlsx-links {__version__}")
    p.add_argument("files", nargs="+")
    p.add_argument("--kind", action="append", default=[], help="only show this kind (repeatable): external, hyperlink, defined-name, connection, dde, ole")
    p.add_argument("--fail-on", default="", help="comma-separated kinds that should exit 1: external,file,http,connection,dde,ole,defined-name,hyperlink")
    p.add_argument("--format", choices=("text", "json"), default="text")
    a = p.parse_args(argv)
    fail_on = [x.strip().lower() for x in a.fail_on.split(",") if x.strip()]
    unknown = [x for x in fail_on if x not in KIND_FAIL]
    if unknown:
        print(f"error: unknown --fail-on kind: {', '.join(unknown)}", file=sys.stderr)
        return 2
    kinds = [k.strip().lower() for k in a.kind]
    # map aliases
    kind_alias = {"external": "external-workbook", "external-workbook": "external-workbook"}
    kinds = [kind_alias.get(k, k) for k in kinds]

    all_rows = []
    worst = 0
    for fpath in a.files:
        path = Path(fpath)
        try:
            found = scan(path)
        except ScanError as e:
            print(f"error: {e}", file=sys.stderr)
            worst = max(worst, 2)
            continue
        if kinds:
            found = [x for x in found if x.kind in kinds]
        all_rows.append((fpath, found))
        tripped = []
        for fo in fail_on:
            tripped.extend([x for x in found if KIND_FAIL[fo](x)])
        if tripped:
            worst = max(worst, 1)

    if a.format == "json":
        json.dump(
            {
                "files": [
                    {
                        "file": f,
                        "findings": [x.__dict__ for x in found],
                    }
                    for f, found in all_rows
                ]
            },
            sys.stdout,
            indent=2,
        )
        sys.stdout.write("\n")
    else:
        for f, found in all_rows:
            print(f"{f}: {len(found)} link(s)")
            for x in found:
                print(f"  {x.line()}")
    return worst
