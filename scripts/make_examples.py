#!/usr/bin/env python3
import sys
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests"))
from xlsx_builder import build

def main() -> None:
    build(ROOT / "examples/quarterly-report.xlsx")
    build(
        ROOT / "examples/clean.xlsx",
        external=None,
        hyperlinks=[("A1", "Sheet1!B1", False)],
        defined_name=None,
        connection=None,
    )
    print("wrote examples/quarterly-report.xlsx and examples/clean.xlsx")

if __name__ == "__main__":
    main()
