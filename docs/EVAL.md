# How xlsx-links was checked

The example workbooks are built by `scripts/make_examples.py` / `tests/xlsx_builder.py` as zip files of known XML, without Excel.

- `examples/quarterly-report.xlsx` is built with one external workbook path, a web hyperlink, a `file://` hyperlink, an internal sheet jump, a defined name pointing at `[budget.xlsx]`, and a query connection. CI diffs `xlsx-links` output against `examples/quarterly-report.out.txt` (7 links).
- `examples/clean.xlsx` has only an internal jump. `--fail-on external,file,http` must exit 0, and the listing must match `examples/clean.out.txt`.
- A non-zip file raises a clear error (exit 2). 11 unit tests on Python 3.10-3.13.

This is not a measurement on real-world workbooks. A later release may add a corpus eval like xlsx-scrub's, with the corpus kept outside the repository.
