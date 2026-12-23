# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf"]
# ///
"""Small packet and scoring smoke test. All ratings below are synthetic."""

import csv
import io
import json
import tempfile
from contextlib import redirect_stdout
from pathlib import Path

import pymupdf
from blind import prepare, score

with tempfile.TemporaryDirectory() as td:
    root = Path(td)
    inputs = [root / "a", root / "b"]
    for directory in inputs:
        directory.mkdir()
        with pymupdf.open() as doc:
            doc.new_page().insert_text((36, 50), "Sample")
            doc.save(directory / "one.pdf")
    dest = root / "packet"
    prepare(inputs, dest, 1, 0)
    assert len(list((dest / "reader").glob("*/*.png"))) == 2
    assert len(json.loads((dest / "key.json").read_text())) == 2
    file = dest / "reader/ratings.csv"
    with file.open(encoding="utf-8-sig") as f:
        rows = list(csv.reader(f))
    for row in rows[1:]:
        row[3:8] = [2, 3, 4, 1, 2.5]
        row[9:] = [5, 3, 4, 2, 5]
    with file.open("w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(rows)
    with redirect_stdout(io.StringIO()) as capture:
        score(dest)
    assert capture.getvalue().count("median_layout") == 2
    assert capture.getvalue().count("reading_order") == 2
    print("PASS reader packet and scoring")
