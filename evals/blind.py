#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf"]
# ///
"""Make a metadata-free reader packet from two or more matched folders of PDFs."""

import argparse
import csv
import json
import random
import statistics
from pathlib import Path

import pymupdf

VISUAL = ["hierarchy", "spacing", "contrast", "reading_order", "genre_fit"]
COLUMNS = [
    "case",
    "trial",
    "label",
    "correct",
    "questions",
    "layout_1_to_5",
    "edits",
    "minutes",
    "notes",
] + VISUAL


def prepare(folders, dest, trials, seed):
    if trials < 1 or len(folders) < 2 or len({f.resolve() for f in folders}) != len(folders):
        raise ValueError("Choose two or more distinct folders and positive trial count")
    cases = sorted(f.name for f in folders[0].glob("*.pdf"))
    if not cases or any(sorted(x.name for x in folder.glob("*.pdf")) != cases for folder in folders):
        raise ValueError("The input directories must have the same nonempty set of PDF names")
    rng = random.Random(seed)
    dest.mkdir(parents=True)
    packet = dest / "reader"
    packet.mkdir()
    rows = []
    key = {}
    for trial in range(1, trials + 1):
        for i, case in enumerate(cases, 1):
            labels = list(range(1, len(folders) + 1))
            rng.shuffle(labels)
            for folder, label in zip(folders, labels):
                code = f"case{i:02d}-trial{trial:02d}-v{label:02d}"
                key[code] = [folder.name, case]
                pages = packet / code
                pages.mkdir()
                with pymupdf.open(folder / case) as doc:
                    if not len(doc) or doc.needs_pass:
                        raise ValueError(f"Unreadable {case}")
                    for n, p in enumerate(doc, 1):
                        p.get_pixmap(dpi=110).save(pages / f"{n:03d}.png")
                rows.append([i, trial, code] + [""] * (len(COLUMNS) - 3))
    with (packet / "ratings.csv").open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(COLUMNS)
        writer.writerows(sorted(rows))
    (dest / "key.json").write_text(json.dumps(key, ensure_ascii=False, indent=2), encoding="utf-8")


def score(folder):
    key = json.loads((folder / "key.json").read_text(encoding="utf8"))
    with (folder / "reader/ratings.csv").open(encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    if len(rows) != len(key) or set(r["label"] for r in rows) != set(key):
        raise ValueError("Missing or duplicate rating")
    scores = {}
    aesthetic = {}
    for r in rows:
        name = key[r["label"]][0]
        n, total, layout, edits = map(int, [r["correct"], r["questions"], r["layout_1_to_5"], r["edits"]])
        minutes = float(r["minutes"])
        if not (
            0 <= n <= total
            and total > 0
            and 1 <= layout <= 5
            and edits >= 0
            and 0 <= minutes < float("inf")
        ):
            raise ValueError("Check rating values")
        if any(r.get(k) for k in VISUAL):
            for field in VISUAL:
                if r.get(field):
                    rating = int(r[field])
                    if not 1 <= rating <= 5:
                        raise ValueError(f"{field} should be between 1 and 5")
                    aesthetic.setdefault(name, {}).setdefault(field, []).append(rating)
        scores.setdefault(name, []).append([n, total, layout, edits, minutes])
    for name, values in scores.items():
        correct, questions, layout, edits, minutes = zip(*values)
        print(
            name,
            dict(
                n=len(values),
                accuracy=sum(correct) / sum(questions),
                median_layout=statistics.median(layout),
                median_edits=statistics.median(edits),
                median_minutes=statistics.median(minutes),
                visual={
                    k: {"median": statistics.median(v), "n": len(v)}
                    for k, v in aesthetic.get(name, {}).items()
                },
            ),
        )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("folders", nargs="*", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--trials", type=int, default=1)
    parser.add_argument("--seed", type=int)
    parser.add_argument("--score", action="store_true")
    args = parser.parse_args()
    if args.score:
        score(args.out)
    else:
        if len({f.name for f in args.folders}) != len(args.folders):
            parser.error("Use distinct folder names")
        prepare(args.folders, args.out, args.trials, args.seed)
