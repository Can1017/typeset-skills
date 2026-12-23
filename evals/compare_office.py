# /// script
# requires-python = ">=3.10"
# dependencies = ["pymupdf", "python-pptx>=1.0.2", "python-docx>=1.2"]
# ///
"""Record matched editable Office submissions and the render evidence. No downloads or external code."""

import argparse
import json
import re
import subprocess
from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile

import pymupdf
from docx import Document
from pptx import Presentation
from pptx.oxml.ns import qn


def fingerprint(path):
    return sha256(path.read_bytes()).hexdigest()


def source_info(folder, spec):
    def git(*args):
        return subprocess.check_output(["git", "-C", str(folder), *args], text=True).strip()

    actual = git("rev-parse", "HEAD")
    if actual != spec["revision"] or git("status", "--porcelain", "--untracked-files=no"):
        raise ValueError(f"Use a clean checkout of {spec['repo']} at {spec['revision']}")
    skill = folder / spec["skill"]
    return dict(
        repo=spec["repo"], revision=actual, files={f: fingerprint(skill / f) for f in spec["files"]}
    )


def collect(path):
    pdf = path.with_suffix(".pdf")
    with pymupdf.open(pdf) as doc:
        pages = len(doc)
        if not pages or doc.needs_pass:
            raise ValueError(f"Missing pages for {path.name}")
        result = dict(
            pages=pages,
            office_sha256=fingerprint(path),
            pdf_sha256=fingerprint(pdf),
            text_characters=[len(p.get_text().strip()) for p in doc],
        )
    with ZipFile(path) as z:
        if z.testzip():
            raise ValueError("Broken Office archive")
        result["workbooks"] = sum(
            n.startswith("ppt/embeddings/") and n.endswith(".xlsx") for n in z.namelist()
        )
    if path.suffix == ".docx":
        doc = Document(path)
        result.update(
            sections=len(doc.sections),
            tables=len(doc.tables),
            pictures=len(doc.inline_shapes),
            formulas=len(doc.element.xpath("//m:oMath")),
        )
    else:
        deck = Presentation(path)
        if len(deck.slides) != pages:
            raise ValueError(f"PDF and deck page count differ for {path.name}. Use visible-only decks.")
        seconds = []
        counts = []
        for slide in deck.slides:
            if not slide.has_notes_slide:
                notes = ""
            else:
                frame = slide.notes_slide.notes_text_frame
                notes = frame.text if frame is not None else ""
            duration = re.search(r"建议\s*(\d+)\s*秒", notes)
            seconds.append(int(duration[1]) if duration else None)
            # Count slide-level pictures only. Master branding is not an authored picture.
            areas = []
            for pic in slide._element.iter(qn("p:pic")):
                ext = pic.find("./" + qn("p:spPr") + "/" + qn("a:xfrm") + "/" + qn("a:ext"))
                if ext is not None and pic.getparent().tag == qn("p:spTree"):
                    areas.append(
                        round(
                            int(ext.get("cx"))
                            * int(ext.get("cy"))
                            / deck.slide_width
                            / deck.slide_height,
                            4,
                        )
                    )
            counts.append(
                dict(
                    tables=sum(s.has_table for s in slide.shapes),
                    charts=sum(s.has_chart for s in slide.shapes),
                    picture_areas=areas,
                    notes=bool(notes.strip()),
                )
            )
        result.update(timing=seconds, slides=counts)
    return result


def compare(folders):
    if (
        len(folders) < 2
        or len({f.resolve() for f in folders}) != len(folders)
        or len({f.name for f in folders}) != len(folders)
    ):
        raise ValueError("Provide distinct, uniquely named submission folders")
    submissions = {}
    expected = None
    for folder in folders:
        files = sorted(
            p
            for p in folder.iterdir()
            if p.is_file() and p.suffix in (".docx", ".pptx") and not p.name.startswith("~$")
        )
        names = [p.name for p in files]
        if (
            not names
            or len({p.stem for p in files}) != len(files)
            or (expected is not None and expected != names)
        ):
            raise ValueError("Match Office filenames and provide one PDF per case")
        expected = names
        submissions[folder.name] = {p.name: collect(p) for p in files}
    return submissions


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("folders", nargs="+", type=Path)
    ap.add_argument("--brief", required=True, type=Path)
    ap.add_argument("--inputs", nargs="+", type=Path, required=True)
    ap.add_argument("--engine", required=True)
    ap.add_argument("--word", type=Path, help="Pinned developer Word checkout")
    ap.add_argument("--slides", type=Path, help="Pinned developer slides checkout")
    ap.add_argument("--out", type=Path, required=True)
    args = ap.parse_args()
    pins = json.loads(Path(__file__).with_name("community.json").read_text())
    if len({p.name for p in args.inputs}) != len(args.inputs):
        ap.error("Use unique material filenames")
    report = dict(
        schema=1,
        brief=fingerprint(args.brief),
        inputs={p.name: fingerprint(p) for p in args.inputs},
        engine=args.engine,
        checkouts={k: source_info(getattr(args, k), v) for k, v in pins.items() if getattr(args, k)},
        submissions=compare(args.folders),
    )
    args.out.parent.mkdir(parents=True, exist_ok=True)
    with args.out.open("x", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(
        f"{len(report['submissions'])} submissions, {len(next(iter(report['submissions'].values())))} cases"
    )


if __name__ == "__main__":
    main()
