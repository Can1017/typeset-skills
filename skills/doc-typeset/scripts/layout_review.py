"""Bounded pagination trials and side-by-side document previews."""

import re
from collections import Counter
from pathlib import Path
from unicodedata import normalize

import pymupdf
from pdf_audit import audit, internal_page, visible_links


def metrics(path, target_pages=None):
    report = audit(path)
    warnings = [item for row in report["pages"] for item in row["warnings"]]
    short = "正文较短，检查分页"
    soft = {"页末可能有孤立标题", "页末可能有孤立小标题（加粗短行）", short, "检查伪代码是否跨页"}
    overshoot = max(0, report["total"] - target_pages) if target_pages else 0
    score = (
        sum(w not in soft for w in warnings),
        overshoot,
        sum(w in soft and w != short for w in warnings),
        warnings.count(short),
        report["total"],
    )
    return score, report


def table_headers(page, lines):
    """Recognize a row between two full-width rules; keep its text and column positions."""
    bars = sorted(
        {
            round(r.y0)
            for obj in page.get_drawings()
            if (r := obj["rect"]).height < 2 and r.width > page.rect.width * 0.5
        }
    )
    for start, end in zip(bars, bars[1:]):
        if not 10 <= end - start <= 45:
            continue
        cells = [
            (i, round(x), text)
            for i, (x, center, text) in enumerate(lines)
            if start < center < end and text
        ]
        if len({x for _, x, _ in cells}) >= 2:
            yield tuple((x, t) for _, x, t in cells), [i for i, _, _ in cells]


def _same_title(printed, heading):
    # Typst applies smart punctuation to the page, but not to PDF bookmarks.
    def clean(text):
        return normalize("NFKC", text).replace("’", "'").replace("‘", "'")
    return clean(printed).endswith(clean(heading))


def body(path, *, crop_margins=True):
    """Ignore changed TOC folios only for a complete, verified sequence of jumps."""
    with pymupdf.open(path) as doc:
        outline = [
            (level, re.sub(r"\s+", "", title), page)
            for level, title, page in doc.get_toc()
            if level <= 3
        ]
        names = doc.resolve_names()
        parts, images, rows, links = [], [], [], []
        prior = set()
        repeats = []
        for page in doc:
            page_lines = []
            offset = len(parts)
            jumps = []
            for link in visible_links(page):
                dest = internal_page(link, names, len(doc))
                links.append((link["kind"], link.get("uri"), bool(dest)))
                if dest:
                    rect = link["from"]
                    jumps.append((rect, dest, []))
            lines = page.get_text(
                "dict", flags=pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES
            )["blocks"]
            for line in (line for block in lines for line in block.get("lines", [])):
                _, y, _, bottom = line["bbox"]
                text = "".join(span["text"] for span in line["spans"])
                raw = re.sub(r"\s+", "", text)
                if crop_margins:
                    if bottom <= page.rect.height * 0.08 or y >= page.rect.height * 0.92:
                        continue
                elif y >= page.rect.height * 0.94 and re.fullmatch(r"\d+/\d+", raw):
                    continue
                # A single TOC link can span multiple lines. Group by link bounds
                # and retain every original character except the verified folio.
                if outline:
                    cx = (line["bbox"][0] + line["bbox"][2]) / 2
                    cy = (y + bottom) / 2
                    hits = [ids for rect, _, ids in jumps
                            if rect.x0 <= cx <= rect.x1 and rect.y0 <= cy <= rect.y1]
                    if len(hits) == 1:
                        hits[0].append(len(parts))
                page_lines.append((line["bbox"][0], (y + bottom) / 2, raw))
                parts.append(raw)
            for _, dest, ids in sorted(jumps, key=lambda j: j[2]):
                if not ids:
                    continue
                text = "".join(parts[i] for i in ids)
                match = re.fullmatch(r"(.+?)(?:\.{4,}|\.*\u2060)(\d+)", text)
                if match:
                    rows.append((ids, match[1], int(match[2]), dest))
            current = set()
            for signature, indices in table_headers(page, page_lines):
                current.add(signature)
                if indices[0] == 0 and signature in prior:
                    # Pagination can move an identical continuation header. Still
                    # compare every occurrence, independently of its position.
                    repeats.append(signature)
                    for i in indices:
                        parts[offset + i] = ""
            prior = current
            images.extend(img["digest"] for img in page.get_image_info(hashes=True))
        if (
            rows
            and len(rows) == len(outline)
            and all(
                target == physical
                and printed == physical - outline[0][2] + 1
                and _same_title(title, heading)
                for (_, title, printed, target), (_, heading, physical) in zip(
                    rows, outline
                )
            )
        ):
            for ids, title, _, _ in rows:
                parts[ids[0]] = title
                for idx in ids[1:]:
                    parts[idx] = ""
        return "".join(parts), images, links, [entry[:2] for entry in outline], repeats


def _short_body_sections(pdf, report, section_texts):
    """Map non-TOC short body pages back to explicit #pagebreak()-delimited section indices."""
    if not section_texts:
        return []
    short_pages = [
        row["page"]
        for row in report["pages"]
        if "正文较短，检查分页" in row["warnings"] and row["page"] > 1
    ]
    if not short_pages:
        return []
    norm_secs = [re.sub(r"\s+", "", normalize("NFKC", s)) for s in section_texts]
    found = []
    with pymupdf.open(pdf) as doc:
        for pno in short_pages:
            page = doc[pno - 1]
            h = page.rect.height
            lines = []
            for blk in page.get_text("dict")["blocks"]:
                for ln in blk.get("lines", []):
                    _, y0, _, y1 = ln["bbox"]
                    if y1 <= h * 0.08 or y0 >= h * 0.92:
                        continue
                    txt = "".join(sp["text"] for sp in ln["spans"]).strip()
                    if txt:
                        lines.append(txt)
            # Skip TOC pages whose lines mostly end with dotted page leaders
            toc_lines = sum(
                1 for ln in lines if re.search(r"\.{4,}\u2060?\d+$", re.sub(r"\s+", "", ln))
            )
            if toc_lines >= 2:
                continue
            page_compact = re.sub(r"\s+", "", normalize("NFKC", "".join(lines)))
            if len(page_compact) < 8:
                continue
            # Score each section by matching 10-char chunks from this short page
            step = max(6, len(page_compact) // 12)
            probes = [
                page_compact[k : k + 10]
                for k in range(0, max(1, len(page_compact) - 9), step)
                if len(page_compact[k : k + 10]) >= 6
            ]
            if not probes:
                probes = [page_compact]
            best_idx, best_hits = -1, 0
            for idx, sec_norm in enumerate(norm_secs):
                hits = sum(1 for pr in probes if pr in sec_norm)
                if hits > best_hits:
                    best_hits, best_idx = hits, idx
            if best_idx >= 0 and best_hits > 0 and best_idx not in found:
                found.append(best_idx)
    return found


def balance(
    pdf,
    compile_trial,
    gentle_trial=None,
    section_texts=None,
    section_trial=None,
    target_pages=None,
    on_accept=None,
    crop_margins=True,
):
    score, report = metrics(pdf, target_pages=target_pages)
    if not any(score[:4]):
        return False

    def risks(data):
        return Counter(w for row in data["pages"] for w in row["warnings"])

    candidate = Path(pdf).with_name("trial.pdf")
    adopted_global = None
    for tag, name, render in (("gentle", "轻度", gentle_trial), (True, "紧凑", compile_trial)):
        if render is None:
            continue
        render(candidate)
        new_score, trial = metrics(candidate, target_pages=target_pages)
        if new_score >= score or trial["total"] > report["total"]:
            reason = "评分或页数未改善"
        elif not risks(trial) <= risks(report):
            reason = "出现新增风险"
        elif (
            trial["internal_links"] < report["internal_links"]
            or trial["links"] < report["links"]
        ):
            reason = "链接减少"
        elif body(pdf, crop_margins=crop_margins) != body(candidate, crop_margins=crop_margins):
            reason = "正文、图像、链接或大纲存在差异"
        else:
            candidate.replace(pdf)
            if on_accept:
                on_accept()
            print(f"分页优化通过（{name}）  {report['total']} → {trial['total']} 页")
            score, report = new_score, trial
            adopted_global = tag
            if not any(score[:4]):
                break
            continue
        print(f"{name}试排未采用，{reason}")

    # Phase 2: Local per-section balancing for any remaining short tail page inside explicit pagebreak sections
    adopted_local = False
    if section_trial is not None and section_texts:
        short_secs = _short_body_sections(pdf, report, section_texts)
        tight_map = {}
        for sec_idx in short_secs:
            levels = [("gentle", "轻度"), ("compact", "紧凑")]
            if len(section_texts[sec_idx]) > 4000:
                levels = [("tail-gentle", "末章轻度"), ("tail-compact", "末章紧凑")] + levels
            for lvl, label in levels:
                trial_map = dict(tight_map)
                trial_map[sec_idx] = lvl
                section_trial(candidate, adopted_global or False, trial_map)
                new_score, trial = metrics(candidate, target_pages=target_pages)
                if (
                    new_score < score
                    and trial["total"] <= report["total"]
                    and risks(trial) <= risks(report)
                    and trial["internal_links"] >= report["internal_links"]
                    and trial["links"] >= report["links"]
                    and body(pdf, crop_margins=crop_margins) == body(candidate, crop_margins=crop_margins)
                ):
                    before_pages = report["total"]
                    candidate.replace(pdf)
                    print(
                        f"分节分页优化通过（第 {sec_idx + 1} 节·{label}）  {before_pages} → {trial['total']} 页"
                    )
                    tight_map = trial_map
                    score, report = new_score, trial
                    adopted_local = True
                    break

    if adopted_global is not None or adopted_local:
        return True
    print("分页试排未能确认改善，保留原版")
    return False


def balance_word(docx, pdf, render, template_mode=False, target_pages=None, scope="all", profile=None):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt

    if scope == "locked":
        return False
    candidate = docx.with_name("compact.docx")
    winner = docx.with_name("accepted.docx")
    styles_to_tune = (
        "Normal",
        "First Paragraph",
        "Body Text",
        "Heading 1",
        "Heading 2",
        "Heading 3",
        "Caption",
        "Image Caption",
        "Table item",
        "Ref Item",
        "Reference Heading",
        "Source Attribution",
        "Captioned Figure",
    )

    def _run_scaled_trial(path, spacing_scale, cell_pad_scale):
        doc = Document(docx)
        for style in (styles_to_tune if scope != "tables" else ()):
            if style not in doc.styles:
                continue
            fmt = doc.styles[style].paragraph_format
            for key in ("space_before", "space_after"):
                gap = getattr(fmt, key)
                if gap and gap.pt >= 2.0:
                    value = gap.pt * spacing_scale
                    # A missing gap in a sampled template inherits generous built-in spacing.
                    # Cap only those defaults on a targeted trial. Never modify the line rule.
                    if target_pages and profile and spacing_scale < .8 and style.startswith("Heading "):
                        if key[6:] not in profile.get("h" + style[-1], {}):
                            value = min(value, 10 if key == "space_before" else 5)
                    setattr(fmt, key, Pt(round(value, 2)))
        # Gently tighten vertical table cell padding (never alters fonts, sizes, or page margins)
        for mar in doc.element.xpath("//w:tcPr/w:tcMar/*[self::w:top or self::w:bottom]"):
            raw = mar.get(qn("w:w"))
            if scope != "paragraphs" and raw and raw.isdigit() and int(raw) >= 40:
                mar.set(qn("w:w"), str(max(28, int(round(int(raw) * cell_pad_scale)))))
        doc.save(candidate)
        render(candidate, path)

    if balance(
        pdf,
        lambda path: _run_scaled_trial(path, 0.72, 0.70),
        gentle_trial=lambda path: _run_scaled_trial(path, 0.85, 0.85),
        target_pages=target_pages,
        on_accept=lambda: candidate.replace(winner),
    ):
        winner.replace(docx)
        if template_mode:
            print("模板分页优化仅微调段落/标题段距与表内垂直留白，字体、字号与页边距保持模板原样。")
        return True
    # Check if explicit forced pagebreaks are causing short pages
    doc_check = Document(docx)
    breaks = doc_check.element.xpath("//w:br[@w:type='page']")
    if breaks:
        _, rep = metrics(pdf, target_pages=target_pages)
        if any("正文较短，检查分页" in row["warnings"] for row in rep["pages"]):
            print(
                f"提示：文档包含 {len(breaks)} 处显式强制分页符，若仍出现孤立短页，可检查原稿中多余的 <!-- pagebreak -->。"
            )
    return False


def gallery(target, variants, page_number, render):
    # Draw thumbnails from actual pages with a common scale and labeled gutters.
    cols = min(3, len(variants))
    rows = (len(variants) + cols - 1) // cols
    with pymupdf.open() as sheet:
        page = sheet.new_page(width=cols * 340, height=rows * 490)
        page.draw_rect(page.rect, fill=(0.93, 0.94, 0.96), color=None)
        for index, variant in enumerate(variants):
            x, y = index % cols * 340, index // cols * 490
            path, caption = render(index, variant)
            with pymupdf.open(path) as src:
                if page_number > len(src):
                    raise ValueError(f"{variant} 只有 {len(src)} 页")
                page.insert_text(
                    (x + 16, y + 25),
                    f"{index + 1:02d}   {caption}",
                    fontname="hebo",
                    fontsize=14,
                    color=(0.1, 0.2, 0.32),
                )
                page.insert_text(
                    (x + 260, y + 24), f"{page_number} / {len(src)}", fontsize=11
                )
                box = pymupdf.Rect(x + 16, y + 37, x + 324, y + 474)
                page.draw_rect(box, fill=(1, 1, 1), color=None)
                page.show_pdf_page(box, src, page_number - 1)
        png = page.get_pixmap(matrix=pymupdf.Matrix(2, 2)).tobytes("png")
        with target.open("xb") as out:
            out.write(png)
