"""Reference paragraphs in Word. Preserve links, author names and citation order."""

import re
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.shared import Pt

HEADER = re.compile(r"(?:参\s*考\s*文\s*献|References|Bibliography)\s*[：:]?", re.I)
NUMBER = re.compile(r"^\s*(\[\d{1,6}\])(?=\s|[A-Za-z\u3400-\u9fff])")
BODY = {"Body Text", "Normal", "First Paragraph", "Compact", "Ref Item", "Bibliography", "References"}


def split_label(p):
    """Keep the original characters (including spaces), IDs and inline runs intact."""
    if p._p.xpath(".//w:tab"):
        return
    # Split within a direct run, never inside a field or a hyperlink.
    prefix = re.match(r"^\s*\[\d{1,6}\]\s*", p.text)
    if not prefix:
        return
    pos = prefix.end()
    nodes = p._p.xpath("./w:r/w:t")
    if not "".join(node.text or "" for node in nodes).startswith(prefix.group(0)):
        return
    for node in nodes:
        text = node.text or ""
        if pos > len(text):
            pos -= len(text)
            continue
        if text[:pos].strip() and not text[:pos].strip().endswith("]"):
            return
        after = text[pos:]
        node.text = text[:pos]
        tab = OxmlElement("w:tab")
        node.addnext(tab)
        if after:
            right = OxmlElement("w:t")
            right.text = after
            right.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            tab.addnext(right)
        return


def format_references(doc, profile):
    style = doc.styles["Ref Item"]
    ref = (profile or {}).get("reference", {})
    heading = (profile or {}).get("reference_heading", {})
    in_refs = False
    items = []
    for p in doc.paragraphs:
        sn = p.style.name
        text = p.text.strip()
        if sn.startswith("Heading ") or text in ("附录", "Appendix"):
            in_refs = False
        if (sn in BODY or sn.startswith("Heading ")) and HEADER.fullmatch(text):
            in_refs = True
            if not sn.startswith("Heading "):
                p.style = "Reference Heading"
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.keep_together = True
            p.paragraph_format.first_line_indent = Pt(0)
            if heading and sn.startswith("Heading "):
                # Keep the native heading level and TOC bookmarks.
                p.style = "Reference Heading"
                outline = OxmlElement("w:outlineLvl")
                outline.set(qn("w:val"), str(int(sn.split()[-1]) - 1))
                from word_layout import insert_property

                insert_property(p._p.get_or_add_pPr(), outline)
            continue
        if sn == "Bibliography" or (
            in_refs and sn in BODY and (NUMBER.match(text) or sn in ("Ref Item", "References"))
        ):
            items.append(p)
        elif in_refs and sn in BODY and text and not NUMBER.match(text):
            # Do not relabel ordinary prose following a manual bibliography.
            in_refs = False
    if not items:
        return
    digits = max((len(m[1]) - 2 for p in items if (m := NUMBER.match(p.text))), default=1)
    size = ref.get("pt", 10.5)
    hanging = ref.get("hanging", max(2.2, (digits + 2) * 0.62 + 0.65) * size)
    hanging = max(hanging, (digits * 0.55 + 1.05) * size)
    for p in items:
        numbered = NUMBER.match(p.text)
        p.style = style
        pf = p.paragraph_format
        pf.keep_together = len(p.text) < 650
        pf.keep_with_next = False
        pf.widow_control = True
        p.alignment = None if ref.get("align") in ("right", "center") else A.LEFT
        if "align" in ref and ref["align"] == "both":
            p.alignment = A.JUSTIFY
        # Citation styles with right-flushed labels may already include tabs.
        if numbered:
            split_label(p)
            pf.tab_stops.clear_all()
            pf.tab_stops.add_tab_stop(Pt(hanging))
        pf.left_indent = Pt(hanging)
        pf.first_line_indent = Pt(-hanging)
        for el in p._p.xpath("./w:pPr/w:ind"):
            for field in ("firstLineChars", "hangingChars", "leftChars"):
                el.attrib.pop(qn("w:" + field), None)
