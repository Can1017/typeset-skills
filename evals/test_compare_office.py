from pathlib import Path
from tempfile import TemporaryDirectory

import pymupdf
from docx import Document
from pptx import Presentation
from compare_office import compare

with TemporaryDirectory() as tmp:
    a, b = Path(tmp) / "a", Path(tmp) / "b"
    for folder in [a, b]:
        folder.mkdir()
        d = Document()
        d.add_table(1, 2)
        d.save(folder / "form.docx")
        p = Presentation()
        page = p.slides.add_slide(p.slide_layouts[6])
        page.notes_slide.notes_text_frame.text = "建议 45 秒"
        p.save(folder / "deck.pptx")
        with pymupdf.open() as pdf:
            pdf.new_page()
            for name in ("form", "deck"):
                pdf.save(folder / (name + ".pdf"))
    matched = compare([a, b])
    assert matched["a"]["form.docx"]["tables"] == 1 and matched["b"]["deck.pptx"]["timing"] == [45]
    (b / "deck.pptx").rename(b / "renamed.pptx")
    try:
        compare([a, b])
    except ValueError:
        pass
    else:
        raise AssertionError("case mismatch")
