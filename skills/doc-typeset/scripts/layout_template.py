"""Local, read-only layout extraction. No template text, macros or relationships are imported."""

import json
import re
import xml.etree.ElementTree as XML
from collections import Counter
from pathlib import Path
from zipfile import ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
ROLES = {
    "Title": "title",
    "Subtitle": "subtitle",
    "Heading 1": "h1",
    "Heading 2": "h2",
    "Heading 3": "h3",
    "Source Attribution": "source_note",
    "Caption": "caption",
    "Image Caption": "figure_caption",
    "Normal": "body",
    "Body Text": "body",
    "First Paragraph": "body",
}


def value(el, tag, attr="val"):
    if el is not None:
        node = el.find(W + tag)
        if node is not None:
            return node.get(W + attr)


def mode(rows):
    out = {}
    # A value and its unit must come from the same sample (e.g. 1.5x vs 21 pt).
    spacing = ("line", "exact", "at_least")
    samples = Counter(tuple(row[k] for k in spacing) for row in rows if "line" in row)
    if samples:
        out.update(zip(spacing, samples.most_common(1)[0][0]))
    for k in sorted({key for row in rows for key in row} - set(spacing)):
        out[k] = Counter(row[k] for row in rows if k in row).most_common(1)[0][0]
    return out


def props(el):
    result = {}
    if el is None:
        return result
    r, p = el.find(W + "rPr"), el.find(W + "pPr")
    if r is not None:
        face = value(r, "rFonts", "eastAsia") or value(r, "rFonts", "ascii")
        if face:
            result["font"] = face
        latin = value(r, "rFonts", "ascii") or value(r, "rFonts", "hAnsi")
        if latin and latin != face:
            result["latin_font"] = latin
        if value(r, "sz"):
            result["pt"] = int(value(r, "sz")) / 2
        if r.find(W + "b") is not None:
            result["bold"] = value(r, "b") not in ("0", "false", "off")
        col = value(r, "color")
        if col and re.fullmatch("[a-fA-F0-9]{6}", col):
            result["color"] = col.upper()
    if p is not None:
        for key in ("before", "after"):
            if value(p, "spacing", key) is not None:
                result[key] = int(value(p, "spacing", key)) / 20
        align = value(p, "jc")
        if align in ("both", "left", "center", "right"):
            result["align"] = align
        if value(p, "ind", "firstLineChars") is not None:
            result["indent_chars"] = int(value(p, "ind", "firstLineChars")) / 100
        elif value(p, "ind", "firstLine"):
            result["indent"] = int(value(p, "ind", "firstLine")) / 20
        if value(p, "spacing", "line"):
            rule = value(p, "spacing", "lineRule")
            unit = 20 if rule in ("exact", "atLeast") else 240
            result["line"] = int(value(p, "spacing", "line")) / unit
            result["exact"] = rule == "exact"
            result["at_least"] = rule == "atLeast"
    return result


def resolve_indent(settings):
    if "indent_chars" in settings:
        settings["indent"] = round(settings.pop("indent_chars") * settings.get("pt", 12), 3)
    return settings


def word_profile(path, deep=False, style_map=None):
    with ZipFile(path) as z:
        return _read_word_profile(z, deep, style_map)


def _read_word_profile(z, deep, style_map=None):
    def read(name):
        if z.getinfo(name).file_size > 32 * 1024**2:
            raise ValueError("模板 XML 超过 32 MiB")
        return XML.fromstring(z.read(name))

    styles = read("word/styles.xml")
    doc = read("word/document.xml")

    body = doc.find(W + "body")
    sections = list(body.iter(W + "sectPr"))
    profile = {"source": "Word", "page": {}, "notes": []}
    if sections:
        section = sections[-1]
        for k in ("left", "right", "top", "bottom", "width", "height"):
            val = value(section, "pgSz", k[0]) if k in ("width", "height") else value(section, "pgMar", k)
            if val:
                profile["page"][k] = round(int(val) * 25.4 / 1440, 3)
        if len(sections) > 1:
            profile["notes"].append("多节文档仅提取末节页面参数")
    ids = {
        s.get(W + "styleId"): s for s in styles.findall(W + "style") if s.get(W + "type") == "paragraph"
    }
    default = next((k for k, s in ids.items() if s.get(W + "default") == "1"), "Normal")

    def resolve(key):
        chain = []
        while key in ids and key not in chain:
            chain.append(key)
            key = value(ids[key], "basedOn")
        output = {}
        for k in reversed(chain):
            item = props(ids[k])
            if "indent" in item:
                output.pop("indent_chars", None)
            output.update(item)
        return output

    names = {name.lower(): role for name, role in ROLES.items()}
    names.update(
        {
            "标题": "title",
            "副标题": "subtitle",
            "正文": "body",
            "来源": "source_note",
            "资料来源": "source_note",
            "数据来源": "source_note",
            "表注": "source_note",
            "图注来源": "source_note",
            "表题": "caption",
            "题注": "caption",
            "图题": "figure_caption",
            **{"标题 " + str(i): "h" + str(i) for i in (1, 2, 3)},
        }
    )
    roles = {k: names.get((value(s, "name") or "").lower()) for k, s in ids.items()}
    # Custom heading names often only expose their outline level.
    for key, sty in ids.items():
        level = value(sty.find(W + "pPr"), "outlineLvl")
        if not roles[key] and level in ("0", "1", "2"):
            roles[key] = "h" + str(int(level) + 1)
    if style_map is not None and not isinstance(style_map, dict):
        raise ValueError("样式映射需要 JSON 对象")
    selected = {}
    for role, name in (style_map or {}).items():
        if role not in ROLES.values() or not isinstance(name, str) or not name.strip():
            raise ValueError(f"无效的样式映射 {role}")
        matches = [
            key
            for key, sty in ids.items()
            if name.casefold() in (key.casefold(), (value(sty, "name") or "").casefold())
        ]
        if len(matches) != 1 or matches[0] in selected.values():
            raise ValueError(f"样式须唯一且不能重复分配 {name}")
        key = matches[0]
        selected[role] = key
        roles[key] = role
        profile[role] = resolve_indent(resolve(key))
    for k, role in roles.items():
        if role and role not in profile and (role != "body" or k == default):
            profile[role] = resolve(k)
    if deep:
        from word_template import extract_details

        profile["word"] = extract_details(read, set(z.namelist()), body, sections, resolve, roles, ids)
    samples = {}
    index = 0
    for p in body.findall(W + "p"):
        runs = [r for r in p.findall(W + "r") if r.findtext(W + "t", "").strip()]
        if not runs:
            continue
        style = value(p.find(W + "pPr"), "pStyle") or default
        role = roles.get(style)
        if style not in selected.values() and role in ("body", None):
            text = "".join(t.text or "" for t in p.iter(W + "t")).strip()
            if re.match(
                r"^(?:数据来源|资料来源|图片来源|来源|图源|出处|注|图注|表注|sources?|note)[：:　 \t]",
                text,
                re.I,
            ):
                role = "source_note"
        settings = resolve(style)
        direct = props(p)
        if "indent" in direct:
            settings.pop("indent_chars", None)
        settings.update(direct)
        settings.update(props(max(runs, key=lambda r: len(r.findtext(W + "t", "")))))
        if (
            style not in selected.values()
            and role in ("body", None)
            and index <= 1
            and settings.get("align") == "center"
        ):
            if index == 0 and (settings.get("bold") or settings.get("pt", 0) >= 16):
                role = "title"
            elif index == 1 and "title" in samples:
                role = "subtitle"
        resolve_indent(settings)
        if role and (role not in selected or selected[role] == style):
            if (
                role == "source_note"
                and style not in selected.values()
                and roles.get(style) in ("body", None)
            ):
                settings["indent"] = (
                    settings.get("indent", 0) if {"indent", "indent_chars"} & direct.keys() else 0
                )
            samples.setdefault(role, []).append(settings)
        index += 1
    for role, rows in samples.items():
        # Direct formatting in a real example overrides stock styles.
        profile[role] = mode(rows)
    for role in set(ROLES.values()):
        if role in profile:
            resolve_indent(profile[role])
    profile["samples"] = {k: len(v) for k, v in samples.items()}
    if not samples.get("title") and not profile.get("title"):
        profile["notes"].append("未识别主标题，使用内置标题")
    return profile


def pdf_profile(path):
    try:
        import pymupdf
    except ImportError:
        raise SystemExit("PDF 参考文件需要额外安装 pymupdf")
    with pymupdf.open(path) as f:
        if f.needs_pass or not len(f):
            raise ValueError("需要可读取的文本型 PDF")
        paper = f[0].rect
        spans = []
        attributed = []
        for i in range(min(len(f), 8)):
            for block in f[i].get_text(
                "dict", flags=pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES
            )["blocks"]:
                for line in block.get("lines", []):
                    raw = "".join(sp["text"] for sp in line["spans"]).strip()
                    if line["spans"] and re.match(
                        r"^(?:数据来源|资料来源|来源|图源|出处|表注|图注|sources?)[：:　 \t]", raw, re.I
                    ):
                        attributed.append(max(line["spans"], key=lambda sp: len(sp["text"])))
                    for s in line["spans"]:
                        txt = s["text"].strip()
                        if len(txt) >= 3 and 6 <= s["size"] <= 48:
                            spans.append((i, s, len(txt)))
        if not spans:
            raise ValueError("未找到可用文字，扫描件需要先做版面识别")
        counts = Counter()
        for _, s, n in spans:
            counts[round(s["size"] * 2) / 2] += n
        size = counts.most_common(1)[0][0]

        def style(s):
            return {
                "pt": round(s["size"], 1),
                "bold": bool(s["flags"] & 16),
                "font": re.sub(r"^[A-Z]{6}\+", "", s["font"]),
                "color": "{:06X}".format(s["color"]),
            }

        title = [
            s
            for i, s, n in spans
            if i == 0 and s["bbox"][1] < paper.height * 0.4 and s["size"] > size * 1.2
        ]
        result = {
            "source": "PDF",
            "page": {
                "width": round(paper.width * 25.4 / 72, 2),
                "height": round(paper.height * 25.4 / 72, 2),
            },
            "body": mode([style(s) for _, s, _ in spans if abs(s["size"] - size) <= 0.25]),
            "notes": ["按前八页文字估计。PDF 字体名可能需替换，页边距和未识别项使用内置值"],
        }

        def alignment(span):
            left, _, right, _ = span["bbox"]
            if abs(left + right - paper.width) < paper.width * 0.06:
                return "center"
            if left > paper.width * 0.45 and right > paper.width * 0.72:
                return "right"
            return "left"

        if title:
            largest = max(title, key=lambda s: s["size"])
            result["title"] = style(largest)
            result["title"]["align"] = alignment(largest)
        if attributed:
            result["source_note"] = mode(
                [
                    dict(style(span), align=alignment(span), indent=0)
                    for span in attributed
                    if 6 <= span["size"] <= 48
                ]
            )
        return result


def extract(path, deep=False, style_map=None):
    ext = Path(path).suffix.lower()
    if style_map is not None and ext not in (".docx", ".dotx"):
        raise ValueError("--style-map 仅用于 Word 模板")
    if deep and ext not in (".docx", ".dotx", ".json"):
        raise ValueError("深度模板需要 DOCX、DOTX 或已保存的 Word 版式")
    if ext in (".docx", ".dotx"):
        result = word_profile(path, deep, style_map)
    elif ext == ".json":
        result = validate(json.loads(Path(path).read_text(encoding="utf-8")))
        if deep and not result.get("word"):
            raise ValueError("此配置没有深度 Word 样式，请使用原范文提取")
    elif ext == ".pdf":
        result = pdf_profile(path)
    else:
        raise SystemExit("参考版式支持 .docx、.dotx 、文本型 .pdf 或 .json")
    for role in set(ROLES.values()):
        fmt = result.get(role, {})
        if not 4 <= fmt.get("pt", 12) <= 100:
            raise ValueError("模板字号超出支持范围")
        if "font" in fmt and result.get("source") == "PDF":
            for prefix, family in (
                ("STKaiti", "Kaiti SC"),
                ("STSong", "Songti SC"),
                ("STHeiti", "Heiti SC"),
                ("PingFangSC", "PingFang SC"),
            ):
                if fmt["font"].startswith(prefix):
                    fmt["font"] = family
                    break
        if "font" in fmt and not re.fullmatch(r"[\w .-]{1,100}", fmt["font"]):
            fmt.pop("font")
            result["notes"].append("无法解析字体名，使用内置字体")
    validate(result)
    print("[参考版式] " + json.dumps(result, ensure_ascii=False))
    return result


def typ_text(style, fonts, size, weight, color):
    face = style.get("font")
    if face:
        alias = {
            "楷体_GB2312": "Kaiti SC",
            "楷体": "Kaiti SC",
            "宋体": "Songti SC",
            "黑体": "Heiti SC",
        }.get(face)
        fonts = (
            "("
            + "".join(
                json.dumps(f, ensure_ascii=False) + ", "
                for f in (style.get("latin_font"), face, alias)
                if f
            )
            + fonts[1:]
        )
    if "bold" in style:
        weight = "bold" if style["bold"] else "regular"
    if "pt" in style:
        size = str(style["pt"]) + "pt"
    if "color" in style:
        color = 'rgb("#' + style["color"] + '")'
    return f'font: {fonts}, size: {size}, weight: "{weight}", fill: {color}'


def apply_word(doc, profile, page):
    from docx.enum.text import WD_ALIGN_PARAGRAPH as A
    from docx.enum.text import WD_LINE_SPACING as LS
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, RGBColor

    align = {"left": A.LEFT, "right": A.RIGHT, "center": A.CENTER, "both": A.JUSTIFY}
    for sec in doc.sections:
        for key, v in page.items():
            setattr(
                sec,
                "page_" + key if key in ("width", "height") else key + "_margin",
                Mm(v),
            )
    for name, role in ROLES.items():
        settings = profile.get(role)
        if not settings or name not in doc.styles:
            continue
        st = doc.styles[name]
        if "font" in settings:
            st.font.name = settings.get("latin_font", settings["font"])
            st.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), settings["font"])
        if "pt" in settings:
            st.font.size = Pt(settings["pt"])
        if "bold" in settings:
            st.font.bold = settings["bold"]
        if "color" in settings:
            st.font.color.rgb = RGBColor.from_string(settings["color"])
        pf = st.paragraph_format
        if "before" in settings:
            pf.space_before = Pt(settings["before"])
        if "after" in settings:
            pf.space_after = Pt(settings["after"])
        if "line" in settings:
            if settings.get("at_least"):
                pf.line_spacing = Pt(settings["line"])
                pf.line_spacing_rule = LS.AT_LEAST
            elif settings["exact"]:
                pf.line_spacing = Pt(settings["line"])
                pf.line_spacing_rule = LS.EXACTLY
            else:
                pf.line_spacing = settings["line"]
        if "align" in settings:
            pf.alignment = align[settings["align"]]
        if "indent" in settings:
            pf.first_line_indent = Pt(settings["indent"])
            for ind in st.element.xpath("./w:pPr/w:ind"):
                ind.attrib.pop(qn("w:firstLineChars"), None)
    for p in doc.paragraphs:
        role = ROLES.get(p.style.name)
        if role in (
            "title",
            "subtitle",
            "caption",
            "figure_caption",
            "source_note",
            "h1",
            "h2",
            "h3",
        ) and "indent" in profile.get(role, {}):
            p.paragraph_format.first_line_indent = None
        if role in (
            "title",
            "subtitle",
            "caption",
            "figure_caption",
            "source_note",
            "h1",
            "h2",
            "h3",
        ) and "align" in profile.get(role, {}):
            p.alignment = align[profile[role]["align"]]


def library():
    import os

    return Path(os.environ.get("CN_DOC_TEMPLATE_DIR", "~/.config/cn-doc-typeset/templates")).expanduser()


def reference(path):
    name = str(path)
    if name.startswith("@"):
        if not re.fullmatch(r"@[\w-]{1,64}", name):
            raise ValueError("模板名仅支持中英文、数字、下划线及短横线")
        return library() / (name[1:] + ".json")
    return Path(path).expanduser()


def save_layout(path, profile):
    dest = reference(path)
    if dest.suffix.lower() != ".json":
        raise ValueError("请使用 @模板名 或 .json 路径保存版式")
    dest.parent.mkdir(parents=True, exist_ok=True)
    with dest.open("x", encoding="utf-8") as stream:
        json.dump(profile, stream, ensure_ascii=False, indent=2, allow_nan=False)
        stream.write("\n")
    print(f"已保存版式 {dest}")


def validate(profile):
    """Accept a narrow data schema before emitting any Typst expressions."""
    roles = set(ROLES.values())
    if not isinstance(profile, dict) or set(profile) - roles - {
        "notes",
        "source",
        "samples",
        "page",
        "version",
        "word",
    }:
        raise ValueError("版式配置有未知字段")
    if profile.get("version", 1) != 1:
        raise ValueError("不支持的版式配置版本")
    profile["version"] = 1
    if "word" in profile:
        from word_template import validate_details

        validate_details(profile["word"])

    def number(value, low, high):
        return type(value) in (int, float) and low <= value <= high

    page = profile.setdefault("page", {})
    if not isinstance(page, dict) or any(
        k not in ("width", "height", "top", "bottom", "left", "right") or not number(v, 0, 2000)
        for k, v in page.items()
    ):
        raise ValueError("页面参数应为毫米数值")
    for role in roles:
        style = profile.get(role, {})
        if not isinstance(style, dict) or set(style) - {
            "pt",
            "font",
            "latin_font",
            "bold",
            "color",
            "align",
            "line",
            "exact",
            "at_least",
            "indent",
            "before",
            "after",
        }:
            raise ValueError(f"未知样式字段 {role}")
        if not number(style.get("pt", 12), 4, 100) or not number(style.get("indent", 0), 0, 300):
            raise ValueError(f"{role} 字号或缩进超出支持范围")
        if not all(number(style.get(k, 0), 0, 300) for k in ("before", "after")):
            raise ValueError(f"{role} 段落间距无效")
        if style.get("at_least") and ("line" not in style or style.get("exact")):
            raise ValueError(f"{role} 最小行距需要指定磅值且不能同时使用固定行距")
        points = style.get("exact") or style.get("at_least")
        if not number(style.get("line", 1), 0.1, 300 if points else 10):
            raise ValueError(f"{role} 行距无效")
        if "line" in style:
            style.setdefault("exact", False)
        for key in ("bold", "exact", "at_least"):
            if key in style and type(style[key]) is not bool:
                raise ValueError(f"{role}.{key} 必须为布尔值")
        if style.get("align", "left") not in ("left", "right", "center", "both"):
            raise ValueError(f"{role} 对齐方式无效")
        for key, pattern in [
            ("color", r"[A-Fa-f0-9]{6}"),
            ("font", r"[\w .-]{1,100}"),
            ("latin_font", r"[\w .-]{1,100}"),
        ]:
            if key in style and (
                not isinstance(style[key], str) or not re.fullmatch(pattern, style[key])
            ):
                raise ValueError(f"{role}.{key} 无效")
    if not page and not any(profile.get(role) for role in roles):
        raise ValueError("模板中没有可用的页面或文字格式")
    return profile
