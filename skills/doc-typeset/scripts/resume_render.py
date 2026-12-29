"""Publication-grade Chinese and bilingual Typst resume renderer.

Supports three distinct layouts inspired by classic & modern open-source templates:
  - classic:   Centered traditional engineering resume (Jake's Resume / chicv / OrangeX4 style)
  - modern:    Left-aligned executive tech resume with vertical accent bar & subtle code tags (RenderCV / ModernCV style)
  - editorial: Swiss two-column grid resume with left section anchors & right content rail (golixp / typst editorial style)
"""

from __future__ import annotations

from pathlib import Path
import re
from typing import Dict, List, Optional, Tuple

from doc_config import RESUME_STYLES
from md_preprocess import escape_typst_str, typ_literal
from unit_breaks import ENGINEERING, OTHER

_HEX_COLOR_RE = re.compile(r"^#[0-9a-fA-F]{6}$")
_PURE_CJK_RE = re.compile(r"^[\u4e00-\u9fff]{2,4}$")


def resume_palette(
    style: str,
    theme: str = "slate",
    accent_override: str = "",
) -> Dict[str, str]:
    """Return hex color tokens for the requested resume style and theme."""
    palettes: Dict[str, Dict[str, str]] = {
        "classic": {
            "ink": "#111827",
            "accent": "#111827",
            "muted": "#4B5563",
            "sub": "#262F3D",
            "rule": "#111827",
            "subtle_rule": "#D1D5DB",
            "tag_bg": "#F3F4F6",
            "link": "#1F2937",
        },
        "modern": {
            "ink": "#1F2937",
            "accent": "#3182CE",
            "muted": "#475569",
            "sub": "#2D3748",
            "rule": "#90CDF4",
            "subtle_rule": "#CBD5E1",
            "tag_bg": "#F1F5F9",
            "link": "#2B6CB0",
        },
        "editorial": {
            "ink": "#1F2937",
            "accent": "#135548",
            "muted": "#4B5563",
            "sub": "#2D3748",
            "rule": "#D1D5DB",
            "subtle_rule": "#E5E7EB",
            "tag_bg": "#F0F7F5",
            "link": "#135548",
        },
    }
    pal = dict(palettes.get(style, palettes["modern"]))
    custom = accent_override.strip()
    if custom:
        if not _HEX_COLOR_RE.match(custom):
            raise ValueError(f"无效的强调色 `{custom}`，请使用 6 位十六进制格式（如 #1E3A5F）")
        pal["accent"] = custom
        pal["link"] = custom
        if style == "classic":
            pal["rule"] = custom
    elif theme == "black":
        pal["accent"] = "#111827"
        pal["link"] = "#111827"
        pal["sub"] = "#262F3D"
        pal["rule"] = "#111827"
        pal["subtle_rule"] = "#D1D5DB"
        pal["tag_bg"] = "#F3F4F6"
    return pal


def _normalize_url(raw: str, default_scheme: str = "https://") -> str:
    s = raw.strip()
    if not s:
        return ""
    if re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*:", s):
        return s
    return default_scheme + s


def _display_url(raw: str) -> str:
    s = raw.strip()
    s = re.sub(r"^https?://", "", s, flags=re.I)
    return s.rstrip("/")


def _format_contact_items(meta: Dict[str, str], doc_org: str, doc_author: str, doc_date: str) -> List[str]:
    """Build ordered Typst inline snippets for resume contact items."""
    items: List[str] = []

    def add_link(url: str, label: str) -> None:
        safe_url = escape_typst_str(url)
        items.append(f'#link("{safe_url}")[{typ_literal(label)}]')

    def add_text(text: str) -> None:
        items.append(typ_literal(text))

    show_labels = meta.get("contact_labels", meta.get("contact-labels", "")).strip().lower() in (
        "1", "true", "yes", "on"
    )

    phone = meta.get("phone", meta.get("tel", "")).strip()
    if phone:
        add_text(f"联系电话：{phone}" if show_labels else phone)

    email = meta.get("email", meta.get("mail", "")).strip()
    if email:
        mail_link = f'#link("{escape_typst_str(_normalize_url(email, "mailto:"))}")[{typ_literal(email)}]'
        items.append(f'{typ_literal("邮箱：")}#h(-0.22em){mail_link}' if show_labels else mail_link)

    age = meta.get("age", "").strip()
    if age:
        add_text(age)

    github = meta.get("github", "").strip()
    if github:
        url = _normalize_url(github if "/" in github or "." in github else f"github.com/{github}")
        add_link(url, _display_url(url))

    website = (
        meta.get("website", "").strip()
        or meta.get("blog", "").strip()
        or meta.get("homepage", "").strip()
    )
    if website:
        url = _normalize_url(website)
        add_link(url, _display_url(url))

    linkedin = meta.get("linkedin", "").strip()
    if linkedin:
        url = _normalize_url(linkedin if "/" in linkedin or "." in linkedin else f"linkedin.com/in/{linkedin}")
        add_link(url, _display_url(url))

    location = meta.get("location", meta.get("city", "")).strip()
    if location:
        add_text(location)

    availability = (
        meta.get("availability", "").strip()
        or meta.get("status", "").strip()
    )
    if availability:
        add_text(availability)

    if not items:
        for fallback in (doc_org, doc_author, doc_date):
            if fallback and fallback.strip():
                add_text(fallback.strip())

    return items


def _resolve_photo(meta: Dict[str, str], input_dir: Path) -> Optional[Tuple[str, Path]]:
    raw = meta.get("photo", meta.get("avatar", "")).strip()
    if not raw:
        return None
    candidate = Path(raw).expanduser()
    if not candidate.is_absolute():
        candidate = (input_dir / candidate).resolve()
    else:
        candidate = candidate.resolve()
    if not candidate.is_file():
        raise ValueError(f"未找到简历照片文件: {raw}")
    ext = candidate.suffix.lower() or ".png"
    if not re.fullmatch(r"\.[a-z0-9]{2,5}", ext):
        ext = ".png"
    return (f"resume-photo{ext}", candidate)


def build_resume_header(
    *,
    meta: Dict[str, str],
    doc_title: str,
    doc_sub: str,
    doc_org: str,
    doc_author: str,
    doc_date: str,
    style: str,
    palette: Dict[str, str],
    heading_fonts: str,
    body_fonts: str,
    input_dir: Path,
    compact_level: str = "normal",
) -> Tuple[str, Optional[Tuple[str, Path]]]:
    """Build the Typst header markup and optional staged photo asset."""
    name = meta.get("name", "").strip() or doc_title
    role = meta.get("role", meta.get("target", "")).strip() or doc_sub
    contacts = _format_contact_items(meta, doc_org, doc_author, doc_date)
    photo_info = _resolve_photo(meta, input_dir)

    name_tracking = "0.08em" if _PURE_CJK_RE.match(name) else "0pt"
    photo_w, photo_h = ("18.5mm", "25mm") if compact_level == "compact" else ("20mm", "27mm")
    photo_box = ""
    if photo_info:
        asset_name = photo_info[0]
        photo_box = (
            f'#box(width: {photo_w}, height: {photo_h}, radius: 1.5pt, clip: true, '
            f'stroke: 0.45pt + rgb("{palette["subtle_rule"]}"))['
            f'#image("{escape_typst_str(asset_name)}", width: 100%, height: 100%, fit: "cover")]'
        )

    after_gap = {"normal": "8pt", "gentle": "6pt", "compact": "4.5pt"}[compact_level]

    if style == "classic":
        show_labels = meta.get("contact_labels", meta.get("contact-labels", "")).strip().lower() in (
            "1", "true", "yes", "on"
        )
        classic_name_sz = {"normal": "21pt", "gentle": "19.5pt", "compact": "18.5pt"}[compact_level]
        classic_gap = {"normal": "6.5pt", "gentle": "5.5pt", "compact": "4.5pt"}[compact_level]
        name_pad_bottom = {"normal": "4.5pt", "gentle": "3.5pt", "compact": "2.5pt"}[compact_level]
        stack_items = [
            f'pad(bottom: {name_pad_bottom}, text(font: {heading_fonts}, size: {classic_name_sz}, weight: "bold", tracking: {name_tracking}, fill: rgb("{palette["ink"]}"))[{typ_literal(name)}])'
        ]
        if role:
            stack_items.append(
                f'text(font: {heading_fonts}, size: 9.8pt, weight: "medium", fill: rgb("{palette["muted"]}"))[{typ_literal(role)}]'
            )
        age_val = meta.get("age", "").strip()
        phone_val = meta.get("phone", meta.get("tel", "")).strip()
        email_val = meta.get("email", meta.get("mail", "")).strip()
        if show_labels and (phone_val or email_val):
            # Pipe-free balanced 2-line contact layout aligned with the right photo
            line1_parts: List[str] = []
            if phone_val:
                line1_parts.append(typ_literal(f"联系电话：{phone_val}"))
            if age_val:
                line1_parts.append(typ_literal(age_val))
            if line1_parts:
                stack_items.append(
                    f'text(font: {body_fonts}, size: 8.8pt, cjk-latin-spacing: none, fill: rgb("{palette["ink"]}"))['
                    + '#h(14pt)'.join(line1_parts)
                    + ']'
                )
            line2_parts: List[str] = []
            if email_val:
                mail_link = f'#link("{escape_typst_str(_normalize_url(email_val, "mailto:"))}")[{typ_literal(email_val)}]'
                line2_parts.append(f'{typ_literal("邮箱：")}#h(-0.22em){mail_link}')
            for k, fmt_url in (("github", "github.com/"), ("linkedin", "linkedin.com/in/")):
                raw_v = meta.get(k, "").strip()
                if raw_v:
                    u = _normalize_url(raw_v if "/" in raw_v or "." in raw_v else f"{fmt_url}{raw_v}")
                    line2_parts.append(f'#link("{escape_typst_str(u)}")[{typ_literal(_display_url(u))}]')
            web_v = meta.get("website", meta.get("blog", meta.get("homepage", ""))).strip()
            if web_v:
                u = _normalize_url(web_v)
                line2_parts.append(f'#link("{escape_typst_str(u)}")[{typ_literal(_display_url(u))}]')
            for k in ("location", "city", "availability", "status"):
                raw_v = meta.get(k, "").strip()
                if raw_v:
                    line2_parts.append(typ_literal(raw_v))
                    if k in ("location", "city"):
                        continue
            if line2_parts:
                stack_items.append(
                    f'text(font: {body_fonts}, size: 8.8pt, cjk-latin-spacing: none, fill: rgb("{palette["ink"]}"))['
                    + '#h(14pt)'.join(line2_parts)
                    + ']'
                )
        elif contacts:
            sep = f' #text(fill: rgb("{palette["subtle_rule"]}"))[ | ] '
            contact_line = sep.join(contacts)
            stack_items.append(
                f'text(font: {body_fonts}, size: 8.8pt, cjk-latin-spacing: none, fill: rgb("{palette["ink"]}"))[{contact_line}]'
            )
        inner_stack = ",\n    ".join(stack_items)
        if photo_box:
            header = f"""#grid(
  columns: (1fr, auto),
  column-gutter: 14pt,
  align: (left + horizon, right + horizon),
  [#stack(\n    dir: ttb,\n    spacing: {classic_gap},\n    {inner_stack},\n  )],
  [{photo_box}],
)
#v({after_gap})"""
        else:
            header = f"""#block(width: 100%)[
  #stack(
    dir: ttb,
    spacing: {classic_gap},
    {inner_stack},
  )
]
#v({after_gap})"""
        return header, photo_info

    if style == "editorial":
        # Swiss split header: left name + role + location/availability; right stacked contacts
        loc_avail: List[str] = []
        loc = meta.get("location", meta.get("city", "")).strip()
        avail = (meta.get("availability", "").strip() or meta.get("status", "").strip())
        if loc:
            loc_avail.append(typ_literal(loc))
        if avail:
            loc_avail.append(typ_literal(avail))

        right_lines: List[str] = []
        phone = meta.get("phone", meta.get("tel", "")).strip()
        email = meta.get("email", meta.get("mail", "")).strip()
        github = meta.get("github", "").strip()
        website = (
            meta.get("website", "").strip()
            or meta.get("blog", "").strip()
            or meta.get("homepage", "").strip()
        )
        linkedin = meta.get("linkedin", "").strip()
        if phone:
            right_lines.append(typ_literal(phone))
        if email:
            right_lines.append(f'#link("{escape_typst_str(_normalize_url(email, "mailto:"))}")[{typ_literal(email)}]')
        if github:
            url = _normalize_url(github if "/" in github or "." in github else f"github.com/{github}")
            right_lines.append(f'#link("{escape_typst_str(url)}")[{typ_literal(_display_url(url))}]')
        if website:
            url = _normalize_url(website)
            right_lines.append(f'#link("{escape_typst_str(url)}")[{typ_literal(_display_url(url))}]')
        if linkedin:
            url = _normalize_url(linkedin if "/" in linkedin or "." in linkedin else f"linkedin.com/in/{linkedin}")
            right_lines.append(f'#link("{escape_typst_str(url)}")[{typ_literal(_display_url(url))}]')
        if not right_lines:
            right_lines = list(contacts)

        left_items = [
            f'text(font: {heading_fonts}, size: {"21.5pt" if compact_level == "normal" else "19.5pt"}, weight: "bold", tracking: {name_tracking}, fill: rgb("{palette["ink"]}"))[{typ_literal(name)}]'
        ]
        if role:
            left_items.append(
                f'text(font: {heading_fonts}, size: 9.8pt, weight: "medium", fill: rgb("{palette["accent"]}"))[{typ_literal(role)}]'
            )
        if loc_avail:
            sep = f' #text(fill: rgb("{palette["subtle_rule"]}"))[ · ] '
            left_items.append(
                f'text(font: {body_fonts}, size: 8.4pt, fill: rgb("{palette["muted"]}"))[{sep.join(loc_avail)}]'
            )
        left_stack = ",\n      ".join(left_items)
        right_block = (
            f'#set par(first-line-indent: 0pt, leading: 0.45em, justify: false)\n'
            f'#text(font: {body_fonts}, size: 8.4pt, fill: rgb("{palette["ink"]}"))['
            + " \\\n".join(right_lines)
            + "]"
            if right_lines
            else ""
        )
        cols = "(1fr, auto, auto)" if photo_box else "(1fr, auto)"
        photo_cell = f",\n  [{photo_box}]" if photo_box else ""
        header = f"""#grid(
  columns: {cols},
  column-gutter: 12pt,
  align: (left + bottom, right + bottom{", right + bottom" if photo_box else ""}),
  [
    #stack(
      dir: ttb,
      spacing: 4.5pt,
      {left_stack},
    )
  ],
  [{right_block}]{photo_cell},
)
#v(6pt)
#grid(
  columns: (26mm, 1fr),
  column-gutter: 11pt,
  align: horizon,
  [#line(length: 100%, stroke: 1.8pt + rgb("{palette["accent"]}"))],
  [#line(length: 100%, stroke: 0.6pt + rgb("{palette["subtle_rule"]}"))],
)
#v({after_gap})"""
        return header, photo_info

    # Default: "modern" — Clean 2–3 line header (name + role, contacts, optional meta) + optional top-right photo
    sep = f' #text(fill: rgb("{palette["subtle_rule"]}"))[ · ] '
    primary_contacts: List[str] = []
    phone = meta.get("phone", meta.get("tel", "")).strip()
    if phone:
        primary_contacts.append(typ_literal(phone))
    email = meta.get("email", meta.get("mail", "")).strip()
    if email:
        primary_contacts.append(f'#link("{escape_typst_str(_normalize_url(email, "mailto:"))}")[{typ_literal(email)}]')
    github = meta.get("github", "").strip()
    if github:
        url = _normalize_url(github if "/" in github or "." in github else f"github.com/{github}")
        primary_contacts.append(f'#link("{escape_typst_str(url)}")[{typ_literal(_display_url(url))}]')
    website = (
        meta.get("website", "").strip()
        or meta.get("blog", "").strip()
        or meta.get("homepage", "").strip()
    )
    if website:
        url = _normalize_url(website)
        primary_contacts.append(f'#link("{escape_typst_str(url)}")[{typ_literal(_display_url(url))}]')
    linkedin = meta.get("linkedin", "").strip()
    if linkedin:
        url = _normalize_url(linkedin if "/" in linkedin or "." in linkedin else f"linkedin.com/in/{linkedin}")
        primary_contacts.append(f'#link("{escape_typst_str(url)}")[{typ_literal(_display_url(url))}]')

    secondary_info: List[str] = []
    age = meta.get("age", "").strip()
    if age:
        secondary_info.append(typ_literal(age))
    birthday = meta.get("birthday", meta.get("birth", "")).strip()
    if birthday:
        secondary_info.append(typ_literal(birthday))
    wechat = meta.get("wechat", "").strip()
    if wechat:
        secondary_info.append(typ_literal(f"微信 {wechat}"))
    location = meta.get("location", meta.get("city", "")).strip()
    if location:
        secondary_info.append(typ_literal(location))
    availability = (
        meta.get("availability", "").strip()
        or meta.get("status", "").strip()
    )
    if availability:
        secondary_info.append(typ_literal(availability))

    if not primary_contacts and not secondary_info:
        for fallback in (doc_org, doc_author, doc_date):
            if fallback and fallback.strip():
                primary_contacts.append(typ_literal(fallback.strip()))

    modern_name_sz = {"normal": "21pt", "gentle": "19.5pt", "compact": "18.5pt"}[compact_level]
    modern_gap = {"normal": "5.5pt", "gentle": "4.8pt", "compact": "4.0pt"}[compact_level]
    role_inline = (
        f'#h(8pt)#text(font: {heading_fonts}, size: 10pt, weight: "medium", '
        f'fill: rgb("{palette["muted"]}"))[{typ_literal(role)}]'
        if role
        else ""
    )
    left_items = [
        f'[#text(font: {heading_fonts}, size: {modern_name_sz}, weight: "bold", tracking: {name_tracking}, fill: rgb("{palette["accent"]}"))[{typ_literal(name)}]{role_inline}]'
    ]
    if primary_contacts:
        left_items.append(
            f'[#text(font: {body_fonts}, size: 8.6pt, fill: rgb("{palette["ink"]}"))[{sep.join(primary_contacts)}]]'
        )
    if secondary_info:
        left_items.append(
            f'[#text(font: {body_fonts}, size: 8.5pt, fill: rgb("{palette["muted"]}"))[{sep.join(secondary_info)}]]'
        )
    modern_stack = ",\n    ".join(left_items)
    if photo_box:
        header = f"""#grid(
  columns: (1fr, auto),
  column-gutter: 14pt,
  align: (left + horizon, right + horizon),
  [#stack(\n    dir: ttb,\n    spacing: {modern_gap},\n    {modern_stack},\n  )],
  [{photo_box}],
)"""
    else:
        header = f"""#block(width: 100%)[
  #stack(
    dir: ttb,
    spacing: {modern_gap},
    {modern_stack},
  )
]"""
    header += f"""
#v({after_gap})"""
    return header, photo_info


def _split_top_level_pipes(text: str) -> List[str]:
    """Split on `|` or `｜` only at top level (ignoring `[...]`, `(...)`, quotes, and backticks)."""
    parts: List[str] = []
    buf: List[str] = []
    bracket_depth = 0
    paren_depth = 0
    in_quote = False
    in_code = False
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch == "\\" and i + 1 < n:
            buf.append(ch)
            buf.append(text[i + 1])
            i += 2
            continue
        if in_code:
            buf.append(ch)
            if ch == "`":
                in_code = False
            i += 1
            continue
        if in_quote:
            buf.append(ch)
            if ch == '"':
                in_quote = False
            i += 1
            continue
        if ch == "`":
            in_code = True
            buf.append(ch)
            i += 1
            continue
        if ch == '"':
            in_quote = True
            buf.append(ch)
            i += 1
            continue
        if ch == "[":
            bracket_depth += 1
            buf.append(ch)
            i += 1
            continue
        if ch == "]" and bracket_depth > 0:
            bracket_depth -= 1
            buf.append(ch)
            i += 1
            continue
        if ch == "(":
            paren_depth += 1
            buf.append(ch)
            i += 1
            continue
        if ch == ")" and paren_depth > 0:
            paren_depth -= 1
            buf.append(ch)
            i += 1
            continue
        if bracket_depth == 0 and paren_depth == 0 and ch in ("|", "｜"):
            parts.append("".join(buf).strip())
            buf = []
            i += 1
            continue
        buf.append(ch)
        i += 1
    parts.append("".join(buf).strip())
    return parts


def _visual_width_units(text: str) -> int:
    """Estimate visual display width (CJK = 2, ASCII = 1) after stripping Typst markup."""
    plain = re.sub(r'#link\("[^"]*"\)\[([^\]]*)\]', r"\1", text)
    plain = re.sub(r"#(?:strong|emph|text|raw)\[([^\]]*)\]", r"\1", plain)
    plain = re.sub(r"[`*\[\]]", "", plain).strip()
    return sum(2 if ord(ch) > 127 else 1 for ch in plain)


def _transform_entries(typ_src: str) -> str:
    """Convert Pandoc headings & metadata lines into `#tsResumeEntry`, `#tsResumeSub`, and `#tsResumeRow`."""
    lines = typ_src.splitlines()
    out: List[str] = []
    i = 0
    n = len(lines)
    in_fence = False
    after_entry = False
    current_section = ""
    # Track output indices of 3-part entries inside education sections for shared column alignment
    edu_entry_indices: List[Tuple[int, int]] = []

    def _flush_edu_group() -> None:
        if len(edu_entry_indices) >= 2:
            max_w = max(w for _, w in edu_entry_indices)
            if max_w <= 28:
                col_pt = max(72.0, min(145.0, round(max_w * 5.0 + 4.0, 1)))
                for idx, _ in edu_entry_indices:
                    out[idx] = out[idx].replace("#tsResumeEntry(", f"#tsResumeEntry(col1: {col_pt}pt, ", 1)
        edu_entry_indices.clear()

    while i < n:
        line = lines[i]
        stripped = line.strip()
        if re.match(r"^`{3,}", stripped):
            in_fence = not in_fence
            out.append(line)
            after_entry = False
            i += 1
            continue

        if not in_fence and re.match(r"^=\s+", line):
            _flush_edu_group()
            current_section = re.sub(r"^=\s+", "", line).strip()
            out.append(line)
            after_entry = False
            i += 1
            continue

        if not in_fence and re.match(r"^==\s+", line):
            raw_heading = re.sub(r"^==\s+", "", line).strip()
            # Consume optional Pandoc heading label on the next line
            if i + 1 < n and re.fullmatch(r"<[^>]+>", lines[i + 1].strip()):
                i += 1
            parts = _split_top_level_pipes(raw_heading)
            if len(parts) >= 3:
                title = parts[0]
                subtitle = " · ".join(p for p in parts[1:-1] if p)
                date = parts[-1]
                out.append(f"#tsResumeEntry(title: [{title}], subtitle: [{subtitle}], date: [{date}])")
                if re.search(r"教育|education", current_section, re.I):
                    edu_entry_indices.append((len(out) - 1, _visual_width_units(title)))
                after_entry = True
            elif len(parts) == 2:
                title, date = parts[0], parts[1]
                out.append(f"#tsResumeEntry(title: [{title}], subtitle: none, date: [{date}])")
                after_entry = True
            else:
                out.append(f"== {raw_heading}")
                after_entry = False
            i += 1
            continue

        if not in_fence and re.match(r"^===\s+", line):
            raw_h3 = re.sub(r"^===\s+", "", line).strip()
            if i + 1 < n and re.fullmatch(r"<[^>]+>", lines[i + 1].strip()):
                i += 1
            parts = _split_top_level_pipes(raw_h3)
            if len(parts) >= 2:
                left = " · ".join(p for p in parts[:-1] if p)
                right = parts[-1]
                out.append(f"#tsResumeRow(label: [{left}], value: [{right}])")
            else:
                out.append(f"=== {raw_h3}")
            after_entry = False
            i += 1
            continue

        if not in_fence and after_entry:
            if not stripped:
                out.append(line)
                i += 1
                continue
            m_emph = re.fullmatch(r"#emph\[([\s\S]+)\]", stripped)
            if m_emph:
                out.append(f"#tsResumeSub([{m_emph.group(1).strip()}])")
                after_entry = False
                i += 1
                continue
            after_entry = False

        out.append(line)
        i += 1

    _flush_edu_group()
    return "\n".join(out)


def _wrap_editorial_sections(typ_src: str) -> str:
    """Wrap top-level `= Section` blocks in `#tsResumeSection([Title])[Body]` for Swiss grid layout."""
    lines = typ_src.splitlines()
    sections: List[Tuple[Optional[str], List[str]]] = []
    current_title: Optional[str] = None
    current_lines: List[str] = []
    in_fence = False
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        stripped = line.strip()
        if re.match(r"^`{3,}", stripped):
            in_fence = not in_fence
            current_lines.append(line)
            i += 1
            continue
        if not in_fence and re.match(r"^=\s+", line):
            if current_title is not None or any(ln.strip() for ln in current_lines):
                sections.append((current_title, current_lines))
            current_title = re.sub(r"^=\s+", "", line).strip()
            # Consume optional Pandoc heading label on the next line
            if i + 1 < n and re.fullmatch(r"<[^>]+>", lines[i + 1].strip()):
                i += 1
            current_lines = []
            i += 1
            continue
        current_lines.append(line)
        i += 1

    if current_title is not None or any(ln.strip() for ln in current_lines):
        sections.append((current_title, current_lines))

    rendered_parts: List[str] = []
    for title, body_lines in sections:
        body = "\n".join(body_lines).strip()
        if title is None:
            if body:
                rendered_parts.append(f"#tsResumeIntro[\n{body}\n]")
            continue
        # Remove top spacing from the very first entry inside the right column so baselines align
        body = re.sub(
            r"^\s*#tsResumeEntry\(",
            "#tsResumeEntry(first: true, ",
            body,
            count=1,
        )
        rendered_parts.append(f"#tsResumeSection([{title}])[\n{body}\n]")
    return "\n\n".join(rendered_parts)


def _bind_cjk_closers(typ_src: str) -> str:
    """Glue CJK closing punctuation to preceding styled spans/code so lines never begin with `；` or `。`."""
    lines = typ_src.splitlines()
    out: List[str] = []
    in_fence = False
    pat = re.compile(r"(\]|`)([，。；：！？、）》」』】”’])")
    for line in lines:
        if re.match(r"^\s*`{3,}", line):
            in_fence = not in_fence
            out.append(line)
            continue
        if in_fence:
            out.append(line)
            continue
        out.append(pat.sub("\\1\u2060\\2", line))
    return "\n".join(out)


def transform_resume_body(main_typ: str, resume_style: str) -> str:
    """Transform Pandoc-emitted Typst body into structured resume entries and sections."""
    transformed = _transform_entries(main_typ)
    transformed = _bind_cjk_closers(transformed)
    if resume_style == "editorial":
        transformed = _wrap_editorial_sections(transformed)
    return transformed


def build_resume_typst(
    *,
    main_typ: str,
    meta: Dict[str, str],
    doc_title: str,
    doc_sub: str,
    doc_org: str,
    doc_author: str,
    doc_date: str,
    resume_style: str,
    theme: str,
    body_fonts: str,
    heading_fonts: str,
    code_fonts: str,
    math_fonts: str,
    margin_tb: Optional[float],
    margin_lr: Optional[float],
    input_dir: Path,
    compact=False,
) -> Tuple[str, Optional[Tuple[str, Path]]]:
    """Assemble a complete Typst source string for a resume document."""
    if resume_style not in RESUME_STYLES:
        raise ValueError(f"无效的简历样式 `{resume_style}`，可选: {', '.join(RESUME_STYLES)}")

    compact_level = "compact" if compact is True else ("gentle" if compact == "gentle" else "normal")
    density = {
        "normal": {
            "mtb": 13.5,
            "mlr": 15.0,
            "body_pt": "9.5pt",
            "leading": "0.80em",
            "par_spacing": "0.58em",
            "list_spacing": "0.54em",
            "entry_above": "10.0pt",
            "entry_below": "4.8pt",
            "sub_above": "2.0pt",
            "sub_below": "5.0pt",
            "sec_above": "13.5pt",
            "sec_below": "6.0pt",
            "grid_gap": "12.0pt",
            "title_pt": "11.3pt",
        },
        "gentle": {
            "mtb": 12.0,
            "mlr": 14.5,
            "body_pt": "9.3pt",
            "leading": "0.74em",
            "par_spacing": "0.52em",
            "list_spacing": "0.48em",
            "entry_above": "9.0pt",
            "entry_below": "4.2pt",
            "sub_above": "1.6pt",
            "sub_below": "4.2pt",
            "sec_above": "12.0pt",
            "sec_below": "5.2pt",
            "grid_gap": "10.5pt",
            "title_pt": "11.0pt",
        },
        "compact": {
            "mtb": 10.0,
            "mlr": 13.0,
            "body_pt": "8.7pt",
            "leading": "0.50em",
            "par_spacing": "0.30em",
            "list_spacing": "0.22em",
            "entry_above": "4.6pt",
            "entry_below": "2.0pt",
            "sub_above": "0.4pt",
            "sub_below": "2.2pt",
            "sec_above": "6.8pt",
            "sec_below": "3.0pt",
            "grid_gap": "5.8pt",
            "title_pt": "10.2pt",
        },
    }[compact_level]

    eff_mtb = margin_tb if margin_tb is not None else density["mtb"]
    eff_mlr = margin_lr if margin_lr is not None else density["mlr"]
    accent_override = meta.get("accent_color", meta.get("accent", "")).strip()
    palette = resume_palette(resume_style, theme=theme, accent_override=accent_override)

    header_typ, photo_info = build_resume_header(
        meta=meta,
        doc_title=doc_title,
        doc_sub=doc_sub,
        doc_org=doc_org,
        doc_author=doc_author,
        doc_date=doc_date,
        style=resume_style,
        palette=palette,
        heading_fonts=heading_fonts,
        body_fonts=body_fonts,
        input_dir=input_dir,
        compact_level=compact_level,
    )
    body_typ = transform_resume_body(main_typ, resume_style)

    # Inline code styling: clean borderless monospace by default; opt-in subtle chip via YAML `code_chips: true`
    use_chips = meta.get("code_chips", meta.get("code-chips", "")).strip().lower() in ("1", "true", "yes", "on")
    if use_chips:
        inline_code_rule = f"""#show raw.where(block: false): it => {{
  box(
    fill: rgb("{palette["tag_bg"]}"),
    inset: (x: 2.4pt, y: 0.5pt),
    outset: (y: 1.0pt),
    radius: 1.5pt,
  )[#text(font: {code_fonts}, size: 8.2pt, fill: rgb("{palette["ink"]}"))[#it]]
}}"""
    else:
        inline_code_rule = f"""#show raw.where(block: false): it => {{
  text(font: {code_fonts}, size: 8.6pt, fill: rgb("{palette["ink"]}"))[#it]
}}"""

    # Section heading rule per style
    if resume_style == "classic":
        h1_rule = f"""#show heading.where(level: 1): it => {{
  set par(first-line-indent: 0pt, justify: false, leading: 0pt, spacing: 0pt)
  block(above: {density["sec_above"]}, below: {density["sec_below"]}, sticky: true, width: 100%)[
    #stack(
      spacing: 3.5pt,
      text(font: {heading_fonts}, size: {density["title_pt"]}, weight: "bold", fill: rgb("{palette["ink"]}"))[#it.body],
      line(length: 100%, stroke: 0.75pt + rgb("{palette["rule"]}")),
    )
  ]
}}"""
    elif resume_style == "modern":
        h1_rule = f"""#show heading.where(level: 1): it => {{
  set par(first-line-indent: 0pt, justify: false, leading: 0pt, spacing: 0pt)
  block(above: {density["sec_above"]}, below: {density["sec_below"]}, sticky: true, width: 100%)[
    #stack(
      spacing: 3.5pt,
      text(font: {heading_fonts}, size: {density["title_pt"]}, weight: "bold", fill: rgb("{palette["accent"]}"))[#it.body],
      line(length: 100%, stroke: 0.75pt + rgb("{palette["rule"]}")),
    )
  ]
}}"""
    else:
        h1_rule = f"""#show heading.where(level: 1): it => {{
  set par(first-line-indent: 0pt, justify: false, leading: 0.9em, spacing: 0pt)
  block(above: 0pt, below: 0pt, sticky: true, width: 100%)[
    #text(font: {heading_fonts}, size: 10.2pt, weight: "bold", fill: rgb("{palette["accent"]}"))[#it.body]
  ]
}}"""

    unit_keep_rule = (
        r'#show regex("\d+(?:\.\d+)?[ ]?(?:(?:' + ENGINEERING +
        r')(?-u:\b)|' + OTHER + r')"): it => box(it)'
    )
    doc_meta_title = meta.get("name", "").strip() or doc_title

    full_typ = f"""
#set document(title: "{escape_typst_str(doc_meta_title)}")

#set page(
  paper: "a4",
  margin: (top: {eff_mtb}mm, bottom: {eff_mtb}mm, left: {eff_mlr}mm, right: {eff_mlr}mm),
  header: none,
  footer: context {{
    if counter(page).final().first() > 1 {{
      set text(font: {body_fonts}, size: 7.8pt, fill: rgb("{palette["muted"]}"))
      align(right)[#counter(page).display("1 / 1", both: true)]
    }}
  }},
)

#set text(
  font: {body_fonts},
  size: {density["body_pt"]},
  fill: rgb("{palette["ink"]}"),
  lang: "zh",
)
{unit_keep_rule}

#set par(
  justify: false,
  leading: {density["leading"]},
  spacing: {density["par_spacing"]},
  first-line-indent: 0pt,
)

#set list(
  indent: 0pt,
  body-indent: 0.52em,
  spacing: {density["list_spacing"]},
  marker: text(fill: rgb("{palette["accent"]}"), size: 7.5pt)[•],
)
#set enum(indent: 0pt, body-indent: 0.52em, spacing: {density["list_spacing"]})

#show strong: set text(weight: "bold", fill: rgb("{palette["ink"]}"))

#show link: it => {{
  if type(it.dest) == str {{
    underline(stroke: 0.45pt + rgb("{palette["subtle_rule"]}"), offset: 1.8pt)[
      #text(fill: rgb("{palette["link"]}"))[#it]
    ]
  }} else {{
    it
  }}
}}

{inline_code_rule}

#show raw.where(block: true): it => {{
  set text(font: {code_fonts}, size: 8.0pt, fill: rgb("{palette["ink"]}"))
  set par(first-line-indent: 0pt, leading: 0.55em, justify: false)
  block(
    breakable: false,
    above: 4pt,
    below: 4pt,
    width: 100%,
    fill: rgb("{palette["tag_bg"]}"),
    radius: 2pt,
    inset: (x: 7pt, y: 5pt),
  )[#it]
}}

#show math.equation: set text(font: {math_fonts})

// Clean compact tables if used in skills / education / publications
#set table(
  stroke: none,
  fill: none,
  inset: (x: 4pt, y: 2.5pt),
)
#show table: set text(size: 8.8pt, fill: rgb("{palette["ink"]}"))
#show table: set par(first-line-indent: 0pt, leading: 0.52em, justify: false)
#show table.cell.where(y: 0): set text(font: {heading_fonts}, weight: "bold", fill: rgb("{palette["accent"]}"))

{h1_rule}

#show heading.where(level: 2): it => {{
  set par(first-line-indent: 0pt, justify: false, leading: 0.9em)
  block(above: {density["entry_above"]}, below: {density["entry_below"]}, sticky: true, width: 100%)[
    #text(font: {heading_fonts}, size: 9.8pt, weight: "bold", fill: rgb("{palette["ink"]}"))[#it.body]
  ]
}}

#show heading.where(level: 3): it => {{
  set par(first-line-indent: 0pt, justify: false, leading: 0.9em)
  block(above: 4pt, below: 1.8pt, sticky: true, width: 100%)[
    #text(font: {heading_fonts}, size: 9.3pt, weight: "bold", fill: rgb("{palette["muted"]}"))[#it.body]
  ]
}}

// Resume Entry: Pipe-free aligned title + optional muted subtitle, Right tabular date
#let tsResumeEntry(title: [], subtitle: none, date: [], first: false, col1: auto) = {{
  block(
    above: if first {{ 0pt }} else {{ {density["entry_above"]} }},
    below: {density["entry_below"]},
    sticky: true,
    width: 100%,
  )[
    #set par(first-line-indent: 0pt, leading: 0.45em, justify: false)
    #if col1 != auto and subtitle != none [
      #grid(
        columns: (col1, 1fr, auto),
        column-gutter: (10pt, 8pt),
        align: (left + bottom, left + bottom, right + bottom),
        [#text(font: {heading_fonts}, size: 9.7pt, weight: "bold", fill: rgb("{palette["ink"]}"))[#title]],
        [#text(font: {body_fonts}, size: 8.9pt, fill: rgb("{palette["muted"]}"))[#subtitle]],
        [#text(font: {body_fonts}, size: 8.5pt, fill: rgb("{palette["muted"]}"), number-width: "tabular")[#date]],
      )
    ] else [
      #grid(
        columns: (1fr, auto),
        column-gutter: 8pt,
        align: (left + bottom, right + bottom),
        [
          #text(font: {heading_fonts}, size: 9.7pt, weight: "bold", fill: rgb("{palette["ink"]}"))[#title]
          #if subtitle != none [
            #h(9pt)#text(font: {body_fonts}, size: 8.8pt, fill: rgb("{palette["muted"]}"))[#subtitle]
          ]
        ],
        [
          #text(font: {body_fonts}, size: 8.5pt, fill: rgb("{palette["muted"]}"), number-width: "tabular")[#date]
        ],
      )
    ]
  ]
}}

// Clean compact row (e.g. Awards / Certifications with optional right-aligned year)
#let tsResumeRow(label: [], value: []) = {{
  block(above: 5.5pt, below: 5.0pt, inset: (y: 1.4pt), width: 100%)[
    #set par(first-line-indent: 0pt, leading: 0.55em, justify: false)
    #grid(
      columns: (1fr, auto),
      column-gutter: 10pt,
      align: (left + bottom, right + bottom),
      [#text(font: {body_fonts}, size: 9.2pt, fill: rgb("{palette["ink"]}"))[#label]],
      [#text(font: {body_fonts}, size: 8.6pt, fill: rgb("{palette["muted"]}"), number-width: "tabular")[#value]],
    )
  ]
}}

// Resume metadata line (e.g. tech stack under a project heading) — crisp upright muted text
#let tsResumeSub(body) = {{
  block(above: {density["sub_above"]}, below: {density["sub_below"]}, inset: (top: 1.5pt, bottom: 0.8pt), width: 100%)[
    #set par(first-line-indent: 0pt, leading: 0.48em, justify: false)
    #text(font: {body_fonts}, size: 8.7pt, fill: rgb("{palette["sub"]}"))[#body]
  ]
}}

// Editorial Swiss Grid Section (left 26mm anchor rail + right content rail)
#let tsResumeIntro(body) = {{
  block(above: 0pt, below: {density["grid_gap"]}, width: 100%)[
    #set par(first-line-indent: 0pt, leading: {density["leading"]}, justify: false)
    #body
  ]
  line(length: 100%, stroke: 0.45pt + rgb("{palette["subtle_rule"]}"))
  v({density["grid_gap"]})
}}

#let tsResumeSection(title, body) = {{
  block(above: 0pt, below: {density["grid_gap"]}, width: 100%)[
    #grid(
      columns: (26mm, 1fr),
      column-gutter: 11pt,
      align: (left + top, left + top),
      [
        #stack(
          spacing: 3.5pt,
          rect(width: 14pt, height: 1.8pt, fill: rgb("{palette["accent"]}"), radius: 0.4pt),
          heading(level: 1, outlined: true, bookmarked: true)[#title],
        )
      ],
      [
        #set par(first-line-indent: 0pt, leading: {density["leading"]}, justify: false)
        #body
      ],
    )
  ]
}}

#let tsSource(body) = block(width: 100%, above: 2pt, below: 2pt)[
  #set par(first-line-indent: 0pt, justify: false, leading: 0.48em)
  #text(font: {body_fonts}, size: 8.1pt, fill: rgb("{palette["muted"]}"))[#body]
]

{header_typ}

{body_typ}
"""
    return full_typ, photo_info
