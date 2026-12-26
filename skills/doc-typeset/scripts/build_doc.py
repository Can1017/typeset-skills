#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["typst", "python-docx>=1.1", "pymupdf>=1.24"]
# ///
"""Build editable Word and PDF documents from Chinese or bilingual Markdown."""

from __future__ import annotations

import argparse
from copy import deepcopy
import json
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from contextlib import ExitStack
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from new_outputs import check_new, new_outputs
from doc_config import (  # noqa: F401
    ADMONITION_META,
    BODY_FONTS,
    CALLOUT_STYLES,
    CODE_FONTS,
    FONT_PACKS,
    HEADING_FONTS,
    MATH_FONTS,
    PRESETS,
    QUOTE_FONTS,
    RESUME_STYLES,
    _parse_simple_yaml,
    _prepend_typst_font,
    bool_opt,
    discover_user_font_paths,
    find_pandoc,
    load_typeset_config,
    resolve_options,
)
from docx_render import build_docx  # noqa: F401
from md_preprocess import (  # noqa: F401
    escape_typst_str,
    fix_typst_relation_subscripts,
    parse_frontmatter,
    preprocess_admonitions_md,
    render_mermaid_blocks,
    style_typst_admonitions,
    typ_literal,
)
from typst_render import (  # noqa: F401
    _apply_section_tight_typst,
    _extract_bracket_cells,
    _is_numeric_cell,
    _resolve_typst_root,
    _split_md_pagebreak_sections,
    _table_widths,
    _visual_len,
    build_pdf,
    cap_typst_image_heights,
    format_typst_tables,
)

# ---------------------------------------------------------------------------
# CLI Entrypoint
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="通用中文/双语规范文档排版引擎（Markdown → PDF + DOCX）")
    ap.add_argument("input", nargs="?", help="输入 Markdown 文件路径")
    ap.add_argument("-o", "--output", help="输出文件路径（不含扩展名或含 .pdf/.docx；默认同目录同名）")
    ap.add_argument("--format", choices=("pdf", "docx", "both"), default="both", help="导出格式（默认 both）")
    ap.add_argument("--preset", choices=("auto", *PRESETS), default="auto",
                    help="文档类别预设（academic 论文 / tech 技术方案 / notes 课程讲义 / exam 试卷 / memo 备忘 / brief 商务简报 / decision 审批简报 / resume 个人简历）")
    ap.add_argument("--resume-style", choices=("auto", *RESUME_STYLES), default="auto",
                    help="简历版式风格（preset=resume 时生效）：classic 经典居中 / modern 现代左对齐 / editorial 瑞士双栏网格")
    ap.add_argument("--mode", choices=("auto", "doc", "academic"), default="auto",
                    help="文档模式：auto（有摘要自动启用论文模式，否则通用文档）、doc、academic")
    ap.add_argument("--toc", choices=("auto", "on", "off"), default="auto", help="是否生成可点击目录（默认 auto）")
    ap.add_argument("--cover", choices=("auto", "on", "off"), default="auto", help="是否生成独立封面页（默认 off，支持 YAML cover: true）")
    ap.add_argument("--numbering", choices=("auto", "on", "off"), default="auto", help="是否自动生成多级章节编号（默认 off，支持 YAML numbering: true）")
    ap.add_argument("--highlight", choices=("auto", "on", "off"), default="auto", help="代码块语法高亮（默认 slate 开启、black 关闭）")
    ap.add_argument("--indent", default="auto", help="段落首行缩进：auto（默认中文 2em，商务简报 0pt）、2em、0pt/off")
    ap.add_argument("--header", choices=("auto", "on", "off"), default="auto", help="是否显示页眉（默认 auto）")
    ap.add_argument("--theme", choices=("auto", "black", "slate"), default="auto", help="配色主题：auto、black（纯黑经典）或 slate（深灰蓝科技）")
    ap.add_argument("--font-pack", choices=("auto", "classic", "editorial", "modern", "book", "wenkai"), default="auto",
                    help="字体方案：auto（随预设）、classic（经典国标）、editorial（思源宋+思源黑）、modern（全思源黑）、book（典雅全衬线）、wenkai（霞鹜文楷笔记）")
    ap.add_argument("--callout-style", choices=("auto", *CALLOUT_STYLES), default="auto",
                    help="提示块样式：auto 按文体选择、plain、lead、surface、hanging、rule、frame、leftbar")
    ap.add_argument("--margin-tb", type=float, default=None, help="上下页边距 mm（默认 28，简历预设 13）")
    ap.add_argument("--margin-lr", type=float, default=None, help="左右页边距 mm（默认 30，简历预设 15）")
    ap.add_argument("--bibliography", type=Path, help="使用本地 BibTeX、BibLaTeX 或 CSL JSON 文献库解析 [@key]")
    ap.add_argument("--citation-style", choices=("numeric","author-date"), help="顺序编码，或 Pandoc 默认著者年份制。院系指定格式用 --csl")
    ap.add_argument("--csl", type=Path, help="与 --bibliography 一起使用的本地 CSL 引用样式")
    ap.add_argument("--template", type=Path, help="提取并应用版式（.docx/.dotx/文本型 .pdf/.json/@名称）")
    ap.add_argument("--style-map",type=Path,help="Word 角色与段落样式名的 JSON 映射")
    ap.add_argument("--save-layout", metavar="@NAME",help="将 --template 提取的版式另存为 @名称 或 JSON 文件")
    ap.add_argument("--list-templates",action="store_true",help="列出本地版式库")
    ap.add_argument("--preview",type=Path,metavar="FILE.png",help="默认预览首页，不写正式文档")
    ap.add_argument("--compare", help="搭配 --preview，逗号分隔 2 至 5 个字体方案或模板路径")
    ap.add_argument("--preview-page", type=int, default=1, help="预览指定物理页")
    verify = ap.add_mutually_exclusive_group()
    verify.add_argument("--verify-pdf", type=Path, help="仅核对已有 Typst PDF 与同参数原稿重建结果")
    verify.add_argument("--verify-docx", type=Path, help="仅核对现有 DOCX 与同参数原稿重建结果")
    ap.add_argument("--balance", action="store_true", help="对 PDF 试排并按检查结果选择分页（模板模式下仅做有界段距与表边距微调）")
    ap.add_argument("--strict-pages", action="store_true", help="超过目标页数时停止交付")
    ap.add_argument("--balance-scope", choices=("all", "paragraphs", "tables", "locked"), default="all", help="模板可调整的间距范围")
    ap.add_argument("--target-pages", type=int, default=None, help="搭配 --balance 指定目标页数上限")
    ap.add_argument("--crossrefs", action="store_true", help="解析公式、表格、图片标签和文内引用")
    ap.add_argument("--section-start", action="append", help="Word 下一节首段完整文字，按顺序重复指定")
    ap.add_argument("--inspect-template",action="store_true",help="不生成文档，只查看或保存识别结果")
    ap.add_argument("--deep-template", action="store_true", help="从 Word 范文提取封面、页眉页脚、表格和标题编号样式")
    ap.add_argument("--refresh-toc", action="store_true", help="用 LibreOffice 实际分页回填 Word 目录")
    ap.add_argument(
        "--pdf-engine",
        choices=("typst", "libreoffice", "word"),
        default="typst",
        help="默认 Typst，可用 LibreOffice 或 macOS Microsoft Word",
    )
    ap.add_argument("--no-config", action="store_true", help="忽略项目级 .typeset.yaml 与用户全局配置")
    args = ap.parse_args()
    from layout_template import library, reference, extract, save_layout

    if args.list_templates:
        print(library())
        for path in sorted(library().glob("*.json")):
            print("@" + path.stem)
        return
    if args.inspect_template:
        if not args.template or args.input or args.output or args.section_start:
            ap.error("单独使用 --inspect-template --template 范文")
        try:
            profile = extract(
                reference(args.template),
                deep=args.deep_template,
                quiet=True,
                style_map=json.loads(args.style_map.read_text(encoding="utf-8-sig"))
                if args.style_map
                else None,
            )
            print(json.dumps(profile, ensure_ascii=False, indent=2))
            if args.save_layout:
                save_layout(args.save_layout, profile, quiet=True)
        except (ValueError, OSError, KeyError, BadZipFile, ParseError) as exc:
            ap.error(str(exc))
        return
    if args.section_start and (
        not args.template
        or not args.deep_template
        or (args.format != "docx" and args.pdf_engine == "typst")
    ):
        ap.error("--section-start 需要 --deep-template 及 Word 输出或 Word 排版引擎")
    if not args.input:
        ap.error("请指定 Markdown 原稿")
    if args.style_map and not args.template:
        ap.error("--style-map 需要 --template")
    if args.save_layout and not args.template:
        ap.error("保存版式需要 --template")
    if args.preview and (args.preview.suffix.lower()!=".png" or args.format=="docx"):
        ap.error("--preview 需要 PNG 路径及 PDF 输出模式")

    checking = args.verify_docx or args.verify_pdf
    if checking and (args.output or args.preview or args.save_layout or args.refresh_toc or (args.balance and args.verify_docx) or args.pdf_engine != "typst"):
        ap.error("仅核对成品，不接受输出选项")
    if checking and not checking.is_file():
        ap.error("找不到待核对的成品")
    if args.deep_template and not args.template:
        ap.error("--deep-template 需要提供 --template")
    if args.balance and args.format == "docx":
        ap.error("--balance 需要 PDF 输出（--format pdf 或 both）以检查实际分页")
    if args.strict_pages and args.target_pages is None:
        ap.error("--strict-pages requires --target-pages")
    if args.balance_scope != "all" and not (args.template and args.balance):
        ap.error("--balance-scope requires --template and --balance")
    if args.target_pages is not None and (args.target_pages < 1 or not args.balance):
        ap.error("--target-pages 需要正整数并搭配 --balance 使用")
    if args.pdf_engine == "word" and (args.format == "docx" or args.refresh_toc):
        ap.error("Word 原生导出要求 PDF 输出，且不与 LibreOffice 刷新混用")
    if args.preview_page < 1 or (args.preview_page != 1 and not args.preview):
        ap.error("--preview-page 需要 --preview 和正数页码")
    if args.compare is not None:
        variants = [x.strip() for x in args.compare.split(",")]
        if (args.save_layout or not args.preview or args.pdf_engine != "typst" or args.balance or args.preview.exists()
                or not 2 <= len(variants) <= 5 or len(set(variants)) != len(variants)
                or args.template or not all(variants)):
            ap.error("--compare 需要 2 至 5 个不同的字体方案或模板，搭配 Typst 和新 --preview 路径，不与 --balance、--template 混用")
    in_md = Path(args.input).resolve()
    if not in_md.is_file():
        raise SystemExit(f"输入文件不存在: {in_md}")

    if args.preview and (args.preview.resolve() == in_md or args.preview.is_symlink()):
        ap.error("请使用独立的预览文件路径")
    if args.output:
        out_base = Path(args.output).expanduser().absolute()
        if out_base.suffix.lower() in (".pdf", ".docx"):
            out_base = out_base.with_suffix("")
        out_pdf = Path(str(out_base) + ".pdf")
        out_docx = Path(str(out_base) + ".docx")
    else:
        out_pdf = in_md.with_suffix(".pdf")
        out_docx = in_md.with_suffix(".docx")

    if in_md in (out_docx.resolve(),out_pdf.resolve()):
        ap.error("输出路径与输入文件冲突")
    outputs = []
    if not checking:
        if args.preview:
            outputs.append(args.preview)
        else:
            if args.format != "pdf":
                outputs.append(out_docx)
            if args.format != "docx":
                outputs.append(out_pdf)
        if args.save_layout:
            outputs.append(reference(args.save_layout))
        check_new(outputs)
    saved_profile = None
    layout = None
    if args.template:
        try:
            ref = reference(args.template).resolve()
            if not checking and ref in (out_pdf.resolve(),out_docx.resolve()):
                ap.error("参考模板与输出文件不能重名，请指定另一个 -o")
            if not ref.is_file():
                ap.error(f"找不到参考模板 {ref}")
            layout = extract(ref, deep=args.deep_template, style_map=json.loads(args.style_map.read_text(encoding="utf-8-sig")) if args.style_map else None)
            page = dict(width=210, height=297,
                        left=30.0 if args.margin_lr is None else args.margin_lr,
                        right=30.0 if args.margin_lr is None else args.margin_lr,
                        top=28.0 if args.margin_tb is None else args.margin_tb,
                        bottom=28.0 if args.margin_tb is None else args.margin_tb)
            page.update(layout["page"])
            if page["width"]-page["left"]-page["right"]<40 or page["height"]-page["top"]-page["bottom"]<40:
                ap.error("模板可用版心小于 40 mm")
            if args.save_layout:
                saved_profile = deepcopy(layout)
            layout["page"] = page
            if args.section_start:
                if len(layout.get("word",{}).get("sections",[]))!=len(args.section_start)+1:
                    ap.error("分节标记数量须等于模板节数减一")
                layout["_section_starts"]=args.section_start
        except (ValueError, OSError, BadZipFile, KeyError, ParseError) as e:
            ap.error(f"无法使用模板 {e}")
    citation_args = []
    raw = in_md.read_text(encoding="utf-8")
    meta_early, _ = parse_frontmatter(raw)
    explicit_indent=args.indent!="auto"
    if not args.no_config:
        cfg = load_typeset_config(in_md.parent, section="doc")
        for attr, cfg_key in (
            ("preset", "preset"),
            ("mode", "mode"),
            ("theme", "theme"),
            ("font_pack", "font_pack"),
            ("callout_style", "callout_style"),
            ("resume_style", "resume_style"),
            ("indent", "indent"),
            ("toc", "toc"),
            ("cover", "cover"),
            ("numbering", "numbering"),
            ("highlight", "highlight"),
            ("header", "header"),
        ):
            if getattr(args, attr) == "auto" and cfg_key not in meta_early and cfg_key in cfg:
                val = cfg[cfg_key]
                if attr in ("toc", "cover", "numbering", "highlight", "header"):
                    b = bool_opt(val)
                    if b is not None:
                        setattr(args, attr, "on" if b else "off")
                else:
                    setattr(args, attr, val)
    if layout and explicit_indent and "body" in layout:
        layout["body"].pop("indent",None)
    if layout and layout.get("word"):
        meta, body = parse_frontmatter(raw)
        for key in ("header","cover","numbering"):
            if key=="cover" and args.section_start:
                # Manual section boundaries replace the automatically inferred title page.
                continue
            if (getattr(args,key)=="auto" and key not in meta and layout["word"].get(key)
                and not (key=="numbering" and re.search(r"^#{1,3}\s+\d",body,re.M))):
                setattr(args,key,"on")
    if not args.bibliography:
        if re.search(r"\[\s*-?@\w", raw):
            # Confirm with the same Markdown parser to exclude code, literals and examples.
            parsed = subprocess.run(
                [find_pandoc(), str(in_md), "--from=markdown", "--to=json"],
                check=True,
                capture_output=True,
                text=True,
            )
            if re.search(r'"t"\s*:\s*"Cite"', parsed.stdout):
                ap.error("原稿含文献引用 [@key]，请用 --bibliography 指定本地文献库")
    if args.citation_style:
        if args.csl or not args.bibliography:ap.error("--citation-style 要求本地文献库，不能与 --csl 同用")
        if args.citation_style=="numeric":args.csl=Path(__file__).with_name("numeric.csl")
    if args.csl and not args.bibliography:
        ap.error("--csl 需要 --bibliography")
    if args.bibliography:
        for path in (args.bibliography, args.csl):
            if path and not path.expanduser().is_file():
                ap.error(f"未找到文献库或样式文件 {path}")
        citation_args = [
            "--citeproc",
            "--fail-if-warnings",
            "--bibliography",
            str(args.bibliography.expanduser().resolve()),
        ]
        if not re.search(
            r"^(?:#+\s+)?(?:参考文献|References|Bibliography)[：:]?[ \t]*$|^reference-section-title:|\{#refs[ .}]",
            raw,
            re.I | re.M,
        ):
            citation_args.extend(["--metadata", "reference-section-title=参考文献"])
        if args.csl:
            citation_args.extend(["--csl", str(args.csl.expanduser().resolve())])
    options = dict(
        citation_args=citation_args,
        crossrefs=args.crossrefs,
        preset=args.preset,
        mode=args.mode,
        toc_opt=args.toc,
        indent_opt=args.indent,
        header_opt=args.header,
        theme=args.theme,
        font_pack=args.font_pack,
        callout_style=args.callout_style,
        resume_style=args.resume_style,
        numbering_opt=args.numbering,
        cover_opt=args.cover,
        highlight_opt=args.highlight,
        margin_tb=args.margin_tb,
        margin_lr=args.margin_lr,
        layout=layout,
    )

    def typeset_pdf(dest):
        build_pdf(in_md, dest, **options)
        if args.balance and args.balance_scope != "locked":
            from layout_review import balance
            is_resume_preset = args.preset == "resume" or (
                args.preset == "auto"
                and (
                    meta_early.get("preset", "").strip().lower() == "resume"
                    or bool(meta_early.get("resume_style", meta_early.get("resume-style", "")).strip())
                )
            )
            sec_texts = None if layout else _split_md_pagebreak_sections(raw)
            balance(
                dest,
                lambda path: build_pdf(in_md, path, compact=True, balance_scope=args.balance_scope, **options),
                gentle_trial=lambda path: build_pdf(in_md, path, compact="gentle", balance_scope=args.balance_scope, **options),
                section_texts=sec_texts,
                section_trial=(
                    (lambda path, base_compact, tight_map: build_pdf(
                        in_md, path, compact=base_compact, section_tight=tight_map, **options
                    ))
                    if sec_texts
                    else None
                ),
                target_pages=args.target_pages,
                crop_margins=not is_resume_preset,
            )

    with ExitStack() as resources:
        if re.search(r"^\s*(`{3,}|~{3,})\s*mermaid\b", raw, re.M | re.I):
            if shutil.which("mmdc"):
                folder = resources.enter_context(tempfile.TemporaryDirectory(prefix="typeset-mermaid-"))
                raw, count, skipped = render_mermaid_blocks(raw, Path(folder))
                if count:
                    options["markdown_text"] = raw
                    print(f"[Mermaid] 已使用本机 mmdc 自动渲染 {count} 张流程图")
                if skipped:
                    print("[Warning] 未能渲染部分 Mermaid 图，已保留源码")
            else:
                print("[Warning] 本机未安装 mmdc，Mermaid 图表保留为代码块")
        if args.verify_pdf:
            from content_check import compare_pdf
            with tempfile.TemporaryDirectory() as folder:
                expected = Path(folder) / "expected.pdf"
                typeset_pdf(expected)
                compare_pdf(expected, args.verify_pdf)
            return
        if args.verify_docx:
            from content_check import compare
            with tempfile.TemporaryDirectory() as folder:
                expected = Path(folder) / "expected.docx"
                build_docx(in_md, expected, check_text=True, **options)
                compare(expected, args.verify_docx)
            return
        target_dir = args.preview.parent if args.preview else out_pdf.parent
        target_dir.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory() as folder:
            need_pdf = args.format in ("both", "pdf")
            keep_word = args.format in ("both","docx") and not args.preview
            # Stage both formats so failed validation doesn't replace a previous output.
            pdf = Path(folder)/"result.pdf"
            docx = Path(folder)/"result.docx"
            if args.compare:
                from layout_review import gallery
                def variant_pdf(index,name):
                    dest = Path(folder) / f"variant{index}.pdf"
                    if name.startswith("style:") and name.split(":", 1)[1].strip() in RESUME_STYLES:
                        style_name = name.split(":", 1)[1].strip()
                        eff_p = "resume" if options["preset"] == "auto" else options["preset"]
                        build_pdf(in_md, dest, **dict(options, preset=eff_p, resume_style=style_name))
                        return dest, f"resume: {style_name}"
                    if name in FONT_PACKS:
                        build_pdf(in_md, dest, **dict(options, font_pack=name))
                        return dest, name
                    try:
                        profile = extract(reference(name))
                    except (OSError, ValueError, BadZipFile, ParseError, KeyError) as e:
                        ap.error(f"第 {index+1} 个模板无法使用 {e}")
                    dims = dict(width=210, height=297,
                                left=30.0 if args.margin_lr is None else args.margin_lr,
                                right=30.0 if args.margin_lr is None else args.margin_lr,
                                top=28.0 if args.margin_tb is None else args.margin_tb,
                                bottom=28.0 if args.margin_tb is None else args.margin_tb)
                    dims.update(profile["page"])
                    if min(dims["width"]-dims["left"]-dims["right"],dims["height"]-dims["top"]-dims["bottom"])<40:
                        ap.error("模板可用版心小于 40 mm")
                    profile["page"] = dims
                    print(f"Template {index+1}  {name}")
                    build_pdf(in_md,dest,**dict(options,layout=profile))
                    return dest, f"Template {index+1}"
                with new_outputs(*outputs) as targets:
                    gallery(targets[0], variants, args.preview_page, variant_pdf)
                print(f"预览已保存 {args.preview}")
                return
            if keep_word or args.pdf_engine in ("libreoffice","word"):
                build_docx(in_md, docx, **options)
            from_word = need_pdf and args.pdf_engine=="libreoffice"
            if from_word or (args.refresh_toc and keep_word):
                from word_layout import render_with_toc
                render_with_toc(docx,pdf if from_word else Path(folder)/"word.pdf")
            if args.pdf_engine == "word":
                from native_word import render
                from pdf_audit import audit
                render(docx, pdf)
                if args.balance:
                    from layout_review import balance_word
                    balance_word(docx, pdf, render, template_mode=bool(layout), target_pages=args.target_pages, scope=args.balance_scope, profile=layout)
                for row in audit(pdf)["pages"]:
                    if row["warnings"]:
                        print(f"Word 第 {row['page']} 页待复核", *row["warnings"])
            elif from_word and args.balance:
                from layout_review import balance_word
                balance_word(docx, pdf, render_with_toc, template_mode=bool(layout), target_pages=args.target_pages, scope=args.balance_scope, profile=layout)
            elif need_pdf and not from_word:
                typeset_pdf(pdf)
            if args.target_pages is not None:
                import pymupdf
                with pymupdf.open(pdf) as rendered:
                    count = len(rendered)
                if count > args.target_pages:
                    message = f"TARGET_PAGES_EXCEEDED: {count} > {args.target_pages} ({args.pdf_engine})"
                    if args.strict_pages:
                        raise ValueError(message)
                    print(message)
            with new_outputs(*outputs) as staged:
                targets = dict(zip(outputs, staged))
                if args.preview:
                    import pymupdf
                    with pymupdf.open(pdf) as src:
                        if args.preview_page > len(src):
                            ap.error(f"只有 {len(src)} 页")
                        src[args.preview_page-1].get_pixmap(matrix=pymupdf.Matrix(1.7,1.7)).save(str(targets[args.preview]))
                else:
                    if keep_word:
                        shutil.copyfile(docx, targets[out_docx])
                    if need_pdf:
                        shutil.copyfile(pdf, targets[out_pdf])
                if saved_profile is not None:
                    save_layout(targets[reference(args.save_layout)], saved_profile, quiet=True)
            for target in outputs:
                print(f"已生成 {target}")


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, BadZipFile) as exc:
        raise SystemExit(str(exc)) from None
    except subprocess.CalledProcessError as exc:
        raise SystemExit(f"{Path(exc.cmd[0]).name} 运行失败，请检查上方诊断信息") from None
