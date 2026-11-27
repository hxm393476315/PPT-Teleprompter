"""演讲者 PPT / Keynote 备注提取与提词 PPT 生成引擎。"""

from __future__ import annotations

import math
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P_NSMAP = {"p": P_NS}

# 16:9 宽屏尺寸
SLIDE_WIDTH_IN = 13.333
SLIDE_HEIGHT_IN = 7.5

# 主体提词文本框可用尺寸（英寸）
BODY_LEFT_IN = 0.6
BODY_TOP_IN = 0.85
BODY_WIDTH_IN = SLIDE_WIDTH_IN - 1.2
BODY_HEIGHT_IN = SLIDE_HEIGHT_IN - 1.25


@dataclass
class ConversionOptions:
    """提词 PPT 生成配置项。"""

    sync_animations: bool = True
    show_empty_placeholder: bool = True
    empty_placeholder_text: str = "（本页无提词）"
    show_page_number: bool = True
    show_click_hint: bool = True
    dark_mode: bool = True
    font_name: str = "PingFang SC"
    max_font_pt: int = 52
    min_font_pt: int = 18


@dataclass
class SlideSummary:
    """单页转换统计信息。"""

    page_number: int
    has_notes: bool
    click_count: int
    font_pt: int


@dataclass
class ConversionResult:
    """单个文件转换结果。"""

    source_path: Path
    output_path: Path
    total_slides: int
    notes_slides: int
    animated_slides: int
    total_clicks: int
    slides: list[SlideSummary] = field(default_factory=list)


def count_click_effects(slide) -> int:
    """统计原幻灯片中需要鼠标/翻页器单击触发的动画次数。"""
    nodes = slide._element.xpath('.//p:timing//p:cTn[@nodeType="clickEffect"]')
    return len(nodes)


def extract_slide_notes(slide) -> str:
    """提取单页演讲者备注纯文本。"""
    if not slide.has_notes_slide:
        return ""
    notes_frame = slide.notes_slide.notes_text_frame
    if notes_frame is None:
        return ""
    lines = [line.rstrip() for line in notes_frame.text.splitlines()]
    return "\n".join(lines).strip()


def _estimate_visual_lines(text: str, font_pt: int, box_width_in: float) -> int:
    """按全角/半角字符宽度估算文本在给定字号下的总行数。"""
    if not text:
        return 1
    # 1 inch = 72 pt；安全系数 0.92 预留字间距与标点换行余量
    box_width_pt = box_width_in * 72.0 * 0.92
    total_lines = 0
    for paragraph in text.split("\n"):
        if not paragraph:
            total_lines += 1
            continue
        line_units = 0.0
        for ch in paragraph:
            # ASCII 字符按半角宽度近似，其余按全角宽度计算
            line_units += 0.56 if ord(ch) < 128 else 1.02
        line_px = line_units * font_pt
        total_lines += max(1, math.ceil(line_px / box_width_pt))
    return total_lines


def calculate_font_size(
    text: str,
    max_pt: int = 52,
    min_pt: int = 18,
    box_width_in: float = BODY_WIDTH_IN,
    box_height_in: float = BODY_HEIGHT_IN,
) -> int:
    """计算能够一页完整装下提词文本的最大字号（pt）。"""
    if not text:
        return max_pt
    box_height_pt = box_height_in * 72.0 * 0.92
    line_height_ratio = 1.32
    for pt in range(max_pt, min_pt - 1, -2):
        lines = _estimate_visual_lines(text, pt, box_width_in)
        needed_height_pt = lines * pt * line_height_ratio
        if needed_height_pt <= box_height_pt:
            return pt
    return min_pt


def _p_elem(tag: str, **attrib: str) -> etree._Element:
    """创建带 PresentationML 命名空间的 XML 节点。"""
    return etree.Element(f"{{{P_NS}}}{tag}", **attrib)


def inject_click_placeholders(slide, click_count: int) -> None:
    """在提词页注入等量不可见单击占位动画，保证一拖二翻页器同步。"""
    if click_count <= 0:
        return

    # 在角落添加一个 1x1pt 完全无填充无边框的透明矩形作为动画承载对象
    placeholder = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.02),
        Inches(0.02),
        Inches(0.02),
        Inches(0.02),
    )
    placeholder.fill.background()
    placeholder.line.fill.background()
    spid = str(placeholder.shape_id)

    timing = _p_elem("timing")
    tn_lst = etree.SubElement(timing, f"{{{P_NS}}}tnLst")
    root_par = etree.SubElement(tn_lst, f"{{{P_NS}}}par")
    root_ctn = etree.SubElement(
        root_par,
        f"{{{P_NS}}}cTn",
        id="1",
        dur="indefinite",
        restart="never",
        nodeType="tmRoot",
    )
    root_children = etree.SubElement(root_ctn, f"{{{P_NS}}}childTnLst")
    seq = etree.SubElement(
        root_children,
        f"{{{P_NS}}}seq",
        concurrent="1",
        nextAc="seek",
    )
    main_ctn = etree.SubElement(
        seq,
        f"{{{P_NS}}}cTn",
        id="2",
        dur="indefinite",
        nodeType="mainSeq",
    )
    main_children = etree.SubElement(main_ctn, f"{{{P_NS}}}childTnLst")

    next_id = 3
    for _ in range(click_count):
        par1 = etree.SubElement(main_children, f"{{{P_NS}}}par")
        ctn1 = etree.SubElement(par1, f"{{{P_NS}}}cTn", id=str(next_id), fill="hold")
        next_id += 1
        st1 = etree.SubElement(ctn1, f"{{{P_NS}}}stCondLst")
        etree.SubElement(st1, f"{{{P_NS}}}cond", delay="indefinite")
        ch1 = etree.SubElement(ctn1, f"{{{P_NS}}}childTnLst")

        par2 = etree.SubElement(ch1, f"{{{P_NS}}}par")
        ctn2 = etree.SubElement(par2, f"{{{P_NS}}}cTn", id=str(next_id), fill="hold")
        next_id += 1
        st2 = etree.SubElement(ctn2, f"{{{P_NS}}}stCondLst")
        etree.SubElement(st2, f"{{{P_NS}}}cond", delay="0")
        ch2 = etree.SubElement(ctn2, f"{{{P_NS}}}childTnLst")

        par3 = etree.SubElement(ch2, f"{{{P_NS}}}par")
        ctn3 = etree.SubElement(
            par3,
            f"{{{P_NS}}}cTn",
            id=str(next_id),
            presetID="1",
            presetClass="entr",
            presetSubtype="0",
            fill="hold",
            grpId="0",
            nodeType="clickEffect",
        )
        next_id += 1
        st3 = etree.SubElement(ctn3, f"{{{P_NS}}}stCondLst")
        etree.SubElement(st3, f"{{{P_NS}}}cond", delay="0")
        ch3 = etree.SubElement(ctn3, f"{{{P_NS}}}childTnLst")

        set_elem = etree.SubElement(ch3, f"{{{P_NS}}}set")
        bhvr = etree.SubElement(set_elem, f"{{{P_NS}}}cBhvr")
        ctn4 = etree.SubElement(
            bhvr, f"{{{P_NS}}}cTn", id=str(next_id), dur="1", fill="hold"
        )
        next_id += 1
        st4 = etree.SubElement(ctn4, f"{{{P_NS}}}stCondLst")
        etree.SubElement(st4, f"{{{P_NS}}}cond", delay="0")
        tgt = etree.SubElement(bhvr, f"{{{P_NS}}}tgtEl")
        etree.SubElement(tgt, f"{{{P_NS}}}spTgt", spid=spid)
        attrs = etree.SubElement(bhvr, f"{{{P_NS}}}attrNameLst")
        etree.SubElement(attrs, f"{{{P_NS}}}attrName").text = "style.visibility"
        to_elem = etree.SubElement(set_elem, f"{{{P_NS}}}to")
        etree.SubElement(to_elem, f"{{{P_NS}}}strVal", val="visible")

    prev_lst = etree.SubElement(seq, f"{{{P_NS}}}prevCondLst")
    prev_cond = etree.SubElement(prev_lst, f"{{{P_NS}}}cond", evt="onPrev", delay="0")
    etree.SubElement(etree.SubElement(prev_cond, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}sldTgt")

    next_lst = etree.SubElement(seq, f"{{{P_NS}}}nextCondLst")
    next_cond = etree.SubElement(next_lst, f"{{{P_NS}}}cond", evt="onNext", delay="0")
    etree.SubElement(etree.SubElement(next_cond, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}sldTgt")

    # 移除可能存在的旧 timing 节点后再挂载
    for old in slide._element.findall(f"{{{P_NS}}}timing"):
        slide._element.remove(old)
    slide._element.append(timing)


def export_keynote_to_pptx(key_path: Path, target_pptx: Path) -> None:
    """通过 macOS AppleScript 调用本机 Keynote 将 .key 静默导出为 .pptx。"""
    src = str(key_path.resolve())
    dst = str(target_pptx.resolve())
    applescript = """
on run argv
    set srcPath to item 1 of argv
    set dstPath to item 2 of argv
    tell application "Keynote"
        set theDoc to open POSIX file srcPath
        export theDoc to POSIX file dstPath as Microsoft PowerPoint
        close theDoc saving no
    end tell
end run
"""
    proc = subprocess.run(
        ["osascript", "-", src, dst],
        input=applescript,
        text=True,
        capture_output=True,
        timeout=120,
    )
    if proc.returncode != 0 or not target_pptx.exists():
        detail = proc.stderr.strip() or proc.stdout.strip() or "未知错误"
        raise RuntimeError(
            f"Keynote 导出失败，请确认本机已安装 Keynote 且允许终端自动化控制：{detail}"
        )


def _apply_slide_background(slide, bg_color: RGBColor) -> None:
    """设置幻灯片纯色背景。"""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = bg_color


def _add_header_bar(
    slide,
    page_num: int,
    total_pages: int,
    click_count: int,
    options: ConversionOptions,
    muted_color: RGBColor,
    accent_color: RGBColor,
) -> None:
    """在顶部角落添加页码和动画点击提示。"""
    if options.show_page_number:
        page_box = slide.shapes.add_textbox(
            Inches(0.6), Inches(0.25), Inches(4.0), Inches(0.45)
        )
        tf = page_box.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = f"P{page_num} / {total_pages}"
        run.font.name = options.font_name
        run.font.size = Pt(20)
        run.font.bold = True
        run.font.color.rgb = muted_color

    if options.show_click_hint and options.sync_animations and click_count > 0:
        hint_box = slide.shapes.add_textbox(
            Inches(SLIDE_WIDTH_IN - 4.6), Inches(0.25), Inches(4.0), Inches(0.45)
        )
        tf = hint_box.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        run = p.add_run()
        run.text = f"页内动画停顿：{click_count} 次"
        run.font.name = options.font_name
        run.font.size = Pt(18)
        run.font.bold = True
        run.font.color.rgb = accent_color


def _add_body_text(
    slide,
    text: str,
    font_pt: int,
    is_empty: bool,
    options: ConversionOptions,
    text_color: RGBColor,
    muted_color: RGBColor,
) -> None:
    """在主体区域添加自适应字号的提词文本。"""
    if not text:
        return

    body_box = slide.shapes.add_textbox(
        Inches(BODY_LEFT_IN),
        Inches(BODY_TOP_IN),
        Inches(BODY_WIDTH_IN),
        Inches(BODY_HEIGHT_IN),
    )
    tf = body_box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE if is_empty else MSO_ANCHOR.TOP

    paragraphs = text.split("\n")
    for idx, line in enumerate(paragraphs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER if is_empty else PP_ALIGN.LEFT
        p.space_after = Pt(max(8, int(font_pt * 0.28)))
        run = p.add_run()
        run.text = line
        run.font.name = options.font_name
        run.font.size = Pt(font_pt)
        run.font.bold = not is_empty
        run.font.color.rgb = muted_color if is_empty else text_color


def convert_file(
    source_path: Path | str,
    output_path: Path | str | None = None,
    options: ConversionOptions | None = None,
) -> ConversionResult:
    """将演讲者 .pptx 或 .key 转换为同步翻页的提词 .pptx。"""
    src = Path(source_path).expanduser().resolve()
    if not src.exists():
        raise FileNotFoundError(f"找不到输入文件：{src}")

    suffix = src.suffix.lower()
    if suffix not in {".pptx", ".key"}:
        raise ValueError(f"暂不支持的文件格式 {suffix}，仅支持 .pptx 和 .key")

    opts = options or ConversionOptions()
    dst = (
        Path(output_path).expanduser().resolve()
        if output_path is not None
        else src.with_name(f"{src.stem}_提词版.pptx")
    )
    dst.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="teleprompter_") as tmp_dir:
        working_pptx = src
        if suffix == ".key":
            working_pptx = Path(tmp_dir) / f"{src.stem}.pptx"
            export_keynote_to_pptx(src, working_pptx)

        src_prs = Presentation(str(working_pptx))
        out_prs = Presentation()
        out_prs.slide_width = Inches(SLIDE_WIDTH_IN)
        out_prs.slide_height = Inches(SLIDE_HEIGHT_IN)
        blank_layout = out_prs.slide_layouts[6]

        if opts.dark_mode:
            bg_color = RGBColor(0x0B, 0x0D, 0x12)
            text_color = RGBColor(0xFF, 0xFF, 0xFF)
            muted_color = RGBColor(0x7A, 0x86, 0x9A)
            accent_color = RGBColor(0x38, 0xBD, 0xF8)
        else:
            bg_color = RGBColor(0xFF, 0xFF, 0xFF)
            text_color = RGBColor(0x11, 0x18, 0x27)
            muted_color = RGBColor(0x6B, 0x72, 0x80)
            accent_color = RGBColor(0x02, 0x84, 0xC7)

        total_slides = len(src_prs.slides)
        notes_slides = 0
        animated_slides = 0
        total_clicks = 0
        summaries: list[SlideSummary] = []

        for idx, src_slide in enumerate(src_prs.slides, start=1):
            raw_notes = extract_slide_notes(src_slide)
            has_notes = bool(raw_notes)
            click_count = count_click_effects(src_slide) if opts.sync_animations else 0

            if has_notes:
                notes_slides += 1
                display_text = raw_notes
                font_pt = calculate_font_size(
                    display_text,
                    max_pt=opts.max_font_pt,
                    min_pt=opts.min_font_pt,
                )
            else:
                display_text = (
                    opts.empty_placeholder_text if opts.show_empty_placeholder else ""
                )
                font_pt = 32

            if click_count > 0:
                animated_slides += 1
                total_clicks += click_count

            out_slide = out_prs.slides.add_slide(blank_layout)
            _apply_slide_background(out_slide, bg_color)
            _add_header_bar(
                out_slide,
                idx,
                total_slides,
                click_count,
                opts,
                muted_color,
                accent_color,
            )
            _add_body_text(
                out_slide,
                display_text,
                font_pt,
                is_empty=not has_notes,
                options=opts,
                text_color=text_color,
                muted_color=muted_color,
            )
            if opts.sync_animations and click_count > 0:
                inject_click_placeholders(out_slide, click_count)

            summaries.append(
                SlideSummary(
                    page_number=idx,
                    has_notes=has_notes,
                    click_count=click_count,
                    font_pt=font_pt,
                )
            )

        out_prs.save(str(dst))

    return ConversionResult(
        source_path=src,
        output_path=dst,
        total_slides=total_slides,
        notes_slides=notes_slides,
        animated_slides=animated_slides,
        total_clicks=total_clicks,
        slides=summaries,
    )
