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
from pptx.util import Cm, Inches, Pt

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NSMAP = {"p": P_NS}

# 模板画布尺寸：70cm × 40cm
SLIDE_WIDTH_CM = 70.0
SLIDE_HEIGHT_CM = 40.0
PT_PER_CM = 72.0 / 2.54

# 主体提词文本框可用尺寸（厘米）
BODY_LEFT_CM = 3.0
BODY_TOP_CM = 4.6
BODY_WIDTH_CM = SLIDE_WIDTH_CM - 6.0
BODY_HEIGHT_CM = SLIDE_HEIGHT_CM - 6.8


@dataclass
class ConversionOptions:
    """提词 PPT 生成配置项。"""

    sync_animations: bool = True
    show_empty_placeholder: bool = True
    empty_placeholder_text: str = "（本页无提词）"
    show_page_number: bool = True
    show_click_hint: bool = True
    dark_mode: bool = True
    font_name: str = "Microsoft YaHei"
    latin_font_name: str = "Ember Modern Display Bold"
    max_font_pt: int = 80
    min_font_pt: int = 32
    line_spacing: float = 1.5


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


def _estimate_visual_lines(text: str, font_pt: int, box_width_cm: float) -> int:
    """按全角/半角字符宽度估算文本在给定字号下的总行数。"""
    if not text:
        return 1
    # 安全系数 0.92 预留字间距与标点换行余量
    box_width_pt = box_width_cm * PT_PER_CM * 0.92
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
    max_pt: int = 80,
    min_pt: int = 32,
    box_width_cm: float = BODY_WIDTH_CM,
    box_height_cm: float = BODY_HEIGHT_CM,
    line_spacing: float = 1.5,
) -> int:
    """计算能够一页完整装下提词文本的最大字号（pt）。"""
    if not text:
        return max_pt
    box_height_pt = box_height_cm * PT_PER_CM * 0.92
    paragraph_count = text.count("\n") + 1
    for pt in range(max_pt, min_pt - 1, -2):
        lines = _estimate_visual_lines(text, pt, box_width_cm)
        space_after_pt = max(12, int(pt * 0.25))
        needed_height_pt = (
            lines * pt * line_spacing + max(0, paragraph_count - 1) * space_after_pt
        )
        if needed_height_pt <= box_height_pt:
            return pt
    return min_pt


def _split_font_runs(line: str) -> list[tuple[str, bool]]:
    """按中文/非ASCII与英文数字(ASCII)切分片段，分别匹配对应字体。"""
    if not line:
        return [("", False)]
    runs: list[tuple[str, bool]] = []
    buf: list[str] = []
    cur_is_latin = line[0].isascii()
    for ch in line:
        is_latin = ch.isascii()
        if is_latin != cur_is_latin and buf:
            runs.append(("".join(buf), cur_is_latin))
            buf = [ch]
            cur_is_latin = is_latin
        else:
            buf.append(ch)
    if buf:
        runs.append(("".join(buf), cur_is_latin))
    return runs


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


def _apply_run_font(
    run,
    font_name: str,
    size_pt: int,
    color: RGBColor,
    ea_font_name: str | None = None,
) -> None:
    """统一设置文本片段的字体、东亚字体(a:ea)、字号、颜色并关闭菜单加粗。"""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = False
    run.font.color.rgb = color
    if ea_font_name:
        r_pr = run._r.get_or_add_rPr()
        for old_ea in r_pr.findall(f"{{{A_NS}}}ea"):
            r_pr.remove(old_ea)
        etree.SubElement(r_pr, f"{{{A_NS}}}ea", typeface=ea_font_name)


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
            Cm(3.0), Cm(1.4), Cm(18.0), Cm(2.2)
        )
        tf = page_box.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = f"P{page_num} / {total_pages}"
        _apply_run_font(run, options.latin_font_name, 38, muted_color)

    if options.show_click_hint and options.sync_animations and click_count > 0:
        hint_box = slide.shapes.add_textbox(
            Cm(SLIDE_WIDTH_CM - 23.0), Cm(1.4), Cm(20.0), Cm(2.2)
        )
        tf = hint_box.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        for seg, is_latin in _split_font_runs(f"页内动画停顿：{click_count} 次"):
            run = p.add_run()
            run.text = seg
            _apply_run_font(
                run,
                options.latin_font_name if is_latin else options.font_name,
                34,
                accent_color,
                ea_font_name=options.font_name,
            )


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
        Cm(BODY_LEFT_CM),
        Cm(BODY_TOP_CM),
        Cm(BODY_WIDTH_CM),
        Cm(BODY_HEIGHT_CM),
    )
    tf = body_box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE if is_empty else MSO_ANCHOR.TOP

    paragraphs = text.split("\n")
    for idx, line in enumerate(paragraphs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER if is_empty else PP_ALIGN.LEFT
        p.line_spacing = options.line_spacing
        p.space_after = Pt(max(12, int(font_pt * 0.25)))
        for seg, is_latin in _split_font_runs(line):
            run = p.add_run()
            run.text = seg
            _apply_run_font(
                run,
                options.latin_font_name if is_latin else options.font_name,
                font_pt,
                muted_color if is_empty else text_color,
                ea_font_name=options.font_name,
            )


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
        out_prs.slide_width = Cm(SLIDE_WIDTH_CM)
        out_prs.slide_height = Cm(SLIDE_HEIGHT_CM)
        blank_layout = out_prs.slide_layouts[6]

        if opts.dark_mode:
            bg_color = RGBColor(0x00, 0x00, 0x00)
            text_color = RGBColor(0xFE, 0xFE, 0x54)
            muted_color = RGBColor(0x9C, 0xA3, 0xAF)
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
                    line_spacing=opts.line_spacing,
                )
            else:
                display_text = (
                    opts.empty_placeholder_text if opts.show_empty_placeholder else ""
                )
                font_pt = 64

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
