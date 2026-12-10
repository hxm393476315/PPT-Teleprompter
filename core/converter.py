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

# 主体提词文本框可用尺寸（厘米），顶部留出左上角 80pt 页码区、底部留出右下角 80pt NEXT/↓续 区域
BODY_LEFT_CM = 3.0
BODY_TOP_CM = 4.8
BODY_WIDTH_CM = SLIDE_WIDTH_CM - 6.0
BODY_HEIGHT_CM = SLIDE_HEIGHT_CM - 9.4
BADGE_RED_COLOR = RGBColor(0xE9, 0x33, 0x23)
BADGE_FONT_NAME = "思源黑体 CN"
BADGE_FONT_PT = 80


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
    font_pt: int = 80
    line_spacing: float = 1.5


@dataclass
class SlideSummary:
    """单页转换统计信息。"""

    page_number: int
    has_notes: bool
    click_count: int
    font_pt: int
    output_pages: int = 1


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


def _xpath(node, expr: str):
    """兼容 python-pptx BaseOxmlElement 与普通 lxml 节点的统一 XPath 查询。"""
    return etree._Element.xpath(node, expr, namespaces={"p": P_NS, "a": A_NS})


def count_click_effects(slide) -> int:
    """统计原幻灯片中需要鼠标/翻页器单击触发的动画与视频播放次数。"""
    el = slide._element

    # 1. 标准 clickEffect 节点
    click_nodes = _xpath(el, './/p:timing//p:cTn[@nodeType="clickEffect"]')
    clicks = len(click_nodes)

    # 2. 主序列中未标注 clickEffect 但显式依赖 onClick 或 mediacall 的顶层步
    main_steps = _xpath(el, './/p:timing//p:cTn[@nodeType="mainSeq"]/p:childTnLst/p:par')
    for step in main_steps:
        if _xpath(step, './/p:cTn[@nodeType="clickEffect"]'):
            continue
        has_auto = bool(
            _xpath(step, './/p:cTn[@nodeType="withEffect" or @nodeType="afterEffect"]')
        )
        if has_auto:
            continue
        has_onclick = bool(_xpath(step, './/p:cond[@evt="onClick"]'))
        has_mediacall = bool(_xpath(step, './/p:cTn[@presetClass="mediacall"]'))
        if has_onclick or has_mediacall:
            clicks += 1

    # 3. 兜底检测页内视频对象（如 Keynote 导出或未显式写入 clickEffect 的单击播放视频）
    video_pics = _xpath(el, './/p:pic[.//a:videoFile]')
    for pic in video_pics:
        c_nv_pr = _xpath(pic, './p:nvPicPr/p:cNvPr')
        if not c_nv_pr:
            continue
        spid = c_nv_pr[0].get("id")
        if not spid:
            continue
        # 若该视频已被任何 timing 节点引用（无论是自动播放还是已计入的点击/媒体调用），跳过
        if _xpath(el, f'.//p:timing//p:spTgt[@spid="{spid}"]'):
            continue
        clicks += 1

    return clicks


def extract_slide_notes(slide) -> str:
    """提取单页演讲者备注纯文本，自动过滤分段间的多余空行。"""
    if not slide.has_notes_slide:
        return ""
    notes_frame = slide.notes_slide.notes_text_frame
    if notes_frame is None:
        return ""
    lines = [line.rstrip() for line in notes_frame.text.splitlines() if line.strip()]
    return "\n".join(lines).strip()


NO_LINE_START_PUNCT = set("，。！？；：、”’）》】」』…—.,!?;:)]}%~")
SENTENCE_END_PUNCT = set("。！？；.!?;")
CLOSING_PUNCT = set("”’）》】」』)]}")


def _char_width_pt(ch: str, font_pt: int) -> float:
    """估算单个字符在指定字号下的宽度（pt）。"""
    if ch in NO_LINE_START_PUNCT:
        return font_pt * (0.45 if ord(ch) < 128 else 0.72)
    return font_pt * (0.56 if ord(ch) < 128 else 1.02)


def _wrap_paragraph(paragraph: str, font_pt: int, box_width_pt: float) -> list[str]:
    """将单段文本按可用宽度折行为多个视觉行（遵守标点避头尾，尽量保持英文单词完整）。"""
    if not paragraph:
        return [""]

    lines: list[str] = []
    cur: list[str] = []
    cur_w = 0.0

    # 先按连续 ASCII 非空白词块与单字符切分，避免英文单词被硬劈断
    tokens: list[str] = []
    i = 0
    n = len(paragraph)
    while i < n:
        if paragraph[i].isascii() and not paragraph[i].isspace():
            j = i
            while j < n and paragraph[j].isascii() and not paragraph[j].isspace():
                j += 1
            tokens.append(paragraph[i:j])
            i = j
        else:
            tokens.append(paragraph[i])
            i += 1

    # 将行首禁排标点绑定到前一个 token，防止标点单独成行或落在行首
    merged_tokens: list[str] = []
    for tok in tokens:
        if merged_tokens and all(ch in NO_LINE_START_PUNCT for ch in tok):
            merged_tokens[-1] += tok
        else:
            merged_tokens.append(tok)

    for tok in merged_tokens:
        tok_w = sum(_char_width_pt(c, font_pt) for c in tok)
        # 若末尾仅因附带标点略微超出（半个字以内），允许标点悬挂在行末不折行
        trailing_punct_len = len(tok) - len(tok.rstrip("".join(NO_LINE_START_PUNCT)))
        allowed_overflow = font_pt * 0.55 if trailing_punct_len > 0 else 0.0
        if cur and cur_w + tok_w > box_width_pt + allowed_overflow:
            lines.append("".join(cur))
            cur = []
            cur_w = 0.0
            if tok.isspace():
                continue
        # 单个超长英文词超过整行宽度时按字符兜底拆分
        if tok_w > box_width_pt and len(tok) > 1:
            for ch in tok:
                chw = _char_width_pt(ch, font_pt)
                if cur and cur_w + chw > box_width_pt and ch not in NO_LINE_START_PUNCT:
                    lines.append("".join(cur))
                    cur = [ch]
                    cur_w = chw
                else:
                    cur.append(ch)
                    cur_w += chw
        else:
            cur.append(tok)
            cur_w += tok_w

    if cur or not lines:
        lines.append("".join(cur))
    return lines


def _split_sentences(paragraph: str) -> list[str]:
    """将自然段切分为完整句子（识别中英文句末标点并保留紧随的闭合引号/括号，保护小数点）。"""
    if not paragraph:
        return []
    sentences: list[str] = []
    start = 0
    i = 0
    n = len(paragraph)
    while i < n:
        ch = paragraph[i]
        is_end = False
        if ch in {"。", "！", "？", "；", "!", "?", ";"}:
            is_end = True
        elif ch == ".":
            # 保护数字小数点（如 3.5 / 2026.12），仅当点号后为空白、闭合引号或行尾时断句
            next_ch = paragraph[i + 1] if i + 1 < n else ""
            if next_ch == "" or next_ch.isspace() or next_ch in CLOSING_PUNCT or next_ch in SENTENCE_END_PUNCT:
                is_end = True

        if is_end:
            j = i + 1
            while j < n and (paragraph[j] in SENTENCE_END_PUNCT or paragraph[j] in CLOSING_PUNCT):
                j += 1
            while j < n and paragraph[j].isspace():
                j += 1
            seg = paragraph[start:j]
            if seg.strip():
                sentences.append(seg)
            start = j
            i = j
        else:
            i += 1

    if start < n:
        tail = paragraph[start:]
        if tail.strip():
            sentences.append(tail)
    return sentences


def _measure_paragraphs_height(
    paras: list[str],
    font_pt: int,
    box_width_pt: float,
    line_h: float,
    para_space_after_pt: float,
) -> float:
    """计算给定段落列表在固定字号与行距下的总渲染高度（pt）。"""
    total_h = 0.0
    for idx, para in enumerate(paras):
        lines = _wrap_paragraph(para, font_pt, box_width_pt)
        total_h += len(lines) * line_h
        if idx < len(paras) - 1:
            total_h += para_space_after_pt
    return total_h


def _split_oversized_sentence_by_lines(
    sentence: str,
    font_pt: int,
    box_width_pt: float,
    box_height_pt: float,
    line_h: float,
) -> list[str]:
    """兜底：当单个超长句子本身超过一整页容量时，按视觉行拆分为多页。"""
    wrapped = _wrap_paragraph(sentence, font_pt, box_width_pt)
    max_lines = max(1, int(box_height_pt // line_h))
    return [
        "".join(wrapped[i : i + max_lines])
        for i in range(0, len(wrapped), max_lines)
    ]


def paginate_notes_text(
    text: str,
    font_pt: int = 80,
    box_width_cm: float = BODY_WIDTH_CM,
    box_height_cm: float = BODY_HEIGHT_CM,
    line_spacing: float = 1.5,
) -> list[str]:
    """固定字号与行距，按完整句子将长提词拆分为多页（最后一句放不下时整句移至下一页）。"""
    if not text:
        return [""]

    box_width_pt = box_width_cm * PT_PER_CM * 0.93
    box_height_pt = box_height_cm * PT_PER_CM * 0.94
    line_h = font_pt * line_spacing
    para_space_after_pt = 24.0

    # 展开为 (句子文本, 是否新自然段首句)
    sentence_items: list[tuple[str, bool]] = []
    for para in text.split("\n"):
        if not para.strip():
            continue
        sents = _split_sentences(para)
        for idx, sent in enumerate(sents):
            sentence_items.append((sent, idx == 0))

    if not sentence_items:
        return [""]

    pages: list[str] = []
    cur_paras: list[str] = []

    for sent, is_para_start in sentence_items:
        candidate = list(cur_paras)
        if is_para_start or not candidate:
            candidate.append(sent)
        else:
            candidate[-1] = f"{candidate[-1]}{sent}"

        cand_h = _measure_paragraphs_height(
            candidate, font_pt, box_width_pt, line_h, para_space_after_pt
        )
        if cand_h <= box_height_pt:
            cur_paras = candidate
            continue

        # 当前页放不下这整句话：先结算当前页，再把整句放到下一页
        if cur_paras:
            pages.append("\n".join(cur_paras).strip("\n"))
            cur_paras = []

        # 检查单句本身是否能装入一整页
        single_h = _measure_paragraphs_height(
            [sent], font_pt, box_width_pt, line_h, para_space_after_pt
        )
        if single_h <= box_height_pt:
            cur_paras = [sent]
        else:
            # 极端单句超页时兜底按行拆分
            chunks = _split_oversized_sentence_by_lines(
                sent, font_pt, box_width_pt, box_height_pt, line_h
            )
            pages.extend(chunks[:-1])
            cur_paras = [chunks[-1]]

    if cur_paras:
        pages.append("\n".join(cur_paras).strip("\n"))

    return pages or [""]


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

    spids: list[str] = []
    next_id = 3
    for _ in range(click_count):
        # 每次点击对应一个独立的 1x1pt 完全无填充无边框透明矩形，避免 Keynote/PPT 合并同对象构建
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
        spids.append(spid)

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

    bld_lst = etree.SubElement(timing, f"{{{P_NS}}}bldLst")
    for spid in spids:
        etree.SubElement(bld_lst, f"{{{P_NS}}}bldP", spid=spid, grpId="0")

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


def _int_to_chinese(num: int) -> str:
    """将正整数转换为中文数字（如 1->一, 10->十, 12->十二, 105->一百零五）。"""
    digits = "零一二三四五六七八九"
    if num <= 0:
        return str(num)
    if num < 10:
        return digits[num]
    if num < 20:
        return "十" if num == 10 else f"十{digits[num % 10]}"
    if num < 100:
        tens, ones = divmod(num, 10)
        return f"{digits[tens]}十" if ones == 0 else f"{digits[tens]}十{digits[ones]}"
    if num < 1000:
        hundreds, rem = divmod(num, 100)
        if rem == 0:
            return f"{digits[hundreds]}百"
        if rem < 10:
            return f"{digits[hundreds]}百零{digits[rem]}"
        if rem < 20:
            return f"{digits[hundreds]}百一{_int_to_chinese(rem)}"
        return f"{digits[hundreds]}百{_int_to_chinese(rem)}"
    return "".join(digits[int(d)] for d in str(num))


def _add_corner_badges(
    slide,
    page_num: int,
    sub_idx: int,
    sub_total: int,
    click_count: int,
    options: ConversionOptions,
    accent_color: RGBColor,
) -> None:
    """添加左上红色汉字页码、右下红色 NEXT/↓续 提示，以及左下动画停顿提示。"""
    if options.show_page_number:
        cn_page = f"第{_int_to_chinese(page_num)}页"
        top_badge_text = cn_page if sub_total <= 1 else f"{cn_page}{sub_idx}/{sub_total}"
        top_box = slide.shapes.add_textbox(
            Cm(3.0), Cm(0.8), Cm(30.0), Cm(3.6)
        )
        tf = top_box.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = top_badge_text
        _apply_run_font(
            run,
            BADGE_FONT_NAME,
            BADGE_FONT_PT,
            BADGE_RED_COLOR,
            ea_font_name=BADGE_FONT_NAME,
        )

        bottom_badge_text = "NEXT" if (sub_total <= 1 or sub_idx == sub_total) else "↓续"
        bottom_box = slide.shapes.add_textbox(
            Cm(SLIDE_WIDTH_CM - 24.0), Cm(SLIDE_HEIGHT_CM - 4.2), Cm(21.0), Cm(3.4)
        )
        tf = bottom_box.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        run = p.add_run()
        run.text = bottom_badge_text
        _apply_run_font(
            run,
            BADGE_FONT_NAME,
            BADGE_FONT_PT,
            BADGE_RED_COLOR,
            ea_font_name=BADGE_FONT_NAME,
        )

    if options.show_click_hint and options.sync_animations and click_count > 0:
        hint_box = slide.shapes.add_textbox(
            Cm(3.0), Cm(SLIDE_HEIGHT_CM - 3.2), Cm(28.0), Cm(2.2)
        )
        tf = hint_box.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        for seg, is_latin in _split_font_runs(f"页内动画停顿：{click_count} 次"):
            run = p.add_run()
            run.text = seg
            _apply_run_font(
                run,
                options.latin_font_name if is_latin else options.font_name,
                32,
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
        p.space_after = Pt(0 if is_empty else 24)
        for seg, is_latin in _split_font_runs(line):
            run = p.add_run()
            run.text = seg
            _apply_run_font(
                run,
                options.latin_font_name if is_latin else options.font_name,
                font_pt,
                text_color,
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
            orig_clicks = count_click_effects(src_slide) if opts.sync_animations else 0

            if has_notes:
                notes_slides += 1
                page_texts = paginate_notes_text(
                    raw_notes,
                    font_pt=opts.font_pt,
                    line_spacing=opts.line_spacing,
                )
            else:
                placeholder = (
                    opts.empty_placeholder_text if opts.show_empty_placeholder else ""
                )
                page_texts = [placeholder]

            sub_total = len(page_texts)
            if orig_clicks > 0:
                animated_slides += 1
                total_clicks += orig_clicks

            for sub_idx, chunk_text in enumerate(page_texts, start=1):
                # 单页提词保留全部动画；多页提词时前 sub_total-1 次翻页已消耗对应点击，剩余放末页
                if not opts.sync_animations:
                    slide_clicks = 0
                elif sub_total == 1:
                    slide_clicks = orig_clicks
                elif sub_idx == sub_total:
                    slide_clicks = max(0, orig_clicks - (sub_total - 1))
                else:
                    slide_clicks = 0

                out_slide = out_prs.slides.add_slide(blank_layout)
                _apply_slide_background(out_slide, bg_color)
                _add_body_text(
                    out_slide,
                    chunk_text,
                    opts.font_pt,
                    is_empty=not has_notes,
                    options=opts,
                    text_color=text_color,
                    muted_color=muted_color,
                )
                _add_corner_badges(
                    out_slide,
                    idx,
                    sub_idx,
                    sub_total,
                    slide_clicks,
                    opts,
                    accent_color,
                )
                if slide_clicks > 0:
                    inject_click_placeholders(out_slide, slide_clicks)

            summaries.append(
                SlideSummary(
                    page_number=idx,
                    has_notes=has_notes,
                    click_count=orig_clicks,
                    font_pt=opts.font_pt,
                    output_pages=sub_total,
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
