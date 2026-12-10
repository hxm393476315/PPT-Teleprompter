"""提词 PPT 转换引擎与本地 HTTP 接口测试。"""

from __future__ import annotations

import base64
import io
import json
import threading
import zipfile
from http.server import ThreadingHTTPServer
from pathlib import Path
from urllib import request

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Cm, Inches, Pt

from app import TeleprompterHandler
from core.converter import (
    ConversionOptions,
    convert_file,
    count_click_effects,
    inject_click_placeholders,
    paginate_notes_text,
)


def _create_sample_pptx(path: Path) -> Path:
    """构造测试用演讲者 PPT：含短备注、超长备注、空备注以及单击动画。"""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # 第 1 页：中英混排短备注（含多余空行）+ 3 次单击动画
    s1 = prs.slides.add_slide(blank)
    s1.notes_slide.notes_text_frame.text = "大家好，欢迎来到 2026 AI 发布会。\n\n请大家看大屏幕。"
    inject_click_placeholders(s1, 3)

    # 第 2 页：无备注 + 1 次单击动画
    s2 = prs.slides.add_slide(blank)
    inject_click_placeholders(s2, 1)

    # 第 3 页：超长备注 + 1 次单击动画（验证多页拆分时动画放在第 1 分页）
    s3 = prs.slides.add_slide(blank)
    long_text = "\n".join(
        [f"第 {i} 段演讲词：这里是一段比较长的现场提词内容，用于验证 70cm×40cm 大画布下字号自动缩小功能是否能正常生效。" for i in range(1, 16)]
    )
    s3.notes_slide.notes_text_frame.text = long_text
    inject_click_placeholders(s3, 1)

    prs.save(str(path))
    return path


def test_convert_file_preserves_pages_notes_and_click_sync(tmp_path: Path) -> None:
    src = _create_sample_pptx(tmp_path / "speaker.pptx")
    out = tmp_path / "teleprompter.pptx"

    res = convert_file(src, out)

    assert res.total_slides == 3
    assert res.notes_slides == 2
    assert res.animated_slides == 3
    assert res.total_clicks == 5
    assert out.exists()

    out_prs = Presentation(str(out))
    # 第1页(1页)、第2页(1页)、第3页超长备注自动分页(>1页)
    assert res.slides[2].output_pages >= 2
    assert len(out_prs.slides) == 2 + res.slides[2].output_pages
    assert out_prs.slide_width == Cm(70)
    assert out_prs.slide_height == Cm(40)

    # 验证单页动画同步次数与右下角红色角标 P1 / P2
    assert count_click_effects(out_prs.slides[0]) == 3
    assert count_click_effects(out_prs.slides[1]) == 1

    s1_shapes = [sh for sh in out_prs.slides[0].shapes if sh.has_text_frame]
    s1_texts = [sh.text_frame.text for sh in s1_shapes]
    assert any("欢迎来到" in t and "2026 AI" in t for t in s1_texts)
    assert any(t == "第一页" for t in s1_texts)
    assert any(t == "NEXT" for t in s1_texts)

    # 验证左上角汉字页码与右下角 NEXT 的红色 #E93323、思源黑体 CN、80pt、非加粗
    p1_badge = next(sh for sh in s1_shapes if sh.text_frame.text == "第一页")
    p1_run = p1_badge.text_frame.paragraphs[0].runs[0]
    assert p1_run.font.color.rgb == RGBColor(0xE9, 0x33, 0x23)
    assert p1_run.font.name == "思源黑体 CN"
    assert p1_run.font.size == Pt(80)
    assert p1_run.font.bold is False

    next_badge = next(sh for sh in s1_shapes if sh.text_frame.text == "NEXT")
    next_run = next_badge.text_frame.paragraphs[0].runs[0]
    assert next_run.font.color.rgb == RGBColor(0xE9, 0x33, 0x23)
    assert next_run.font.name == "思源黑体 CN"
    assert next_run.font.size == Pt(80)
    assert next_run.font.bold is False

    body_shape = next(sh for sh in s1_shapes if "欢迎来到" in sh.text_frame.text)
    assert len(body_shape.text_frame.paragraphs) == 2
    body_para = body_shape.text_frame.paragraphs[0]
    assert body_para.line_spacing == 1.5
    assert body_para.space_after == Pt(24)
    run_fonts = {r.text: r.font.name for r in body_para.runs}
    assert any(font == "Microsoft YaHei" for txt, font in run_fonts.items() if "欢迎来到" in txt)
    assert any(font == "Ember Modern Display Bold" for txt, font in run_fonts.items() if "2026 AI" in txt)
    assert all(r.font.color.rgb == RGBColor(0xFE, 0xFE, 0x54) for r in body_para.runs)
    assert all(r.font.bold is False for r in body_para.runs)
    assert all(
        r._r.rPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ea").attrib.get("typeface")
        == "Microsoft YaHei"
        for r in body_para.runs
    )

    s2_shapes = [sh for sh in out_prs.slides[1].shapes if sh.has_text_frame]
    s2_texts = [sh.text_frame.text for sh in s2_shapes]
    assert any("（本页无提词）" in t for t in s2_texts)
    assert any(t == "第二页" for t in s2_texts)
    assert any(t == "NEXT" for t in s2_texts)
    empty_shape = next(sh for sh in s2_shapes if "（本页无提词）" in sh.text_frame.text)
    assert all(r.font.color.rgb == RGBColor(0xFE, 0xFE, 0x54) for r in empty_shape.text_frame.paragraphs[0].runs)

    # 验证第 3 页分页后的左上角标格式 第三页1/N ... 第三页N/N，右下角 ↓续 / NEXT，且动画放在第 1 分页
    n_p3 = res.slides[2].output_pages
    for sub in range(1, n_p3 + 1):
        slide = out_prs.slides[1 + sub]
        texts = [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
        assert any(t == f"第三页{sub}/{n_p3}" for t in texts)
        expected_bottom = "NEXT" if sub == n_p3 else "↓续"
        assert any(t == expected_bottom for t in texts)
        assert count_click_effects(slide) == (1 if sub == 1 else 0)
    assert res.slides[0].font_pt == 80
    assert res.slides[2].font_pt == 80


def test_convert_file_disable_sync_and_placeholder(tmp_path: Path) -> None:
    src = _create_sample_pptx(tmp_path / "speaker.pptx")
    out = tmp_path / "teleprompter_plain.pptx"

    opts = ConversionOptions(
        sync_animations=False,
        show_empty_placeholder=False,
        dark_mode=False,
    )
    res = convert_file(src, out, opts)

    assert res.total_clicks == 0
    out_prs = Presentation(str(out))
    assert count_click_effects(out_prs.slides[0]) == 0
    s2_texts = [sh.text_frame.text for sh in out_prs.slides[1].shapes if sh.has_text_frame]
    assert not any("（本页无提词）" in t for t in s2_texts)


def test_paginate_notes_text_splits_long_notes_at_80pt() -> None:
    short_pages = paginate_notes_text("简短开场白")
    long_pages = paginate_notes_text(
        "\n".join(f"第 {i} 段：在 70cm×40cm 画布上保持 80pt 与 1.5 倍行距自动分页。" for i in range(1, 15))
    )
    assert len(short_pages) == 1
    assert len(long_pages) >= 2


def test_paginate_notes_avoids_orphan_punctuation_page() -> None:
    # 1) 刚好排满 1 行(20个汉字)后再加句号，句号不应被挤到第 2 行单独成行
    # 2) 刚好排满 6 行(120个汉字，30.6cm 可用高度下的满页边界)后再加句号，不应为了单个句号另起第 2 页
    exact_line = "现场提词文字排满一整行测试字符宽度边界字"
    text_1_line = exact_line + "。"
    assert len(paginate_notes_text(text_1_line)) == 1

    text_6_lines = (exact_line * 6) + "。"
    pages = paginate_notes_text(text_6_lines)
    assert len(pages) == 1
    assert pages[0].endswith("。")


def test_paginate_notes_keeps_last_sentence_intact() -> None:
    # 构造前两句占约 5.5 行，第三句(包含小数点 3.5)占约 2 行，总计超过 6 行容量
    # 预期：第三句不会从中间断开，而是整句移到第 2 页，且 3.5 不会被误断句
    s1 = "第一句是开场白，今天我们要发布全新一代的智能现场播控与多机位协同提词系统，帮助活动现场控台实现零失误同步翻页。"
    s2 = "第二句介绍核心亮点，系统支持多机位同步切换、超低延迟提词显示以及自动标点避头尾排版，目前版本已经升级到了 3.5 正式版。"
    s3 = "第三句是关键收尾句，如果这一页最后放不下这整句话，就应该把这整句话完整放到下一页继续显示。"
    pages = paginate_notes_text(s1 + s2 + s3)
    assert len(pages) == 2
    assert pages[0].endswith("正式版。")
    assert pages[1] == s3


def test_count_click_effects_detects_video_and_mediacall(tmp_path: Path) -> None:
    from lxml import etree

    prs = Presentation()
    blank = prs.slide_layouts[6]

    # 场景 1：页内有 <a:videoFile> 视频但无 <p:timing>（如 Keynote 导出视频），应识别为 1 次点击
    s_video = prs.slides.add_slide(blank)
    pic_xml = """
    <p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
           xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
      <p:nvPicPr>
        <p:cNvPr id="99" name="Video 1"/>
        <p:cNvPicPr/>
        <p:nvPr><a:videoFile r:link="rId2"/></p:nvPr>
      </p:nvPicPr>
      <p:blipFill><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr/>
    </p:pic>
    """
    s_video._element.xpath('./p:cSld/p:spTree')[0].append(etree.fromstring(pic_xml))
    assert count_click_effects(s_video) == 1

    # 场景 2：主序列含 presetClass="mediacall" 且无 nodeType="clickEffect" 时，也应识别为 1 次点击
    s_media = prs.slides.add_slide(blank)
    timing_xml = """
    <p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
      <p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst>
        <p:seq><p:cTn id="2" nodeType="mainSeq"><p:childTnLst>
          <p:par><p:cTn id="3" presetClass="mediacall">
            <p:stCondLst><p:cond evt="onClick"/></p:stCondLst>
            <p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>
              <p:cTn id="4"/><p:tgtEl><p:spTgt spid="99"/></p:tgtEl>
            </p:cBhvr></p:cmd></p:childTnLst>
          </p:cTn></p:par>
        </p:childTnLst></p:cTn></p:seq>
      </p:childTnLst></p:cTn></p:par></p:tnLst>
    </p:timing>
    """
    s_media._element.append(etree.fromstring(timing_xml))
    assert count_click_effects(s_media) == 1

    # 场景 3：interactiveSeq 内的点击暂停不应计入翻页器主序列点击
    s_interactive = prs.slides.add_slide(blank)
    inter_xml = """
    <p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
      <p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst>
        <p:seq><p:cTn id="2" nodeType="mainSeq"><p:childTnLst>
          <p:par><p:cTn id="5" presetClass="mediacall" nodeType="clickEffect">
            <p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr>
              <p:cTn id="6"/><p:tgtEl><p:spTgt spid="8"/></p:tgtEl>
            </p:cBhvr></p:cmd></p:childTnLst>
          </p:cTn></p:par>
        </p:childTnLst></p:cTn></p:seq>
        <p:seq><p:cTn id="8" nodeType="interactiveSeq"><p:childTnLst>
          <p:par><p:cTn id="11" presetClass="mediacall" nodeType="clickEffect"/></p:par>
        </p:childTnLst></p:cTn></p:seq>
      </p:childTnLst></p:cTn></p:par></p:tnLst>
    </p:timing>
    """
    s_interactive._element.append(etree.fromstring(inter_xml))
    assert count_click_effects(s_interactive) == 1


def test_http_convert_and_zip_download(tmp_path: Path) -> None:
    src = _create_sample_pptx(tmp_path / "deck.pptx")
    b64 = base64.b64encode(src.read_bytes()).decode("ascii")

    server = ThreadingHTTPServer(("127.0.0.1", 0), TeleprompterHandler)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()

    try:
        # 测试首页可访问
        with request.urlopen(f"http://127.0.0.1:{port}/") as resp:
            assert resp.status == 200
            html = resp.read().decode("utf-8")
            assert "控台提词 PPT" in html

        # 测试批量转换接口
        payload = json.dumps(
            {
                "files": [
                    {"name": "deck1.pptx", "data": b64},
                    {"name": "deck2.pptx", "data": b64},
                ],
                "options": {"sync_animations": True},
            }
        ).encode("utf-8")
        req = request.Request(
            f"http://127.0.0.1:{port}/api/convert",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with request.urlopen(req) as resp:
            assert resp.status == 200
            body = json.loads(resp.read().decode("utf-8"))

        results = body["results"]
        assert len(results) == 2
        assert all(r["ok"] for r in results)
        ids = ",".join(r["file_id"] for r in results)

        # 测试单文件下载
        with request.urlopen(f"http://127.0.0.1:{port}{results[0]['download_url']}") as resp:
            assert resp.status == 200
            downloaded_prs = Presentation(io.BytesIO(resp.read()))
            assert len(downloaded_prs.slides) > 3

        # 测试 ZIP 批量下载
        with request.urlopen(f"http://127.0.0.1:{port}/api/download-zip?ids={ids}") as resp:
            assert resp.status == 200
            with zipfile.ZipFile(io.BytesIO(resp.read())) as zf:
                assert set(zf.namelist()) == {"deck1_提词版.pptx", "deck2_提词版.pptx"}
    finally:
        server.shutdown()
        server.server_close()
