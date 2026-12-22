"""单元测试：formatter/docx_engine.py 标题识别、排版、图表居中、三线表、编号与交叉引用。"""

from __future__ import annotations

import io
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PIL import Image

from formatter.config import FormatConfig, TextStyleConfig
from formatter.docx_engine import _detect_heading_level_by_text, analyze_docx_structure, process_docx


def _png_bytes() -> io.BytesIO:
    buf = io.BytesIO()
    Image.new("RGB", (100, 60), color=(40, 120, 200)).save(buf, format="PNG")
    buf.seek(0)
    return buf


def _instrs(doc: Document) -> list[str]:
    return [el.text.strip() for el in doc.element.body.iter(qn("w:instrText")) if el.text]


def test_heading_regex_detection_and_exclusions():
    # Arrange & Act & Assert
    assert _detect_heading_level_by_text("第一章 绪论") == 1
    assert _detect_heading_level_by_text("一、研究背景") == 1
    assert _detect_heading_level_by_text("1. 引言") == 1
    assert _detect_heading_level_by_text("1.1 研究意义") == 2
    assert _detect_heading_level_by_text("（二）实验设计") == 2
    assert _detect_heading_level_by_text("1.1.1 数据采集") == 3

    # 排除普通长句、句末标点、图注/表注
    assert _detect_heading_level_by_text("1. 这是一句以句号结尾的普通话。") is None
    assert _detect_heading_level_by_text("图1 系统架构图") is None
    assert _detect_heading_level_by_text("表2-1 参数对比") is None
    assert _detect_heading_level_by_text("1. " + "很长的句子" * 20) is None


def test_cn_en_font_split_and_theme_cleared(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    p = doc.add_paragraph("测试 Mixed Text 123")
    # 故意添加 theme 属性，验证会被清除
    rPr = p.runs[0]._r.get_or_add_rPr()
    rFonts = parse_xml(
        '<w:rFonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia"/>'
    )
    rPr.insert(0, rFonts)
    doc.save(str(src))

    cfg = FormatConfig(
        body=TextStyleConfig(cn_font="仿宋", en_font="Times New Roman", font_size_pt=12.0),
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )

    # Act
    process_docx(src, dst, cfg)

    # Assert
    out = Document(str(dst))
    out_rFonts = out.paragraphs[0].runs[0]._r.find(f".//{qn('w:rFonts')}")
    assert out_rFonts.get(qn("w:eastAsia")) == "仿宋"
    assert out_rFonts.get(qn("w:ascii")) == "Times New Roman"
    assert out_rFonts.get(qn("w:hAnsi")) == "Times New Roman"
    assert out_rFonts.get(qn("w:asciiTheme")) is None
    assert out_rFonts.get(qn("w:eastAsiaTheme")) is None


def test_body_indent_vs_figure_and_table_indent_cleared(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    doc.add_paragraph("这是一段正文。")
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_img.paragraph_format.first_line_indent = Pt(28)
    p_img.add_run().add_picture(_png_bytes(), width=Cm(4))

    tbl = doc.add_table(rows=2, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl.cell(0, 0).paragraphs[0].text = "表头"
    tbl.cell(0, 0).paragraphs[0].paragraph_format.first_line_indent = Pt(24)
    doc.save(str(src))

    # Act
    stats = process_docx(src, dst, FormatConfig(convert_to_mathtype=False, update_fields_via_word=False))

    # Assert
    out = Document(str(dst))
    assert stats.figures_centered == 1
    assert stats.tables_formatted == 1
    body_ind = out.paragraphs[0]._p.find(f".//{qn('w:ind')}")
    assert body_ind.get(qn("w:firstLineChars")) == "200"

    img_p = out.paragraphs[1]
    assert img_p.alignment == WD_ALIGN_PARAGRAPH.CENTER
    img_ind = img_p._p.find(f".//{qn('w:ind')}")
    assert img_ind.get(qn("w:firstLine")) == "0"
    assert img_ind.get(qn("w:firstLineChars")) == "0"

    assert out.tables[0].alignment == WD_TABLE_ALIGNMENT.CENTER
    cell_ind = out.tables[0].cell(0, 0).paragraphs[0]._p.find(f".//{qn('w:ind')}")
    assert cell_ind.get(qn("w:firstLine")) == "0"


def test_three_line_table_borders_and_bold_header(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "列A"
    tbl.cell(1, 0).text = "值1"
    doc.save(str(src))

    # Act
    process_docx(src, dst, FormatConfig(three_line_table=True, convert_to_mathtype=False))

    # Assert
    out = Document(str(dst))
    tbl_borders = out.tables[0]._tbl.tblPr.find(qn("w:tblBorders"))
    assert tbl_borders.find(qn("w:top")).get(qn("w:sz")) == "12"
    assert tbl_borders.find(qn("w:bottom")).get(qn("w:sz")) == "12"
    assert tbl_borders.find(qn("w:insideV")).get(qn("w:val")) == "none"
    header_tc_borders = out.tables[0].cell(0, 0)._tc.tcPr.find(qn("w:tcBorders"))
    assert header_tc_borders.find(qn("w:bottom")).get(qn("w:sz")) == "6"
    # 表头加粗
    assert out.tables[0].cell(0, 0).paragraphs[0].runs[0]._r.find(f".//{qn('w:b')}") is not None


def test_caption_continuous_and_chapter_numbering(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    doc = Document()
    doc.add_paragraph("1. 第一章")
    doc.add_paragraph("图1 架构图")
    doc.add_paragraph("2. 第二章")
    doc.add_paragraph("表1 参数表")
    doc.save(str(src))

    # Act - continuous
    dst_cont = tmp_path / "cont.docx"
    process_docx(src, dst_cont, FormatConfig(numbering_mode="continuous", convert_to_mathtype=False))
    cont_instrs = _instrs(Document(str(dst_cont)))

    # Act - chapter
    dst_chap = tmp_path / "chap.docx"
    process_docx(src, dst_chap, FormatConfig(numbering_mode="chapter", convert_to_mathtype=False))
    chap_instrs = _instrs(Document(str(dst_chap)))

    # Assert
    assert r"SEQ Figure \* ARABIC" in cont_instrs
    assert r"SEQ Table \* ARABIC" in cont_instrs
    assert not any("STYLEREF" in s for s in cont_instrs)

    # 手打章节号“1. 第一章”“2. 第二章”直接写入“1-”“2-”+ SEQ \s 1，避免 STYLEREF 读空出现“图-1”
    chap_doc = Document(str(dst_chap))
    assert "图 1-1" in chap_doc.paragraphs[1].text
    assert "表 2-1" in chap_doc.paragraphs[3].text
    assert r"SEQ Figure \* ARABIC \s 1" in chap_instrs
    assert r"SEQ Table \* ARABIC \s 1" in chap_instrs
    # 图注和表注已套用原生 Caption 样式（不再是 Normal/正文）
    assert chap_doc.paragraphs[1].style.name.lower() in ("caption", "题注")
    assert chap_doc.paragraphs[3].style.name.lower() in ("caption", "题注")


def test_add_missing_captions_only_when_absent(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    # 第一张图有题注，第二张图无题注
    p1 = doc.add_paragraph()
    p1.add_run().add_picture(_png_bytes(), width=Cm(3))
    doc.add_paragraph("图1 已有图注")

    p2 = doc.add_paragraph()
    p2.add_run().add_picture(_png_bytes(), width=Cm(3))

    # 无题注表格
    tbl = doc.add_table(rows=1, cols=1)
    tbl.cell(0, 0).text = "数据"
    doc.save(str(src))

    # Act
    stats = process_docx(
        src, dst, FormatConfig(add_missing_captions=True, convert_to_mathtype=False)
    )

    # Assert
    assert stats.missing_captions_added == 2
    assert stats.fig_captions_numbered == 2
    assert stats.tbl_captions_numbered == 1


def test_display_equation_tab_stops_and_right_numbering(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    doc.add_paragraph("1. 理论推导")
    doc.add_paragraph("$$a^2 + b^2 = c^2$$ (1)")
    doc.save(str(src))

    # Act
    stats = process_docx(
        src,
        dst,
        FormatConfig(numbering_mode="chapter", auto_number_equations=True, convert_to_mathtype=False),
    )

    # Assert
    assert stats.equations_numbered == 1
    out = Document(str(dst))
    eq_p = out.paragraphs[1]
    tabs = eq_p._p.find(f".//{qn('w:tabs')}")
    assert tabs is not None
    tab_vals = [t.get(qn("w:val")) for t in tabs.findall(qn("w:tab"))]
    assert tab_vals == ["center", "right"]
    instrs = _instrs(out)
    assert "(1-1)" in eq_p.text
    assert r"SEQ Equation \* ARABIC \s 1" in instrs


def test_cross_ref_exact_mode_and_unmatched_warning(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    doc.add_paragraph("如图1所示，另见图88。")
    doc.add_paragraph("图1 示例图")
    doc.save(str(src))

    # Act
    stats = process_docx(
        src, dst, FormatConfig(cross_ref_mode="exact_ref", convert_to_mathtype=False)
    )

    # Assert
    assert stats.cross_refs_replaced == 1
    assert any("图88" in w for w in stats.warnings)
    out = Document(str(dst))
    assert r"REF _RefFig_1 \h" in _instrs(out)
    assert "见图88" in out.paragraphs[0].text


def test_cross_ref_relative_position_above_and_below(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    doc.add_paragraph("先看如图1和见表1。")
    doc.add_paragraph("图1 示意图")
    doc.add_paragraph("表1 数据表")
    doc.add_paragraph("回头再看如图1和表1。")
    doc.save(str(src))

    # Act
    stats = process_docx(
        src, dst, FormatConfig(cross_ref_mode="relative_pos", convert_to_mathtype=False)
    )

    # Assert
    assert stats.cross_refs_relative == 4
    out = Document(str(dst))
    assert out.paragraphs[0].text == "先看如下图和见下表。"
    assert out.paragraphs[3].text == "回头再看如上图和上表。"


def test_cross_ref_hybrid_fallback_mode(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    doc.add_paragraph("有效引用如图1，错号引用见图9。")
    doc.add_paragraph("图1 唯一图片")
    doc.save(str(src))

    # Act
    stats = process_docx(
        src, dst, FormatConfig(cross_ref_mode="hybrid_fallback", convert_to_mathtype=False)
    )

    # Assert
    assert stats.cross_refs_replaced == 1
    assert stats.cross_refs_relative == 1
    assert any("图9" in w for w in stats.warnings)
    out = Document(str(dst))
    assert r"REF _RefFig_1 \h" in _instrs(out)
    assert "见下图" in out.paragraphs[0].text


def test_cross_ref_split_across_multiple_runs(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    dst = tmp_path / "out.docx"
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("如")
    p.add_run("图")
    p.add_run("1")
    p.add_run("所示")
    doc.add_paragraph("图1 拆分测试图")
    doc.save(str(src))

    # Act
    stats = process_docx(
        src, dst, FormatConfig(cross_ref_mode="exact_ref", convert_to_mathtype=False)
    )

    # Assert
    assert stats.cross_refs_replaced == 1
    assert r"REF _RefFig_1 \h" in _instrs(Document(str(dst)))


def test_inline_omml_conversion_toggle(tmp_path: Path):
    # Arrange
    src = tmp_path / "in.docx"
    doc = Document()
    p = doc.add_paragraph("能量满足")
    p._p.append(
        parse_xml(
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            "<m:r><m:t>E=mc</m:t></m:r></m:oMath>"
        )
    )
    doc.save(str(src))

    # Act - convert_to_mathtype=True -> OMML 转为 $LaTeX$
    dst_on = tmp_path / "on.docx"
    process_docx(src, dst_on, FormatConfig(convert_to_mathtype=True, convert_omml_equations=True))

    # Act - convert_to_mathtype=False -> 保留原 OMML
    dst_off = tmp_path / "off.docx"
    process_docx(src, dst_off, FormatConfig(convert_to_mathtype=False))

    # Assert
    out_on = Document(str(dst_on))
    assert "$E=mc$" in out_on.paragraphs[0].text

    out_off = Document(str(dst_off))
    m_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    assert out_off.paragraphs[0]._p.find(f".//{{{m_ns}}}oMath") is not None


def test_cover_page_and_toc_are_preserved_untouched(tmp_path: Path):
    # Arrange: 构造含封面标题、校徽图片、封面信息表、目录页，随后才是正文第一章与正文表格
    src = tmp_path / "thesis_with_cover.docx"
    dst = tmp_path / "thesis_out.docx"
    doc = Document()

    # 封面标题（故意右对齐 + 26pt，验证不被改成正文样式）
    p_cover = doc.add_paragraph("硕士学位论文封面标题")
    p_cover.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_cover.runs[0].font.size = Pt(26)

    # 封面校徽图片（故意左对齐，验证不被居中也不被补占位题注）
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_logo.add_run().add_picture(_png_bytes(), width=Cm(2))

    # 封面信息表（故意左对齐，验证不被改为三线表、不被居中）
    cover_tbl = doc.add_table(rows=2, cols=2)
    cover_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    cover_tbl.cell(0, 0).text = "姓名"
    cover_tbl.cell(0, 1).text = "张三"
    cover_tbl.cell(1, 0).text = "学号"
    cover_tbl.cell(1, 1).text = "20260001"

    # 目录页
    p_toc_title = doc.add_paragraph("目 录")
    p_toc_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_toc_entry = doc.add_paragraph("第一章 绪论 ............ 1")
    p_toc_entry.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 正文从这里开始
    doc.add_paragraph("第一章 绪论")
    doc.add_paragraph("正文第一段内容，见表1。")
    doc.add_paragraph("表1 正文实验数据")
    body_tbl = doc.add_table(rows=2, cols=2)
    body_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    body_tbl.cell(0, 0).text = "指标"
    body_tbl.cell(1, 0).text = "99.1%"
    doc.save(str(src))

    cfg = FormatConfig(
        skip_cover_and_toc=True,
        three_line_table=True,
        add_missing_captions=True,
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )

    # Act
    stats = process_docx(src, dst, cfg)

    # Assert
    out = Document(str(dst))
    assert stats.front_blocks_skipped == 5  # 封面标题 + 校徽 + 封面表 + 目录标题 + 目录项
    assert stats.missing_captions_added == 0  # 封面校徽和封面表不得被补题注
    assert stats.tables_formatted == 1  # 仅处理正文表，不动封面表

    # 封面标题保持原样（右对齐、26pt）
    assert out.paragraphs[0].alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert out.paragraphs[0].runs[0].font.size == Pt(26)
    # 封面校徽保持左对齐
    assert out.paragraphs[1].alignment == WD_ALIGN_PARAGRAPH.LEFT
    # 封面表格保持左对齐且未被改为三线表
    assert out.tables[0].alignment == WD_TABLE_ALIGNMENT.LEFT
    assert out.tables[0]._tbl.tblPr.find(qn("w:tblBorders")) is None
    # 目录保持原样左对齐
    assert out.paragraphs[2].alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert out.paragraphs[3].alignment == WD_ALIGN_PARAGRAPH.LEFT

    # 正文表格已被居中并转为三线表
    assert out.tables[1].alignment == WD_TABLE_ALIGNMENT.CENTER
    assert out.tables[1]._tbl.tblPr.find(qn("w:tblBorders")) is not None


def test_running_twice_is_idempotent_no_nested_ref_fields(tmp_path: Path):
    # Arrange: 连续对同一文档刷两次格式，验证不会出现重复编号或嵌套 REF 域
    src = tmp_path / "doc.docx"
    pass1 = tmp_path / "pass1.docx"
    pass2 = tmp_path / "pass2.docx"
    doc = Document()
    doc.add_paragraph("1. 引言")
    doc.add_paragraph("如图1和表1以及式(1)所示。")
    doc.add_paragraph("图1 测试图")
    doc.add_paragraph("表1 测试表")
    doc.add_paragraph("$$a+b=c$$ (1)")
    doc.save(str(src))

    cfg = FormatConfig(convert_to_mathtype=False, update_fields_via_word=False)

    # Act
    process_docx(src, pass1, cfg)
    process_docx(pass1, pass2, cfg)

    # Assert: 第二次重刷后 REF 域数量保持与第一次完全一致，不发生嵌套
    instrs1 = _instrs(Document(str(pass1)))
    instrs2 = _instrs(Document(str(pass2)))
    assert instrs1 == instrs2
    assert instrs2.count(r"REF _RefFig_1 \h") == 1
    assert instrs2.count(r"REF _RefTbl_1 \h") == 1
    assert instrs2.count(r"REF _RefEq_1 \h") == 1


def test_visual_heading_detection_unnumbered_doc(tmp_path: Path):
    # Arrange: 没有任何 Word 标题样式也没有任何编号的文档，靠大字号和整行加粗区分
    src = tmp_path / "unnumbered.docx"
    dst = tmp_path / "unnumbered_out.docx"
    doc = Document()

    p_h1 = doc.add_paragraph()
    r1 = p_h1.add_run("研究背景与意义")
    r1.font.size = Pt(18)

    p_h2 = doc.add_paragraph()
    r2 = p_h2.add_run("关键技术路线")
    r2.font.size = Pt(12)
    r2.bold = True

    p_b1 = doc.add_paragraph()
    rb1 = p_b1.add_run("这是一段很长的正文内容，用于确立全文的基准字号为小四号十二磅。" * 3)
    rb1.font.size = Pt(12)

    # 句末带句号的加粗短句不应被误判为标题
    p_b2 = doc.add_paragraph()
    rb2 = p_b2.add_run("这是一个加粗的普通结论句。")
    rb2.font.size = Pt(12)
    rb2.bold = True

    doc.save(str(src))

    cfg = FormatConfig(
        detect_headings_by_visual=True,
        skip_cover_and_toc=False,
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )

    # Act
    analysis = analyze_docx_structure(src, cfg)
    stats = process_docx(src, dst, cfg)

    # Assert
    assert [it.role for it in analysis] == ["h1", "h2", "body", "body"]
    assert "视觉-大字号" in analysis[0].reason
    assert analysis[1].reason == "视觉-整行加粗"
    assert stats.headings_promoted == 2

    out = Document(str(dst))
    assert out.paragraphs[0].style.name.lower() in ("heading 1", "标题 1")
    assert out.paragraphs[1].style.name.lower() in ("heading 2", "标题 2")
    assert out.paragraphs[3].style.name.lower() not in ("heading 1", "heading 2", "heading 3")


def test_paragraph_overrides_promote_demote_and_override_cover(tmp_path: Path):
    # Arrange
    src = tmp_path / "ov.docx"
    dst = tmp_path / "ov_out.docx"
    doc = Document()
    doc.add_paragraph("前置摘要")  # 0: 默认会被封面保护跳过，手动改为 body
    doc.add_paragraph("1. 第一章")  # 1: 自动 H1，手动降级为 body
    doc.add_paragraph("未编号的重要章节")  # 2: 普通正文，手动提升为 h1
    doc.add_paragraph("保持原样的特殊段落")  # 3: 手动设为 skip
    doc.paragraphs[3].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.save(str(src))

    cfg = FormatConfig(
        skip_cover_and_toc=True,
        detect_headings_by_visual=False,
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )
    overrides = {0: "body", 1: "body", 2: "h1", 3: "skip"}

    # Act
    stats = process_docx(src, dst, cfg, paragraph_overrides=overrides)

    # Assert
    out = Document(str(dst))
    assert stats.headings_promoted == 1
    assert out.paragraphs[0].style.name.lower() not in ("heading 1", "heading 2")
    assert out.paragraphs[1].style.name.lower() not in ("heading 1", "heading 2")
    assert out.paragraphs[2].style.name.lower() in ("heading 1", "标题 1")
    # 第 3 段被手动 skip，原右对齐完好保留
    assert out.paragraphs[3].alignment == WD_ALIGN_PARAGRAPH.RIGHT


def test_en_dash_and_fullwidth_dash_captions_and_refs(tmp_path: Path):
    # Arrange: 题注含 en-dash(–) 和全角连字符(－)，正文用普通 ASCII(-) 引用
    src = tmp_path / "dash.docx"
    dst = tmp_path / "dash_out.docx"
    doc = Document()
    doc.add_paragraph("实验配置见表5-4，混淆矩阵如图7-2所示。")
    doc.add_paragraph("表 5－4 运算配置")
    doc.add_paragraph("图 7–2 混淆矩阵")
    doc.save(str(src))

    cfg = FormatConfig(
        cross_ref_mode="exact_ref",
        skip_cover_and_toc=False,
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )

    # Act
    stats = process_docx(src, dst, cfg)

    # Assert
    assert stats.warnings == []
    assert stats.fig_captions_numbered == 1
    assert stats.tbl_captions_numbered == 1
    assert stats.cross_refs_replaced == 2


def test_numpr_multilevel_list_and_custom_heading_rules(tmp_path: Path):
    # Arrange
    src = tmp_path / "numpr_custom.docx"
    dst = tmp_path / "numpr_custom_out.docx"
    doc = Document()

    # Word 自动编号 L1 (ilvl=0) 与 L2 (ilvl=1)
    p1 = doc.add_paragraph("系统总体设计")
    p1._p.get_or_add_pPr().append(
        parse_xml(
            '<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
        )
    )
    p2 = doc.add_paragraph("核心模块划分")
    p2._p.get_or_add_pPr().append(
        parse_xml(
            '<w:numPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>'
        )
    )
    # 自定义正则匹配二级标题
    doc.add_paragraph("（1）数据集说明")
    # 内置无编号学术一级标题词
    doc.add_paragraph("参考文献")
    doc.add_paragraph("致谢")
    doc.save(str(src))

    cfg = FormatConfig(
        detect_headings_by_numpr=True,
        detect_headings_by_visual=False,
        custom_heading_regex=r"2:^（\d+）\s*\S+",
        skip_cover_and_toc=False,
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )

    # Act
    analysis = analyze_docx_structure(src, cfg)
    stats = process_docx(src, dst, cfg)

    # Assert
    assert [it.role for it in analysis] == ["h1", "h2", "h2", "h1", "h1"]
    assert "Word自动编号" in analysis[0].reason
    assert analysis[2].reason == "自定义正则"
    assert "自定义词" in analysis[3].reason
    assert stats.headings_promoted == 5


def test_plain_text_equation_detection_and_image_single_spacing(tmp_path: Path):
    # Arrange: 复现用户真实截图里的纯文本公式 + 带固定行距正文环境下的图片段落
    src = tmp_path / "plain_eq.docx"
    dst = tmp_path / "plain_eq_out.docx"
    doc = Document()
    doc.add_paragraph("5. 目标识别模型")
    doc.add_paragraph("L_total=0.5·L_BCE(s,t_norm)+7.5·L_CIoU(b_pred,b_gt)+1.5·L_DFL(P_dist,y_ltrb)")
    p_img = doc.add_paragraph()
    p_img.paragraph_format.line_spacing_rule = 4  # WD_LINE_SPACING.EXACTLY
    p_img.paragraph_format.line_spacing = Pt(20)
    p_img.add_run().add_picture(_png_bytes(), width=Cm(5))
    doc.add_paragraph("图5-1 损失函数结构图")
    doc.save(str(src))

    cfg = FormatConfig(
        numbering_mode="chapter",
        convert_to_mathtype=True,
        convert_plain_text_equations=True,
        auto_number_equations=True,
        update_fields_via_word=False,
    )

    # Act
    stats = process_docx(src, dst, cfg)

    # Assert
    assert stats.equations_numbered == 1
    assert stats.figures_centered == 1
    out = Document(str(dst))
    # 纯文本公式被规范为 LaTeX（因较长自动拆为两行 array）并带章节右编号 (5-1)
    eq_text = out.paragraphs[1].text
    assert r"\begin{array}{l}" in eq_text
    assert r"L_{total}=0.5\cdot L_{BCE}(s,t_{norm})" in eq_text
    assert r"\\ \quad +7.5\cdot L_{CIoU}(b_{pred},b_{gt})+1.5\cdot L_{DFL}(P_{dist},y_{ltrb})" in eq_text or r"\\ \quad +1.5\cdot L_{DFL}(P_{dist},y_{ltrb})" in eq_text
    assert "(5-1)" in eq_text
    # 图片段落强制切回单倍行距且居中
    from docx.enum.text import WD_LINE_SPACING

    assert out.paragraphs[2].alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert out.paragraphs[2].paragraph_format.line_spacing_rule == WD_LINE_SPACING.SINGLE
    # 图注显示“图 5-1”而非“图-1”，且样式为 Caption
    assert "图 5-1" in out.paragraphs[3].text
    assert out.paragraphs[3].style.name.lower() in ("caption", "题注")


def test_quick_styles_three_line_white_header_and_inline_eq_at_least(tmp_path: Path):
    # Arrange
    from docx.enum.text import WD_LINE_SPACING
    from docx.shared import RGBColor

    src = tmp_path / "styles_and_eq.docx"
    dst = tmp_path / "styles_and_eq_out.docx"
    doc = Document()

    # 普通正文（无公式）
    doc.add_paragraph("这是不含公式的普通正文段落。")
    # 含行内公式的正文
    doc.add_paragraph("这是含行内公式 $E=mc^2$ 的正文段落。")

    # 图片段落
    p_img = doc.add_paragraph()
    p_img.add_run().add_picture(_png_bytes(), width=Cm(4))
    doc.add_paragraph("图1 示例图")

    # 原蓝底白字表头的表格
    tbl = doc.add_table(rows=2, cols=2)
    r_hdr = tbl.cell(0, 0).paragraphs[0].add_run("白色表头")
    r_hdr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    tbl.cell(1, 0).text = "数据"
    doc.save(str(src))

    cfg = FormatConfig(
        body=TextStyleConfig(line_spacing_mode="exact", line_spacing_value=20.0, first_line_indent_chars=2.0),
        three_line_table=True,
        fix_equation_baseline=True,
        skip_cover_and_toc=False,
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )

    # Act
    process_docx(src, dst, cfg)

    # Assert
    out = Document(str(dst))
    # 1) 无公式正文保持固定值 20pt；含行内公式正文自动转为最小值 20pt
    assert out.paragraphs[0].paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY
    assert out.paragraphs[1].paragraph_format.line_spacing_rule == WD_LINE_SPACING.AT_LEAST
    assert out.paragraphs[1].paragraph_format.line_spacing == Pt(20.0)

    # 2) 图片/题注/表格文字分别绑定到对应专用样式且含 qFormat 置顶标记
    assert out.paragraphs[2].style.name == "图片"
    assert out.paragraphs[2].style._element.find(qn("w:qFormat")) is not None
    assert out.paragraphs[3].style.name.lower() in ("题注", "caption")
    assert out.tables[0].cell(0, 0).paragraphs[0].style.name == "表格文字"

    # 3) 三线表原白色表头文字已强制重置为黑色 #000000
    hdr_color = out.tables[0].cell(0, 0).paragraphs[0].runs[0]._r.find(f".//{qn('w:color')}")
    assert hdr_color is not None and hdr_color.get(qn("w:val")) == "000000"


def test_all_formatted_text_forced_black_while_cover_color_preserved(tmp_path: Path):
    # Arrange: 封面蓝色保持不动，正文/标题/图注原有彩色全部强制变黑 #000000
    from docx.shared import RGBColor

    src = tmp_path / "colors.docx"
    dst = tmp_path / "colors_out.docx"
    doc = Document()

    p_cov = doc.add_paragraph()
    rc = p_cov.add_run("蓝色封面标题")
    rc.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    p_h1 = doc.add_paragraph()
    rh = p_h1.add_run("1. 彩色一级标题")
    rh.font.color.rgb = RGBColor(0x2F, 0x54, 0x96)

    p_body = doc.add_paragraph()
    rb = p_body.add_run("红色粘贴正文。")
    rb.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)

    p_cap = doc.add_paragraph()
    rf = p_cap.add_run("图1 灰色图注")
    rf.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    doc.save(str(src))

    # Act
    process_docx(
        src, dst, FormatConfig(skip_cover_and_toc=True, convert_to_mathtype=False, update_fields_via_word=False)
    )

    # Assert
    out = Document(str(dst))
    # 封面保留原蓝色
    cov_c = out.paragraphs[0].runs[0]._r.find(f".//{qn('w:color')}")
    assert cov_c.get(qn("w:val")) == "1F4E79"
    # 一级标题、正文、图注全部统一黑色
    for idx in (1, 2, 3):
        c = out.paragraphs[idx].runs[0]._r.find(f".//{qn('w:color')}")
        assert c is not None and c.get(qn("w:val")) == "000000"


def test_inline_plain_text_equations_wrapped_and_at_least_spacing(tmp_path: Path):
    # Arrange: 直接使用用户截图里的真实句子，同时放入 F-35 / PNG / dataset_yolo.mat 验证不误伤
    from docx.enum.text import WD_LINE_SPACING

    src = tmp_path / "inline_plain.docx"
    dst = tmp_path / "inline_plain_out.docx"
    doc = Document()
    doc.add_paragraph(
        "其中 T_k(·)表示平移坐标(r_k,c_k)构成的变换算子，满足欧氏距离‖p_i-p_j‖_2≥12.0m（48像素）。"
    )
    doc.add_paragraph(
        "执行归一化 A_norm=|C_n|/(max(|C_n|)+ε)写出 PNG 图像，F-35 与 F35_centered.mat 及 y_n∈{0,1}。"
    )
    doc.save(str(src))

    cfg = FormatConfig(
        body=TextStyleConfig(line_spacing_mode="exact", line_spacing_value=20.0, first_line_indent_chars=2.0),
        convert_to_mathtype=True,
        convert_plain_text_equations=True,
        fix_equation_baseline=True,
        skip_cover_and_toc=False,
        update_fields_via_word=False,
    )

    # Act
    process_docx(src, dst, cfg)

    # Assert
    out = Document(str(dst))
    t0 = out.paragraphs[0].text
    t1 = out.paragraphs[1].text

    assert r"$T_k(\cdot )$" in t0
    assert r"$(r_k,c_k)$" in t0
    assert r"$\|p_i-p_j\|_2\ge 12.0m$" in t0
    assert r"$A_{norm}=|C_n|/(max(|C_n|)+\epsilon )$" in t1
    assert r"$y_n\in \{0,1\}$" in t1

    # 普通英文缩写/型号/文件名不得被误包成公式
    assert "$PNG$" not in t1 and "PNG" in t1
    assert "$F-35$" not in t1 and "F-35" in t1
    assert "$F35_centered.mat$" not in t1 and "F35_centered.mat" in t1

    # 两段都因含行内公式自动从固定值 20pt 切换为最小值 20pt
    assert out.paragraphs[0].paragraph_format.line_spacing_rule == WD_LINE_SPACING.AT_LEAST
    assert out.paragraphs[1].paragraph_format.line_spacing_rule == WD_LINE_SPACING.AT_LEAST








