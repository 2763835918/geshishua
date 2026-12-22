"""单元测试：formatter/template_reader.py 从 .docx / .dotx 模板读取字体与段落格式。"""

from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from formatter.config import FormatConfig
from formatter.template_reader import extract_styles_from_template


def _set_run_fonts(run, cn: str, en: str, size_pt: float, bold: bool = False, italic: bool = False) -> None:
    run.font.name = en
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:eastAsia"), cn)
    rfonts.set(qn("w:ascii"), en)
    rfonts.set(qn("w:hAnsi"), en)


def _set_first_line_chars(para, chars: float) -> None:
    ppr = para._p.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:firstLineChars"), str(int(round(chars * 100))))


def _convert_docx_to_dotx(src_docx: Path, dst_dotx: Path) -> None:
    """将 .docx 转为标准 Word .dotx（替换主文档 Content-Type 为 template.main+xml）。"""
    doc_ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    tpl_ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
    with zipfile.ZipFile(src_docx, "r") as zin, zipfile.ZipFile(dst_dotx, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.decode("utf-8").replace(doc_ct, tpl_ct).encode("utf-8")
            zout.writestr(item, data)


def test_extract_from_formatted_docx_paragraphs_and_table(tmp_path: Path):
    # Arrange: 构造包含实际排版段落与表格的参考文档
    tpl = tmp_path / "sample_gov.docx"
    doc = Document()

    p1 = doc.add_paragraph(style="Heading 1")
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p1.paragraph_format.line_spacing = Pt(28)
    p1.paragraph_format.space_before = Pt(10)
    p1.paragraph_format.space_after = Pt(6)
    _set_run_fonts(p1.add_run("1 绪论"), "方正小标宋简体", "Times New Roman", 18.0, bold=False)

    p2 = doc.add_paragraph(style="Heading 2")
    p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p2.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p2.paragraph_format.line_spacing = Pt(28)
    _set_run_fonts(p2.add_run("1.1 研究背景"), "楷体_GB2312", "Times New Roman", 16.0, bold=False)

    p3 = doc.add_paragraph(style="Heading 3")
    p3.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p3.paragraph_format.line_spacing = 1.5
    _set_run_fonts(p3.add_run("1.1.1 核心问题"), "仿宋_GB2312", "Times New Roman", 16.0, bold=True)

    pb = doc.add_paragraph()
    pb.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pb.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pb.paragraph_format.line_spacing = Pt(28)
    _set_first_line_chars(pb, 2.0)
    _set_run_fonts(pb.add_run("这是公文标准正文段落，采用仿宋三号字与固定二十八磅行距。"), "仿宋_GB2312", "Arial", 16.0, bold=False)

    pc = doc.add_paragraph()
    pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc.paragraph_format.line_spacing = 1.25
    _set_run_fonts(pc.add_run("表 1 实验参数表"), "黑体", "Times New Roman", 10.5, bold=True)

    tbl = doc.add_table(rows=2, cols=2)
    for c in tbl.rows[0].cells:
        _set_run_fonts(c.paragraphs[0].add_run("表头"), "黑体", "Times New Roman", 10.5, bold=True)
    for c in tbl.rows[1].cells:
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_run_fonts(c.paragraphs[0].add_run("数据值"), "仿宋_GB2312", "Calibri", 10.5, bold=False)

    doc.save(str(tpl))

    # Act
    res = extract_styles_from_template(tpl)

    # Assert
    assert res.styles["heading1"].cn_font == "方正小标宋简体"
    assert res.styles["heading1"].font_size_pt == 18.0
    assert res.styles["heading1"].alignment == "center"
    assert res.styles["heading1"].line_spacing_mode == "exact"
    assert res.styles["heading1"].line_spacing_value == 28.0
    assert res.styles["heading1"].space_before_pt == 10.0

    assert res.styles["heading2"].cn_font == "楷体_GB2312"
    assert res.styles["heading2"].font_size_pt == 16.0

    assert res.styles["heading3"].cn_font == "仿宋_GB2312"
    assert res.styles["heading3"].bold is True
    assert res.styles["heading3"].line_spacing_mode == "multiple"
    assert res.styles["heading3"].line_spacing_value == 1.5

    assert res.styles["body"].cn_font == "仿宋_GB2312"
    assert res.styles["body"].en_font == "Arial"
    assert res.styles["body"].font_size_pt == 16.0
    assert res.styles["body"].alignment == "justify"
    assert res.styles["body"].first_line_indent_chars == 2.0
    assert res.styles["body"].line_spacing_mode == "exact"
    assert res.styles["body"].line_spacing_value == 28.0

    assert res.styles["caption"].cn_font == "黑体"
    assert res.styles["caption"].font_size_pt == 10.5
    assert res.styles["caption"].bold is True

    assert res.styles["table_text"].cn_font == "仿宋_GB2312"
    assert res.styles["table_text"].en_font == "Calibri"
    assert res.styles["table_text"].font_size_pt == 10.5
    assert res.styles["table_text"].bold is False
    assert "实际内容" in res.sources["body"]
    assert len(res.summary_lines()) >= 7


def test_extract_from_empty_dotx_styles_xml_fallback(tmp_path: Path):
    # Arrange: 构造空白 .dotx 模板，仅在 styles.xml 中定义 Heading 1 与 Normal
    tmp_docx = tmp_path / "base.docx"
    dotx = tmp_path / "university_template.dotx"
    doc = Document()

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    normal.paragraph_format.line_spacing = Pt(20)
    rpr_n = normal._element.get_or_add_rPr()
    rf_n = OxmlElement("w:rFonts")
    rf_n.set(qn("w:eastAsia"), "宋体")
    rf_n.set(qn("w:ascii"), "Times New Roman")
    rpr_n.append(rf_n)

    h1 = doc.styles["Heading 1"]
    h1.font.name = "Arial"
    h1.font.size = Pt(16)
    h1.font.bold = True
    rpr_h1 = h1._element.get_or_add_rPr()
    rf_h1 = OxmlElement("w:rFonts")
    rf_h1.set(qn("w:eastAsia"), "黑体")
    rf_h1.set(qn("w:ascii"), "Arial")
    rpr_h1.append(rf_h1)

    doc.save(str(tmp_docx))
    _convert_docx_to_dotx(tmp_docx, dotx)

    # Act
    res = extract_styles_from_template(dotx, base_config=FormatConfig())

    # Assert: .dotx 正常打开，并通过 styles.xml 回退提取到样式
    assert res.styles["heading1"].cn_font == "黑体"
    assert res.styles["heading1"].en_font == "Arial"
    assert res.styles["heading1"].font_size_pt == 16.0
    assert res.styles["heading1"].bold is True
    assert "样式定义" in res.sources["heading1"]

    assert res.styles["body"].cn_font == "宋体"
    assert res.styles["body"].font_size_pt == 12.0
    assert res.styles["body"].line_spacing_mode == "exact"
    assert res.styles["body"].line_spacing_value == 20.0
    assert "样式定义" in res.sources["body"]
