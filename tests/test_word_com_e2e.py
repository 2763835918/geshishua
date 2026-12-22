"""E2E 集成测试：真实调用本机 Word COM + MathType（含表格内公式、货币防误伤、按章编号域刷新）。"""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn

from formatter.config import FormatConfig
from formatter.pipeline import format_single_file


def _count_mathtype_ole(doc: Document) -> int:
    o_ns = "urn:schemas-microsoft-com:office:office"
    cnt = 0
    for ole in doc.element.body.iter(f"{{{o_ns}}}OLEObject"):
        prog = (ole.get("ProgID") or "").lower()
        if "equation" in prog or "mathtype" in prog:
            cnt += 1
    return cnt


def test_word_com_mathtype_table_equations_and_currency_preserved(tmp_path: Path):
    # Arrange: 包含行内公式、表格内公式、OMML 公式，以及不应被误伤的价格 $100
    src = tmp_path / "com_sample.docx"
    doc = Document()
    doc.add_paragraph("成本为 $100 元，而能量公式为 $E=mc^2$。")

    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "指标"
    tbl.cell(0, 1).text = "公式"
    tbl.cell(1, 0).text = "均方误差"
    tbl.cell(1, 1).text = r"$\frac{1}{n}\sum_{i=1}^{n} e_i^2$"

    p_omml = doc.add_paragraph()
    p_omml._p.append(
        parse_xml(
            '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            "<m:oMath><m:r><m:t>x+y=z</m:t></m:r></m:oMath>"
            "</m:oMathPara>"
        )
    )
    doc.save(str(src))

    cfg = FormatConfig(
        convert_to_mathtype=True,
        convert_omml_equations=True,
        convert_latex_equations=True,
        auto_number_equations=True,
        update_fields_via_word=True,
    )

    # Act
    res = format_single_file(src, cfg, output_dir=tmp_path)

    # Assert
    assert res.success, res.error_message
    assert res.com_stats.mathtype_available is True
    assert res.com_stats.equations_converted == 3
    assert res.com_stats.fields_updated is True

    out = Document(str(res.output_path))
    assert _count_mathtype_ole(out) == 3
    # 货币文本 $100 必须完好保留
    assert "$100" in out.paragraphs[0].text


def test_word_com_chapter_numbering_and_field_update(tmp_path: Path):
    # Arrange
    src = tmp_path / "chapter_sample.docx"
    doc = Document()
    doc.add_paragraph("1. 第一章")
    doc.add_paragraph("如图1所示，见式(1)。")
    doc.add_paragraph("图1 架构图")
    doc.add_paragraph("$$a+b=c$$ (1)")
    doc.add_paragraph("2. 第二章")
    doc.add_paragraph("见表1。")
    doc.add_paragraph("表1 结果表")
    doc.save(str(src))

    cfg = FormatConfig(
        numbering_mode="chapter",
        cross_ref_mode="exact_ref",
        convert_to_mathtype=True,
        auto_number_equations=True,
        enable_equation_cross_ref=True,
        update_fields_via_word=True,
    )

    # Act
    res = format_single_file(src, cfg, output_dir=tmp_path)

    # Assert
    assert res.success, res.error_message
    assert res.com_stats.fields_updated is True
    out = Document(str(res.output_path))
    instrs = [el.text.strip() for el in out.element.body.iter(qn("w:instrText")) if el.text]
    assert "图 1-1" in out.paragraphs[2].text
    assert "表 2-1" in out.paragraphs[6].text
    assert r"SEQ Figure \* ARABIC \s 1" in instrs
    assert r"SEQ Table \* ARABIC \s 1" in instrs
    assert r"SEQ Equation \* ARABIC \s 1" in instrs
    assert r"REF _RefFig_1 \h" in instrs
    assert r"REF _RefTbl_1 \h" in instrs
    assert r"REF _RefEq_1 \h" in instrs
    assert _count_mathtype_ole(out) == 1


def test_word_com_plain_text_equation_to_mathtype(tmp_path: Path):
    # Arrange: 用真实本机 Word + MathType 实测用户截图里的纯文本公式
    src = tmp_path / "plain_eq_com.docx"
    doc = Document()
    doc.add_paragraph("5. 损失函数")
    doc.add_paragraph("L_total=0.5·L_BCE(s,t_norm)+7.5·L_CIoU(b_pred,b_gt)+1.5·L_DFL(P_dist,y_ltrb)")
    doc.save(str(src))

    cfg = FormatConfig(
        numbering_mode="chapter",
        convert_to_mathtype=True,
        convert_plain_text_equations=True,
        auto_number_equations=True,
        update_fields_via_word=True,
    )

    # Act
    res = format_single_file(src, cfg, output_dir=tmp_path)

    # Assert
    assert res.success, res.error_message
    assert res.com_stats.equations_converted == 1
    out = Document(str(res.output_path))
    assert _count_mathtype_ole(out) == 1
    assert "(5-1)" in out.paragraphs[1].text


def test_word_com_inline_plain_text_equations_to_mathtype(tmp_path: Path):
    # Arrange: 真实本机 Word + MathType 转换截图里的 4 个行内纯文本公式
    src = tmp_path / "inline_plain_com.docx"
    doc = Document()
    doc.add_paragraph(
        "其中 T_k(·)表示平移坐标(r_k,c_k)，满足‖p_i-p_j‖_2≥12.0m，且归一化 A_norm=|C_n|/(max(|C_n|)+ε)写出 PNG。"
    )
    doc.save(str(src))

    cfg = FormatConfig(
        convert_to_mathtype=True,
        convert_plain_text_equations=True,
        fix_equation_baseline=True,
        skip_cover_and_toc=False,
        update_fields_via_word=True,
    )

    # Act
    res = format_single_file(src, cfg, output_dir=tmp_path)

    # Assert
    assert res.success, res.error_message
    assert res.com_stats.equations_converted == 4
    out = Document(str(res.output_path))
    assert _count_mathtype_ole(out) == 4
    assert "PNG" in out.paragraphs[0].text
    assert "$" not in out.paragraphs[0].text


def test_word_com_inline_equation_after_ref_field_no_delete_range_error(tmp_path: Path):
    # Arrange: 段落内同时存在交叉引用域（如图1）和后续行内公式（rc_cor、t=5.5s、x^2），验证不再触发“无法删除范围”
    src = tmp_path / "ref_before_eq.docx"
    doc = Document()
    doc.add_paragraph("1. 测试章")
    doc.add_paragraph("图1 测试图")
    doc.add_paragraph("如图1所示，在时刻 t=5.5s 时，距离变量 rc_cor 满足 $x^2+y^2=1$。")
    doc.save(str(src))

    cfg = FormatConfig(
        convert_to_mathtype=True,
        convert_latex_equations=True,
        convert_plain_text_equations=True,
        enable_cross_ref=True,
        cross_ref_mode="exact_ref",
        update_fields_via_word=True,
    )

    # Act
    res = format_single_file(src, cfg, output_dir=tmp_path)

    # Assert
    assert res.success, res.error_message
    assert res.com_stats.equations_failed == 0, res.com_stats.warnings
    assert res.com_stats.equations_converted == 3
    out = Document(str(res.output_path))
    assert _count_mathtype_ole(out) == 3
    assert "$" not in out.paragraphs[2].text



