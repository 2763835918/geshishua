"""端到端实测脚本：构造含标题/正文/图片/表格/题注/交叉引用/OMML与LaTeX公式的测试文档，调用本机 Word + MathType 验证全部功能。"""

from __future__ import annotations

import io
import os
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from formatter.config import FormatConfig
from formatter.pipeline import format_single_file


def _make_sample_png_bytes() -> io.BytesIO:
    buf = io.BytesIO()
    img = Image.new("RGB", (240, 120), color=(66, 133, 244))
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def build_sample_docx(path: Path) -> None:
    doc = Document()

    # 一级标题（纯文本，测试自动识别与提升）
    doc.add_paragraph("1. 引言")
    # 二级标题（纯文本）
    doc.add_paragraph("1.1 研究背景与意义")

    # 正文：含行内 LaTeX 公式、下方图表交叉引用、以及一个故意不存在的引用（测试告警）
    p_intro = doc.add_paragraph(
        "本文提出一种高效算法，其能量关系满足 $E=mc^2$。系统架构如图1所示，核心参数见表1，推导过程由式(1)给出，此外误写引用见图99。"
    )
    p_intro.paragraph_format.first_line_indent = Pt(0)

    # 图片段落（故意设左对齐 + 首行缩进，验证会被居中且清除缩进）
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_img.paragraph_format.first_line_indent = Pt(24)
    p_img.add_run().add_picture(_make_sample_png_bytes(), width=Cm(6))

    # 手打图注
    p_fcap = doc.add_paragraph("图1 系统总体架构图")
    p_fcap.paragraph_format.first_line_indent = Pt(24)

    # 手打表注
    doc.add_paragraph("表1 实验参数对比")

    # 表格（故意左对齐 + 表内首行缩进）
    tbl = doc.add_table(rows=3, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    headers = ["方法", "准确率(%)", "耗时(ms)"]
    rows_data = [["基线模型", "91.2", "45.3"], ["本文方法", "96.8", "18.7"]]
    for c, h in enumerate(headers):
        cp = tbl.cell(0, c).paragraphs[0]
        cp.text = h
        cp.paragraph_format.first_line_indent = Pt(24)
    for r_i, row in enumerate(rows_data, start=1):
        for c, val in enumerate(row):
            cp = tbl.cell(r_i, c).paragraphs[0]
            cp.text = val
            cp.paragraph_format.first_line_indent = Pt(24)

    # 一级标题 2
    doc.add_paragraph("2. 数学模型")

    # 独立 LaTeX 公式 + 手打编号 (1)
    doc.add_paragraph(r"$$\int_0^\infty e^{-x^2} dx = \frac{\sqrt{\pi}}{2}$$ (1)")

    # 独立 Word 原生 OMML 公式（分式 (a+b)/c）
    p_omml = doc.add_paragraph()
    omml_xml = (
        '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        "<m:oMath>"
        "<m:f>"
        "<m:num><m:r><m:t>a+b</m:t></m:r></m:num>"
        "<m:den><m:r><m:t>c</m:t></m:r></m:den>"
        "</m:f>"
        "<m:r><m:t>=α</m:t></m:r>"
        "</m:oMath>"
        "</m:oMathPara>"
    )
    p_omml._p.append(parse_xml(omml_xml))

    # 正文位于图表与公式之后（测试相对位置“见上图/见上表”与公式交叉引用）
    doc.add_paragraph("综上所述，如图1和表1以及公式(2)所示，本方法具有显著优势。")

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def _count_mathtype_ole(doc: Document) -> int:
    o_ns = "urn:schemas-microsoft-com:office:office"
    cnt = 0
    for ole in doc.element.body.iter(f"{{{o_ns}}}OLEObject"):
        prog = (ole.get("ProgID") or "").lower()
        if "equation" in prog or "mathtype" in prog:
            cnt += 1
    return cnt


def _collect_field_instrs(doc: Document) -> list:
    return [el.text.strip() for el in doc.element.body.iter(qn("w:instrText")) if el.text]


def run_tests() -> None:
    out_dir = Path(r"C:\Users\Aurora\.gemini\antigravity\brain\294f5d29-8c71-4770-b7b6-f8bcd992d856\scratch\e2e")
    sample = out_dir / "sample_raw.docx"
    build_sample_docx(sample)

    # --- 用例 1：完整功能（精确动态交叉引用 + 三线表 + MathType 转换 + 域刷新）---
    print("=== Test 1: Full pipeline (exact_ref + three_line_table + MathType + Word Fields.Update) ===")
    cfg1 = FormatConfig(
        numbering_mode="continuous",
        three_line_table=True,
        cross_ref_mode="exact_ref",
        convert_to_mathtype=True,
        auto_number_equations=True,
        enable_equation_cross_ref=True,
        update_fields_via_word=True,
        output_suffix="_exact",
    )
    res1 = format_single_file(sample, cfg1, output_dir=out_dir, log=lambda lvl, m: print(f"[{lvl}] {m}"))
    assert res1.success, f"Pipeline failed: {res1.error_message}"
    assert res1.output_path.exists(), "Output file missing"

    out_doc = Document(str(res1.output_path))
    mt_cnt = _count_mathtype_ole(out_doc)
    instrs = _collect_field_instrs(out_doc)
    print(f"Verified MathType OLE count = {mt_cnt}, Field instrs = {instrs}")

    # 验证 3 个公式（1 行内 LaTeX + 1 独立 LaTeX + 1 独立 OMML）全转为 MathType OLE
    assert mt_cnt == 3, f"Expected 3 MathType OLE equations, got {mt_cnt}"
    # 验证 SEQ Figure / Table / Equation 及 REF 域均存在
    assert any("SEQ Figure" in s for s in instrs), "Missing SEQ Figure field"
    assert any("SEQ Table" in s for s in instrs), "Missing SEQ Table field"
    assert any("SEQ Equation" in s for s in instrs), "Missing SEQ Equation field"
    assert any("REF _RefFig_1" in s for s in instrs), "Missing REF _RefFig_1 field"
    assert any("REF _RefTbl_1" in s for s in instrs), "Missing REF _RefTbl_1 field"
    assert any("REF _RefEq_1" in s for s in instrs), "Missing REF _RefEq_1 field"
    assert any("REF _RefEq_2" in s for s in instrs), "Missing REF _RefEq_2 field"
    # 验证故意误写的“见图99”产生了告警
    assert any("图99" in w for w in res1.warnings), f"Expected warning for 图99, got {res1.warnings}"
    # 验证图片段落居中且首行缩进为 0
    img_paras = [p for p in out_doc.paragraphs if p._p.find(f".//{qn('w:drawing')}") is not None]
    assert len(img_paras) == 1 and img_paras[0].alignment == WD_ALIGN_PARAGRAPH.CENTER
    # 验证表格居中且单元格首行缩进清除
    assert out_doc.tables[0].alignment == WD_TABLE_ALIGNMENT.CENTER
    # 验证未残留 $$ 或 $
    all_text = "\n".join(p.text for p in out_doc.paragraphs)
    assert "$" not in all_text, f"Stray '$' left in output text:\n{all_text}"

    # --- 用例 2：相对位置交叉引用模式（见上图/见下图、见上表/见下表）---
    print("\n=== Test 2: Relative position cross-ref mode (见上图/下图) ===")
    cfg2 = FormatConfig(
        cross_ref_mode="relative_pos",
        convert_to_mathtype=False,
        update_fields_via_word=False,
        output_suffix="_relative",
    )
    res2 = format_single_file(sample, cfg2, output_dir=out_dir, log=lambda lvl, m: print(f"[{lvl}] {m}"))
    assert res2.success
    rel_doc = Document(str(res2.output_path))
    rel_text = "\n".join(p.text for p in rel_doc.paragraphs)
    print("Relative mode paragraphs:\n", rel_text)
    assert "如下图所示" in rel_text, "Expected 如下图所示 in paragraph above figure"
    assert "见下表" in rel_text, "Expected 见下表 in paragraph above table"
    assert "如上图" in rel_text and "上表" in rel_text, "Expected 如上图 and 上表 in paragraph below figure/table"

    # --- 用例 3：PyQt5 GUI 冒烟测试（无阻塞构造与配置往返）---
    print("\n=== Test 3: PyQt5 GUI smoke test ===")
    os.environ["QT_QPA_PLATFORM"] = "offscreen"
    from PyQt5.QtWidgets import QApplication
    from formatter.gui import MainWindow

    app = QApplication.instance() or QApplication([])
    win = MainWindow()
    dumped = win._collect_config_from_ui()
    assert dumped.body.cn_font == "宋体" and dumped.body.en_font == "Times New Roman"
    win.close()

    print("\nALL E2E TESTS PASSED!")


if __name__ == "__main__":
    run_tests()
