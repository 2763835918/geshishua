"""审查报告 11 项问题专项回归测试（覆盖全部 7 个已复现缺陷 + 保护/开关/域刷新/统一分类）。"""

from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn

from formatter import pipeline as pipeline_mod
from formatter.config import FormatConfig
from formatter.docx_engine import (
    MT_MARK_END,
    MT_MARK_START,
    analyze_docx_structure,
    process_docx,
)
from formatter.pipeline import format_single_file, plan_batch_output_paths
from formatter.word_com_engine import RE_MARKED_TEX, _update_all_fields


def _instrs(doc: Document) -> list[str]:
    return [el.text.strip() for el in doc.element.body.iter(qn("w:instrText")) if el.text]


def _bookmarks(doc: Document) -> list[str]:
    return [el.get(qn("w:name")) for el in doc.element.body.iter(qn("w:bookmarkStart"))]


# --- P0 #1: 批量处理绝不覆盖原稿或跨目录重名文件 ---
def test_audit_p0_1_batch_never_overwrites_second_input_file(tmp_path: Path):
    f1 = tmp_path / "论文.docx"
    f2 = tmp_path / "论文_已格式化.docx"
    d1 = Document()
    d1.add_paragraph("first")
    d1.save(str(f1))
    d2 = Document()
    d2.add_paragraph("second")
    d2.save(str(f2))

    cfg = FormatConfig(convert_to_mathtype=False, update_fields_via_word=False)
    plan = plan_batch_output_paths([f1, f2], cfg)

    assert plan[f1].resolve() != f2.resolve()
    assert plan[f1].resolve() != plan[f2].resolve()

    r1 = format_single_file(f1, cfg, explicit_output_path=plan[f1])
    r2 = format_single_file(f2, cfg, explicit_output_path=plan[f2])
    assert r1.success and r2.success

    # 两份原稿内容均未被破坏，且两份输出内容各自正确
    assert Document(str(f1)).paragraphs[0].text == "first"
    assert Document(str(f2)).paragraphs[0].text == "second"
    assert Document(str(r1.output_path)).paragraphs[0].text == "first"
    assert Document(str(r2.output_path)).paragraphs[0].text == "second"


def test_audit_p0_1_cross_dir_same_name_to_unified_output_dir(tmp_path: Path):
    dir_a = tmp_path / "a"
    dir_b = tmp_path / "b"
    out_dir = tmp_path / "out"
    dir_a.mkdir()
    dir_b.mkdir()
    fa = dir_a / "report.docx"
    fb = dir_b / "report.docx"
    fa.write_bytes(b"")
    fb.write_bytes(b"")

    plan = plan_batch_output_paths([fa, fb], FormatConfig(), output_dir=out_dir)
    assert plan[fa] != plan[fb]
    assert plan[fa].parent == out_dir and plan[fb].parent == out_dir


# --- P0 #2: MathType 不可用时保留原生 OMML 不退化为 LaTeX 文本 ---
def test_audit_p0_2_mathtype_unavailable_preserves_native_omml(tmp_path: Path, monkeypatch):
    src = tmp_path / "omml_keep.docx"
    doc = Document()
    p = doc.add_paragraph()
    p._p.append(
        parse_xml(
            '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            "<m:oMath><m:f><m:num><m:r><m:t>a+b</m:t></m:r></m:num>"
            "<m:den><m:r><m:t>c+d</m:t></m:r></m:den></m:f></m:oMath>"
            "</m:oMathPara>"
        )
    )
    doc.save(str(src))

    monkeypatch.setattr(pipeline_mod, "is_mathtype_plugin_installed", lambda: False)
    cfg = FormatConfig(convert_to_mathtype=True, convert_omml_equations=True, update_fields_via_word=False)

    res = format_single_file(src, cfg, output_dir=tmp_path)
    assert res.success
    assert any("MathType" in w for w in res.warnings)

    out = Document(str(res.output_path))
    m_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    assert out.paragraphs[0]._p.find(f".//{{{m_ns}}}oMath") is not None
    assert r"\frac" not in out.paragraphs[0].text


# --- P0 #3: 修订模式 <w:ins> 包裹的公式不丢失 ---
def test_audit_p0_3_tracked_changes_equation_not_lost(tmp_path: Path):
    src = tmp_path / "tracked_eq.docx"
    dst = tmp_path / "tracked_eq_out.docx"
    doc = Document()
    p = doc.add_paragraph()
    p._p.append(
        parse_xml(
            '<w:ins xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" w:id="1" w:author="U">'
            "<m:oMath><m:r><m:t>x=y</m:t></m:r></m:oMath>"
            "</w:ins>"
        )
    )
    doc.save(str(src))

    cfg = FormatConfig(convert_to_mathtype=False, auto_number_equations=True, update_fields_via_word=False)
    stats = process_docx(src, dst, cfg)
    assert stats.equations_numbered == 1

    out = Document(str(dst))
    m_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    assert out.paragraphs[0]._p.find(f".//{{{m_ns}}}oMath") is not None
    assert "(1)" in out.paragraphs[0].text


# --- P0 #4: 跨章按章编号书签唯一、公式交叉引用全部命中 ---
def test_audit_p0_4_multichapter_unique_equation_bookmarks_and_refs(tmp_path: Path):
    src = tmp_path / "ch3_eq.docx"
    dst = tmp_path / "ch3_eq_out.docx"
    doc = Document()
    doc.add_paragraph("1. 第一章")
    doc.add_paragraph("$$a=1$$")
    doc.add_paragraph("2. 第二章")
    doc.add_paragraph("$$b=2$$")
    doc.add_paragraph("3. 第三章")
    doc.add_paragraph("$$c=3$$")
    doc.add_paragraph("参考式(1-1)、式(2-1)和式(3-1)。")
    doc.save(str(src))

    cfg = FormatConfig(
        numbering_mode="chapter",
        auto_number_equations=True,
        enable_equation_cross_ref=True,
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )
    stats = process_docx(src, dst, cfg)
    out = Document(str(dst))
    bms = [b for b in _bookmarks(out) if b and b.startswith("_RefEq_")]

    assert bms == ["_RefEq_1", "_RefEq_2", "_RefEq_3"]
    assert stats.eq_cross_refs_replaced == 3
    assert stats.warnings == []
    instrs = _instrs(out)
    assert r"REF _RefEq_1 \h" in instrs
    assert r"REF _RefEq_2 \h" in instrs
    assert r"REF _RefEq_3 \h" in instrs


# --- P1 #5: 以图1/表3开头的正文句子不被误判为题注 ---
def test_audit_p1_5_body_sentence_starting_with_fig_num_not_caption(tmp_path: Path):
    src = tmp_path / "cap_vs_body.docx"
    dst = tmp_path / "cap_vs_body_out.docx"
    doc = Document()
    doc.add_paragraph("图1显示了试验结果。")
    doc.add_paragraph("表3列出了不同模型的性能。")
    doc.add_paragraph("图1 结果")
    doc.save(str(src))

    cfg = FormatConfig(
        skip_cover_and_toc=False,
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )
    stats = process_docx(src, dst, cfg)
    out = Document(str(dst))

    assert stats.fig_captions_numbered == 1
    assert stats.tbl_captions_numbered == 0
    assert out.paragraphs[0].style.name.lower() not in ("caption", "题注")
    assert out.paragraphs[1].style.name.lower() not in ("caption", "题注")
    assert out.paragraphs[2].style.name.lower() in ("caption", "题注")
    assert "图 1" in out.paragraphs[2].text


# --- P1 #6: 行内公式不吞左括号 ---
def test_audit_p1_6_inline_plain_eq_preserves_left_parenthesis(tmp_path: Path):
    src = tmp_path / "paren.docx"
    dst = tmp_path / "paren_out.docx"
    doc = Document()
    doc.add_paragraph("Test (T_k and y)")
    doc.save(str(src))

    cfg = FormatConfig(
        convert_to_mathtype=True,
        convert_plain_text_equations=True,
        skip_cover_and_toc=False,
        update_fields_via_word=False,
    )
    process_docx(src, dst, cfg)
    out_text = Document(str(dst)).paragraphs[0].text
    assert f"Test ({MT_MARK_START}$T_k${MT_MARK_END} and y)" == out_text


# --- P1 #7: 已有 \[...\] 公式不被重复包装 ---
def test_audit_p1_7_existing_bracket_latex_not_double_wrapped(tmp_path: Path):
    src = tmp_path / "bracket.docx"
    dst = tmp_path / "bracket_out.docx"
    doc = Document()
    doc.add_paragraph(r"Test \[x=y\] end")
    doc.save(str(src))

    cfg = FormatConfig(
        convert_to_mathtype=True,
        convert_plain_text_equations=True,
        skip_cover_and_toc=False,
        update_fields_via_word=False,
    )
    process_docx(src, dst, cfg)
    out_text = Document(str(dst)).paragraphs[0].text
    assert out_text == r"Test \[x=y\] end"


# --- P1 #8: 手动将标题降级为正文时真正清除 Heading 样式 ---
def test_audit_p1_8_manual_demote_heading_clears_heading_style(tmp_path: Path):
    src = tmp_path / "demote.docx"
    dst = tmp_path / "demote_out.docx"
    doc = Document()
    doc.add_heading("原本是一级标题", level=1)
    doc.save(str(src))

    cfg = FormatConfig(skip_cover_and_toc=False, convert_to_mathtype=False, update_fields_via_word=False)
    process_docx(src, dst, cfg, paragraph_overrides={0: "body"})

    out = Document(str(dst))
    assert out.paragraphs[0].style.name.lower() in ("normal", "正文", "body text")


# --- P1 #9: 关闭 LaTeX 开关时仅匹配 ⟦MT⟧ 内部标记，不误转原生 $...$，且记录受保护段落索引 ---
def test_audit_p1_9_formula_toggle_isolation_and_protected_indices(tmp_path: Path):
    src = tmp_path / "iso.docx"
    dst = tmp_path / "iso_out.docx"
    doc = Document()
    doc.add_paragraph("封面内容 $cover$")
    doc.add_paragraph("1. 第一章")
    p = doc.add_paragraph("原生LaTeX $x+y$ 与原生OMML ")
    p._p.append(
        parse_xml(
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            "<m:r><m:t>a=b</m:t></m:r></m:oMath>"
        )
    )
    doc.save(str(src))

    cfg = FormatConfig(
        skip_cover_and_toc=True,
        convert_to_mathtype=True,
        convert_omml_equations=True,
        convert_latex_equations=False,
        convert_plain_text_equations=False,
        update_fields_via_word=False,
    )
    stats = process_docx(src, dst, cfg)
    assert 1 in stats.protected_para_indices  # 封面段落受保护
    p2_text = Document(str(dst)).paragraphs[2].text
    # RE_MARKED_TEX 仅命中 OMML 生成的 ⟦MT⟧$a=b$⟦/MT⟧，绝不命中原生的 $x+y$
    marked = [m.group(1) for m in RE_MARKED_TEX.finditer(p2_text)]
    assert marked == ["$a=b$"]


# --- P1 #10: Word 域刷新返回非零或抛异常时真实上报失败 ---
def test_audit_p1_10_update_all_fields_reports_failure():
    class _FailingFields:
        def Update(self):
            return 3  # Word 返回第 3 个域更新失败

    fake_doc = SimpleNamespace(Fields=_FailingFields(), StoryRanges=[])
    ok, errs = _update_all_fields(fake_doc)
    assert ok is False
    assert any("3" in e for e in errs)


# --- P2 #12: 统一标题分类器保证预览、正文起点与实际排版完全一致 ---
def test_audit_p2_12_unified_heading_classifier_custom_h1_overrides_regex_h2(tmp_path: Path):
    src = tmp_path / "unified.docx"
    dst = tmp_path / "unified_out.docx"
    doc = Document()
    doc.add_paragraph("封面页")
    doc.add_paragraph("1.1 研究背景")
    doc.add_paragraph("正文内容。")
    doc.save(str(src))

    # 用户把 "1.1 研究背景" 自定义为一级标题
    cfg = FormatConfig(
        skip_cover_and_toc=True,
        custom_h1_keywords=["1.1 研究背景"],
        convert_to_mathtype=False,
        update_fields_via_word=False,
    )
    analysis = analyze_docx_structure(src, cfg)
    stats = process_docx(src, dst, cfg)

    assert [it.role for it in analysis] == ["skip", "h1", "body"]
    assert stats.front_blocks_skipped == 1
    out = Document(str(dst))
    assert out.paragraphs[1].style.name.lower() in ("heading 1", "标题 1")
