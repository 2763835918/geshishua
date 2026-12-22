"""单元测试：formatter/pipeline.py 输出路径保护、缺失文件报错与无 COM 管线。"""

from __future__ import annotations

from pathlib import Path

from docx import Document

from formatter.config import FormatConfig
from formatter.pipeline import build_output_path, format_single_file


def test_build_output_path_never_overwrites_source(tmp_path: Path):
    # Arrange
    src = tmp_path / "thesis.docx"
    src.write_bytes(b"")

    # Act
    p_default = build_output_path(src, FormatConfig(output_suffix="_已格式化"))
    p_empty_suffix = build_output_path(src, FormatConfig(output_suffix=""))
    custom_dir = tmp_path / "out"
    p_custom = build_output_path(src, FormatConfig(output_suffix="_v2"), output_dir=custom_dir)

    # Assert
    assert p_default == tmp_path / "thesis_已格式化.docx"
    assert p_empty_suffix != src
    assert p_custom == custom_dir / "thesis_v2.docx"


def test_format_single_file_missing_input_reports_error(tmp_path: Path):
    # Arrange
    missing = tmp_path / "does_not_exist.docx"
    logs = []

    # Act
    res = format_single_file(missing, FormatConfig(), log=lambda lvl, msg: logs.append((lvl, msg)))

    # Assert
    assert res.success is False
    assert "不存在" in res.error_message
    assert any(lvl == "error" for lvl, _ in logs)


def test_format_single_file_phase1_only_pipeline(tmp_path: Path):
    # Arrange
    src = tmp_path / "report.docx"
    doc = Document()
    doc.add_paragraph("1. 概述")
    doc.add_paragraph("正文内容如图1所示。")
    doc.add_paragraph("图1 示例")
    doc.save(str(src))

    cfg = FormatConfig(convert_to_mathtype=False, update_fields_via_word=False)
    logs = []

    # Act
    res = format_single_file(src, cfg, log=lambda lvl, msg: logs.append((lvl, msg)))

    # Assert
    assert res.success is True
    assert res.output_path.exists()
    assert res.docx_stats.headings_promoted == 1
    assert res.docx_stats.fig_captions_numbered == 1
    assert res.docx_stats.cross_refs_replaced == 1
    assert any(lvl == "ok" for lvl, _ in logs)
