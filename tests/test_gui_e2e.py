"""E2E 桌面界面测试：formatter/gui.py（PyQt5 离屏模式，覆盖配置往返、预设管理、文件列表）。"""

from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from docx import Document
from docx.shared import Pt
from PyQt5.QtWidgets import QApplication

from formatter.config import FormatConfig, TextStyleConfig
from formatter.gui import MainWindow, PreviewDialog


@pytest.fixture(scope="module")
def qt_app():
    app = QApplication.instance() or QApplication([])
    return app


def test_gui_config_full_roundtrip(qt_app):
    # Arrange
    win = MainWindow()
    target = FormatConfig(
        detect_headings_by_regex=False,
        apply_typography=True,
        heading1=TextStyleConfig(
            cn_font="华文中宋",
            en_font="Arial",
            font_size_pt=18.0,
            bold=True,
            italic=False,
            alignment="center",
            line_spacing_mode="exact",
            line_spacing_value=24.0,
            space_before_pt=10.0,
            space_after_pt=8.0,
            first_line_indent_chars=0.0,
        ),
        body=TextStyleConfig(
            cn_font="仿宋",
            en_font="Times New Roman",
            font_size_pt=12.0,
            bold=False,
            italic=False,
            alignment="justify",
            line_spacing_mode="exact",
            line_spacing_value=20.0,
            space_before_pt=0.0,
            space_after_pt=0.0,
            first_line_indent_chars=2.0,
        ),
        three_line_table=True,
        numbering_mode="chapter",
        caption_separator="",
        add_missing_captions=True,
        cross_ref_mode="hybrid_fallback",
        convert_to_mathtype=True,
        convert_omml_equations=True,
        convert_latex_equations=False,
        auto_number_equations=True,
        enable_equation_cross_ref=False,
        output_suffix="_论文终稿",
    )

    # Act
    win._apply_config_to_ui(target)
    dumped = win._collect_config_from_ui()

    # Assert
    assert dumped.detect_headings_by_regex is False
    assert dumped.heading1 == target.heading1
    assert dumped.body == target.body
    assert dumped.three_line_table is True
    assert dumped.numbering_mode == "chapter"
    assert dumped.caption_separator == ""
    assert dumped.add_missing_captions is True
    assert dumped.cross_ref_mode == "hybrid_fallback"
    assert dumped.convert_latex_equations is False
    assert dumped.enable_equation_cross_ref is False
    assert dumped.output_suffix == "_论文终稿"

    # 再测 relative_pos 单选模式
    win.rb_relative.setChecked(True)
    assert win._collect_config_from_ui().cross_ref_mode == "relative_pos"
    win.close()


def test_gui_preset_save_load_and_delete(qt_app, tmp_path: Path):
    # Arrange
    win = MainWindow()
    win.presets_dir = tmp_path
    win._load_preset_list()

    custom_cfg = FormatConfig(three_line_table=True, cross_ref_mode="relative_pos", output_suffix="_custom")
    win._apply_config_to_ui(custom_cfg)
    preset_file = tmp_path / "测试预设.json"
    win._collect_config_from_ui().save_preset(preset_file)

    # Act: 重新加载预设列表并切换到自定义预设
    win._load_preset_list()
    idx = win.preset_cb.findData("custom::测试预设")
    assert idx >= 0
    win.preset_cb.setCurrentIndex(idx)
    win._on_preset_selected(idx)

    # Assert
    loaded = win._collect_config_from_ui()
    assert loaded.three_line_table is True
    assert loaded.cross_ref_mode == "relative_pos"
    assert loaded.output_suffix == "_custom"

    # Act: 删除自定义预设
    win._delete_custom_preset()
    assert not preset_file.exists()
    assert win.preset_cb.findData("custom::测试预设") == -1
    win.close()


def test_gui_preset_update_remember_and_template_import(qt_app, tmp_path: Path):
    # Arrange: 自定义预设更新 + 重启记忆
    win = MainWindow()
    win.presets_dir = tmp_path
    win._load_preset_list()

    preset_file = tmp_path / "课题组模板.json"
    FormatConfig(output_suffix="_v1").save_preset(preset_file)
    win._load_preset_list()
    idx = win.preset_cb.findData("custom::课题组模板")
    assert idx >= 0
    win.preset_cb.setCurrentIndex(idx)
    win._on_preset_selected(idx)

    # 修改并覆盖更新当前预设
    win.suffix_edit.setText("_v2")
    win._update_current_preset()
    assert FormatConfig.load_preset(preset_file).output_suffix == "_v2"
    # _state.json 不应出现在预设下拉框中
    assert win.preset_cb.findData("custom::_state") == -1
    assert win._load_last_preset_key() == "custom::课题组模板"

    # 模拟下次启动恢复上次预设
    win2 = MainWindow()
    win2.presets_dir = tmp_path
    win2._load_preset_list()
    win2._restore_last_preset()
    assert win2.preset_cb.currentData() == "custom::课题组模板"
    assert win2._collect_config_from_ui().output_suffix == "_v2"

    # 测试从 Word 模板读取格式：仅覆盖字体段落，不改动编号与三线表等开关
    win2.three_line_chk.setChecked(True)
    win2.num_mode_cb.setCurrentIndex(win2.num_mode_cb.findData("chapter"))
    win2.conv_mt_chk.setChecked(False)

    tpl = tmp_path / "ref_tpl.docx"
    doc = Document()
    p_h1 = doc.add_paragraph(style="Heading 1")
    r_h1 = p_h1.add_run("1 引言")
    r_h1.font.size = Pt(18)
    r_h1.bold = True
    p_body = doc.add_paragraph()
    r_b = p_body.add_run("这是用于测试界面导入的正文内容。" * 2)
    r_b.font.size = Pt(14)
    doc.save(str(tpl))

    extracted_cnt = win2.apply_styles_from_template_file(tpl)
    dumped = win2._collect_config_from_ui()
    assert extracted_cnt >= 2
    assert dumped.heading1.font_size_pt == 18.0
    assert dumped.body.font_size_pt == 14.0
    # 开关保持不变
    assert dumped.three_line_table is True
    assert dumped.numbering_mode == "chapter"
    assert dumped.convert_to_mathtype is False

    win.close()
    win2.close()


def test_gui_file_list_add_dedup_remove_and_clear(qt_app, tmp_path: Path):
    # Arrange
    win = MainWindow()
    f1 = tmp_path / "a.docx"
    f2 = tmp_path / "b.docx"
    f1.write_bytes(b"")
    f2.write_bytes(b"")

    # Act: 添加含重复路径的文件
    win._add_file_paths([f1, f2, f1])
    assert win.file_list.count() == 2

    # 选中第一项并移除
    win.file_list.item(0).setSelected(True)
    win._remove_selected_files()
    assert win.file_list.count() == 1

    # 清空
    win.file_list.clear()
    assert win.file_list.count() == 0
    win.close()


def test_gui_preview_dialog_filter_override_and_set_body_start(qt_app, tmp_path: Path):
    # Arrange
    src = tmp_path / "preview_sample.docx"
    doc = Document()
    doc.add_paragraph("论文封面")
    p_h1 = doc.add_paragraph()
    r1 = p_h1.add_run("核心方法")
    r1.font.size = Pt(18)
    p_b = doc.add_paragraph()
    rb = p_b.add_run("这是正文内容，用于确立基准字号。" * 4)
    rb.font.size = Pt(12)
    doc.save(str(src))

    cfg = FormatConfig(detect_headings_by_visual=True, skip_cover_and_toc=True)
    dlg = PreviewDialog(src, cfg)

    # Act & Assert: 默认筛选只显示疑似标题与封面/目录（共 2 行：封面 + 核心方法）
    assert dlg.table.rowCount() == 2

    # 切换到显示全部段落 -> 3 行
    dlg.filter_cb.setCurrentIndex(1)
    assert dlg.table.rowCount() == 3

    # 手动将第 2 段（正文）改为 h2
    dlg._on_role_changed(2, "h2", 2)
    assert dlg.overrides[2] == "h2"

    # 选中第 1 行（核心方法）设为正文起点 -> 第 0 段被标为 skip
    dlg.table.selectRow(1)
    dlg._set_selected_as_body_start()
    assert dlg.overrides[0] == "skip"

    # 重置手动修改
    dlg._reset_overrides()
    assert dlg.overrides == {}
    dlg.close()


def test_gui_preview_manual_add_heading_and_custom_rules(qt_app, tmp_path: Path):
    # Arrange
    src = tmp_path / "manual_add.docx"
    doc = Document()
    doc.add_paragraph("1. 第一章")
    doc.add_paragraph("未识别的特殊小节")
    doc.add_paragraph("普通正文句子。")
    doc.save(str(src))

    cfg = FormatConfig(detect_headings_by_visual=False)
    dlg = PreviewDialog(src, cfg)

    # Act: 手动输入关键词添加二级标题并勾选加入规则库
    cnt = dlg.add_heading_by_keyword("特殊小节", "h2", match_mode="contains", save_to_rules=True)

    # Assert
    assert cnt == 1
    assert dlg.overrides[1] == "h2"
    assert dlg.added_custom_keywords == [(2, "特殊小节")]
    dlg.close()

    # 验证主界面自定义规则往返
    win = MainWindow()
    custom_cfg = FormatConfig(
        detect_headings_by_numpr=False,
        custom_h1_keywords=["绪论", "参考文献"],
        custom_h2_keywords=["（1）"],
        custom_heading_regex=r"2:^（\d+）",
    )
    win._apply_config_to_ui(custom_cfg)
    dumped = win._collect_config_from_ui()
    assert dumped.detect_headings_by_numpr is False
    assert dumped.custom_h1_keywords == ["绪论", "参考文献"]
    assert dumped.custom_h2_keywords == ["（1）"]
    assert dumped.custom_heading_regex == r"2:^（\d+）"
    win.close()


