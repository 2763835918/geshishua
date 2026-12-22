"""E2E 桌面界面测试：formatter/gui.py（PyQt5 离屏模式，覆盖配置往返、预设管理、文件列表）。"""

from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PyQt5.QtWidgets import QApplication

from formatter.config import FormatConfig, TextStyleConfig
from formatter.gui import MainWindow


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
