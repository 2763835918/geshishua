"""单元测试：formatter/config.py 配置序列化、容错反序列化与预设管理。"""

from __future__ import annotations

import json
from pathlib import Path

from formatter.config import FormatConfig, TextStyleConfig, get_builtin_presets


def test_format_config_roundtrip():
    # Arrange
    cfg = FormatConfig(
        detect_headings_by_regex=False,
        numbering_mode="chapter",
        cross_ref_mode="hybrid_fallback",
        three_line_table=True,
        body=TextStyleConfig(
            cn_font="仿宋",
            en_font="Arial",
            font_size_pt=14.0,
            bold=True,
            alignment="left",
            line_spacing_mode="exact",
            line_spacing_value=24.0,
            space_before_pt=2.0,
            space_after_pt=4.0,
            first_line_indent_chars=2.0,
        ),
    )

    # Act
    restored = FormatConfig.from_dict(cfg.to_dict())

    # Assert
    assert restored == cfg


def test_from_dict_ignores_unknown_fields():
    # Arrange
    raw = {
        "numbering_mode": "chapter",
        "legacy_removed_flag": True,
        "body": {
            "cn_font": "楷体",
            "font_size_pt": 10.5,
            "unknown_nested_key": "ignored",
        },
    }

    # Act
    cfg = FormatConfig.from_dict(raw)

    # Assert
    assert cfg.numbering_mode == "chapter"
    assert cfg.body.cn_font == "楷体"
    assert cfg.body.font_size_pt == 10.5
    assert cfg.body.en_font == "Times New Roman"


def test_save_and_load_preset_unicode_filename(tmp_path: Path):
    # Arrange
    preset_path = tmp_path / "presets" / "博士学位论文模板.json"
    cfg = FormatConfig(
        numbering_mode="chapter",
        caption_separator="",
        cross_ref_mode="relative_pos",
        output_suffix="_终稿",
    )

    # Act
    cfg.save_preset(preset_path)
    loaded = FormatConfig.load_preset(preset_path)

    # Assert
    assert preset_path.exists()
    raw_json = json.loads(preset_path.read_text(encoding="utf-8"))
    assert raw_json["output_suffix"] == "_终稿"
    assert loaded == cfg


def test_builtin_presets_valid():
    # Arrange & Act
    presets = get_builtin_presets()

    # Assert
    assert len(presets) >= 2
    modes = {cfg.numbering_mode for cfg in presets.values()}
    assert "chapter" in modes
    assert "continuous" in modes
    for cfg in presets.values():
        assert isinstance(cfg, FormatConfig)
        assert cfg.body.cn_font
        assert cfg.body.en_font
