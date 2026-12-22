"""端到端文档处理管线：安全拷贝 -> Phase 1 (python-docx) -> Phase 2 (Word COM / MathType)。"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Dict, List, Optional

from .config import FormatConfig
from .docx_engine import DocxProcessStats, process_docx
from .word_com_engine import WordComStats, process_word_com


LogCallback = Callable[[str, str], None]  # (level: "info"|"warn"|"error"|"ok", message)


@dataclass
class FileProcessResult:
    input_path: Path
    output_path: Path
    success: bool = True
    error_message: str = ""
    docx_stats: DocxProcessStats = field(default_factory=DocxProcessStats)
    com_stats: WordComStats = field(default_factory=WordComStats)
    warnings: List[str] = field(default_factory=list)


def build_output_path(input_path: Path, config: FormatConfig, output_dir: Optional[Path] = None) -> Path:
    """生成不覆盖原文件的输出路径，如 原文件名_已格式化.docx。"""
    target_dir = output_dir if output_dir is not None else input_path.parent
    suffix = config.output_suffix or "_已格式化"
    candidate = target_dir / f"{input_path.stem}{suffix}.docx"
    # 若目标文件恰好与原文件同名，强制追加 _out
    if candidate.resolve() == input_path.resolve():
        candidate = target_dir / f"{input_path.stem}_已格式化.docx"
    return candidate


def format_single_file(
    input_path: Path,
    config: FormatConfig,
    output_dir: Optional[Path] = None,
    log: Optional[LogCallback] = None,
    paragraph_overrides: Optional[Dict[int, str]] = None,
) -> FileProcessResult:
    """对单个 .docx 文件执行完整格式化流程。"""
    def _emit(level: str, msg: str) -> None:
        if log is not None:
            log(level, msg)

    output_path = build_output_path(input_path, config, output_dir)
    result = FileProcessResult(input_path=input_path, output_path=output_path)

    if not input_path.exists():
        result.success = False
        result.error_message = f"文件不存在：{input_path}"
        _emit("error", result.error_message)
        return result

    try:
        _emit("info", f"[1/2] 正在执行样式、图表与自动编号排版：{input_path.name}")
        dstats = process_docx(input_path, output_path, config, paragraph_overrides=paragraph_overrides)
        result.docx_stats = dstats
        result.warnings.extend(dstats.warnings)

        _emit(
            "info",
            (f"      已保护跳过封面与目录共 {dstats.front_blocks_skipped} 个区块；" if dstats.front_blocks_skipped else "      ")
            + f"完成排版：标题 {dstats.headings_formatted} 处（自动识别 {dstats.headings_promoted} 处），"
            f"正文 {dstats.body_paragraphs_formatted} 段，图居中 {dstats.figures_centered} 处，"
            f"表格 {dstats.tables_formatted} 个，图注 {dstats.fig_captions_numbered} 处，"
            f"表注 {dstats.tbl_captions_numbered} 处，独立公式编号 {dstats.equations_numbered} 处，"
            f"动态交叉引用 {dstats.cross_refs_replaced + dstats.eq_cross_refs_replaced} 处"
            + (f"，相对位置引用 {dstats.cross_refs_relative} 处" if dstats.cross_refs_relative else ""),
        )
        for w in dstats.warnings:
            _emit("warn", f"      [告警] {w}")

        need_word_com = config.convert_to_mathtype or config.update_fields_via_word
        if need_word_com:
            _emit("info", "[2/2] 正在调用本机 Word 执行 MathType 公式转换与全篇域刷新…")
            cstats = process_word_com(output_path, config, log=_emit)
            result.com_stats = cstats
            result.warnings.extend(cstats.warnings)
            for w in cstats.warnings:
                _emit("warn", f"      [告警] {w}")
        else:
            _emit("info", "[2/2] 已跳过 Word COM 后处理（未勾选公式转换与域刷新）。")

        _emit("ok", f"✔ 处理完成，已保存至：{output_path}")
        return result

    except Exception as exc:
        result.success = False
        result.error_message = str(exc)
        _emit("error", f"✖ 处理失败（{input_path.name}）：{exc}")
        return result
