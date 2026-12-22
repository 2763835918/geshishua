"""端到端文档处理管线：批量防覆盖路径规划 -> 临时文件原子处理 -> Phase 1 (python-docx) -> Phase 2 (Word COM / MathType)。"""

from __future__ import annotations

import copy
import os
import shutil
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Dict, Iterable, List, Optional, Set

from .config import FormatConfig
from .docx_engine import DocxProcessStats, process_docx
from .word_com_engine import WordComStats, is_mathtype_plugin_installed, process_word_com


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


def _norm_key(p: Path) -> str:
    return str(p.resolve()).lower()


def build_output_path(
    input_path: Path,
    config: FormatConfig,
    output_dir: Optional[Path] = None,
    reserved_paths: Optional[Iterable[Path]] = None,
    avoid_existing: bool = True,
) -> Path:
    """
    生成绝不覆盖原稿、绝不与批量输入/已有文件冲突的安全输出路径。
    若发生重名，自动追加 _1 / _2 ... 序号。
    """
    target_dir = output_dir if output_dir is not None else input_path.parent
    suffix = config.output_suffix or "_已格式化"
    reserved: Set[str] = {_norm_key(input_path)}
    if reserved_paths is not None:
        for rp in reserved_paths:
            reserved.add(_norm_key(rp))

    base_name = f"{input_path.stem}{suffix}"
    candidate = target_dir / f"{base_name}.docx"
    counter = 1
    while _norm_key(candidate) in reserved or (avoid_existing and candidate.exists()):
        candidate = target_dir / f"{base_name}_{counter}.docx"
        counter += 1
    return candidate


def plan_batch_output_paths(
    input_paths: List[Path],
    config: FormatConfig,
    output_dir: Optional[Path] = None,
) -> Dict[Path, Path]:
    """批量处理开始前统一规划所有输出路径，排除全部输入路径与已有文件，彻底避免互相覆盖。"""
    reserved: Set[Path] = {p.resolve() for p in input_paths}
    plan: Dict[Path, Path] = {}
    for p in input_paths:
        out_p = build_output_path(p, config, output_dir=output_dir, reserved_paths=reserved, avoid_existing=True)
        reserved.add(out_p.resolve())
        plan[p] = out_p
    return plan


def format_single_file(
    input_path: Path,
    config: FormatConfig,
    output_dir: Optional[Path] = None,
    log: Optional[LogCallback] = None,
    paragraph_overrides: Optional[Dict[int, str]] = None,
    reserved_paths: Optional[Iterable[Path]] = None,
    explicit_output_path: Optional[Path] = None,
) -> FileProcessResult:
    """对单个 .docx 文件执行完整格式化流程（先写入临时文件，成功后再原子提交到目标路径）。"""
    def _emit(level: str, msg: str) -> None:
        if log is not None:
            log(level, msg)

    if explicit_output_path is not None:
        output_path = explicit_output_path
    else:
        output_path = build_output_path(
            input_path, config, output_dir=output_dir, reserved_paths=reserved_paths, avoid_existing=False
        )
    result = FileProcessResult(input_path=input_path, output_path=output_path)

    if not input_path.exists():
        result.success = False
        result.error_message = f"文件不存在：{input_path}"
        _emit("error", result.error_message)
        return result

    # 前置 MathType 探测：若开启 MathType 转换但本机未安装插件，提前关闭转换以防原生 OMML 退化为 LaTeX 纯文本
    effective_cfg = copy.deepcopy(config)
    if effective_cfg.convert_to_mathtype and not is_mathtype_plugin_installed():
        msg = "未检测到本机 MathType 加载项，已自动跳过公式转 MathType 以保护 Word 原生公式不被破坏。"
        effective_cfg.convert_to_mathtype = False
        result.warnings.append(msg)
        _emit("warn", f"      [告警] {msg}")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_fd, tmp_name = tempfile.mkstemp(prefix=".geshishua_", suffix=".docx", dir=str(output_path.parent))
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)

    try:
        _emit("info", f"[1/2] 正在执行样式、图表与自动编号排版：{input_path.name}")
        dstats = process_docx(input_path, tmp_path, effective_cfg, paragraph_overrides=paragraph_overrides)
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

        need_word_com = effective_cfg.convert_to_mathtype or effective_cfg.update_fields_via_word
        if need_word_com:
            _emit("info", "[2/2] 正在调用本机 Word 执行 MathType 公式转换与全篇域刷新…")
            cstats = process_word_com(
                tmp_path,
                effective_cfg,
                log=_emit,
                protected_para_indices=set(dstats.protected_para_indices),
            )
            result.com_stats = cstats
            result.warnings.extend(cstats.warnings)
            for w in cstats.warnings:
                _emit("warn", f"      [告警] {w}")

            # 双保险回退：若前置探测通过但 Word 启动后 MathType 实际未启用，重跑 Phase 1 保留原生 OMML 不退化
            if effective_cfg.convert_to_mathtype and not cstats.mathtype_available:
                fb_msg = "Word 中 MathType 未处于启用状态，已自动回退重新生成以保留原生公式不退化为纯文本。"
                result.warnings.append(fb_msg)
                _emit("warn", f"      [告警] {fb_msg}")
                safe_cfg = copy.deepcopy(effective_cfg)
                safe_cfg.convert_to_mathtype = False
                process_docx(input_path, tmp_path, safe_cfg, paragraph_overrides=paragraph_overrides)
                if safe_cfg.update_fields_via_word:
                    process_word_com(
                        tmp_path,
                        safe_cfg,
                        log=_emit,
                        protected_para_indices=set(dstats.protected_para_indices),
                    )
        else:
            _emit("info", "[2/2] 已跳过 Word COM 后处理（未勾选公式转换与域刷新）。")

        # 原子提交临时文件到最终目标路径
        shutil.move(str(tmp_path), str(output_path))
        _emit("ok", f"✔ 处理完成，已保存至：{output_path}")
        return result

    except Exception as exc:
        result.success = False
        result.error_message = str(exc)
        _emit("error", f"✖ 处理失败（{input_path.name}）：{exc}")
        return result
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass
