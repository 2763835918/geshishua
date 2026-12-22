"""Phase 2: Windows Word COM 自动化引擎（MathType 静默转公式 + 全篇域更新）。"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, List, Optional

from .config import FormatConfig


LogCallback = Callable[[str, str], None]

# 匹配 $$...$$、\[...\]、$...$（行内 $...$ 不跨越中文句读标点与换行，防止单美元货币与后续公式误配对）
RE_TEX_SPAN = re.compile(
    r"(\$\$[^$]+?\$\$|\\\[[\s\S]+?\\\]|\$(?!\s)(?:[^$\\\r\n，。；！？]|\\.)+?(?<!\s)\$)"
)


@dataclass
class WordComStats:
    mathtype_available: bool = False
    equations_converted: int = 0
    equations_failed: int = 0
    fields_updated: bool = False
    warnings: List[str] = field(default_factory=list)


def _looks_like_currency(tex_inner: str) -> bool:
    """过滤诸如 $100 或 $12.50 等货币文本，避免误伤普通正文。"""
    s = tex_inner.strip()
    return bool(re.fullmatch(r"\d+(?:,\d{3})*(?:\.\d+)?", s))


def _is_mathtype_loaded(word_app) -> bool:
    try:
        for addin in word_app.AddIns:
            if addin.Installed and "mathtype" in str(addin.Name).lower():
                return True
    except Exception:
        pass
    return False


def _update_all_fields(wdoc) -> None:
    """全篇刷新正文、页眉页脚、文本框中的全部 Word 域（SEQ / STYLEREF / REF）。"""
    try:
        wdoc.Fields.Update()
    except Exception:
        pass

    try:
        for story in wdoc.StoryRanges:
            curr = story
            while curr is not None:
                try:
                    curr.Fields.Update()
                except Exception:
                    pass
                try:
                    curr = curr.NextStoryRange
                except Exception:
                    break
    except Exception:
        pass


def _convert_via_scratch_paragraph(word_app, wdoc, target_rng, normalized: str) -> bool:
    """当表格单元格内原地 TeXToggle 失败时，借用文档末尾临时段落转换后无缝剪贴回原位。"""
    before_shapes = wdoc.InlineShapes.Count
    end_rng = wdoc.Range(wdoc.Content.End - 1, wdoc.Content.End - 1)
    end_rng.InsertParagraphAfter()
    scratch_p = wdoc.Paragraphs(wdoc.Paragraphs.Count)
    scratch_p.Range.Text = normalized
    sr = scratch_p.Range
    wdoc.Range(sr.Start + 1, sr.Start + 1).Select()
    word_app.Run("MTCommand_TeXToggle")

    converted = wdoc.InlineShapes.Count > before_shapes
    if converted:
        # 将临时段落中生成的 MathType 对象复制到目标位置
        shape_rng = wdoc.Paragraphs(wdoc.Paragraphs.Count).Range
        shape_rng.End = shape_rng.End - 1  # 排除段落标记 \r
        shape_rng.Copy()
        target_rng.Paste()
    # 清理临时段落
    try:
        wdoc.Paragraphs(wdoc.Paragraphs.Count).Range.Delete()
    except Exception:
        pass
    return converted


def _convert_tex_in_paragraph(word_app, wdoc, para, stats: WordComStats) -> None:
    r"""
    在单个 Word 段落内将所有 LaTeX 公式（$$...$$ / \[...\] / $...$）
    静默替换为真正的 MathType OLE 公式对象，同时保留段落其余文字与制表位编号。
    """
    # 从后往前替换，避免前面长度变化导致后续字符索引偏移
    p_range = para.Range
    text = p_range.Text
    if "$" not in text and r"\[" not in text:
        return

    matches = list(RE_TEX_SPAN.finditer(text))
    if not matches:
        return

    for m in reversed(matches):
        token = m.group(0)
        # 统一规范为单 $...$，避免 MTCommand_TeXToggle 在含制表位/编号的段落中残留外层 $
        if token.startswith("$$") and token.endswith("$$"):
            inner = token[2:-2].strip()
        elif token.startswith(r"\[") and token.endswith(r"\]"):
            inner = token[2:-2].strip()
        else:
            inner = token[1:-1].strip()
            if _looks_like_currency(inner):
                continue

        if not inner:
            continue

        start_pos = p_range.Start + m.start()
        end_pos = p_range.Start + m.end()
        try:
            target_rng = wdoc.Range(start_pos, end_pos)
            normalized = f"${inner}$"
            if target_rng.Text != normalized:
                target_rng.Text = normalized
                target_rng = wdoc.Range(start_pos, start_pos + len(normalized))

            before_shapes = wdoc.InlineShapes.Count
            # 将光标置于 $ 内部再调用 MTCommand_TeXToggle
            wdoc.Range(start_pos + 1, start_pos + 1).Select()
            word_app.Run("MTCommand_TeXToggle")

            if wdoc.InlineShapes.Count > before_shapes:
                stats.equations_converted += 1
            else:
                # 若原地转换未生效（如表格特殊单元格），先恢复干净文本再走临时段落无缝回退
                # MathType 失败时偶尔会在末尾多出一个 '.'，同步清理
                cur_end = min(wdoc.Content.End - 1, start_pos + len(normalized) + 2)
                probe_rng = wdoc.Range(start_pos, cur_end)
                if probe_rng.Text.startswith(f"{normalized}."):
                    replace_rng = wdoc.Range(start_pos, start_pos + len(normalized) + 1)
                else:
                    replace_rng = wdoc.Range(start_pos, start_pos + len(normalized))

                if _convert_via_scratch_paragraph(word_app, wdoc, replace_rng, normalized):
                    stats.equations_converted += 1
                else:
                    stats.equations_failed += 1
                    stats.warnings.append(f"公式未能转为 MathType 对象（{token[:30]}）")
        except Exception as exc:
            stats.equations_failed += 1
            stats.warnings.append(f"公式转 MathType 失败（{token[:30]}）：{exc}")


def process_word_com(
    docx_path: Path,
    config: FormatConfig,
    log: Optional[LogCallback] = None,
) -> WordComStats:
    """在后台调用本机 Microsoft Word 执行 MathType 公式转换与全篇域刷新。"""
    import pythoncom
    import win32com.client

    def _emit(level: str, msg: str) -> None:
        if log is not None:
            log(level, msg)

    stats = WordComStats()
    pythoncom.CoInitialize()
    word_app = None
    wdoc = None
    try:
        word_app = win32com.client.DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = 0  # wdAlertsNone
        try:
            word_app.ScreenUpdating = False
        except Exception:
            pass

        wdoc = word_app.Documents.Open(str(docx_path.resolve()))

        if config.convert_to_mathtype and (
            config.convert_omml_equations or config.convert_latex_equations or config.convert_plain_text_equations
        ):
            stats.mathtype_available = _is_mathtype_loaded(word_app)
            if not stats.mathtype_available:
                stats.warnings.append(
                    "未检测到已加载的 MathType Word 插件（MathType Commands），已跳过公式转换。"
                )
            else:
                _emit("info", "      已检测到 MathType 插件，正在静默转换公式…")
                # Word COM 的 wdoc.Paragraphs 已包含正文段落与表格单元格内的全部段落
                para_count = wdoc.Paragraphs.Count
                for idx in range(1, para_count + 1):
                    _convert_tex_in_paragraph(word_app, wdoc, wdoc.Paragraphs(idx), stats)

                # 若开启基线/行距保护：
                # 1) 独立公式段落（带制表位）：单倍行距 + 超宽公式自动等比微缩防编号掉到下一行居中
                # 2) 含行内 MathType 公式的正文段落：若行距为固定值(4)，自动改为最小值(3)
                if config.fix_equation_baseline:
                    try:
                        ps = wdoc.PageSetup
                        printable_pt = float(ps.PageWidth - ps.LeftMargin - ps.RightMargin)
                    except Exception:
                        printable_pt = 415.0  # A4 默认可用宽度 ~14.65cm

                    max_eq_width_pt = max(200.0, printable_pt - 54.0)

                    for idx in range(1, wdoc.Paragraphs.Count + 1):
                        p = wdoc.Paragraphs(idx)
                        if p.Range.InlineShapes.Count > 0:
                            try:
                                if "\t" in p.Range.Text:
                                    p.Format.LineSpacingRule = 0  # wdLineSpaceSingle
                                    # 检查独立公式是否超宽导致右侧编号换行
                                    if p.Range.InlineShapes.Count == 1:
                                        sh = p.Range.InlineShapes(1)
                                        w_pt = float(sh.Width)
                                        if w_pt > max_eq_width_pt:
                                            ratio = max_eq_width_pt / w_pt
                                            if ratio >= 0.78:
                                                # 轻度超宽：等比微缩，让公式和右侧编号稳稳保持同一行
                                                sh.LockAspectRatio = True
                                                sh.Width = max_eq_width_pt
                                            else:
                                                # 极端超宽：最多缩至 80% 保证可读，移除居中制表位使编号在行末右对齐
                                                sh.LockAspectRatio = True
                                                sh.Width = min(w_pt * 0.80, printable_pt - 6.0)
                                                try:
                                                    p.Format.TabStops.ClearAll()
                                                    # 2 = wdAlignTabRight
                                                    p.Format.TabStops.Add(printable_pt, 2)
                                                except Exception:
                                                    pass
                                elif p.Format.LineSpacingRule == 4:  # wdLineSpaceExactly
                                    p.Format.LineSpacingRule = 3  # wdLineSpaceAtLeast
                            except Exception:
                                pass

                _emit(
                    "info",
                    f"      MathType 转换完成：成功 {stats.equations_converted} 个"
                    + (f"，失败 {stats.equations_failed} 个" if stats.equations_failed else ""),
                )

        if config.update_fields_via_word:
            _update_all_fields(wdoc)
            stats.fields_updated = True
            _emit("info", "      已完成全篇域刷新（自动编号与交叉引用已生效）。")

        wdoc.Save()
    finally:
        if wdoc is not None:
            try:
                wdoc.Close(False)
            except Exception:
                pass
        if word_app is not None:
            try:
                word_app.Quit(False)
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return stats
