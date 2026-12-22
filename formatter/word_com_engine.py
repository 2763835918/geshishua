"""Phase 2: Windows Word COM 自动化引擎（MathType 静默转公式 + 全篇域更新）。"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, List, Optional, Set, Tuple

from .config import FormatConfig
from .docx_engine import MT_MARK_END, MT_MARK_START


LogCallback = Callable[[str, str], None]

# 仅匹配 Phase 1 生成的内部标记公式（⟦MT⟧$...$⟦/MT⟧）
RE_MARKED_TEX = re.compile(
    rf"{re.escape(MT_MARK_START)}(\$\$[^$]+?\$\$|\$(?!\s)(?:[^$\\\r\n]|\\.)+?(?<!\s)\$){re.escape(MT_MARK_END)}"
)

# 匹配 $$...$$、\[...\]、$...$（行内 $...$ 不跨越中文句读标点与换行，防止单美元货币与后续公式误配对）
RE_TEX_SPAN = re.compile(
    r"(\$\$[^$]+?\$\$|\\\[[\s\S]+?\\\]|\$(?!\s)(?:[^$\\\r\n，。；！？]|\\.)+?(?<!\s)\$)"
)

# 同时匹配内部标记公式与普通 LaTeX 公式
RE_ALL_TEX_SPAN = re.compile(
    rf"({re.escape(MT_MARK_START)}(?:\$\$[^$]+?\$\$|\$(?!\s)(?:[^$\\\r\n]|\\.)+?(?<!\s)\$){re.escape(MT_MARK_END)}"
    r"|\$\$[^$]+?\$\$|\\\[[\s\S]+?\\\]|\$(?!\s)(?:[^$\\\r\n，。；！？]|\\.)+?(?<!\s)\$)"
)


def is_mathtype_plugin_installed() -> bool:
    """快速前置检测本机 Word 启动目录中是否存在 MathType 加载项（<1ms，不启动 Word）。"""
    appdata = os.environ.get("APPDATA", "")
    candidates = []
    if appdata:
        candidates.append(Path(appdata) / "Microsoft" / "Word" / "STARTUP")
    for base in (os.environ.get("ProgramFiles(x86)", ""), os.environ.get("ProgramFiles", "")):
        if base:
            candidates.append(Path(base) / "MathType" / "Office Support" / "64")
            candidates.append(Path(base) / "MathType" / "Office Support" / "32")
    for d in candidates:
        if d.exists():
            for p in d.glob("MathType*.dot*"):
                if p.is_file():
                    return True
    return False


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


def _update_all_fields(wdoc) -> Tuple[bool, List[str]]:
    """
    全篇刷新正文、页眉页脚、文本框中的全部 Word 域（SEQ / STYLEREF / REF）。
    返回: (all_ok, warnings)
    """
    errors: List[str] = []
    any_succeeded = False

    try:
        rc = wdoc.Fields.Update()
        if rc and int(rc) != 0:
            errors.append(f"正文域刷新存在未更新项（Word 返回第 {rc} 个域异常）。")
        else:
            any_succeeded = True
    except Exception as exc:
        errors.append(f"正文域刷新失败：{exc}")

    try:
        for story in wdoc.StoryRanges:
            curr = story
            while curr is not None:
                try:
                    rc = curr.Fields.Update()
                    if rc and int(rc) != 0:
                        errors.append(f"扩展区域（页眉/页脚/文本框）域刷新异常（返回值 {rc}）。")
                    else:
                        any_succeeded = True
                except Exception as exc:
                    errors.append(f"扩展区域域刷新失败：{exc}")
                try:
                    curr = curr.NextStoryRange
                except Exception:
                    break
    except Exception as exc:
        errors.append(f"遍历文档 StoryRanges 失败：{exc}")

    return (any_succeeded and not errors), errors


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


def _escape_word_find_text(s: str) -> str:
    """在 Word Range.Find（非通配符模式）中，'^' 是特殊转义前缀，需转义为 '^^'。"""
    return s.replace("^", "^^")


def _locate_token_range(wdoc, para, raw_token: str, search_start: int):
    """
    使用 Word 原生 Range.Find 在段落内精确定位 raw_token 的真实 Story 坐标。
    彻底避免段落含 REF/SEQ 域、书签或 InlineShape 时 `p_range.Start + m.start()` 偏移错位导致的“无法删除范围”错误。
    """
    p_rng = para.Range
    p_end = p_rng.End

    if search_start >= p_end:
        return None

    esc = _escape_word_find_text(raw_token)
    if len(esc) <= 250:
        r = wdoc.Range(search_start, p_end)
        f = r.Find
        f.ClearFormatting()
        f.MatchWildcards = False
        f.MatchCase = True
        f.Forward = True
        f.Wrap = 0  # wdFindStop
        if f.Execute(FindText=esc):
            if r.Start >= search_start and r.End <= p_end:
                return wdoc.Range(r.Start, r.End)
        return None

    # 超长公式（>250 字符，如两行 array 公式）：分段定位首尾再校验
    prefix = _escape_word_find_text(raw_token[:100])
    suffix = _escape_word_find_text(raw_token[-100:])
    r1 = wdoc.Range(search_start, p_end)
    f1 = r1.Find
    f1.ClearFormatting()
    f1.MatchWildcards = False
    f1.MatchCase = True
    f1.Forward = True
    f1.Wrap = 0
    if not f1.Execute(FindText=prefix) or r1.Start < search_start or r1.End > p_end:
        return None

    r2 = wdoc.Range(r1.End, p_end)
    f2 = r2.Find
    f2.ClearFormatting()
    f2.MatchWildcards = False
    f2.MatchCase = True
    f2.Forward = True
    f2.Wrap = 0
    if not f2.Execute(FindText=suffix) or r2.End > p_end:
        return None

    cand = wdoc.Range(r1.Start, r2.End)
    if cand.Text == raw_token:
        return cand
    return None


def _convert_tex_in_paragraph(
    word_app,
    wdoc,
    para,
    stats: WordComStats,
    include_raw_latex: bool = True,
    on_progress: Optional[Callable[[], None]] = None,
) -> None:
    r"""
    在单个 Word 段落内将待转换的公式（Phase 1 标记的 ⟦MT⟧$...$⟦/MT⟧，以及当 include_raw_latex=True 时的
    原生 $$...$$ / \[...\] / $...$）静默替换为真正的 MathType OLE 公式对象。
    """
    p_range = para.Range
    text = p_range.Text
    if include_raw_latex:
        if "$" not in text and r"\[" not in text and MT_MARK_START not in text:
            return
        pattern = RE_ALL_TEX_SPAN
    else:
        if MT_MARK_START not in text:
            return
        pattern = RE_MARKED_TEX

    matches = list(pattern.finditer(text))
    if not matches:
        return

    search_start = p_range.Start
    for m in matches:
        raw_token = m.group(0)
        is_marked = raw_token.startswith(MT_MARK_START) and raw_token.endswith(MT_MARK_END)
        token = raw_token[len(MT_MARK_START) : -len(MT_MARK_END)] if is_marked else raw_token

        # 统一规范为单 $...$，避免 MTCommand_TeXToggle 在含制表位/编号的段落中残留外层 $
        if token.startswith("$$") and token.endswith("$$"):
            inner = token[2:-2].strip()
        elif token.startswith(r"\[") and token.endswith(r"\]"):
            inner = token[2:-2].strip()
        else:
            inner = token[1:-1].strip()
            if not is_marked and _looks_like_currency(inner):
                continue

        if not inner:
            continue

        try:
            target_rng = _locate_token_range(wdoc, para, raw_token, search_start)
            if target_rng is None:
                stats.equations_failed += 1
                stats.warnings.append(f"公式未能精确定位（{token[:30]}）")
                continue

            start_pos = target_rng.Start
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
                search_start = start_pos + 1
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
                    search_start = start_pos + 1
                else:
                    stats.equations_failed += 1
                    search_start = replace_rng.End
                    stats.warnings.append(f"公式未能转为 MathType 对象（{token[:30]}）")
        except Exception as exc:
            stats.equations_failed += 1
            stats.warnings.append(f"公式转 MathType 失败（{token[:30]}）：{exc}")
        finally:
            if on_progress is not None:
                on_progress()


def process_word_com(
    docx_path: Path,
    config: FormatConfig,
    log: Optional[LogCallback] = None,
    protected_para_indices: Optional[Set[int]] = None,
) -> WordComStats:
    """在后台调用本机 Microsoft Word 执行 MathType 公式转换与全篇域刷新。"""
    import pythoncom
    import win32com.client

    def _emit(level: str, msg: str) -> None:
        if log is not None:
            log(level, msg)

    stats = WordComStats()
    protected = protected_para_indices or set()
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
                # 线性枚举 wdoc.Paragraphs（避免 wdoc.Paragraphs(idx) 的 O(N^2) COM 随机索引开销），
                # 先筛选出真正包含待转公式的段落并统计总数，便于实时输出进度
                scan_pattern = RE_ALL_TEX_SPAN if config.convert_latex_equations else RE_MARKED_TEX
                target_para_indices: List[int] = []
                total_candidates = 0
                for idx, para in enumerate(wdoc.Paragraphs, start=1):
                    if idx in protected:
                        continue
                    try:
                        p_txt = para.Range.Text
                    except Exception:
                        continue
                    if config.convert_latex_equations:
                        if "$" not in p_txt and r"\[" not in p_txt and MT_MARK_START not in p_txt:
                            continue
                    else:
                        if MT_MARK_START not in p_txt:
                            continue
                    m_cnt = len(scan_pattern.findall(p_txt))
                    if m_cnt > 0:
                        target_para_indices.append(idx)
                        total_candidates += m_cnt

                _emit(
                    "info",
                    f"      已检测到 MathType 插件，共 {total_candidates} 处待转换公式，正在静默转换…",
                )
                processed_eq = [0]

                def _on_eq_step() -> None:
                    processed_eq[0] += 1
                    if total_candidates >= 20 and (
                        processed_eq[0] % 10 == 0 or processed_eq[0] == total_candidates
                    ):
                        _emit("info", f"      MathType 转换进度：{processed_eq[0]} / {total_candidates}…")

                for idx in target_para_indices:
                    if idx > wdoc.Paragraphs.Count:
                        continue
                    _convert_tex_in_paragraph(
                        word_app,
                        wdoc,
                        wdoc.Paragraphs(idx),
                        stats,
                        include_raw_latex=config.convert_latex_equations,
                        on_progress=_on_eq_step,
                    )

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

                    for p in wdoc.Paragraphs:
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
            ok, field_errs = _update_all_fields(wdoc)
            stats.fields_updated = ok
            stats.warnings.extend(field_errs)
            if ok:
                _emit("info", "      已完成全篇域刷新（自动编号与交叉引用已生效）。")
            else:
                _emit("warn", "      全篇域刷新存在异常，部分编号/交叉引用可能需在 Word 中按 Ctrl+A 再按 F9 手动更新。")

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
