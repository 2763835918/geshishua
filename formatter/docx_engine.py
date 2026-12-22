"""Phase 1: 基于 python-docx 的文档排版、图表居中、三线表、自动编号与交叉引用引擎。"""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

from .config import FormatConfig, TextStyleConfig
from .omml_to_latex import SYMBOL_MAP, omml_to_latex


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O_NS = "urn:schemas-microsoft-com:office:office"

# Phase 1 生成的待转 MathType 内部标记（供 Phase 2 精准区分来源，严格遵守独立开关）
MT_MARK_START = "\u27e6MT\u27e7"
MT_MARK_END = "\u27e6/MT\u27e7"


ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


@dataclass
class AnchorItem:
    kind: str  # "fig" | "tbl" | "eq"
    old_num: str
    bookmark: str
    block_idx: int
    display_text: str


@dataclass
class ParagraphAnalysisItem:
    para_idx: int  # 顶层段落索引（与 paragraph_overrides 键一致）
    role: str  # "skip" | "h1" | "h2" | "h3" | "body" | "caption" | "figure" | "equation"
    reason: str  # 识别依据说明
    text: str  # 段落文本预览
    editable: bool = True  # 图片/独立公式/题注默认不可改分类


@dataclass
class DocxProcessStats:
    front_blocks_skipped: int = 0
    headings_formatted: int = 0
    headings_promoted: int = 0
    body_paragraphs_formatted: int = 0
    figures_centered: int = 0
    tables_formatted: int = 0
    fig_captions_numbered: int = 0
    tbl_captions_numbered: int = 0
    missing_captions_added: int = 0
    cross_refs_replaced: int = 0
    cross_refs_relative: int = 0
    equations_numbered: int = 0
    eq_cross_refs_replaced: int = 0
    protected_para_indices: List[int] = field(default_factory=list)  # 1-based Word COM 段落索引
    warnings: List[str] = field(default_factory=list)


# 标题正则（用于将纯文本标题提升为 Word 标题 1/2/3）
RE_H1_PATTERNS = [
    re.compile(r"^第[一二三四五六七八九十百0-9]+[章部分]\s*\S+"),
    re.compile(r"^[一二三四五六七八九十]+[、.．]\s*\S+"),
    re.compile(r"^(\d+)[、.．]?\s+[^\d\s].*$"),
]
RE_H2_PATTERNS = [
    re.compile(r"^\d+\.\d+\.?\s*\S+"),
    re.compile(r"^[（(][一二三四五六七八九十]+[)）]\s*\S+"),
]
RE_H3_PATTERNS = [
    re.compile(r"^\d+\.\d+\.\d+\.?\s*\S+"),
]

# 兼容常见连字符/长短横线（ASCII -、en-dash –、em-dash —、数学减号 −、全角 －）及小数点
DASH_CHARS = r"\-\u2010-\u2015\u2212\uff0d."
RE_DASH_NORM = re.compile(r"[\u2010-\u2015\u2212\uff0d.]")

# 题注正则：以 图/表 开头，后接编号（如 图1、图 1-1、表2.1、图7–2），允许有空格与题注正文
RE_FIG_CAPTION = re.compile(rf"^图\s*([0-9]+(?:[{DASH_CHARS}][0-9]+)?)\s*(.*)$")
RE_TBL_CAPTION = re.compile(rf"^表\s*([0-9]+(?:[{DASH_CHARS}][0-9]+)?)\s*(.*)$")
# 若“图X/表X”后紧跟正文谓语/虚词，则属于普通正文句子而非题注
RE_CAPTION_BODY_VERB = re.compile(
    r"^(?:显示|给出|展示|表明|列出|说明|描述|对比|比较|总结|汇总|反映|揭示|可见|可知|中|的|是|为|分别|如|和|与|及|、|，|。)"
)


def _match_caption_paragraph(para: Paragraph, text: str) -> Optional[Tuple[str, str, str]]:
    """
    精准判断段落是否为图注或表注，避免把“图1显示了试验结果。”等正文误判为题注。
    返回: (kind["fig"|"tbl"], raw_num, title_text) 或 None
    """
    if not text or len(text) > 120:
        return None
    m_fig = RE_FIG_CAPTION.match(text)
    m_tbl = RE_TBL_CAPTION.match(text)
    if not m_fig and not m_tbl:
        return None
    kind = "fig" if m_fig else "tbl"
    m = m_fig if m_fig else m_tbl
    raw_num = _normalize_num(m.group(1))
    rest = m.group(2).strip()

    # 若段落本身已是 Word 题注样式，直接放行
    st_name = (para.style.name or "").strip().lower()
    if st_name in ("caption", "题注"):
        return kind, raw_num, rest

    # 正文句子通常以句末标点结尾，或紧跟“显示/给出/列出/中/的”等谓语
    if text[-1] in "。！？；":
        return None
    if rest and RE_CAPTION_BODY_VERB.match(rest):
        return None
    return kind, raw_num, rest

# 独立 LaTeX 公式段落正则：$$...$$ 或 \[...\]，末尾可带手打编号 (1) / （1-1） / [1]
RE_DISPLAY_LATEX = re.compile(
    rf"^\s*(\$\$[\s\S]+?\$\$|\\\[[\s\S]+?\\\])\s*(?:[（(\[]\s*([0-9]+(?:[{DASH_CHARS}][0-9]+)?)\s*[）)\]])?\s*$"
)
RE_MANUAL_EQ_NUM = re.compile(rf"^\s*[（(\[]\s*([0-9]+(?:[{DASH_CHARS}][0-9]+)?)\s*[）)\]]\s*$")
RE_TRAILING_EQ_NUM = re.compile(rf"\s*[（(\[]\s*([0-9]+(?:[{DASH_CHARS}][0-9]+)?)\s*[）)\]]\s*$")

# 纯文本独立公式特征（含关系符 + 数学运算符/下标/函数，不含长中文句子）
RE_EQ_RELATION = re.compile(r"[=≤≥≈≠∝≡<>]")
RE_EQ_MATH_OP = re.compile(r"[+\-−×÷·⋅/^_∑∏∫√±α-ωΑ-Ω]|[A-Za-z_][A-Za-z0-9_]*\([^()]*\)")
RE_CJK_CHAR = re.compile(r"[\u4e00-\u9fff]")
RE_MULTI_SUB = re.compile(r"([A-Za-z0-9\)\]}])_([A-Za-z0-9]{2,})")
# 行内纯文本公式候选片段（连续无空格的数学/变量符号串，允许内部含括号/下标/运算符/希腊字母）
RE_INLINE_PLAIN_EQ_TOKEN = re.compile(
    r"(?<![A-Za-z0-9_.$\\])"
    r"[A-Za-z0-9α-ωΑ-ΩΔΣΠΩ‖|(]"
    r"[A-Za-z0-9_^{}()\[\]|‖·⋅×÷±+\-−=≤≥≈≠∈∉⊂⊆∪∩∼~°α-ωΑ-ΩΔΣΠΩ/.,:]*"
    r"[A-Za-z0-9α-ωΑ-Ω°)\]}|‖]"
)
RE_INLINE_STRONG_MATH = re.compile(r"[=≤≥≈≠∈∉⊂⊆∪∩‖±∑∏∫√^~∼]|[α-ωΑ-ΩΔ]")
RE_INLINE_SUB_VAR = re.compile(r"\b[A-Za-zα-ωΑ-ΩΔ]{1,3}_[A-Za-z0-9]{1,8}\b")
RE_FILENAME_LIKE = re.compile(r"\.(?:mat|png|jpg|jpeg|gif|pdf|docx|doc|py|json|yaml|yml|txt|csv|exe|bat)\b|https?://|www\.", re.IGNORECASE)

# 正文交叉引用正则
RE_FIG_TBL_REF = re.compile(rf"(如|见)?(图|表)\s*([0-9]+(?:[{DASH_CHARS}][0-9]+)?)")
RE_EQ_REF = re.compile(rf"(公式|式)\s*([（(])\s*([0-9]+(?:[{DASH_CHARS}][0-9]+)?)\s*([）)])")


# 目录标题正则（如“目录”“目 录”“Contents”）
RE_TOC_TITLE = re.compile(r"^(?:目\s*录|contents|table\s+of\s+contents)$", re.IGNORECASE)


def _is_toc_paragraph(para: Paragraph) -> bool:
    """判断段落是否属于 Word 目录（TOC 样式、TOC 域或“目录”标题）。"""
    style_name = (para.style.name or "").strip().lower()
    if style_name.startswith("toc") or style_name.startswith("目录"):
        return True
    for instr in para._p.iter(qn("w:instrText")):
        if instr.text and instr.text.strip().upper().startswith("TOC"):
            return True
    text = para.text.strip()
    if text and RE_TOC_TITLE.match(text):
        return True
    return False


def _get_effective_run_size_pt(run_el, para: Paragraph, default_pt: float = 11.0) -> float:
    rPr = run_el.find(qn("w:rPr"))
    if rPr is not None:
        sz = rPr.find(qn("w:sz"))
        if sz is not None and sz.get(qn("w:val")):
            try:
                return int(sz.get(qn("w:val"))) / 2.0
            except ValueError:
                pass
    try:
        if para.style and para.style.font and para.style.font.size:
            return float(para.style.font.size.pt)
    except Exception:
        pass
    return default_pt


def _is_run_bold(run_el, para: Paragraph) -> bool:
    rPr = run_el.find(qn("w:rPr"))
    if rPr is not None:
        b = rPr.find(qn("w:b"))
        if b is not None:
            val = b.get(qn("w:val"))
            return val not in ("0", "false", "False")
    try:
        if para.style and para.style.font and para.style.font.bold is not None:
            return bool(para.style.font.bold)
    except Exception:
        pass
    return False


def _paragraph_visual_metrics(para: Paragraph, default_pt: float = 11.0) -> Tuple[float, bool]:
    """返回段落的(主导字号pt, 是否整行加粗)。"""
    size_weights: Dict[float, int] = {}
    has_text = False
    all_bold = True
    for r_el in para._p.findall(qn("w:r")):
        t_str = "".join(t.text or "" for t in r_el.findall(qn("w:t"))).strip()
        if not t_str:
            continue
        has_text = True
        pt = _get_effective_run_size_pt(r_el, para, default_pt)
        size_weights[pt] = size_weights.get(pt, 0) + len(t_str)
        if not _is_run_bold(r_el, para):
            all_bold = False
    if not has_text:
        return default_pt, False
    dom_pt = max(size_weights.items(), key=lambda kv: kv[1])[0]
    return dom_pt, all_bold


def _estimate_body_baseline(blocks: list, doc: Document) -> Tuple[float, bool]:
    """统计全文出现字符数最多的字号作为正文基准字号，同时判断正文是否普遍加粗。"""
    size_chars: Dict[float, int] = {}
    bold_chars = 0
    total_chars = 0
    for el in blocks:
        if el.tag != qn("w:p"):
            continue
        para = Paragraph(el, doc._body)
        if _get_heading_level_from_style(para) is not None or _is_toc_paragraph(para):
            continue
        for r_el in el.findall(qn("w:r")):
            t_str = "".join(t.text or "" for t in r_el.findall(qn("w:t"))).strip()
            if not t_str:
                continue
            pt = _get_effective_run_size_pt(r_el, para, 11.0)
            size_chars[pt] = size_chars.get(pt, 0) + len(t_str)
            total_chars += len(t_str)
            if _is_run_bold(r_el, para):
                bold_chars += len(t_str)
    if not size_chars:
        return 11.0, False
    body_pt = max(size_chars.items(), key=lambda kv: kv[1])[0]
    body_mostly_bold = total_chars > 0 and (bold_chars / total_chars) > 0.5
    return body_pt, body_mostly_bold


def _is_visual_heading_candidate(para: Paragraph) -> bool:
    t = para.text.strip()
    if not t or len(t) > 40:
        return False
    if t[-1] in "。！？；，,.;!?：:":
        return False
    if RE_FIG_CAPTION.match(t) or RE_TBL_CAPTION.match(t) or _is_toc_paragraph(para):
        return False
    if re.search(r"(?:\.{3,}|…{2,}|·{3,}|\t)\s*\d+\s*$", t):
        return False
    if _has_image(para._p) or _has_omml(para._p) or _has_mathtype_ole(para._p):
        return False
    if RE_DISPLAY_LATEX.match(t):
        return False
    return True


def _build_visual_heading_map(blocks: list, doc: Document, config: FormatConfig) -> Dict[object, Tuple[int, str]]:
    """
    基于全文基准字号与整行加粗特征，为无样式无编号的短行分配候选标题层级。
    返回: {p_el: (level, reason)}
    """
    if not config.detect_headings_by_visual:
        return {}

    body_pt, body_mostly_bold = _estimate_body_baseline(blocks, doc)
    candidates: List[Tuple[object, float, bool]] = []
    larger_sizes = set()

    for el in blocks:
        if el.tag != qn("w:p"):
            continue
        para = Paragraph(el, doc._body)
        if _get_heading_level_from_style(para) is not None:
            continue
        if config.detect_headings_by_regex and _detect_heading_level_by_text(para.text.strip()) is not None:
            continue
        if not _is_visual_heading_candidate(para):
            continue
        p_pt, is_bold = _paragraph_visual_metrics(para, body_pt)
        if p_pt >= body_pt + 1.5:
            larger_sizes.add(p_pt)
            candidates.append((el, p_pt, is_bold))
        elif is_bold and not body_mostly_bold:
            candidates.append((el, p_pt, True))

    sorted_larger = sorted(larger_sizes, reverse=True)
    result: Dict[object, Tuple[int, str]] = {}
    for el, p_pt, is_bold in candidates:
        if p_pt >= body_pt + 1.5:
            rank = sorted_larger.index(p_pt)
            level = min(3, rank + 1)
            result[el] = (level, f"视觉-大字号({p_pt:g}pt)")
        elif is_bold:
            # 若文档已有2个以上大字号级别则归为三级，否则归为二级
            level = 3 if len(sorted_larger) >= 2 else 2
            result[el] = (level, "视觉-整行加粗")
    return result


def _classify_heading_level(
    para: Paragraph,
    text: str,
    config: FormatConfig,
    visual_map: Optional[Dict[object, Tuple[int, str]]] = None,
    override_role: Optional[str] = None,
) -> Tuple[Optional[int], str]:
    """
    统一标题分类函数（供 _find_body_start_index、analyze_docx_structure、process_docx 共用）。
    优先级：手动覆写 > 已有标题样式 > 自定义规则 > 编号规则 > Word自动编号 > 视觉特征。
    """
    if override_role == "body":
        return None, "手动指定"
    if override_role in ("h1", "h2", "h3"):
        return int(override_role[1]), "手动指定"

    h_level = _get_heading_level_from_style(para)
    if h_level is not None:
        return h_level, "已有标题样式"

    if text:
        c_hit = _detect_heading_by_custom_rules(text, config)
        if c_hit is not None:
            return c_hit[0], c_hit[1]
        if config.detect_headings_by_regex:
            r_lvl = _detect_heading_level_by_text(text)
            if r_lvl is not None:
                return r_lvl, "编号规则"

    n_hit = _detect_heading_by_numpr(para, config)
    if n_hit is not None:
        return n_hit[0], n_hit[1]

    if visual_map and para._p in visual_map:
        return visual_map[para._p]

    return None, "正文"


def _find_body_start_index(
    blocks: list, doc: Document, config: FormatConfig, visual_map: Optional[Dict[object, Tuple[int, str]]] = None
) -> int:
    """
    确定正文起始块索引（自动跳过封面与目录）：
    - 先找到最后一个目录段落之后的索引 after_last_toc；
    - 再从 after_last_toc 之后使用统一分类器寻找第一个非目录的正文一级标题（优先非视觉一级标题，其次视觉大字号）；
    - 若存在目录，目录之前的大字号文本视作封面标题，不会误当正文起点。
    """
    if not config.skip_cover_and_toc:
        return 0

    after_last_toc = 0
    for idx, el in enumerate(blocks):
        if el.tag == qn("w:p") and _is_toc_paragraph(Paragraph(el, doc._body)):
            after_last_toc = idx + 1

    first_explicit_h1: Optional[int] = None
    first_visual_h1: Optional[int] = None

    for idx in range(after_last_toc, len(blocks)):
        el = blocks[idx]
        if el.tag != qn("w:p"):
            continue
        para = Paragraph(el, doc._body)
        if _is_toc_paragraph(para):
            continue

        lvl, reason = _classify_heading_level(para, para.text.strip(), config, visual_map)
        if lvl == 1:
            if reason.startswith("视觉-"):
                if first_visual_h1 is None:
                    first_visual_h1 = idx
            else:
                first_explicit_h1 = idx
                break

    if first_explicit_h1 is not None:
        return first_explicit_h1
    if first_visual_h1 is not None:
        return first_visual_h1
    return after_last_toc


def _detect_heading_by_custom_rules(text: str, config: FormatConfig) -> Optional[Tuple[int, str]]:
    """按用户自定义关键词/前缀及自定义正则识别标题。"""
    t = text.strip()
    if not t or len(t) > 60:
        return None
    if t[-1] in "。！？；，,.;!?":
        return None
    if re.search(r"(?:\.{3,}|…{2,}|·{3,}|\t)\s*\d+\s*$", t):
        return None

    # 1) 自定义关键词/前缀（精确匹配或作为前缀匹配）
    for level, kw_list in (
        (1, config.custom_h1_keywords),
        (2, config.custom_h2_keywords),
        (3, config.custom_h3_keywords),
    ):
        for kw in kw_list:
            k = kw.strip()
            if not k:
                continue
            if t.lower() == k.lower() or (len(k) >= 2 and t.lower().startswith(k.lower())):
                return level, f"自定义词({k})"

    # 2) 自定义正则（每行一条，支持 "1:^正则" / "2:^正则" / "3:^正则"，无前缀默认二级）
    if config.custom_heading_regex.strip():
        for raw_line in config.custom_heading_regex.splitlines():
            line = raw_line.strip()
            if not line:
                continue
            lvl = 2
            pat_str = line
            if len(line) > 2 and line[0] in ("1", "2", "3") and line[1] in (":", "："):
                lvl = int(line[0])
                pat_str = line[2:].strip()
            try:
                if pat_str and re.search(pat_str, t):
                    return lvl, "自定义正则"
            except re.error:
                continue
    return None


def _detect_heading_by_numpr(para: Paragraph, config: FormatConfig) -> Optional[Tuple[int, str]]:
    """识别使用 Word 自动编号/多级列表（<w:numPr>）的短行标题。"""
    if not config.detect_headings_by_numpr:
        return None
    t = para.text.strip()
    if not t or len(t) > 45:
        return None
    if t[-1] in "。！？；，,.;!?：:":
        return None
    if RE_FIG_CAPTION.match(t) or RE_TBL_CAPTION.match(t) or _is_toc_paragraph(para):
        return None
    pPr = para._p.find(qn("w:pPr"))
    if pPr is None:
        return None
    numPr = pPr.find(qn("w:numPr"))
    if numPr is None:
        return None
    ilvl_el = numPr.find(qn("w:ilvl"))
    ilvl = 0
    if ilvl_el is not None and ilvl_el.get(qn("w:val")) is not None:
        try:
            ilvl = int(ilvl_el.get(qn("w:val")))
        except ValueError:
            ilvl = 0
    level = min(3, max(1, ilvl + 1))
    return level, f"Word自动编号(L{level})"


def _normalize_num(num: str) -> str:
    return RE_DASH_NORM.sub("-", num).strip()


def _get_or_create_rPr(run_el):
    rPr = run_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        run_el.insert(0, rPr)
    return rPr


def _apply_run_font(run_el, style: TextStyleConfig) -> None:
    """设置单个 <w:r> 的中英文字体、字号、加粗、斜体。"""
    rPr = _get_or_create_rPr(run_el)

    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)

    # 清除主题字体属性，防止 Word 主题覆盖指定字体
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        if qn(f"w:{attr}") in rFonts.attrib:
            del rFonts.attrib[qn(f"w:{attr}")]

    rFonts.set(qn("w:eastAsia"), style.cn_font)
    rFonts.set(qn("w:ascii"), style.en_font)
    rFonts.set(qn("w:hAnsi"), style.en_font)
    rFonts.set(qn("w:cs"), style.en_font)

    half_pts = str(int(round(style.font_size_pt * 2)))
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), half_pts)

    for tag, flag in (("w:b", style.bold), ("w:bCs", style.bold), ("w:i", style.italic), ("w:iCs", style.italic)):
        el = rPr.find(qn(tag))
        if flag:
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            if qn("w:val") in el.attrib:
                del el.attrib[qn("w:val")]
        else:
            if el is not None:
                rPr.remove(el)
            # 显式设为 false 防止继承样式的粗体/斜体
            el = OxmlElement(tag)
            el.set(qn("w:val"), "0")
            rPr.append(el)

    # 默认统一黑色字体，清除主题色（如 Word 默认蓝色标题或网页粘贴的灰色/彩色文字）
    color_el = rPr.find(qn("w:color"))
    if color_el is None:
        color_el = OxmlElement("w:color")
        rPr.append(color_el)
    for attr in ("themeColor", "themeTint", "themeShade"):
        if qn(f"w:{attr}") in color_el.attrib:
            del color_el.attrib[qn(f"w:{attr}")]
    color_el.set(qn("w:val"), "000000")


def _clear_paragraph_indents(paragraph: Paragraph) -> None:
    """彻底清除段落的首行缩进、悬挂缩进与左右缩进（含字符单位属性）。"""
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    for attr in ("firstLine", "firstLineChars", "hanging", "hangingChars", "left", "leftChars", "right", "rightChars"):
        if qn(f"w:{attr}") in ind.attrib:
            del ind.attrib[qn(f"w:{attr}")]
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:firstLineChars"), "0")
    ind.set(qn("w:left"), "0")


def _apply_paragraph_style(paragraph: Paragraph, style: TextStyleConfig, format_runs: bool = True) -> None:
    """将 TextStyleConfig 应用到段落及其普通文本 runs。"""
    pf = paragraph.paragraph_format
    pf.alignment = ALIGN_MAP.get(style.alignment, WD_ALIGN_PARAGRAPH.LEFT)
    pf.space_before = Pt(style.space_before_pt)
    pf.space_after = Pt(style.space_after_pt)

    if style.line_spacing_mode == "exact":
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(style.line_spacing_value)
    elif style.line_spacing_mode == "at_least":
        pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        pf.line_spacing = Pt(style.line_spacing_value)
    else:
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = style.line_spacing_value

    _clear_paragraph_indents(paragraph)
    if style.first_line_indent_chars > 0:
        pPr = paragraph._p.get_or_add_pPr()
        ind = pPr.find(qn("w:ind"))
        ind.set(qn("w:firstLineChars"), str(int(round(style.first_line_indent_chars * 100))))
        ind.set(qn("w:firstLine"), str(int(round(style.first_line_indent_chars * style.font_size_pt * 20))))

    if format_runs:
        for r_el in paragraph._p.findall(qn("w:r")):
            # 不破坏嵌入的 MathType OLE 对象或图片 run 的内部结构，仅格式化文字/域 run
            if r_el.find(qn("w:object")) is not None or r_el.find(qn("w:drawing")) is not None:
                continue
            _apply_run_font(r_el, style)


def _has_mathtype_ole(p_el) -> bool:
    for ole in p_el.iter(f"{{{O_NS}}}OLEObject"):
        prog_id = (ole.get("ProgID") or "").lower()
        if "equation" in prog_id or "mathtype" in prog_id:
            return True
    return False


def _has_image(p_el) -> bool:
    """判断段落是否包含真正的图片（排除 MathType OLE 公式对象）。"""
    if p_el.find(f".//{qn('w:drawing')}") is not None:
        return True
    if p_el.find(f".//{qn('w:pict')}") is not None and not _has_mathtype_ole(p_el):
        return True
    return False


def _has_omml(p_el) -> bool:
    return (
        p_el.find(f".//{{{M_NS}}}oMath") is not None
        or p_el.find(f".//{{{M_NS}}}oMathPara") is not None
    )


def _get_heading_level_from_style(paragraph: Paragraph) -> Optional[int]:
    name = (paragraph.style.name or "").strip().lower()
    if name in ("heading 1", "标题 1", "标题1"):
        return 1
    if name in ("heading 2", "标题 2", "标题2"):
        return 2
    if name in ("heading 3", "标题 3", "标题3"):
        return 3
    return None


def _detect_heading_level_by_text(text: str) -> Optional[int]:
    t = text.strip()
    if not t or len(t) > 60:
        return None
    if t[-1] in "。！？；，,.;!?":
        return None
    # 排除题注与手打目录行（含省略号/点线引导符或制表符页码）
    if RE_FIG_CAPTION.match(t) or RE_TBL_CAPTION.match(t):
        return None
    if re.search(r"(?:\.{3,}|…{2,}|·{3,}|\t)\s*\d+\s*$", t):
        return None
    for pat in RE_H3_PATTERNS:
        if pat.match(t):
            return 3
    for pat in RE_H2_PATTERNS:
        if pat.match(t):
            return 2
    for pat in RE_H1_PATTERNS:
        if pat.match(t):
            return 1
    return None


def _cn_num_to_arabic(cn: str) -> str:
    """将常见中文章节数字（一~九十九）转为阿拉伯数字字符串。"""
    if cn.isdigit():
        return cn
    digits = {"零": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
    if cn == "十":
        return "10"
    if "十" in cn:
        parts = cn.split("十", 1)
        tens = digits.get(parts[0], 1) if parts[0] else 1
        ones = digits.get(parts[1], 0) if parts[1] else 0
        return str(tens * 10 + ones)
    if cn in digits:
        return str(digits[cn])
    return cn


def _extract_chapter_info(para: Paragraph, fallback_idx: int) -> Tuple[str, bool]:
    """
    提取一级标题的章节号及是否带有 Word 自动编号（numPr）。
    返回: (chapter_label, has_word_auto_num)
    """
    pPr = para._p.find(qn("w:pPr"))
    has_numpr = pPr is not None and pPr.find(qn("w:numPr")) is not None
    if not has_numpr:
        try:
            st_pPr = para.style._element.find(qn("w:pPr"))
            if st_pPr is not None and st_pPr.find(qn("w:numPr")) is not None:
                has_numpr = True
        except Exception:
            pass
    if has_numpr:
        return str(max(1, fallback_idx)), True

    t = para.text.strip()
    m_num = re.match(r"^(\d+)(?:\s|[、.．]|$)", t)
    if m_num:
        return m_num.group(1), False
    m_ch = re.match(r"^第([一二三四五六七八九十百0-9]+)[章部分]", t)
    if m_ch:
        return _cn_num_to_arabic(m_ch.group(1)), False
    m_cn = re.match(r"^([一二三四五六七八九十]+)[、.．]", t)
    if m_cn:
        return _cn_num_to_arabic(m_cn.group(1)), False
    return str(max(1, fallback_idx)), False


def _ensure_quick_style(doc: Document, name: str, candidates: Tuple[str, ...] = (), ui_priority: int = 10):
    """获取或新建段落样式，并设置 <w:qFormat/> 使其置顶显示在 Word 顶部样式栏。"""
    st = None
    for cand in (name, *candidates):
        try:
            st = doc.styles[cand]
            break
        except KeyError:
            continue
    if st is None:
        st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)

    el = st._element
    if el.find(qn("w:qFormat")) is None:
        el.append(OxmlElement("w:qFormat"))
    unhide = el.find(qn("w:unhideWhenUsed"))
    if unhide is not None:
        el.remove(unhide)
    semi = el.find(qn("w:semiHidden"))
    if semi is not None:
        el.remove(semi)
    prio = el.find(qn("w:uiPriority"))
    if prio is None:
        prio = OxmlElement("w:uiPriority")
        el.append(prio)
    prio.set(qn("w:val"), str(ui_priority))
    return st


def _sync_style_definition(style_obj, cfg_style: TextStyleConfig) -> None:
    """将 TextStyleConfig 同步写入 Word 样式定义本身，便于用户在 Word 中右键修改样式联动全篇。"""
    pf = style_obj.paragraph_format
    pf.alignment = ALIGN_MAP.get(cfg_style.alignment, WD_ALIGN_PARAGRAPH.LEFT)
    pf.space_before = Pt(cfg_style.space_before_pt)
    pf.space_after = Pt(cfg_style.space_after_pt)
    if cfg_style.line_spacing_mode == "exact":
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(cfg_style.line_spacing_value)
    elif cfg_style.line_spacing_mode == "at_least":
        pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        pf.line_spacing = Pt(cfg_style.line_spacing_value)
    else:
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = cfg_style.line_spacing_value

    pPr = style_obj._element.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    for attr in ("firstLine", "firstLineChars", "hanging", "hangingChars", "left", "leftChars", "right", "rightChars"):
        if qn(f"w:{attr}") in ind.attrib:
            del ind.attrib[qn(f"w:{attr}")]
    if cfg_style.first_line_indent_chars > 0:
        ind.set(qn("w:firstLineChars"), str(int(round(cfg_style.first_line_indent_chars * 100))))
        ind.set(qn("w:firstLine"), str(int(round(cfg_style.first_line_indent_chars * cfg_style.font_size_pt * 20))))
    else:
        ind.set(qn("w:firstLine"), "0")
        ind.set(qn("w:firstLineChars"), "0")
        ind.set(qn("w:left"), "0")

    rPr = style_obj._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        if qn(f"w:{attr}") in rFonts.attrib:
            del rFonts.attrib[qn(f"w:{attr}")]
    rFonts.set(qn("w:eastAsia"), cfg_style.cn_font)
    rFonts.set(qn("w:ascii"), cfg_style.en_font)
    rFonts.set(qn("w:hAnsi"), cfg_style.en_font)
    rFonts.set(qn("w:cs"), cfg_style.en_font)

    half_pts = str(int(round(cfg_style.font_size_pt * 2)))
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), half_pts)

    color_el = rPr.find(qn("w:color"))
    if color_el is None:
        color_el = OxmlElement("w:color")
        rPr.append(color_el)
    for attr in ("themeColor", "themeTint", "themeShade"):
        if qn(f"w:{attr}") in color_el.attrib:
            del color_el.attrib[qn(f"w:{attr}")]
    color_el.set(qn("w:val"), "000000")


def _ensure_document_custom_styles(doc: Document, config: FormatConfig):
    """创建/同步 图片、题注、表格文字 三个置顶 Word 样式。"""
    fig_style = _ensure_quick_style(doc, "图片", ui_priority=11)
    _sync_style_definition(
        fig_style,
        TextStyleConfig(
            cn_font=config.caption.cn_font,
            en_font=config.caption.en_font,
            font_size_pt=config.caption.font_size_pt,
            alignment="center",
            line_spacing_mode="multiple",
            line_spacing_value=1.0,
            space_before_pt=6.0,
            space_after_pt=3.0,
            first_line_indent_chars=0.0,
        ),
    )

    cap_style = _ensure_quick_style(doc, "题注", candidates=("Caption", "caption"), ui_priority=12)
    _sync_style_definition(cap_style, config.caption)

    tbl_style = _ensure_quick_style(doc, "表格文字", ui_priority=13)
    _sync_style_definition(tbl_style, config.table_text)

    return fig_style, cap_style, tbl_style


def _has_inline_equation(p_el, text: str) -> bool:
    """判断正文段落是否包含行内公式（OMML、MathType OLE 或行内 $...$ LaTeX）。"""
    if _has_omml(p_el) or _has_mathtype_ole(p_el):
        return True
    if "$" in text:
        for m in re.finditer(r"\$(?!\s)(?:[^$\\\r\n，。；！？]|\\.)+?(?<!\s)\$", text):
            inner = m.group(0)[1:-1].strip()
            if inner and not re.fullmatch(r"\d+(?:,\d{3})*(?:\.\d+)?", inner):
                return True
    return False


def _set_caption_style(doc: Document, paragraph: Paragraph, cap_style=None) -> None:
    """为图注/表注套用 Word 原生 Caption / 题注样式，使其不再归属正文样式。"""
    if cap_style is not None:
        paragraph.style = cap_style
        return
    for name in ("题注", "Caption", "caption"):
        try:
            paragraph.style = doc.styles[name]
            return
        except KeyError:
            continue


def _is_plain_text_equation(text: str) -> Tuple[bool, str, Optional[str]]:
    """
    判断独立段落是否为不带 $ 的纯文本数学公式（如 L_total=0.5·L_BCE(s,t_norm)+...）。
    返回: (is_plain_eq, expr_without_num, manual_num_or_None)
    """
    t = text.strip()
    if not t or len(t) < 5 or len(t) > 300:
        return False, "", None
    if t[-1] in "。！？；":
        return False, "", None
    if RE_FIG_CAPTION.match(t) or RE_TBL_CAPTION.match(t) or RE_TOC_TITLE.match(t):
        return False, "", None
    if "http://" in t.lower() or "https://" in t.lower() or "www." in t.lower():
        return False, "", None
    if re.search(r"[A-Za-z]:\\|\.(?:docx|pdf|png|jpg|py|json|exe)\b", t, re.IGNORECASE):
        return False, "", None

    manual_num = None
    expr = t
    m_tail = RE_TRAILING_EQ_NUM.search(t)
    if m_tail:
        candidate_expr = t[: m_tail.start()].strip()
        if candidate_expr:
            expr = candidate_expr
            manual_num = _normalize_num(m_tail.group(1))

    # 中文字符过多（>=3个）视为普通正文句子，不误判为公式
    if len(RE_CJK_CHAR.findall(expr)) >= 3:
        return False, "", None
    if not RE_EQ_RELATION.search(expr):
        return False, "", None
    if not RE_EQ_MATH_OP.search(expr):
        return False, "", None
    return True, expr, manual_num


def _estimate_latex_visible_len(tex: str) -> int:
    """估算 LaTeX 公式的可见字符宽度（忽略花括号与空白，命令按 1-2 字符计）。"""
    s = re.sub(r"\\[A-Za-z]+", "X", tex)
    s = re.sub(r"[{}\s]", "", s)
    return len(s)


def _wrap_long_latex_two_lines(tex: str, max_visible_chars: int = 58) -> str:
    """
    若独立公式过长，在顶层（括号深度为 0）最靠近中部的 + / - 处自动拆为两行
    MathType 兼容的 \\begin{array}{l} ... \\\\ \\quad ... \\end{array}。
    """
    if not tex or r"\\" in tex or r"\begin{" in tex:
        return tex
    if _estimate_latex_visible_len(tex) <= max_visible_chars:
        return tex

    depth = 0
    eq_pos = -1
    candidates: List[int] = []
    n = len(tex)
    for idx, ch in enumerate(tex):
        if ch in "([{":
            depth += 1
        elif ch in ")]}":
            depth = max(0, depth - 1)
        elif depth == 0:
            if ch == "=" and eq_pos == -1:
                eq_pos = idx
            elif ch in "+-" and idx > max(eq_pos + 1, 0):
                # 排除紧跟在运算符后的负号
                prev = tex[:idx].rstrip()
                if prev and prev[-1] not in "=(+-*/":
                    candidates.append(idx)

    if not candidates:
        return tex

    target = n * 0.55
    valid = [c for c in candidates if n * 0.28 <= c <= n * 0.82]
    pool = valid if valid else candidates
    split_idx = min(pool, key=lambda c: abs(c - target))

    part1 = tex[:split_idx].strip()
    part2 = tex[split_idx:].strip()
    if not part1 or not part2:
        return tex
    return rf"\begin{{array}}{{l}} {part1} \\ \quad {part2} \end{{array}}"


RE_MULTI_SUP = re.compile(r"([A-Za-z0-9\)\]}])\^([A-Za-z0-9]{2,})")


def _is_inline_plain_equation_token(token: str) -> bool:
    """判断行内片段是否为应转 MathType 的纯文本公式（排除文件名、普通英文词、纯尺寸如 81×81）。"""
    t = token.strip()
    if len(t) < 3 or "$" in t:
        return False
    if RE_FILENAME_LIKE.search(t):
        return False
    # 排除纯英文带连字符型号如 F-35、YOLOv8s、HRRP 等
    if re.fullmatch(r"[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*", t):
        return False
    # 排除纯数字/纯尺寸/纯百分比/纯角度如 12.0m、81×81、90°、20m×20m
    if re.fullmatch(r"[0-9.,]+(?:[a-zA-Z%°]+)?(?:[×x][0-9.,]+(?:[a-zA-Z%°]+)?)?", t):
        return False
    # 排除纯数值区间如 1.0~1.41m、0.08~0.12s、86~152m（~ 仅用于数值范围，并非统计分布）
    if re.fullmatch(
        r"[+-]?\d+(?:\.\d+)?(?:\s*[a-zA-Z%°]+)?\s*[~～]\s*[+-]?\d+(?:\.\d+)?(?:\s*[a-zA-Z%°]+)?",
        t,
    ):
        return False
    # 排除纯日期/编号如 2026-12-22、7-2
    if re.fullmatch(r"\d+(?:[-.:]\d+)+", t):
        return False
    # 排除首字母大写的普通英文/模型标识符如 Yak_point、Data_4g1s（无数学运算符）
    if re.fullmatch(r"[A-Z][a-z]{2,}_[A-Za-z0-9_]+", t):
        return False
    # 排除无数学含义的普通括号说明如 (F35_centered) / (images,labels)
    if "_" in t and not RE_INLINE_STRONG_MATH.search(t) and not RE_INLINE_SUB_VAR.search(t):
        return False
    # 必须包含强数学符号（关系/集合/范数/希腊字母/波浪分布）或短变量下标（如 T_k、P_k、r_k、A_norm）
    if RE_INLINE_STRONG_MATH.search(t):
        # 需至少含一个字母或希腊字母（避免纯符号串）
        return bool(re.search(r"[A-Za-zα-ωΑ-ΩΔ]", t))
    if RE_INLINE_SUB_VAR.search(t):
        return True
    return False


def _plain_text_to_latex(expr: str) -> str:
    """将纯文本公式规范化为 MathType 兼容的标准 LaTeX 字符串。"""
    # 先保护集合花括号如 {0,1} -> \{0,1\}（仅当花括号内含逗号或不在 _ / ^ 后面时）
    s = re.sub(r"(?<![_^])\{([^{}]+)\}", r"\\{\1\\}", expr)
    # 分布波浪号 ~ -> \sim
    s = s.replace("~", r"\sim ")
    out_chars = []
    for ch in s:
        out_chars.append(SYMBOL_MAP.get(ch, ch))
    s = "".join(out_chars)
    # 规范多字母下标/上标，例如 L_total -> L_{total}, t_norm -> t_{norm}
    s = RE_MULTI_SUB.sub(r"\1_{\2}", s)
    s = RE_MULTI_SUP.sub(r"\1^{\2}", s)
    return " ".join(s.split()).strip()


def _wrap_inline_plain_equations_in_paragraph(p_el, style: TextStyleConfig) -> int:
    """
    扫描正文/表格段落中的纯文本行内公式（如 T_k(·)、(r_k,c_k)、‖p_i-p_j‖_2≥12.0m、A_norm=|C_n|/(max(|C_n|)+ε)），
    转为 $LaTeX$ 交由 Phase 2 静默转为 MathType。跳过 Word 域内部及已有 $...$。
    """
    children = list(p_el)
    new_children = []
    i = 0
    field_depth = 0
    converted_cnt = 0

    def _upd_depth(node, depth: int) -> int:
        for fc in node.findall(qn("w:fldChar")):
            ft = fc.get(qn("w:fldCharType"))
            if ft == "begin":
                depth += 1
            elif ft == "end":
                depth = max(0, depth - 1)
        return depth

    while i < len(children):
        el = children[i]
        if field_depth > 0 or not _is_plain_text_run(el):
            field_depth = _upd_depth(el, field_depth)
            new_children.append(el)
            i += 1
            continue

        text_parts = []
        j = i
        while j < len(children) and _is_plain_text_run(children[j]):
            for t in children[j].findall(qn("w:t")):
                if t.text:
                    text_parts.append(t.text)
            j += 1
        segment = "".join(text_parts)

        # 找出已有 LaTeX 区间（含 $...$、$$...$$、\[...\] 以及内部 ⟦MT⟧ 标记），避免重复包裹
        existing_tex_spans = [
            (m.start(), m.end())
            for m in re.finditer(
                rf"{re.escape(MT_MARK_START)}[\s\S]+?{re.escape(MT_MARK_END)}|\$\$[^$]+?\$\$|\\\[[\s\S]+?\\\]|\$(?!\s)(?:[^$\\\r\n，。；！？]|\\.)+?(?<!\s)\$",
                segment,
            )
        ]

        def _in_existing(a: int, b: int) -> bool:
            return any(not (b <= ea or a >= eb) for ea, eb in existing_tex_spans)

        reps = []
        for m in RE_INLINE_PLAIN_EQ_TOKEN.finditer(segment):
            if _in_existing(m.start(), m.end()):
                continue
            tok = m.group(0)
            # 去掉末尾误带入的句号/逗号/冒号
            start_adj = m.start()
            end = m.end()
            while tok and tok[-1] in ".,:":
                tok = tok[:-1]
                end -= 1
            # 若开头是多余的 (，逐个剥离并同步推进起始偏移，避免吞掉正文里的左括号
            while tok.startswith("(") and tok.count("(") > tok.count(")"):
                tok = tok[1:]
                start_adj += 1
            while tok.endswith(")") and tok.count(")") > tok.count("("):
                tok = tok[:-1]
                end -= 1
            if not _is_inline_plain_equation_token(tok):
                continue
            tex = _plain_text_to_latex(tok)
            if tex:
                reps.append((start_adj, end, f"{MT_MARK_START}${tex}${MT_MARK_END}"))
                converted_cnt += 1

        if not reps:
            new_children.extend(children[i:j])
        else:
            pos = 0
            for a, b, rep_str in reps:
                if a < pos:
                    continue
                if a > pos:
                    new_children.append(_make_text_run(segment[pos:a], style))
                new_children.append(_make_text_run(rep_str, style))
                pos = b
            if pos < len(segment):
                new_children.append(_make_text_run(segment[pos:], style))
        i = j

    if converted_cnt > 0:
        for child in list(p_el):
            if child.tag != qn("w:pPr"):
                p_el.remove(child)
        for node in new_children:
            if node.tag != qn("w:pPr"):
                p_el.append(node)
    return converted_cnt


def _set_heading_style(doc: Document, paragraph: Paragraph, level: int) -> None:
    candidates = [f"Heading {level}", f"标题 {level}", f"标题{level}"]
    for name in candidates:
        try:
            paragraph.style = doc.styles[name]
            return
        except KeyError:
            continue


def _set_body_style(doc: Document, paragraph: Paragraph) -> None:
    """将段落重置为 Word 普通正文样式并移除残留的 outlineLvl 大纲级别（防降级标题仍进目录/导航窗格）。"""
    for name in ("Normal", "正文", "Body Text"):
        try:
            paragraph.style = doc.styles[name]
            break
        except KeyError:
            continue
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is not None:
        outline = pPr.find(qn("w:outlineLvl"))
        if outline is not None:
            pPr.remove(outline)


def _make_text_run(text: str, style: Optional[TextStyleConfig] = None):
    r = OxmlElement("w:r")
    if style is not None:
        _apply_run_font(r, style)
    t = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    return r


def _make_tab_run(style: Optional[TextStyleConfig] = None):
    r = OxmlElement("w:r")
    if style is not None:
        _apply_run_font(r, style)
    r.append(OxmlElement("w:tab"))
    return r


def _make_field_runs(instr: str, display_text: str, style: Optional[TextStyleConfig] = None) -> List[OxmlElement]:
    """构造标准 Word 域（begin / instrText / separate / display / end）。"""
    r_begin = OxmlElement("w:r")
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin.append(fld_begin)

    r_instr = OxmlElement("w:r")
    instr_el = OxmlElement("w:instrText")
    instr_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr_el.text = f" {instr} "
    r_instr.append(instr_el)

    r_sep = OxmlElement("w:r")
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep.append(fld_sep)

    r_val = _make_text_run(display_text, style)

    r_end = OxmlElement("w:r")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end.append(fld_end)

    if style is not None:
        _apply_run_font(r_begin, style)
        _apply_run_font(r_instr, style)
        _apply_run_font(r_sep, style)
        _apply_run_font(r_end, style)

    return [r_begin, r_instr, r_sep, r_val, r_end]


def _make_bookmark_pair(bm_id: int, bm_name: str):
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bm_id))
    start.set(qn("w:name"), bm_name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bm_id))
    return start, end


def _clear_paragraph_children(p_el) -> None:
    """移除段落中除 <w:pPr> 外的所有子节点。"""
    for child in list(p_el):
        if child.tag != qn("w:pPr"):
            p_el.remove(child)


def _apply_three_line_table(table: Table) -> None:
    """将表格设为标准学术三线表（顶底 1.5pt，表头底线 0.75pt，无竖线与底纹）。"""
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)

    tbl_borders = parse_xml(
        f"<w:tblBorders {nsdecls('w')}>"
        '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:left w:val="none"/>'
        '<w:right w:val="none"/>'
        '<w:insideH w:val="none"/>'
        '<w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tblPr.append(tbl_borders)

    # 清除所有单元格底纹与局部边框，重置文字颜色为黑色（防原蓝底白字变白底白字），并给第一行加 0.75pt 下边框
    for r_idx, row in enumerate(table.rows):
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            shd = tcPr.find(qn("w:shd"))
            if shd is not None:
                tcPr.remove(shd)
            tcBorders = tcPr.find(qn("w:tcBorders"))
            if tcBorders is not None:
                tcPr.remove(tcBorders)
            if r_idx == 0:
                tcBorders = parse_xml(
                    f"<w:tcBorders {nsdecls('w')}>"
                    '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                    "</w:tcBorders>"
                )
                tcPr.append(tcBorders)
            # 强制将表内所有文字颜色重置为黑色，避免原深色表头的白色文字在去底纹后不可见
            for r_el in cell._tc.iter(qn("w:r")):
                rPr = _get_or_create_rPr(r_el)
                color_el = rPr.find(qn("w:color"))
                if color_el is None:
                    color_el = OxmlElement("w:color")
                    rPr.append(color_el)
                for attr in ("themeColor", "themeTint", "themeShade"):
                    if qn(f"w:{attr}") in color_el.attrib:
                        del color_el.attrib[qn(f"w:{attr}")]
                color_el.set(qn("w:val"), "000000")


def _get_printable_width_twips(doc: Document) -> int:
    """计算页面正文可用宽度（单位 twips = 1/20 pt）。"""
    try:
        sec = doc.sections[0]
        width_emu = sec.page_width - sec.left_margin - sec.right_margin
        return int(round(width_emu / 635))  # 1 twip = 635 EMU
    except Exception:
        return 8306  # A4 默认正文宽 ~14.65cm


def _set_equation_tab_stops(paragraph: Paragraph, printable_width_twips: int) -> None:
    """设置居中制表位与右对齐制表位，用于独立公式居中 + 编号右对齐。"""
    pPr = paragraph._p.get_or_add_pPr()
    tabs = pPr.find(qn("w:tabs"))
    if tabs is not None:
        pPr.remove(tabs)
    tabs = OxmlElement("w:tabs")

    t_center = OxmlElement("w:tab")
    t_center.set(qn("w:val"), "center")
    t_center.set(qn("w:pos"), str(printable_width_twips // 2))
    tabs.append(t_center)

    t_right = OxmlElement("w:tab")
    t_right.set(qn("w:val"), "right")
    t_right.set(qn("w:pos"), str(printable_width_twips))
    tabs.append(t_right)

    pPr.append(tabs)


def _is_display_equation_paragraph(
    p_el, allow_plain_text: bool = False
) -> Tuple[bool, str, Optional[str]]:
    """
    判断段落是否为独立公式段落。
    返回: (is_display, kind["omml"|"latex"|"mathtype"|"plain_text"], manual_eq_num_or_None)
    """
    has_omath_para = p_el.find(f".//{{{M_NS}}}oMathPara") is not None
    has_omath = p_el.find(f".//{{{M_NS}}}oMath") is not None
    has_mt = _has_mathtype_ole(p_el)

    # 提取除公式外的纯文本
    non_math_texts = []
    for child in p_el:
        if child.tag == qn("w:r"):
            if child.find(qn("w:object")) is not None:
                continue
            for t in child.findall(qn("w:t")):
                if t.text:
                    non_math_texts.append(t.text)
    plain = "".join(non_math_texts).strip()

    if has_omath_para or has_omath:
        if not plain:
            return True, "omml", None
        m = RE_MANUAL_EQ_NUM.match(plain)
        if m:
            return True, "omml", _normalize_num(m.group(1))
        return False, "", None

    if has_mt:
        if not plain:
            return True, "mathtype", None
        m = RE_MANUAL_EQ_NUM.match(plain)
        if m:
            return True, "mathtype", _normalize_num(m.group(1))
        return False, "", None

    # 检查纯文本独立 LaTeX 公式 $$...$$ 或 \[...\]
    full_text = "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()
    m_tex = RE_DISPLAY_LATEX.match(full_text)
    if m_tex:
        manual_num = _normalize_num(m_tex.group(2)) if m_tex.group(2) else None
        return True, "latex", manual_num

    # 检查不带 $ 的纯文本独立公式（如 L_total=0.5·L_BCE(s,t_norm)+...）
    if allow_plain_text and not _has_image(p_el):
        is_peq, _, p_num = _is_plain_text_equation(full_text)
        if is_peq:
            return True, "plain_text", p_num

    return False, "", None


def _rebuild_caption_paragraph(
    p_el,
    label: str,
    seq_name: str,
    title_text: str,
    bm_id: int,
    bm_name: str,
    chapter_label: str,
    chapter_has_auto_num: bool,
    seq_num: int,
    config: FormatConfig,
) -> str:
    """将题注段落重写为含书签与 SEQ 域的原生自动编号题注，返回预览文本。"""
    _clear_paragraph_children(p_el)
    sep = config.caption_separator

    bm_start, bm_end = _make_bookmark_pair(bm_id, bm_name)
    p_el.append(bm_start)
    p_el.append(_make_text_run(f"{label}{sep}", config.caption))

    if config.numbering_mode == "chapter":
        ch_str = chapter_label or "1"
        if chapter_has_auto_num:
            for r in _make_field_runs(r"STYLEREF 1 \s", ch_str, config.caption):
                p_el.append(r)
            p_el.append(_make_text_run("-", config.caption))
        else:
            # 一级标题为手打章节号（无 Word numPr）时直接写入章节号，避免 STYLEREF 读空出现“图-1”
            p_el.append(_make_text_run(f"{ch_str}-", config.caption))
        for r in _make_field_runs(rf"SEQ {seq_name} \* ARABIC \s 1", str(seq_num), config.caption):
            p_el.append(r)
        display_num = f"{label}{sep}{ch_str}-{seq_num}"
    else:
        for r in _make_field_runs(rf"SEQ {seq_name} \* ARABIC", str(seq_num), config.caption):
            p_el.append(r)
        display_num = f"{label}{sep}{seq_num}"

    p_el.append(bm_end)

    clean_title = title_text.strip()
    if clean_title:
        p_el.append(_make_text_run(f"  {clean_title}", config.caption))

    return display_num


def _rebuild_display_equation_paragraph(
    paragraph: Paragraph,
    eq_kind: str,
    bm_id: int,
    bm_name: str,
    chapter_label: str,
    chapter_has_auto_num: bool,
    eq_seq: int,
    printable_width_twips: int,
    config: FormatConfig,
) -> str:
    """将独立公式段落排版为“居中公式 + 右对齐自动编号 (1) / (1-1)”。"""
    p_el = paragraph._p
    formula_nodes = []

    if eq_kind == "omml":
        # 递归查找（兼容开启修订模式时 <w:ins> 包裹的 <m:oMath>/<m:oMathPara>），避免清空段落导致公式丢失
        want_mt = config.convert_to_mathtype and config.convert_omml_equations
        seen_omaths = set()
        for om_para in p_el.iter(f"{{{M_NS}}}oMathPara"):
            for om in om_para.findall(f"{{{M_NS}}}oMath"):
                seen_omaths.add(om)
                if want_mt:
                    tex = omml_to_latex(om)
                    if tex:
                        if config.fix_equation_baseline:
                            tex = _wrap_long_latex_two_lines(tex)
                        formula_nodes.append(_make_text_run(f"{MT_MARK_START}${tex}${MT_MARK_END}", config.body))
                        continue
                formula_nodes.append(copy.deepcopy(om))
        for om in p_el.iter(f"{{{M_NS}}}oMath"):
            if om in seen_omaths:
                continue
            if want_mt:
                tex = omml_to_latex(om)
                if tex:
                    if config.fix_equation_baseline:
                        tex = _wrap_long_latex_two_lines(tex)
                    formula_nodes.append(_make_text_run(f"{MT_MARK_START}${tex}${MT_MARK_END}", config.body))
                    continue
            formula_nodes.append(copy.deepcopy(om))
    elif eq_kind == "mathtype":
        # 递归提取包含 MathType OLE 对象的 <w:r>（兼容修订 <w:ins>）
        for r_el in p_el.iter(qn("w:r")):
            if r_el.find(qn("w:object")) is not None:
                formula_nodes.append(copy.deepcopy(r_el))
    elif eq_kind == "latex":
        full_text = "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()
        m_tex = RE_DISPLAY_LATEX.match(full_text)
        tex_str = m_tex.group(1).strip() if m_tex else full_text
        if config.convert_to_mathtype and config.convert_latex_equations and config.fix_equation_baseline:
            if tex_str.startswith("$$") and tex_str.endswith("$$"):
                inner = _wrap_long_latex_two_lines(tex_str[2:-2].strip())
                tex_str = f"$${inner}$$"
            elif tex_str.startswith(r"\[") and tex_str.endswith(r"\]"):
                inner = _wrap_long_latex_two_lines(tex_str[2:-2].strip())
                tex_str = rf"\[{inner}\]"
        formula_nodes.append(_make_text_run(tex_str, config.body))
    elif eq_kind == "plain_text":
        full_text = "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()
        _, expr, _ = _is_plain_text_equation(full_text)
        if config.convert_to_mathtype and config.convert_plain_text_equations:
            tex = _plain_text_to_latex(expr or full_text)
            if config.fix_equation_baseline:
                tex = _wrap_long_latex_two_lines(tex)
            formula_nodes.append(_make_text_run(f"{MT_MARK_START}${tex}${MT_MARK_END}", config.body))
        else:
            formula_nodes.append(_make_text_run(expr or full_text, config.body))

    # 安全校验：若未能提取到任何公式节点，绝不清空原段落
    if not formula_nodes:
        return ""

    _clear_paragraph_children(p_el)
    _clear_paragraph_indents(paragraph)
    paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    paragraph.paragraph_format.space_before = Pt(4.0)
    paragraph.paragraph_format.space_after = Pt(4.0)
    _set_equation_tab_stops(paragraph, printable_width_twips)

    p_el.append(_make_tab_run(config.body))
    for node in formula_nodes:
        p_el.append(node)
    p_el.append(_make_tab_run(config.body))

    bm_start, bm_end = _make_bookmark_pair(bm_id, bm_name)
    p_el.append(bm_start)
    p_el.append(_make_text_run("(", config.body))
    if config.numbering_mode == "chapter":
        ch_str = chapter_label or "1"
        if chapter_has_auto_num:
            for r in _make_field_runs(r"STYLEREF 1 \s", ch_str, config.body):
                p_el.append(r)
            p_el.append(_make_text_run("-", config.body))
        else:
            p_el.append(_make_text_run(f"{ch_str}-", config.body))
        for r in _make_field_runs(r"SEQ Equation \* ARABIC \s 1", str(eq_seq), config.body):
            p_el.append(r)
        display_num = f"({ch_str}-{eq_seq})"
    else:
        for r in _make_field_runs(r"SEQ Equation \* ARABIC", str(eq_seq), config.body):
            p_el.append(r)
        display_num = f"({eq_seq})"
    p_el.append(_make_text_run(")", config.body))
    p_el.append(bm_end)

    return display_num


def _is_plain_text_run(el) -> bool:
    """判断节点是否为仅含文本的 <w:r>（不含公式/图片/域/对象/制表符）。"""
    if el.tag != qn("w:r"):
        return False
    for child in el:
        if child.tag not in (qn("w:rPr"), qn("w:t")):
            return False
    return True


def _relative_label(prefix: str, kind_char: str, is_above: bool) -> str:
    pos = "上" if is_above else "下"
    if prefix:
        return f"{prefix}{pos}{kind_char}"
    return f"{pos}{kind_char}"


def _find_nearest_anchor(anchors: List[AnchorItem], current_block: int) -> Optional[AnchorItem]:
    if not anchors:
        return None
    # 优先就近，距离相同时优先取下方（常见行文习惯“如下图所示”）
    return min(anchors, key=lambda a: (abs(a.block_idx - current_block), 0 if a.block_idx > current_block else 1))


def _replace_refs_in_paragraph(
    p_el,
    block_idx: int,
    fig_map: Dict[str, AnchorItem],
    tbl_map: Dict[str, AnchorItem],
    eq_map: Dict[str, AnchorItem],
    fig_list: List[AnchorItem],
    tbl_list: List[AnchorItem],
    config: FormatConfig,
    stats: DocxProcessStats,
) -> None:
    """在保留行内公式、图片、已有域（防止二次重刷嵌套 REF 域）的前提下，替换段落中的图表与公式交叉引用。"""
    children = list(p_el)
    new_children = []
    i = 0
    field_depth = 0

    def _update_field_depth(node, depth: int) -> int:
        for fc in node.findall(qn("w:fldChar")):
            ftype = fc.get(qn("w:fldCharType"))
            if ftype == "begin":
                depth += 1
            elif ftype == "end":
                depth = max(0, depth - 1)
        return depth

    while i < len(children):
        el = children[i]
        # 处于 Word 域（begin...end）内部的 run 原样保留，避免二次刷格式时在已有 REF 域内嵌套新域
        if field_depth > 0 or not _is_plain_text_run(el):
            field_depth = _update_field_depth(el, field_depth)
            new_children.append(el)
            i += 1
            continue

        # 合并连续纯文本 run，避免 Word 把 "图" 和 "1" 拆在两个 run 里导致正则漏匹配
        text_parts = []
        j = i
        while j < len(children) and _is_plain_text_run(children[j]):
            for t in children[j].findall(qn("w:t")):
                if t.text:
                    text_parts.append(t.text)
            j += 1
        segment = "".join(text_parts)

        # 构建该段纯文本中的所有替换切片
        replacements = []  # (start, end, List[OxmlElement])

        if config.enable_cross_ref:
            for m in RE_FIG_TBL_REF.finditer(segment):
                prefix = m.group(1) or ""
                kind_char = m.group(2)
                raw_num = _normalize_num(m.group(3))
                amap = fig_map if kind_char == "图" else tbl_map
                alist = fig_list if kind_char == "图" else tbl_list
                matched = amap.get(raw_num)

                if config.cross_ref_mode == "relative_pos":
                    target = matched or _find_nearest_anchor(alist, block_idx)
                    if target is not None:
                        is_above = target.block_idx < block_idx
                        rep_str = _relative_label(prefix, kind_char, is_above)
                        replacements.append((m.start(), m.end(), [_make_text_run(rep_str, config.body)]))
                        stats.cross_refs_relative += 1
                    else:
                        stats.warnings.append(f"未找到可关联的{kind_char}位置，跳过引用：“{m.group(0)}”")
                elif config.cross_ref_mode == "exact_ref":
                    if matched is not None:
                        nodes = []
                        if prefix:
                            nodes.append(_make_text_run(prefix, config.body))
                        nodes.extend(_make_field_runs(rf"REF {matched.bookmark} \h", matched.display_text, config.body))
                        replacements.append((m.start(), m.end(), nodes))
                        stats.cross_refs_replaced += 1
                    else:
                        snippet = segment[max(0, m.start() - 8) : min(len(segment), m.end() + 8)]
                        stats.warnings.append(f"交叉引用未匹配到题注：“{m.group(0)}”（上下文：…{snippet}…）")
                elif config.cross_ref_mode == "hybrid_fallback":
                    if matched is not None:
                        nodes = []
                        if prefix:
                            nodes.append(_make_text_run(prefix, config.body))
                        nodes.extend(_make_field_runs(rf"REF {matched.bookmark} \h", matched.display_text, config.body))
                        replacements.append((m.start(), m.end(), nodes))
                        stats.cross_refs_replaced += 1
                    else:
                        target = _find_nearest_anchor(alist, block_idx)
                        if target is not None:
                            is_above = target.block_idx < block_idx
                            rep_str = _relative_label(prefix, kind_char, is_above)
                            replacements.append((m.start(), m.end(), [_make_text_run(rep_str, config.body)]))
                            stats.cross_refs_relative += 1
                            stats.warnings.append(
                                f"未匹配到题注“{m.group(0)}”，已降级替换为“{rep_str}”"
                            )

        if config.enable_equation_cross_ref and config.auto_number_equations:
            for m in RE_EQ_REF.finditer(segment):
                prefix = m.group(1)
                raw_num = _normalize_num(m.group(3))
                matched = eq_map.get(raw_num)
                if matched is not None:
                    nodes = [_make_text_run(prefix, config.body)]
                    nodes.extend(_make_field_runs(rf"REF {matched.bookmark} \h", matched.display_text, config.body))
                    replacements.append((m.start(), m.end(), nodes))
                    stats.eq_cross_refs_replaced += 1
                else:
                    snippet = segment[max(0, m.start() - 8) : min(len(segment), m.end() + 8)]
                    stats.warnings.append(f"公式交叉引用未匹配：“{m.group(0)}”（上下文：…{snippet}…）")

        if not replacements:
            new_children.extend(children[i:j])
        else:
            replacements.sort(key=lambda x: x[0])
            pos = 0
            for start, end, nodes in replacements:
                if start < pos:
                    continue
                if start > pos:
                    new_children.append(_make_text_run(segment[pos:start], config.body))
                new_children.extend(nodes)
                pos = end
            if pos < len(segment):
                new_children.append(_make_text_run(segment[pos:], config.body))

        i = j

    # 写回段落
    for child in list(p_el):
        if child.tag != qn("w:pPr"):
            p_el.remove(child)
    for node in new_children:
        if node.tag != qn("w:pPr"):
            p_el.append(node)


def _insert_paragraph_before(ref_el, doc: Document) -> Paragraph:
    new_p = OxmlElement("w:p")
    ref_el.addprevious(new_p)
    return Paragraph(new_p, doc._body)


def _insert_paragraph_after(ref_el, doc: Document) -> Paragraph:
    new_p = OxmlElement("w:p")
    ref_el.addnext(new_p)
    return Paragraph(new_p, doc._body)


def analyze_docx_structure(
    input_path: Path,
    config: FormatConfig,
    paragraph_overrides: Optional[Dict[int, str]] = None,
) -> List[ParagraphAnalysisItem]:
    """扫描文档所有顶层段落，返回识别分类与依据，供预览微调弹窗展示。"""
    doc = Document(str(input_path))
    body_el = doc.element.body
    initial_blocks = [el for el in body_el if el.tag in (qn("w:p"), qn("w:tbl"))]
    visual_map = _build_visual_heading_map(initial_blocks, doc, config)
    body_start_idx = _find_body_start_index(initial_blocks, doc, config, visual_map)
    protected_els = set(initial_blocks[:body_start_idx])
    overrides = paragraph_overrides or {}

    items: List[ParagraphAnalysisItem] = []
    para_idx = 0
    for el in initial_blocks:
        if el.tag != qn("w:p"):
            continue
        para = Paragraph(el, doc._body)
        text = para.text.strip()
        preview = text[:80] + ("…" if len(text) > 80 else "")

        if para_idx in overrides:
            ov = overrides[para_idx]
            items.append(ParagraphAnalysisItem(para_idx, ov, "手动指定", preview or "(空行/对象)", editable=True))
            para_idx += 1
            continue

        if el in protected_els or (config.skip_cover_and_toc and _is_toc_paragraph(para)):
            reason = "目录保护" if _is_toc_paragraph(para) else "封面/前置页保护"
            items.append(ParagraphAnalysisItem(para_idx, "skip", reason, preview or "(空行/图片)", editable=True))
            para_idx += 1
            continue

        if _has_image(el) and not text.strip("\u200b\ufeff\xa0 "):
            items.append(ParagraphAnalysisItem(para_idx, "figure", "图片段落", "[图片]", editable=False))
            para_idx += 1
            continue

        is_disp_eq, _, _ = _is_display_equation_paragraph(el, allow_plain_text=config.convert_plain_text_equations)
        if is_disp_eq:
            items.append(ParagraphAnalysisItem(para_idx, "equation", "独立公式", preview or "[公式]", editable=False))
            para_idx += 1
            continue

        if _match_caption_paragraph(para, text) is not None:
            items.append(ParagraphAnalysisItem(para_idx, "caption", "图表题注", preview, editable=False))
            para_idx += 1
            continue

        h_level, reason = _classify_heading_level(para, text, config, visual_map)
        if h_level is not None:
            items.append(ParagraphAnalysisItem(para_idx, f"h{h_level}", reason, preview, editable=True))
        else:
            items.append(ParagraphAnalysisItem(para_idx, "body", "正文", preview or "(空行)", editable=True))
        para_idx += 1

    return items


def process_docx(
    input_path: Path,
    output_path: Path,
    config: FormatConfig,
    paragraph_overrides: Optional[Dict[int, str]] = None,
) -> DocxProcessStats:
    """执行 Phase 1 文档排版、图表处理、自动编号与交叉引用。"""
    doc = Document(str(input_path))
    stats = DocxProcessStats()
    overrides = paragraph_overrides or {}

    fig_style, cap_style, tbl_style = _ensure_document_custom_styles(doc, config)
    printable_width_twips = _get_printable_width_twips(doc)

    # 先找出已有最大书签 ID，避免冲突
    bm_id_counter = 100
    for bm in doc.element.body.iter(qn("w:bookmarkStart")):
        try:
            bm_id_counter = max(bm_id_counter, int(bm.get(qn("w:id"), "0")) + 1)
        except ValueError:
            pass

    # 第一遍：收集块级元素，识别封面/目录保护边界、视觉候选标题及手动覆写
    body_el = doc.element.body
    initial_blocks = [el for el in body_el if el.tag in (qn("w:p"), qn("w:tbl"))]
    initial_paragraphs = [el for el in initial_blocks if el.tag == qn("w:p")]
    visual_map = _build_visual_heading_map(initial_blocks, doc, config)
    body_start_idx = _find_body_start_index(initial_blocks, doc, config, visual_map)
    protected_els = set(initial_blocks[:body_start_idx])
    # 同时保护正文中可能出现的任何 TOC 段落
    if config.skip_cover_and_toc:
        for el in initial_blocks[body_start_idx:]:
            if el.tag == qn("w:p") and _is_toc_paragraph(Paragraph(el, doc._body)):
                protected_els.add(el)

    # 应用用户手动覆写（手动指定优先级高于自动封面保护与自动识别）
    el_override_role: Dict[object, str] = {}
    for p_idx, role in overrides.items():
        if 0 <= p_idx < len(initial_paragraphs):
            p_el = initial_paragraphs[p_idx]
            el_override_role[p_el] = role
            if role == "skip":
                protected_els.add(p_el)
            elif role in ("h1", "h2", "h3", "body"):
                protected_els.discard(p_el)

    stats.front_blocks_skipped = len(protected_els)

    # 如开启“为无题注图表补占位题注”，先安全补齐占位题注段落（跳过受保护的封面与目录）
    if config.auto_number_captions and config.add_missing_captions:
        blocks_snapshot = [el for el in body_el if el.tag in (qn("w:p"), qn("w:tbl"))]
        for idx, el in enumerate(blocks_snapshot):
            if el in protected_els:
                continue
            if el.tag == qn("w:p") and _has_image(el):
                # 看下一块是不是图注
                next_is_cap = False
                if idx + 1 < len(blocks_snapshot) and blocks_snapshot[idx + 1].tag == qn("w:p"):
                    next_text = "".join(t.text or "" for t in blocks_snapshot[idx + 1].iter(qn("w:t"))).strip()
                    if RE_FIG_CAPTION.match(next_text):
                        next_is_cap = True
                if not next_is_cap:
                    cap_p = _insert_paragraph_after(el, doc)
                    cap_p.text = "图 0 待补充图名"
                    stats.missing_captions_added += 1
            elif el.tag == qn("w:tbl"):
                # 看上一块是不是表注
                prev_is_cap = False
                if idx - 1 >= 0 and blocks_snapshot[idx - 1].tag == qn("w:p"):
                    prev_text = "".join(t.text or "" for t in blocks_snapshot[idx - 1].iter(qn("w:t"))).strip()
                    if RE_TBL_CAPTION.match(prev_text):
                        prev_is_cap = True
                if not prev_is_cap:
                    cap_p = _insert_paragraph_before(el, doc)
                    cap_p.text = "表 0 待补充表名"
                    stats.missing_captions_added += 1

    # 重新遍历块级元素执行排版与自动编号
    blocks = [el for el in body_el if el.tag in (qn("w:p"), qn("w:tbl"))]
    chapter_idx = 0
    chapter_label = "1"
    chapter_has_auto_num = False
    fig_seq = 0
    tbl_seq = 0
    eq_seq = 0
    # 独立全局书签计数器（跨章永不重置，避免 _RefEq_N / _RefFig_N / _RefTbl_N 重复）
    eq_bm_counter = 0
    fig_bm_counter = 0
    tbl_bm_counter = 0

    fig_map: Dict[str, AnchorItem] = {}
    tbl_map: Dict[str, AnchorItem] = {}
    eq_map: Dict[str, AnchorItem] = {}
    fig_list: List[AnchorItem] = []
    tbl_list: List[AnchorItem] = []

    caption_p_els = set()
    heading_p_els = set()
    equation_p_els = set()
    image_p_els = set()

    for block_idx, el in enumerate(blocks):
        if el in protected_els:
            continue
        if el.tag == qn("w:tbl"):
            table = Table(el, doc._body)
            if config.center_tables:
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                tblPr = table._tbl.tblPr
                tblInd = tblPr.find(qn("w:tblInd"))
                if tblInd is not None:
                    tblPr.remove(tblInd)
                tblInd = OxmlElement("w:tblInd")
                tblInd.set(qn("w:w"), "0")
                tblInd.set(qn("w:type"), "dxa")
                tblPr.append(tblInd)

            for r_idx, row in enumerate(table.rows):
                for cell in row.cells:
                    for cp in cell.paragraphs:
                        cp.style = tbl_style
                        if config.center_tables:
                            _clear_paragraph_indents(cp)
                        if config.format_table_font:
                            cell_style = copy.copy(config.table_text)
                            if r_idx == 0 and config.three_line_table:
                                cell_style.bold = True
                            _apply_paragraph_style(cp, cell_style, format_runs=True)

            if config.three_line_table:
                _apply_three_line_table(table)

            stats.tables_formatted += 1
            continue

        # 段落处理
        para = Paragraph(el, doc._body)
        text = para.text.strip()

        # 1) 图片段落（绑定专用“图片”样式，居中 + 清除缩进 + 单倍行距，防固定行距压扁图片）
        if _has_image(el) and not text.strip("\u200b\ufeff\xa0 "):
            image_p_els.add(el)
            if config.center_figures:
                para.style = fig_style
                _clear_paragraph_indents(para)
                para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
                stats.figures_centered += 1
            continue

        # 2) 独立公式段落（支持 Word OMML、LaTeX、已有 MathType 及纯文本独立公式）
        is_disp_eq, eq_kind, manual_eq_num = _is_display_equation_paragraph(
            el, allow_plain_text=config.convert_plain_text_equations
        )
        if is_disp_eq:
            equation_p_els.add(el)
            if config.auto_number_equations:
                eq_seq += 1
                eq_bm_counter += 1
                bm_name = f"_RefEq_{eq_bm_counter}"
                display_num = _rebuild_display_equation_paragraph(
                    para,
                    eq_kind,
                    bm_id_counter,
                    bm_name,
                    chapter_label,
                    chapter_has_auto_num,
                    eq_seq,
                    printable_width_twips,
                    config,
                )
                if not display_num:
                    stats.warnings.append(f"跳过无法提取内容的独立公式段落，已保留原文：{text[:30]}")
                    eq_seq -= 1
                    eq_bm_counter -= 1
                    continue
                bm_id_counter += 1
                item = AnchorItem("eq", manual_eq_num or f"{chapter_label}-{eq_seq}", bm_name, block_idx, display_num)
                # 同时登记原始手打编号、完整章节号（如 1-1 / 2-1）与全局序号，避免跨章键覆盖
                if manual_eq_num:
                    eq_map[manual_eq_num] = item
                if config.numbering_mode == "chapter":
                    eq_map[f"{chapter_label}-{eq_seq}"] = item
                    eq_map.setdefault(str(eq_bm_counter), item)
                else:
                    eq_map[str(eq_seq)] = item
                stats.equations_numbered += 1
            elif eq_kind == "plain_text" and config.convert_to_mathtype and config.convert_plain_text_equations:
                _, expr, _ = _is_plain_text_equation(text)
                tex = _plain_text_to_latex(expr or text)
                if config.fix_equation_baseline:
                    tex = _wrap_long_latex_two_lines(tex)
                _clear_paragraph_children(el)
                _clear_paragraph_indents(para)
                para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
                el.append(_make_text_run(f"{MT_MARK_START}${tex}${MT_MARK_END}", config.body))
            continue

        # 3) 图表题注段落（精准排除“图1显示了…”等正文句，统一套用 Word 原生 题注 样式）
        cap_match = _match_caption_paragraph(para, text)
        if cap_match is not None and cap_match[0] == "fig":
            caption_p_els.add(el)
            _set_caption_style(doc, para, cap_style)
            if config.auto_number_captions:
                fig_seq += 1
                fig_bm_counter += 1
                old_num = cap_match[1]
                title_text = cap_match[2]
                bm_name = f"_RefFig_{fig_bm_counter}"
                display_num = _rebuild_caption_paragraph(
                    el,
                    "图",
                    "Figure",
                    title_text,
                    bm_id_counter,
                    bm_name,
                    chapter_label,
                    chapter_has_auto_num,
                    fig_seq,
                    config,
                )
                bm_id_counter += 1
                item = AnchorItem("fig", old_num, bm_name, block_idx, display_num)
                fig_list.append(item)
                if old_num != "0":
                    fig_map[old_num] = item
                if config.numbering_mode == "chapter":
                    fig_map.setdefault(f"{chapter_label}-{fig_seq}", item)
                stats.fig_captions_numbered += 1
            if config.apply_typography or config.center_figures:
                _apply_paragraph_style(para, config.caption, format_runs=True)
            continue

        if cap_match is not None and cap_match[0] == "tbl":
            caption_p_els.add(el)
            _set_caption_style(doc, para, cap_style)
            if config.auto_number_captions:
                tbl_seq += 1
                tbl_bm_counter += 1
                old_num = cap_match[1]
                title_text = cap_match[2]
                bm_name = f"_RefTbl_{tbl_bm_counter}"
                display_num = _rebuild_caption_paragraph(
                    el,
                    "表",
                    "Table",
                    title_text,
                    bm_id_counter,
                    bm_name,
                    chapter_label,
                    chapter_has_auto_num,
                    tbl_seq,
                    config,
                )
                bm_id_counter += 1
                item = AnchorItem("tbl", old_num, bm_name, block_idx, display_num)
                tbl_list.append(item)
                if old_num != "0":
                    tbl_map[old_num] = item
                if config.numbering_mode == "chapter":
                    tbl_map.setdefault(f"{chapter_label}-{tbl_seq}", item)
                stats.tbl_captions_numbered += 1
            if config.apply_typography or config.center_tables:
                _apply_paragraph_style(para, config.caption, format_runs=True)
            continue

        # 4) 标题识别与格式化（统一分类器，手动降级为正文时真正清除 Heading 样式与大纲级别）
        ov_role = el_override_role.get(el)
        if ov_role == "body" and _get_heading_level_from_style(para) is not None:
            _set_body_style(doc, para)

        h_level, _ = _classify_heading_level(para, text, config, visual_map, override_role=ov_role)
        if h_level is not None and _get_heading_level_from_style(para) != h_level:
            _set_heading_style(doc, para, h_level)
            stats.headings_promoted += 1

        if h_level is not None:
            heading_p_els.add(el)
            if h_level == 1:
                chapter_idx += 1
                chapter_label, chapter_has_auto_num = _extract_chapter_info(para, chapter_idx)
                if config.numbering_mode == "chapter":
                    fig_seq = 0
                    tbl_seq = 0
                    eq_seq = 0
            if config.apply_typography:
                h_style = {1: config.heading1, 2: config.heading2, 3: config.heading3}[h_level]
                _apply_paragraph_style(para, h_style, format_runs=True)
                stats.headings_formatted += 1
            continue

        # 5) 普通正文段落（若正文设为固定值且本段含行内公式，自动转为最小值防公式上下裁切）
        if text or _has_omml(el) or _has_mathtype_ole(el):
            if config.apply_typography:
                p_style = config.body
                if (
                    config.fix_equation_baseline
                    and config.body.line_spacing_mode == "exact"
                    and _has_inline_equation(el, text)
                ):
                    p_style = copy.copy(config.body)
                    p_style.line_spacing_mode = "at_least"
                _apply_paragraph_style(para, p_style, format_runs=True)
                stats.body_paragraphs_formatted += 1

    # 第二遍：正文交叉引用替换（此时所有图表与公式的 block_idx 和书签都已建好）
    if config.enable_cross_ref or (config.enable_equation_cross_ref and config.auto_number_equations):
        for block_idx, el in enumerate(blocks):
            if el in protected_els or el.tag != qn("w:p"):
                continue
            if el in caption_p_els or el in heading_p_els or el in equation_p_els or el in image_p_els:
                continue
            _replace_refs_in_paragraph(
                el, block_idx, fig_map, tbl_map, eq_map, fig_list, tbl_list, config, stats
            )

    # 第三遍：
    # 1) 若开启“Word 原生公式转 MathType”，将正文及表格单元格中剩余的行内/未编号 OMML 转为 $LaTeX$
    # 2) 若开启“纯文本公式转 MathType”，将正文及表格单元格中的行内纯文本公式（如 T_k(·)、A_norm=...）转为 $LaTeX$
    #    并确保含行内公式的正文段落从固定值自动切换为最小值防裁切
    if config.convert_to_mathtype and (config.convert_omml_equations or config.convert_plain_text_equations):
        def _replace_omml_in_p(p_el, run_style: TextStyleConfig) -> None:
            for om_el in list(p_el.iter(f"{{{M_NS}}}oMathPara")) + list(p_el.iter(f"{{{M_NS}}}oMath")):
                if om_el.getparent() is None:
                    continue
                tex = omml_to_latex(om_el)
                if tex:
                    r_tex = _make_text_run(f"{MT_MARK_START}${tex}${MT_MARK_END}", run_style)
                    om_el.addprevious(r_tex)
                    om_el.getparent().remove(om_el)

        for el in blocks:
            if el in protected_els:
                continue
            if el.tag == qn("w:p"):
                if config.convert_omml_equations:
                    _replace_omml_in_p(el, config.body)
                if (
                    config.convert_plain_text_equations
                    and el not in caption_p_els
                    and el not in heading_p_els
                    and el not in equation_p_els
                    and el not in image_p_els
                ):
                    cnt = _wrap_inline_plain_equations_in_paragraph(el, config.body)
                    if cnt > 0 and config.fix_equation_baseline and config.body.line_spacing_mode == "exact":
                        para_obj = Paragraph(el, doc._body)
                        para_obj.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
                        para_obj.paragraph_format.line_spacing = Pt(config.body.line_spacing_value)
            elif el.tag == qn("w:tbl"):
                for p_el in el.iter(qn("w:p")):
                    if config.convert_omml_equations:
                        _replace_omml_in_p(p_el, config.table_text)
                    if config.convert_plain_text_equations:
                        _wrap_inline_plain_equations_in_paragraph(p_el, config.table_text)

    # 记录受保护段落（含受保护表格内的段落）的 1-based 顺序索引，供 Phase 2 Word COM 同步跳过
    com_p_idx = 0
    for el in body_el:
        if el.tag == qn("w:p"):
            com_p_idx += 1
            if el in protected_els:
                stats.protected_para_indices.append(com_p_idx)
        elif el.tag == qn("w:tbl"):
            is_prot_tbl = el in protected_els
            for _ in el.iter(qn("w:p")):
                com_p_idx += 1
                if is_prot_tbl:
                    stats.protected_para_indices.append(com_p_idx)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return stats
