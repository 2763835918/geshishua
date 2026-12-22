"""从 Word 模板文件（.docx / .dotx）提取字体与段落样式配置。

提取策略：
1. 优先从文档实际段落与表格中统计提取（一级/二级/三级标题、正文、图表题注、表格文字）；
2. 文档中缺失的层级自动回退解析 styles.xml 样式定义（完整追踪 basedOn 继承链与 docDefaults）。
"""

from __future__ import annotations

import io
import zipfile
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from .config import FormatConfig, TextStyleConfig
from .docx_engine import (
    _build_visual_heading_map,
    _classify_heading_level,
    _find_body_start_index,
    _has_image,
    _has_mathtype_ole,
    _has_omml,
    _is_toc_paragraph,
    _match_caption_paragraph,
    RE_DISPLAY_LATEX,
)

ROLE_LABELS: Dict[str, str] = {
    "heading1": "一级标题",
    "heading2": "二级标题",
    "heading3": "三级标题",
    "body": "正文",
    "caption": "图表题注",
    "table_text": "表格文字",
}

STYLE_CANDIDATES: Dict[str, List[str]] = {
    "heading1": ["Heading 1", "Heading1", "heading 1", "标题 1", "标题1", "1"],
    "heading2": ["Heading 2", "Heading2", "heading 2", "标题 2", "标题2", "2"],
    "heading3": ["Heading 3", "Heading3", "heading 3", "标题 3", "标题3", "3"],
    "body": ["Normal", "正文", "Body Text", "BodyText", "正文文本", "a"],
    "caption": ["Caption", "caption", "题注"],
    "table_text": ["表格文字", "Table Text", "TableText"],
}

_ALIGN_MAP = {
    "left": "left",
    "start": "left",
    "center": "center",
    "right": "right",
    "end": "right",
    "both": "justify",
    "distribute": "justify",
}

_ALIGN_CN = {
    "left": "左对齐",
    "center": "居中",
    "right": "右对齐",
    "justify": "两端对齐",
}

_TEMPLATE_CT_PREFIXES = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
)
_DOC_MAIN_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"


@dataclass
class TemplateExtractResult:
    """模板格式提取结果。"""

    source_path: Path
    styles: Dict[str, TextStyleConfig] = field(default_factory=dict)
    sources: Dict[str, str] = field(default_factory=dict)
    missing: List[str] = field(default_factory=list)

    def summary_lines(self) -> List[str]:
        lines: List[str] = [f"已从模板读取格式：{self.source_path.name}"]
        for role, label in ROLE_LABELS.items():
            if role in self.styles:
                st = self.styles[role]
                src = self.sources.get(role, "")
                if st.line_spacing_mode == "exact":
                    sp_str = f"固定{st.line_spacing_value:g}pt"
                elif st.line_spacing_mode == "at_least":
                    sp_str = f"最小{st.line_spacing_value:g}pt"
                else:
                    sp_str = f"{st.line_spacing_value:g}倍行距"
                bold_str = "加粗" if st.bold else "常规"
                align_str = _ALIGN_CN.get(st.alignment, st.alignment)
                lines.append(
                    f"  - {label}（{src}）：{st.cn_font} / {st.en_font}，{st.font_size_pt:g}pt，"
                    f"{bold_str}，{align_str}，{sp_str}，首行缩进{st.first_line_indent_chars:g}字符"
                )
            else:
                lines.append(f"  - {label}：模板中未检测到，保留当前设置")
        return lines


def _open_word_template(path: Path) -> Document:
    """打开 .docx 或 .dotx 模板文件；.dotx 在内存中转换主文档 Content-Type 后交给 python-docx 解析。"""
    suffix = path.suffix.lower()
    if suffix not in (".dotx", ".dotm"):
        try:
            return Document(str(path))
        except ValueError as exc:
            if "template" not in str(exc).lower() and "content type" not in str(exc).lower():
                raise

    buf = io.BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8", errors="ignore")
                for tpl_ct in _TEMPLATE_CT_PREFIXES:
                    text = text.replace(tpl_ct, _DOC_MAIN_CT)
                data = text.encode("utf-8")
            zout.writestr(item, data)
    buf.seek(0)
    return Document(buf)


def _index_styles(doc: Document) -> Tuple[Dict[str, object], Dict[str, str], Optional[object], Optional[object]]:
    """
    索引 styles.xml：
    返回 (id_to_el, name_lower_to_id, default_rpr, default_ppr)。
    """
    styles_el = doc.styles.element
    id_to_el: Dict[str, object] = {}
    name_to_id: Dict[str, str] = {}

    for st_el in styles_el.findall(qn("w:style")):
        sid = st_el.get(qn("w:styleId"))
        if not sid:
            continue
        id_to_el[sid] = st_el
        name_to_id[sid.lower()] = sid
        name_el = st_el.find(qn("w:name"))
        if name_el is not None:
            nm = name_el.get(qn("w:val"))
            if nm:
                name_to_id[nm.lower()] = sid

    default_rpr = None
    default_ppr = None
    doc_defaults = styles_el.find(qn("w:docDefaults"))
    if doc_defaults is not None:
        rpr_def = doc_defaults.find(qn("w:rPrDefault"))
        if rpr_def is not None:
            default_rpr = rpr_def.find(qn("w:rPr"))
        ppr_def = doc_defaults.find(qn("w:pPrDefault"))
        if ppr_def is not None:
            default_ppr = ppr_def.find(qn("w:pPr"))

    return id_to_el, name_to_id, default_rpr, default_ppr


def _resolve_style_chain(style_id: Optional[str], id_to_el: Dict[str, object]) -> List[object]:
    """按基类到子类顺序返回样式元素链 [root_base, ..., leaf]。"""
    chain: List[object] = []
    seen = set()
    cur = style_id
    while cur and cur not in seen and cur in id_to_el:
        seen.add(cur)
        el = id_to_el[cur]
        chain.append(el)
        based = el.find(qn("w:basedOn"))
        cur = based.get(qn("w:val")) if based is not None else None
    chain.reverse()
    return chain


def _parse_toggle(el: object) -> bool:
    val = el.get(qn("w:val"))
    if val is None:
        return True
    return str(val).lower() not in ("0", "false", "off")


def _extract_rpr_props(rpr_list: List[Optional[object]]) -> Dict[str, object]:
    """按优先级从低到高合并一组 w:rPr，提取字体、字号、加粗、斜体。"""
    props: Dict[str, object] = {}
    for rpr in rpr_list:
        if rpr is None:
            continue
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is not None:
            ea = rfonts.get(qn("w:eastAsia"))
            ascii_f = rfonts.get(qn("w:ascii"))
            hansi_f = rfonts.get(qn("w:hAnsi"))
            if ea:
                props["cn_font"] = ea
            if ascii_f:
                props["en_font"] = ascii_f
            elif hansi_f:
                props["en_font"] = hansi_f

        sz = rpr.find(qn("w:sz"))
        if sz is None:
            sz = rpr.find(qn("w:szCs"))
        if sz is not None and sz.get(qn("w:val")):
            try:
                props["font_size_pt"] = round(int(sz.get(qn("w:val"))) / 2.0, 2)
            except ValueError:
                pass

        b_el = rpr.find(qn("w:b"))
        if b_el is not None:
            props["bold"] = _parse_toggle(b_el)

        i_el = rpr.find(qn("w:i"))
        if i_el is not None:
            props["italic"] = _parse_toggle(i_el)

    return props


def _extract_ppr_props(ppr_list: List[Optional[object]], font_size_pt: float) -> Dict[str, object]:
    """按优先级从低到高合并一组 w:pPr，提取对齐、行距、段前后间距、首行缩进。"""
    props: Dict[str, object] = {}
    for ppr in ppr_list:
        if ppr is None:
            continue
        jc = ppr.find(qn("w:jc"))
        if jc is not None and jc.get(qn("w:val")):
            mapped = _ALIGN_MAP.get(jc.get(qn("w:val")).lower())
            if mapped:
                props["alignment"] = mapped

        sp = ppr.find(qn("w:spacing"))
        if sp is not None:
            line_val = sp.get(qn("w:line"))
            line_rule = (sp.get(qn("w:lineRule")) or "auto").lower()
            if line_val is not None:
                try:
                    lv = int(line_val)
                    if line_rule == "exact":
                        props["line_spacing_mode"] = "exact"
                        props["line_spacing_value"] = round(lv / 20.0, 2)
                    elif line_rule == "atleast":
                        props["line_spacing_mode"] = "at_least"
                        props["line_spacing_value"] = round(lv / 20.0, 2)
                    else:
                        props["line_spacing_mode"] = "multiple"
                        props["line_spacing_value"] = round(lv / 240.0, 2)
                except ValueError:
                    pass

            before = sp.get(qn("w:before"))
            before_lines = sp.get(qn("w:beforeLines"))
            if before is not None:
                try:
                    props["space_before_pt"] = round(int(before) / 20.0, 2)
                except ValueError:
                    pass
            elif before_lines is not None:
                try:
                    props["space_before_pt"] = round(int(before_lines) / 100.0 * font_size_pt, 1)
                except ValueError:
                    pass

            after = sp.get(qn("w:after"))
            after_lines = sp.get(qn("w:afterLines"))
            if after is not None:
                try:
                    props["space_after_pt"] = round(int(after) / 20.0, 2)
                except ValueError:
                    pass
            elif after_lines is not None:
                try:
                    props["space_after_pt"] = round(int(after_lines) / 100.0 * font_size_pt, 1)
                except ValueError:
                    pass

        ind = ppr.find(qn("w:ind"))
        if ind is not None:
            fl_chars = ind.get(qn("w:firstLineChars"))
            fl_twips = ind.get(qn("w:firstLine"))
            hanging = ind.get(qn("w:hanging")) or ind.get(qn("w:hangingChars"))
            if fl_chars is not None:
                try:
                    props["first_line_indent_chars"] = round(int(fl_chars) / 100.0, 2)
                except ValueError:
                    pass
            elif fl_twips is not None:
                try:
                    tw = int(fl_twips)
                    if tw == 0:
                        props["first_line_indent_chars"] = 0.0
                    else:
                        denom = max(font_size_pt, 6.0) * 20.0
                        props["first_line_indent_chars"] = round(tw / denom, 1)
                except ValueError:
                    pass
            elif hanging is not None:
                props["first_line_indent_chars"] = 0.0

    return props


def _build_text_style(r_props: Dict[str, object], p_props: Dict[str, object], fallback: TextStyleConfig) -> TextStyleConfig:
    """将提取到的属性字典装配为 TextStyleConfig，缺失项用 fallback 兜底。"""
    cn_font = str(r_props.get("cn_font") or fallback.cn_font)
    en_font = str(r_props.get("en_font") or fallback.en_font)
    font_size_pt = float(r_props.get("font_size_pt", fallback.font_size_pt))
    font_size_pt = max(5.0, min(72.0, font_size_pt))

    spacing_mode = str(p_props.get("line_spacing_mode", fallback.line_spacing_mode))
    spacing_val = float(p_props.get("line_spacing_value", fallback.line_spacing_value))
    spacing_val = max(0.5, min(100.0, spacing_val))

    return TextStyleConfig(
        cn_font=cn_font,
        en_font=en_font,
        font_size_pt=font_size_pt,
        bold=bool(r_props.get("bold", fallback.bold)),
        italic=bool(r_props.get("italic", fallback.italic)),
        alignment=str(p_props.get("alignment", fallback.alignment)),
        line_spacing_mode=spacing_mode,
        line_spacing_value=spacing_val,
        space_before_pt=max(0.0, min(72.0, float(p_props.get("space_before_pt", fallback.space_before_pt)))),
        space_after_pt=max(0.0, min(72.0, float(p_props.get("space_after_pt", fallback.space_after_pt)))),
        first_line_indent_chars=max(
            0.0, min(10.0, float(p_props.get("first_line_indent_chars", fallback.first_line_indent_chars)))
        ),
    )


def _extract_paragraph_style(
    para: Paragraph,
    id_to_el: Dict[str, object],
    default_rpr: Optional[object],
    default_ppr: Optional[object],
    fallback: TextStyleConfig,
) -> Optional[Tuple[TextStyleConfig, int]]:
    """提取单个段落的有效样式及文本字符权重。"""
    p_el = para._p
    ppr = p_el.find(qn("w:pPr"))
    style_id = None
    if ppr is not None:
        ps = ppr.find(qn("w:pStyle"))
        if ps is not None:
            style_id = ps.get(qn("w:val"))
    if not style_id:
        style_id = "Normal" if "Normal" in id_to_el else None

    chain = _resolve_style_chain(style_id, id_to_el)
    base_rpr_list: List[Optional[object]] = [default_rpr] + [st.find(qn("w:rPr")) for st in chain]
    if ppr is not None:
        base_rpr_list.append(ppr.find(qn("w:rPr")))
    ppr_list: List[Optional[object]] = [default_ppr] + [st.find(qn("w:pPr")) for st in chain] + [ppr]

    # 统计段落内各 run 的加权众数样式
    run_votes: Dict[tuple, int] = defaultdict(int)
    total_chars = 0
    for r_el in p_el.findall(qn("w:r")):
        txt = "".join(t.text or "" for t in r_el.findall(qn("w:t"))).strip()
        if not txt:
            continue
        rpr = r_el.find(qn("w:rPr"))
        # 若 run 有字符样式 rStyle，也纳入继承链
        r_chain_rprs: List[Optional[object]] = []
        if rpr is not None:
            rs = rpr.find(qn("w:rStyle"))
            if rs is not None and rs.get(qn("w:val")):
                for cst in _resolve_style_chain(rs.get(qn("w:val")), id_to_el):
                    r_chain_rprs.append(cst.find(qn("w:rPr")))
        merged_r = _extract_rpr_props(base_rpr_list + r_chain_rprs + [rpr])
        key = (
            merged_r.get("cn_font"),
            merged_r.get("en_font"),
            merged_r.get("font_size_pt"),
            merged_r.get("bold"),
            merged_r.get("italic"),
        )
        run_votes[key] += len(txt)
        total_chars += len(txt)

    if total_chars == 0:
        return None

    best_key = max(run_votes.items(), key=lambda kv: kv[1])[0]
    r_props: Dict[str, object] = {}
    for k, v in zip(("cn_font", "en_font", "font_size_pt", "bold", "italic"), best_key):
        if v is not None:
            r_props[k] = v

    eff_size = float(r_props.get("font_size_pt", fallback.font_size_pt))
    p_props = _extract_ppr_props(ppr_list, eff_size)
    return _build_text_style(r_props, p_props, fallback), total_chars


def _style_to_key(st: TextStyleConfig) -> tuple:
    return (
        st.cn_font,
        st.en_font,
        st.font_size_pt,
        st.bold,
        st.italic,
        st.alignment,
        st.line_spacing_mode,
        st.line_spacing_value,
        st.space_before_pt,
        st.space_after_pt,
        st.first_line_indent_chars,
    )


def _pick_dominant_style(samples: List[Tuple[TextStyleConfig, int]], by_chars: bool) -> Optional[TextStyleConfig]:
    if not samples:
        return None
    weights: Dict[tuple, int] = defaultdict(int)
    key_to_style: Dict[tuple, TextStyleConfig] = {}
    for st, char_len in samples:
        k = _style_to_key(st)
        key_to_style[k] = st
        weights[k] += char_len if by_chars else 1
    best_k = max(weights.items(), key=lambda kv: kv[1])[0]
    return key_to_style[best_k]


def _extract_from_style_def(
    role: str,
    id_to_el: Dict[str, object],
    name_to_id: Dict[str, str],
    default_rpr: Optional[object],
    default_ppr: Optional[object],
    fallback: TextStyleConfig,
) -> Optional[Tuple[TextStyleConfig, str]]:
    """从 styles.xml 中查找指定角色对应的样式定义并解析。"""
    matched_sid = None
    matched_label = None
    for cand in STYLE_CANDIDATES.get(role, []):
        sid = name_to_id.get(cand.lower())
        if sid and sid in id_to_el:
            matched_sid = sid
            st_el = id_to_el[sid]
            nm = st_el.find(qn("w:name"))
            matched_label = nm.get(qn("w:val")) if nm is not None and nm.get(qn("w:val")) else sid
            break

    if not matched_sid:
        return None

    chain = _resolve_style_chain(matched_sid, id_to_el)
    rpr_list: List[Optional[object]] = [default_rpr] + [st.find(qn("w:rPr")) for st in chain]
    ppr_list: List[Optional[object]] = [default_ppr] + [st.find(qn("w:pPr")) for st in chain]
    r_props = _extract_rpr_props(rpr_list)
    eff_size = float(r_props.get("font_size_pt", fallback.font_size_pt))
    p_props = _extract_ppr_props(ppr_list, eff_size)

    # 若样式定义本身完全为空（既无 rPr 也无 pPr），则不强行覆盖
    if not r_props and not p_props:
        return None

    return _build_text_style(r_props, p_props, fallback), str(matched_label)


def extract_styles_from_template(
    template_path: Path,
    base_config: Optional[FormatConfig] = None,
) -> TemplateExtractResult:
    """
    从 Word 模板（.docx / .dotx）提取六类字体与段落样式：
    heading1, heading2, heading3, body, caption, table_text。
    """
    template_path = Path(template_path)
    base = base_config or FormatConfig()
    doc = _open_word_template(template_path)
    id_to_el, name_to_id, default_rpr, default_ppr = _index_styles(doc)

    # 1. 优先从实际段落与表格统计提取
    detect_cfg = FormatConfig(skip_cover_and_toc=True)
    blocks = [el for el in doc.element.body if el.tag in (qn("w:p"), qn("w:tbl"))]
    visual_map = _build_visual_heading_map(blocks, doc, detect_cfg)
    body_start_idx = _find_body_start_index(blocks, doc, detect_cfg, visual_map)

    role_samples: Dict[str, List[Tuple[TextStyleConfig, int]]] = defaultdict(list)
    pre_body_samples: Dict[str, List[Tuple[TextStyleConfig, int]]] = defaultdict(list)

    fallbacks = {
        "heading1": base.heading1,
        "heading2": base.heading2,
        "heading3": base.heading3,
        "body": base.body,
        "caption": base.caption,
        "table_text": base.table_text,
    }

    for b_idx, el in enumerate(blocks):
        target_bucket = role_samples if b_idx >= body_start_idx else pre_body_samples

        if el.tag == qn("w:tbl"):
            tbl = Table(el, doc._body)
            data_rows = list(tbl.rows[1:]) if len(tbl.rows) > 1 else list(tbl.rows)
            for row in data_rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if not p.text.strip():
                            continue
                        extracted = _extract_paragraph_style(
                            p, id_to_el, default_rpr, default_ppr, fallbacks["table_text"]
                        )
                        if extracted is not None:
                            target_bucket["table_text"].append(extracted)
            continue

        if el.tag != qn("w:p"):
            continue

        para = Paragraph(el, doc._body)
        text = para.text.strip()
        if not text:
            continue
        if _is_toc_paragraph(para):
            continue
        if _has_image(el) or _has_omml(el) or _has_mathtype_ole(el) or RE_DISPLAY_LATEX.match(text):
            continue

        if _match_caption_paragraph(para, text) is not None:
            role = "caption"
        else:
            h_lvl, _ = _classify_heading_level(para, text, detect_cfg, visual_map)
            role = f"heading{h_lvl}" if h_lvl in (1, 2, 3) else "body"

        extracted = _extract_paragraph_style(para, id_to_el, default_rpr, default_ppr, fallbacks[role])
        if extracted is not None:
            target_bucket[role].append(extracted)

    result = TemplateExtractResult(source_path=template_path)

    for role in ("heading1", "heading2", "heading3", "body", "caption", "table_text"):
        samples = role_samples.get(role) or pre_body_samples.get(role)
        if samples:
            by_chars = role in ("body", "table_text")
            dom = _pick_dominant_style(samples, by_chars=by_chars)
            if dom is not None:
                result.styles[role] = dom
                unit = "单元格" if role == "table_text" else "段"
                result.sources[role] = f"实际内容({len(samples)}{unit})"
                continue

        # 2. 回退读取 styles.xml 样式定义
        from_def = _extract_from_style_def(
            role, id_to_el, name_to_id, default_rpr, default_ppr, fallbacks[role]
        )
        if from_def is not None:
            st, style_name = from_def
            result.styles[role] = st
            result.sources[role] = f"样式定义({style_name})"
        else:
            result.missing.append(role)

    return result
