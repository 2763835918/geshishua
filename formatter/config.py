"""配置数据模型与预设模板管理。"""

from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Dict, List


# 常用中文字号 -> 磅值(pt)映射
FONT_SIZE_MAP: Dict[str, float] = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
}

COMMON_CN_FONTS: List[str] = [
    "宋体",
    "黑体",
    "仿宋_GB2312",
    "楷体_GB2312",
    "方正小标宋简体",
    "微软雅黑",
    "仿宋",
    "楷体",
    "华文中宋",
    "等线",
]

COMMON_EN_FONTS: List[str] = [
    "Times New Roman",
    "Arial",
    "Calibri",
    "Cambria",
    "Consolas",
    "Georgia",
]


@dataclass
class TextStyleConfig:
    """单个样式（标题/正文/题注/表格文字）的字体与段落配置。"""

    cn_font: str = "宋体"
    en_font: str = "Times New Roman"
    font_size_pt: float = 12.0  # 默认小四
    bold: bool = False
    italic: bool = False
    alignment: str = "justify"  # left / center / right / justify
    line_spacing_mode: str = "multiple"  # multiple(多倍行距) / exact(固定值磅)
    line_spacing_value: float = 1.5  # 倍数或磅值
    space_before_pt: float = 0.0
    space_after_pt: float = 0.0
    first_line_indent_chars: float = 0.0  # 首行缩进字符数（如 2.0）


@dataclass
class FormatConfig:
    """Word 自动格式刷完整配置。"""

    # --- 封面与目录保护 ---
    skip_cover_and_toc: bool = True  # 自动跳过目录及首个正文一级标题前的封面/前置内容

    # --- 标题识别 ---
    detect_headings_by_regex: bool = True  # 按编号规则（1. / 1.1 / 第一章）提升为标题样式
    detect_headings_by_visual: bool = True  # 按视觉特征（大字号/整行加粗短行）识别无编号标题
    detect_headings_by_numpr: bool = True  # 识别 Word 自动编号/多级列表短行（numPr）
    # 自定义标题关键词/前缀（精确匹配或开头匹配，逗号/分号/换行分隔，随预设保存）
    custom_h1_keywords: List[str] = field(
        default_factory=lambda: ["摘要", "Abstract", "引言", "绪论", "结论", "总结", "参考文献", "致谢", "附录"]
    )
    custom_h2_keywords: List[str] = field(default_factory=list)
    custom_h3_keywords: List[str] = field(default_factory=list)
    custom_heading_regex: str = ""  # 可选自定义正则（每行一条，格式如 "2:^（\\d+）" 表示二级标题）

    # --- 各级标题与正文 ---
    apply_typography: bool = True
    heading1: TextStyleConfig = field(
        default_factory=lambda: TextStyleConfig(
            cn_font="黑体",
            en_font="Times New Roman",
            font_size_pt=16.0,  # 三号
            bold=True,
            alignment="left",
            line_spacing_mode="multiple",
            line_spacing_value=1.5,
            space_before_pt=12.0,
            space_after_pt=6.0,
            first_line_indent_chars=0.0,
        )
    )
    heading2: TextStyleConfig = field(
        default_factory=lambda: TextStyleConfig(
            cn_font="黑体",
            en_font="Times New Roman",
            font_size_pt=14.0,  # 四号
            bold=True,
            alignment="left",
            line_spacing_mode="multiple",
            line_spacing_value=1.5,
            space_before_pt=6.0,
            space_after_pt=6.0,
            first_line_indent_chars=0.0,
        )
    )
    heading3: TextStyleConfig = field(
        default_factory=lambda: TextStyleConfig(
            cn_font="黑体",
            en_font="Times New Roman",
            font_size_pt=12.0,  # 小四
            bold=True,
            alignment="left",
            line_spacing_mode="multiple",
            line_spacing_value=1.5,
            space_before_pt=4.0,
            space_after_pt=4.0,
            first_line_indent_chars=0.0,
        )
    )
    body: TextStyleConfig = field(
        default_factory=lambda: TextStyleConfig(
            cn_font="宋体",
            en_font="Times New Roman",
            font_size_pt=12.0,  # 小四
            bold=False,
            alignment="justify",
            line_spacing_mode="multiple",
            line_spacing_value=1.5,
            space_before_pt=0.0,
            space_after_pt=0.0,
            first_line_indent_chars=2.0,
        )
    )
    caption: TextStyleConfig = field(
        default_factory=lambda: TextStyleConfig(
            cn_font="宋体",
            en_font="Times New Roman",
            font_size_pt=10.5,  # 五号
            bold=False,
            alignment="center",
            line_spacing_mode="multiple",
            line_spacing_value=1.25,
            space_before_pt=3.0,
            space_after_pt=3.0,
            first_line_indent_chars=0.0,
        )
    )

    # --- 图表格式化 ---
    center_figures: bool = True  # 图片段落居中并清除首行缩进
    center_tables: bool = True  # 表格整体居中并清除表内首行缩进
    format_table_font: bool = True  # 统一表内字体字号
    table_text: TextStyleConfig = field(
        default_factory=lambda: TextStyleConfig(
            cn_font="宋体",
            en_font="Times New Roman",
            font_size_pt=10.5,  # 五号
            bold=False,
            alignment="center",
            line_spacing_mode="multiple",
            line_spacing_value=1.15,
            space_before_pt=0.0,
            space_after_pt=0.0,
            first_line_indent_chars=0.0,
        )
    )
    three_line_table: bool = False  # 可选：一键转为学术三线表

    # --- 图表自动编号 ---
    auto_number_captions: bool = True
    numbering_mode: str = "continuous"  # continuous(图 1) / chapter(图 1-1)
    caption_separator: str = " "  # “图”与编号间的分隔符，如 " " -> "图 1"，"" -> "图1"
    add_missing_captions: bool = False  # 可选：为无题注图表补占位题注

    # --- 交叉引用 ---
    enable_cross_ref: bool = True
    # exact_ref: 精确动态 REF 域（未匹配告警）
    # relative_pos: 全部按相对位置替换为 见上图/下图、见上表/下表
    # hybrid_fallback: 优先动态 REF 域，未匹配项降级为 见上图/下图
    cross_ref_mode: str = "exact_ref"

    # --- 公式转 MathType、右编号与交叉引用 ---
    convert_to_mathtype: bool = True
    convert_omml_equations: bool = True  # Word 原生公式 (OMML)
    convert_latex_equations: bool = True  # LaTeX 文本公式 ($...$ / $$...$$)
    convert_plain_text_equations: bool = True  # 纯文本独立公式（如 L_total=0.5·L_BCE(...)）
    fix_equation_baseline: bool = True  # 消除行内公式悬浮/偏高问题
    auto_number_equations: bool = True  # 独立公式居中 + 右对齐自动编号 (1) / (1-1)
    enable_equation_cross_ref: bool = True  # 正文中的 式(1) / 公式(1-1) 转为动态 REF 域

    # --- 输出与 Word 刷新 ---
    update_fields_via_word: bool = True  # 末尾调用 Word 刷新全篇域
    output_suffix: str = "_已格式化"

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict) -> "FormatConfig":
        style_keys = ("heading1", "heading2", "heading3", "body", "caption", "table_text")
        kwargs = {}
        valid_fields = cls.__dataclass_fields__.keys()
        for k, v in data.items():
            if k not in valid_fields:
                continue
            if k in style_keys and isinstance(v, dict):
                ts_valid = TextStyleConfig.__dataclass_fields__.keys()
                kwargs[k] = TextStyleConfig(**{sk: sv for sk, sv in v.items() if sk in ts_valid})
            else:
                kwargs[k] = v
        return cls(**kwargs)

    def save_preset(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(self.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")

    @classmethod
    def load_preset(cls, path: Path) -> "FormatConfig":
        data = json.loads(path.read_text(encoding="utf-8"))
        return cls.from_dict(data)


def get_builtin_presets() -> Dict[str, FormatConfig]:
    """返回内置默认模板。"""
    thesis = FormatConfig(
        numbering_mode="chapter",
        three_line_table=True,
        body=TextStyleConfig(
            cn_font="宋体",
            en_font="Times New Roman",
            font_size_pt=12.0,  # 小四
            alignment="justify",
            line_spacing_mode="exact",
            line_spacing_value=20.0,
            first_line_indent_chars=2.0,
        ),
    )
    engineering = FormatConfig(
        numbering_mode="chapter",
        three_line_table=False,
        heading1=TextStyleConfig(
            cn_font="微软雅黑",
            en_font="Times New Roman",
            font_size_pt=16.0,  # 三号
            bold=True,
            alignment="left",
            line_spacing_mode="multiple",
            line_spacing_value=1.5,
            space_before_pt=12.0,
            space_after_pt=6.0,
            first_line_indent_chars=0.0,
        ),
        heading2=TextStyleConfig(
            cn_font="微软雅黑",
            en_font="Times New Roman",
            font_size_pt=14.0,  # 四号
            bold=True,
            alignment="left",
            line_spacing_mode="multiple",
            line_spacing_value=1.5,
            space_before_pt=6.0,
            space_after_pt=6.0,
            first_line_indent_chars=0.0,
        ),
        heading3=TextStyleConfig(
            cn_font="黑体",
            en_font="Times New Roman",
            font_size_pt=12.0,  # 小四
            bold=True,
            alignment="left",
            line_spacing_mode="multiple",
            line_spacing_value=1.5,
            space_before_pt=4.0,
            space_after_pt=4.0,
            first_line_indent_chars=0.0,
        ),
        body=TextStyleConfig(
            cn_font="宋体",
            en_font="Times New Roman",
            font_size_pt=12.0,  # 小四
            alignment="justify",
            line_spacing_mode="multiple",
            line_spacing_value=1.5,
            first_line_indent_chars=2.0,
        ),
    )
    gov_doc = FormatConfig(
        numbering_mode="continuous",
        three_line_table=False,
        heading1=TextStyleConfig(
            cn_font="黑体",
            en_font="Times New Roman",
            font_size_pt=16.0,  # 三号
            bold=False,
            alignment="left",
            line_spacing_mode="exact",
            line_spacing_value=28.0,
            space_before_pt=0.0,
            space_after_pt=0.0,
            first_line_indent_chars=2.0,
        ),
        heading2=TextStyleConfig(
            cn_font="楷体_GB2312",
            en_font="Times New Roman",
            font_size_pt=16.0,  # 三号
            bold=False,
            alignment="left",
            line_spacing_mode="exact",
            line_spacing_value=28.0,
            space_before_pt=0.0,
            space_after_pt=0.0,
            first_line_indent_chars=2.0,
        ),
        heading3=TextStyleConfig(
            cn_font="仿宋_GB2312",
            en_font="Times New Roman",
            font_size_pt=16.0,  # 三号
            bold=True,
            alignment="left",
            line_spacing_mode="exact",
            line_spacing_value=28.0,
            space_before_pt=0.0,
            space_after_pt=0.0,
            first_line_indent_chars=2.0,
        ),
        body=TextStyleConfig(
            cn_font="仿宋_GB2312",
            en_font="Times New Roman",
            font_size_pt=16.0,  # 三号
            bold=False,
            alignment="justify",
            line_spacing_mode="exact",
            line_spacing_value=28.0,
            space_before_pt=0.0,
            space_after_pt=0.0,
            first_line_indent_chars=2.0,
        ),
        caption=TextStyleConfig(
            cn_font="仿宋_GB2312",
            en_font="Times New Roman",
            font_size_pt=12.0,  # 小四
            bold=False,
            alignment="center",
            line_spacing_mode="multiple",
            line_spacing_value=1.25,
            space_before_pt=3.0,
            space_after_pt=3.0,
            first_line_indent_chars=0.0,
        ),
        table_text=TextStyleConfig(
            cn_font="仿宋_GB2312",
            en_font="Times New Roman",
            font_size_pt=12.0,  # 小四
            bold=False,
            alignment="center",
            line_spacing_mode="multiple",
            line_spacing_value=1.15,
            space_before_pt=0.0,
            space_after_pt=0.0,
            first_line_indent_chars=0.0,
        ),
    )
    report = FormatConfig(
        numbering_mode="continuous",
        three_line_table=False,
        body=TextStyleConfig(
            cn_font="宋体",
            en_font="Times New Roman",
            font_size_pt=12.0,
            alignment="justify",
            line_spacing_mode="multiple",
            line_spacing_value=1.5,
            first_line_indent_chars=2.0,
        ),
    )
    return {
        "硕博学位论文标准（按章编号+三线表）": thesis,
        "工程/算法设计报告（微软雅黑标题+按章编号）": engineering,
        "公文/规范报告 GB/T 9704（黑体/楷体/仿宋_GB2312）": gov_doc,
        "通用报告模板（通篇连续编号）": report,
    }
