"""PyQt5 桌面图形界面：支持拖入批量文件、模板预设、四类排版参数配置与实时日志。"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from typing import Dict, List, Optional

from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QTextCursor
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from .config import (
    COMMON_CN_FONTS,
    COMMON_EN_FONTS,
    FONT_SIZE_MAP,
    FormatConfig,
    TextStyleConfig,
    get_builtin_presets,
)
from .docx_engine import ParagraphAnalysisItem, analyze_docx_structure
from .pipeline import FileProcessResult, format_single_file, plan_batch_output_paths
from .template_reader import extract_styles_from_template


APP_QSS = """
QMainWindow {
    background-color: #f4f6f9;
}
QGroupBox {
    font-weight: bold;
    border: 1px solid #d8dee9;
    border-radius: 6px;
    margin-top: 10px;
    padding-top: 10px;
    background-color: #ffffff;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 6px;
    color: #1f2937;
}
QTabWidget::pane {
    border: 1px solid #d8dee9;
    border-radius: 6px;
    background: #ffffff;
}
QTabBar::tab {
    background: #e5e9f0;
    color: #374151;
    padding: 7px 12px;
    margin-right: 3px;
    min-width: 0px;
    border-top-left-radius: 5px;
    border-top-right-radius: 5px;
}
QTabBar::tab:selected {
    background: #ffffff;
    color: #1d4ed8;
    font-weight: bold;
}
QPushButton {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 5px;
    padding: 6px 12px;
    color: #1f2937;
}
QPushButton:hover {
    background-color: #f1f5f9;
    border-color: #94a3b8;
}
QPushButton#PrimaryBtn {
    background-color: #2563eb;
    color: #ffffff;
    border: none;
    font-weight: bold;
    font-size: 14px;
    padding: 9px 22px;
}
QPushButton#PrimaryBtn:hover {
    background-color: #1d4ed8;
}
QPushButton#PrimaryBtn:disabled {
    background-color: #93c5fd;
}
QListWidget, QTextEdit, QLineEdit, QComboBox, QDoubleSpinBox {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 4px;
    padding: 3px 6px;
}
QProgressBar {
    border: 1px solid #cbd5e1;
    border-radius: 5px;
    text-align: center;
    background-color: #e2e8f0;
    height: 20px;
}
QProgressBar::chunk {
    background-color: #2563eb;
    border-radius: 4px;
}
"""


def _app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


class DropFileListWidget(QListWidget):
    """支持拖入 .docx 文件或文件夹的文件列表控件。"""

    files_dropped = pyqtSignal(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setSelectionMode(QListWidget.ExtendedSelection)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event):
        paths: List[Path] = []
        for url in event.mimeData().urls():
            p = Path(url.toLocalFile())
            if p.is_dir():
                for child in sorted(p.glob("*.docx")):
                    if not child.name.startswith("~$"):
                        paths.append(child)
            elif p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$"):
                paths.append(p)
        if paths:
            self.files_dropped.emit(paths)
        event.acceptProposedAction()


class StyleEditorWidget(QWidget):
    """可复用的单个样式（标题/正文/题注/表格）编辑面板。"""

    ALIGN_ITEMS = [
        ("左对齐", "left"),
        ("居中对齐", "center"),
        ("右对齐", "right"),
        ("两端对齐", "justify"),
    ]
    SPACING_ITEMS = [
        ("多倍行距（倍）", "multiple"),
        ("固定值（磅）", "exact"),
        ("最小值（磅）", "at_least"),
    ]

    def __init__(self, parent=None):
        super().__init__(parent)
        grid = QGridLayout(self)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(8)

        self.cn_font_cb = QComboBox()
        self.cn_font_cb.setEditable(True)
        self.cn_font_cb.addItems(COMMON_CN_FONTS)

        self.en_font_cb = QComboBox()
        self.en_font_cb.setEditable(True)
        self.en_font_cb.addItems(COMMON_EN_FONTS)

        self.size_preset_cb = QComboBox()
        self.size_preset_cb.addItem("自定义", None)
        for name, pt in FONT_SIZE_MAP.items():
            self.size_preset_cb.addItem(f"{name} ({pt:g}pt)", pt)
        self.size_preset_cb.currentIndexChanged.connect(self._on_size_preset_changed)

        self.size_spin = QDoubleSpinBox()
        self.size_spin.setRange(5.0, 72.0)
        self.size_spin.setSingleStep(0.5)
        self.size_spin.setSuffix(" pt")

        self.bold_chk = QCheckBox("加粗")
        self.italic_chk = QCheckBox("斜体")

        self.align_cb = QComboBox()
        for label, val in self.ALIGN_ITEMS:
            self.align_cb.addItem(label, val)

        self.spacing_mode_cb = QComboBox()
        for label, val in self.SPACING_ITEMS:
            self.spacing_mode_cb.addItem(label, val)

        self.spacing_val_spin = QDoubleSpinBox()
        self.spacing_val_spin.setRange(0.5, 100.0)
        self.spacing_val_spin.setSingleStep(0.25)

        self.before_spin = QDoubleSpinBox()
        self.before_spin.setRange(0.0, 72.0)
        self.before_spin.setSingleStep(1.0)
        self.before_spin.setSuffix(" pt")

        self.after_spin = QDoubleSpinBox()
        self.after_spin.setRange(0.0, 72.0)
        self.after_spin.setSingleStep(1.0)
        self.after_spin.setSuffix(" pt")

        self.indent_spin = QDoubleSpinBox()
        self.indent_spin.setRange(0.0, 10.0)
        self.indent_spin.setSingleStep(0.5)
        self.indent_spin.setSuffix(" 字符")

        grid.addWidget(QLabel("中文字体："), 0, 0)
        grid.addWidget(self.cn_font_cb, 0, 1)
        grid.addWidget(QLabel("英文字体："), 0, 2)
        grid.addWidget(self.en_font_cb, 0, 3)

        grid.addWidget(QLabel("字号快捷："), 1, 0)
        grid.addWidget(self.size_preset_cb, 1, 1)
        grid.addWidget(QLabel("字号磅值："), 1, 2)
        grid.addWidget(self.size_spin, 1, 3)

        grid.addWidget(QLabel("对齐方式："), 2, 0)
        grid.addWidget(self.align_cb, 2, 1)
        style_box = QHBoxLayout()
        style_box.addWidget(self.bold_chk)
        style_box.addWidget(self.italic_chk)
        style_box.addStretch()
        grid.addWidget(QLabel("字形："), 2, 2)
        grid.addLayout(style_box, 2, 3)

        grid.addWidget(QLabel("行距模式："), 3, 0)
        grid.addWidget(self.spacing_mode_cb, 3, 1)
        grid.addWidget(QLabel("行距数值："), 3, 2)
        grid.addWidget(self.spacing_val_spin, 3, 3)

        grid.addWidget(QLabel("段前间距："), 4, 0)
        grid.addWidget(self.before_spin, 4, 1)
        grid.addWidget(QLabel("段后间距："), 4, 2)
        grid.addWidget(self.after_spin, 4, 3)

        grid.addWidget(QLabel("首行缩进："), 5, 0)
        grid.addWidget(self.indent_spin, 5, 1)

    def _on_size_preset_changed(self, idx: int) -> None:
        val = self.size_preset_cb.itemData(idx)
        if val is not None:
            self.size_spin.setValue(float(val))

    def load_style(self, st: TextStyleConfig) -> None:
        self.cn_font_cb.setCurrentText(st.cn_font)
        self.en_font_cb.setCurrentText(st.en_font)
        self.size_spin.setValue(st.font_size_pt)
        matched_idx = 0
        for i in range(1, self.size_preset_cb.count()):
            if abs(float(self.size_preset_cb.itemData(i)) - st.font_size_pt) < 0.05:
                matched_idx = i
                break
        self.size_preset_cb.blockSignals(True)
        self.size_preset_cb.setCurrentIndex(matched_idx)
        self.size_preset_cb.blockSignals(False)

        self.bold_chk.setChecked(st.bold)
        self.italic_chk.setChecked(st.italic)

        a_idx = self.align_cb.findData(st.alignment)
        if a_idx >= 0:
            self.align_cb.setCurrentIndex(a_idx)

        s_idx = self.spacing_mode_cb.findData(st.line_spacing_mode)
        if s_idx >= 0:
            self.spacing_mode_cb.setCurrentIndex(s_idx)

        self.spacing_val_spin.setValue(st.line_spacing_value)
        self.before_spin.setValue(st.space_before_pt)
        self.after_spin.setValue(st.space_after_pt)
        self.indent_spin.setValue(st.first_line_indent_chars)

    def dump_style(self) -> TextStyleConfig:
        return TextStyleConfig(
            cn_font=self.cn_font_cb.currentText().strip() or "宋体",
            en_font=self.en_font_cb.currentText().strip() or "Times New Roman",
            font_size_pt=float(self.size_spin.value()),
            bold=self.bold_chk.isChecked(),
            italic=self.italic_chk.isChecked(),
            alignment=self.align_cb.currentData(),
            line_spacing_mode=self.spacing_mode_cb.currentData(),
            line_spacing_value=float(self.spacing_val_spin.value()),
            space_before_pt=float(self.before_spin.value()),
            space_after_pt=float(self.after_spin.value()),
            first_line_indent_chars=float(self.indent_spin.value()),
        )


class AddHeadingDialog(QDialog):
    """手动输入标题文字/关键词，快速匹配文档段落并设为指定标题层级。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("手动添加标题")
        self.resize(440, 210)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.kw_edit = QLineEdit()
        self.kw_edit.setPlaceholderText("输入或粘贴漏掉的标题文字/前缀，如：实验结果分析 或 （1）")
        form.addRow("标题文字/关键词：", self.kw_edit)

        self.match_cb = QComboBox()
        self.match_cb.addItem("包含该文字（推荐）", "contains")
        self.match_cb.addItem("以该文字开头（适合编号前缀）", "startswith")
        self.match_cb.addItem("精确完全匹配", "exact")
        form.addRow("匹配方式：", self.match_cb)

        self.level_cb = QComboBox()
        self.level_cb.addItem("一级标题", "h1")
        self.level_cb.addItem("二级标题", "h2")
        self.level_cb.addItem("三级标题", "h3")
        form.addRow("设为层级：", self.level_cb)

        lay.addLayout(form)
        self.save_rule_chk = QCheckBox("顺便加入自定义标题规则库（方便后续文档自动识别）")
        self.save_rule_chk.setChecked(True)
        lay.addWidget(self.save_rule_chk)

        btns = QHBoxLayout()
        btns.addStretch()
        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        btn_ok = QPushButton("匹配并添加")
        btn_ok.setObjectName("PrimaryBtn")
        btn_ok.clicked.connect(self.accept)
        btns.addWidget(btn_cancel)
        btns.addWidget(btn_ok)
        lay.addLayout(btns)


class PreviewDialog(QDialog):
    """刷前识别预览与手动微调弹窗：支持修改各段标题层级、调整封面跳过起点与关键词筛选。"""

    ROLE_OPTIONS = [
        ("封面/目录（跳过）", "skip"),
        ("一级标题", "h1"),
        ("二级标题", "h2"),
        ("三级标题", "h3"),
        ("正文", "body"),
    ]
    READONLY_LABELS = {
        "figure": "图片段落",
        "equation": "独立公式",
        "caption": "图表题注",
    }

    def __init__(
        self,
        docx_path: Path,
        config: FormatConfig,
        existing_overrides: Optional[Dict[int, str]] = None,
        parent=None,
    ):
        super().__init__(parent)
        self.setWindowTitle(f"识别预览与微调 — {docx_path.name}")
        self.resize(960, 620)
        self.docx_path = docx_path
        self.config = config
        self.overrides: Dict[int, str] = dict(existing_overrides or {})
        self.added_custom_keywords: List[tuple] = []  # [(level_int, keyword), ...]
        self.run_immediately: bool = False
        self.items: List[ParagraphAnalysisItem] = analyze_docx_structure(
            docx_path, config, paragraph_overrides=self.overrides
        )
        self._build_ui()
        self._populate_table()

    def _build_ui(self) -> None:
        lay = QVBoxLayout(self)

        # 顶部筛选与快捷操作栏
        top = QHBoxLayout()
        top.addWidget(QLabel("显示范围："))
        self.filter_cb = QComboBox()
        self.filter_cb.addItem("仅看疑似标题与封面/目录", "interesting")
        self.filter_cb.addItem("显示全部段落", "all")
        self.filter_cb.currentIndexChanged.connect(self._populate_table)
        top.addWidget(self.filter_cb)

        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("搜索段落文本…")
        self.search_edit.textChanged.connect(self._populate_table)
        top.addWidget(self.search_edit, stretch=1)

        btn_add_heading = QPushButton("+ 手动添加标题")
        btn_add_heading.clicked.connect(self._open_add_heading_dialog)
        top.addWidget(btn_add_heading)

        btn_set_start = QPushButton("将选中行设为正文起点（之前全部跳过）")
        btn_set_start.clicked.connect(self._set_selected_as_body_start)
        top.addWidget(btn_set_start)

        btn_reset = QPushButton("重置手动修改")
        btn_reset.clicked.connect(self._reset_overrides)
        top.addWidget(btn_reset)
        lay.addLayout(top)

        # 中间四列表格
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["段号", "识别依据", "当前分类（可手动修改）", "段落文本预览"])
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.verticalHeader().setVisible(False)
        hdr = self.table.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(3, QHeaderView.Stretch)
        lay.addWidget(self.table, stretch=1)

        # 底部状态与按钮
        bottom = QHBoxLayout()
        self.status_lbl = QLabel()
        bottom.addWidget(self.status_lbl)
        bottom.addStretch()

        btn_cancel = QPushButton("取消")
        btn_cancel.clicked.connect(self.reject)
        btn_save = QPushButton("仅保存本次标记")
        btn_save.clicked.connect(self._on_save_only)
        btn_run = QPushButton("保存并立即刷格式")
        btn_run.setObjectName("PrimaryBtn")
        btn_run.clicked.connect(self._on_save_and_run)
        bottom.addWidget(btn_cancel)
        bottom.addWidget(btn_save)
        bottom.addWidget(btn_run)
        lay.addLayout(bottom)

    def _filtered_items(self) -> List[ParagraphAnalysisItem]:
        mode = self.filter_cb.currentData()
        kw = self.search_edit.text().strip().lower()
        res = []
        for it in self.items:
            if mode == "interesting" and it.role == "body" and it.para_idx not in self.overrides:
                continue
            if kw and kw not in it.text.lower() and kw not in it.reason.lower():
                continue
            res.append(it)
        return res

    def _populate_table(self) -> None:
        visible = self._filtered_items()
        self.table.setRowCount(len(visible))
        for row, it in enumerate(visible):
            idx_item = QTableWidgetItem(str(it.para_idx + 1))
            idx_item.setData(Qt.UserRole, it.para_idx)
            idx_item.setFlags(idx_item.flags() & ~Qt.ItemIsEditable)
            idx_item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, 0, idx_item)

            reason_item = QTableWidgetItem(it.reason)
            reason_item.setFlags(reason_item.flags() & ~Qt.ItemIsEditable)
            self.table.setItem(row, 1, reason_item)

            if it.editable:
                cb = QComboBox()
                for label, val in self.ROLE_OPTIONS:
                    cb.addItem(label, val)
                c_idx = cb.findData(it.role)
                if c_idx >= 0:
                    cb.setCurrentIndex(c_idx)
                cb.currentIndexChanged.connect(
                    lambda _i, p_idx=it.para_idx, combo=cb, r=row: self._on_role_changed(p_idx, combo.currentData(), r)
                )
                self.table.setCellWidget(row, 2, cb)
            else:
                ro = QTableWidgetItem(self.READONLY_LABELS.get(it.role, it.role))
                ro.setFlags(ro.flags() & ~Qt.ItemIsEditable)
                self.table.setItem(row, 2, ro)

            txt_item = QTableWidgetItem(it.text)
            txt_item.setFlags(txt_item.flags() & ~Qt.ItemIsEditable)
            self.table.setItem(row, 3, txt_item)

        self.status_lbl.setText(
            f"全文共 {len(self.items)} 段，当前显示 {len(visible)} 段，已手动微调 {len(self.overrides)} 处"
        )

    def _on_role_changed(self, para_idx: int, new_role: str, table_row: int) -> None:
        self.overrides[para_idx] = new_role
        for it in self.items:
            if it.para_idx == para_idx:
                it.role = new_role
                it.reason = "手动指定"
                break
        if table_row < self.table.rowCount():
            item = self.table.item(table_row, 1)
            if item is not None:
                item.setText("手动指定")
        self.status_lbl.setText(
            f"全文共 {len(self.items)} 段，当前显示 {self.table.rowCount()} 段，已手动微调 {len(self.overrides)} 处"
        )

    def add_heading_by_keyword(
        self, keyword: str, role: str, match_mode: str = "contains", save_to_rules: bool = False
    ) -> int:
        """按用户输入文字/关键词批量匹配文档段落并设为指定标题层级，返回命中段数。"""
        kw = keyword.strip()
        if not kw:
            return 0
        kw_low = kw.lower()
        matched = 0
        for it in self.items:
            if not it.editable:
                continue
            txt_low = it.text.strip().lower()
            hit = (
                (match_mode == "exact" and txt_low == kw_low)
                or (match_mode == "startswith" and txt_low.startswith(kw_low))
                or (match_mode == "contains" and kw_low in txt_low)
            )
            if hit:
                self.overrides[it.para_idx] = role
                matched += 1
        if save_to_rules and role in ("h1", "h2", "h3"):
            self.added_custom_keywords.append((int(role[1]), kw))
        if matched > 0:
            self.items = analyze_docx_structure(self.docx_path, self.config, paragraph_overrides=self.overrides)
            self._populate_table()
        return matched

    def _open_add_heading_dialog(self) -> None:
        dlg = AddHeadingDialog(self)
        if dlg.exec_() != QDialog.Accepted:
            return
        kw = dlg.kw_edit.text().strip()
        if not kw:
            return
        role = dlg.level_cb.currentData()
        mode = dlg.match_cb.currentData()
        save_rule = dlg.save_rule_chk.isChecked()
        cnt = self.add_heading_by_keyword(kw, role, match_mode=mode, save_to_rules=save_rule)
        if cnt == 0:
            QMessageBox.information(self, "未匹配到段落", f"文档中未找到匹配“{kw}”的段落，可切换“显示全部段落”查看原文。")
        else:
            self.status_lbl.setText(
                f"已匹配并添加 {cnt} 处标题（全文共 {len(self.items)} 段，已手动微调 {len(self.overrides)} 处）"
            )

    def _set_selected_as_body_start(self) -> None:
        row = self.table.currentRow()
        if row < 0:
            QMessageBox.information(self, "提示", "请先在表格中点击选中正文起始行。")
            return
        start_p_idx = int(self.table.item(row, 0).data(Qt.UserRole))
        for it in self.items:
            if not it.editable:
                continue
            if it.para_idx < start_p_idx:
                self.overrides[it.para_idx] = "skip"
            elif it.para_idx == start_p_idx and it.role == "skip":
                self.overrides[it.para_idx] = "h1"
            elif it.para_idx > start_p_idx and self.overrides.get(it.para_idx) == "skip":
                del self.overrides[it.para_idx]
        self.items = analyze_docx_structure(self.docx_path, self.config, paragraph_overrides=self.overrides)
        self._populate_table()

    def _reset_overrides(self) -> None:
        self.overrides.clear()
        self.items = analyze_docx_structure(self.docx_path, self.config, paragraph_overrides=None)
        self._populate_table()

    def _on_save_only(self) -> None:
        self.run_immediately = False
        self.accept()

    def _on_save_and_run(self) -> None:
        self.run_immediately = True
        self.accept()


class FormatWorker(QThread):
    """后台线程执行批量文档格式化，避免界面卡顿。"""

    log_signal = pyqtSignal(str, str)
    progress_signal = pyqtSignal(int, int)
    finished_signal = pyqtSignal(list)

    def __init__(
        self,
        files: List[Path],
        config: FormatConfig,
        output_dir: Optional[Path],
        file_overrides: Optional[Dict[str, Dict[int, str]]] = None,
    ):
        super().__init__()
        self.files = files
        self.config = config
        self.output_dir = output_dir
        self.file_overrides = file_overrides or {}

    def run(self) -> None:
        results: List[FileProcessResult] = []
        total = len(self.files)
        # 批量开始前统一规划输出路径，彻底防止覆盖待处理的其他原稿或跨目录重名文件
        output_plan = plan_batch_output_paths(self.files, self.config, output_dir=self.output_dir)
        for idx, path in enumerate(self.files, start=1):
            self.log_signal.emit("info", f"================ ({idx}/{total}) {path.name} ================")
            ov = self.file_overrides.get(str(path.resolve()))
            res = format_single_file(
                path,
                self.config,
                output_dir=self.output_dir,
                log=lambda lvl, msg: self.log_signal.emit(lvl, msg),
                paragraph_overrides=ov,
                explicit_output_path=output_plan[path],
            )
            results.append(res)
            self.progress_signal.emit(idx, total)
        self.finished_signal.emit(results)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Word 自动格式刷 v1.0（排版 · 图表编号 · 交叉引用 · MathType）")
        self.resize(1120, 760)
        self.presets_dir = _app_base_dir() / "presets"
        self.presets_dir.mkdir(parents=True, exist_ok=True)
        self.worker: Optional[FormatWorker] = None
        self.last_output_dir: Optional[Path] = None
        self.file_overrides: Dict[str, Dict[int, str]] = {}

        self._build_ui()
        self._load_preset_list()
        self._restore_last_preset()

    def _build_ui(self) -> None:
        root = QWidget()
        self.setCentralWidget(root)
        main_layout = QVBoxLayout(root)
        main_layout.setContentsMargins(12, 10, 12, 10)
        main_layout.setSpacing(10)

        # --- 顶部模板预设栏 ---
        preset_bar = QHBoxLayout()
        preset_bar.addWidget(QLabel("模板预设："))
        self.preset_cb = QComboBox()
        self.preset_cb.setMinimumWidth(260)
        self.preset_cb.currentIndexChanged.connect(self._on_preset_selected)
        preset_bar.addWidget(self.preset_cb)

        btn_update_preset = QPushButton("保存更新")
        btn_update_preset.setToolTip("直接将当前界面参数覆盖保存到选中的自定义预设")
        btn_update_preset.clicked.connect(self._update_current_preset)
        preset_bar.addWidget(btn_update_preset)

        btn_save_preset = QPushButton("另存为预设")
        btn_save_preset.clicked.connect(self._save_custom_preset)
        preset_bar.addWidget(btn_save_preset)

        btn_manage_preset = QPushButton("管理预设")
        manage_menu = QMenu(btn_manage_preset)
        manage_menu.addAction("重命名当前预设…", self._rename_custom_preset)
        manage_menu.addAction("删除当前预设", self._delete_custom_preset)
        manage_menu.addSeparator()
        manage_menu.addAction("导入预设 (.json)…", self._import_preset_json)
        manage_menu.addAction("导出当前预设 (.json)…", self._export_preset_json)
        btn_manage_preset.setMenu(manage_menu)
        preset_bar.addWidget(btn_manage_preset)

        btn_from_tpl = QPushButton("从模板读取格式…")
        btn_from_tpl.setToolTip("读取 .docx / .dotx 模板中的标题、正文、题注与表格字体段落格式")
        btn_from_tpl.clicked.connect(self._import_from_word_template)
        preset_bar.addWidget(btn_from_tpl)

        preset_bar.addStretch()
        main_layout.addLayout(preset_bar)

        # --- 中部左右分栏 ---
        splitter = QSplitter(Qt.Horizontal)

        # 左侧：文件列表 + 输出目录
        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)
        left_layout.setContentsMargins(0, 0, 0, 0)

        file_grp = QGroupBox("待处理 Word 文件（支持拖入 .docx / 文件夹）")
        fg_layout = QVBoxLayout(file_grp)
        self.file_list = DropFileListWidget()
        self.file_list.files_dropped.connect(self._add_file_paths)
        fg_layout.addWidget(self.file_list)

        fbtn_row = QHBoxLayout()
        btn_add = QPushButton("添加文件")
        btn_add.clicked.connect(self._browse_files)
        btn_rm = QPushButton("移除选中")
        btn_rm.clicked.connect(self._remove_selected_files)
        btn_clear = QPushButton("清空")
        btn_clear.clicked.connect(self.file_list.clear)
        fbtn_row.addWidget(btn_add)
        fbtn_row.addWidget(btn_rm)
        fbtn_row.addWidget(btn_clear)
        fg_layout.addLayout(fbtn_row)
        left_layout.addWidget(file_grp, stretch=1)

        out_grp = QGroupBox("输出设置（绝不覆盖原稿）")
        out_form = QFormLayout(out_grp)
        out_dir_row = QHBoxLayout()
        self.out_dir_edit = QLineEdit()
        self.out_dir_edit.setPlaceholderText("留空则保存在原文件同目录")
        btn_out_dir = QPushButton("浏览…")
        btn_out_dir.clicked.connect(self._browse_output_dir)
        out_dir_row.addWidget(self.out_dir_edit)
        out_dir_row.addWidget(btn_out_dir)
        out_form.addRow("输出目录：", out_dir_row)

        self.suffix_edit = QLineEdit("_已格式化")
        out_form.addRow("文件名后缀：", self.suffix_edit)
        left_layout.addWidget(out_grp)

        splitter.addWidget(left_panel)

        # 右侧：四类参数 Tabs
        self.tabs = QTabWidget()
        self.tabs.addTab(self._build_typography_tab(), "1. 字体与段落")
        self.tabs.addTab(self._build_fig_tbl_tab(), "2. 图表与三线表")
        self.tabs.addTab(self._build_numbering_tab(), "3. 自动编号与交叉引用")
        self.tabs.addTab(self._build_formula_tab(), "4. 公式与 MathType")
        splitter.addWidget(self.tabs)

        splitter.setStretchFactor(0, 4)
        splitter.setStretchFactor(1, 6)
        main_layout.addWidget(splitter, stretch=3)

        # --- 底部执行栏与日志区 ---
        action_row = QHBoxLayout()
        self.preview_btn = QPushButton("识别预览与微调")
        self.preview_btn.clicked.connect(self._open_preview_dialog)
        action_row.addWidget(self.preview_btn)

        self.run_btn = QPushButton("开始一键刷格式")
        self.run_btn.setObjectName("PrimaryBtn")
        self.run_btn.clicked.connect(self._start_processing)
        action_row.addWidget(self.run_btn)

        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        action_row.addWidget(self.progress_bar, stretch=1)

        self.open_out_btn = QPushButton("打开输出目录")
        self.open_out_btn.clicked.connect(self._open_output_dir)
        action_row.addWidget(self.open_out_btn)
        main_layout.addLayout(action_row)

        log_grp = QGroupBox("运行日志与告警明细")
        lg_layout = QVBoxLayout(log_grp)
        self.log_view = QTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setFont(QFont("Consolas", 9))
        self.log_view.setMaximumHeight(180)
        lg_layout.addWidget(self.log_view)
        main_layout.addWidget(log_grp, stretch=1)

    def _build_typography_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)

        top_row = QHBoxLayout()
        self.apply_typo_chk = QCheckBox("启用字体与段落排版")
        self.detect_heading_chk = QCheckBox("自动识别纯文本编号标题（如 1. / 1.1 / 第一章）并设为标题样式")
        top_row.addWidget(self.apply_typo_chk)
        top_row.addWidget(self.detect_heading_chk)
        top_row.addStretch()
        lay.addLayout(top_row)

        detect_row = QHBoxLayout()
        self.detect_visual_chk = QCheckBox("视觉特征识别无编号标题（大字号 / 整行加粗短行）")
        self.detect_numpr_chk = QCheckBox("识别 Word 自动编号/多级列表短行（numPr）")
        detect_row.addWidget(self.detect_visual_chk)
        detect_row.addWidget(self.detect_numpr_chk)
        detect_row.addStretch()
        lay.addLayout(detect_row)

        self.skip_cover_toc_chk = QCheckBox(
            "保护封面与目录：自动跳过目录及首个正文一级标题前的封面内容（不修改其字体、表格与图片格式）"
        )
        lay.addWidget(self.skip_cover_toc_chk)

        self.style_subtabs = QTabWidget()
        self.h1_editor = StyleEditorWidget()
        self.h2_editor = StyleEditorWidget()
        self.h3_editor = StyleEditorWidget()
        self.body_editor = StyleEditorWidget()
        self.caption_editor = StyleEditorWidget()

        self.style_subtabs.addTab(self.h1_editor, "一级标题")
        self.style_subtabs.addTab(self.h2_editor, "二级标题")
        self.style_subtabs.addTab(self.h3_editor, "三级标题")
        self.style_subtabs.addTab(self.body_editor, "正文")
        self.style_subtabs.addTab(self.caption_editor, "图表题注")
        self.style_subtabs.addTab(self._build_custom_heading_rules_tab(), "自定义标题规则")
        lay.addWidget(self.style_subtabs)
        return w

    def _build_custom_heading_rules_tab(self) -> QWidget:
        w = QWidget()
        form = QFormLayout(w)
        form.setVerticalSpacing(10)

        self.custom_h1_edit = QLineEdit()
        self.custom_h1_edit.setPlaceholderText("逗号分隔，如：摘要, 引言, 结论, 参考文献, 致谢")
        form.addRow("一级标题关键词/前缀：", self.custom_h1_edit)

        self.custom_h2_edit = QLineEdit()
        self.custom_h2_edit.setPlaceholderText("逗号分隔，如：第1节, （1）, 1）")
        form.addRow("二级标题关键词/前缀：", self.custom_h2_edit)

        self.custom_h3_edit = QLineEdit()
        self.custom_h3_edit.setPlaceholderText("逗号分隔，如：①, (a)")
        form.addRow("三级标题关键词/前缀：", self.custom_h3_edit)

        self.custom_regex_edit = QTextEdit()
        self.custom_regex_edit.setMaximumHeight(90)
        self.custom_regex_edit.setPlaceholderText(
            "可选高级正则（每行一条），格式为“级别:正则”，例如：\n2:^（\\d+）\\s*\\S+\n3:^\\d+）\\s*\\S+"
        )
        form.addRow("自定义正则（可选）：", self.custom_regex_edit)
        return w

    def _build_fig_tbl_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)

        fig_grp = QGroupBox("图片排版")
        fg = QVBoxLayout(fig_grp)
        self.center_fig_chk = QCheckBox("图片所在段落自动居中，并彻底清除首行缩进与左缩进")
        fg.addWidget(self.center_fig_chk)
        lay.addWidget(fig_grp)

        tbl_grp = QGroupBox("表格排版")
        tg = QVBoxLayout(tbl_grp)
        self.center_tbl_chk = QCheckBox("表格整体居中显示，并清除表内所有单元格的首行缩进")
        self.three_line_chk = QCheckBox("一键转为学术三线表（顶底 1.5pt、表头 0.75pt、无竖线与底纹，表头加粗）")
        self.fmt_tbl_font_chk = QCheckBox("统一表格内文字字体、字号与行距")
        tg.addWidget(self.center_tbl_chk)
        tg.addWidget(self.three_line_chk)
        tg.addWidget(self.fmt_tbl_font_chk)

        self.table_text_editor = StyleEditorWidget()
        tg.addWidget(self.table_text_editor)
        lay.addWidget(tbl_grp)
        lay.addStretch()
        return w

    def _build_numbering_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)

        cap_grp = QGroupBox("图表题注自动编号（Word 原生 SEQ 域）")
        cg = QVBoxLayout(cap_grp)
        self.auto_num_cap_chk = QCheckBox("识别已有手打题注（如“图1 xxx”“表 2-1 xxx”）并转为 Word 自动编号域")
        cg.addWidget(self.auto_num_cap_chk)

        mode_row = QHBoxLayout()
        mode_row.addWidget(QLabel("编号规则："))
        self.num_mode_cb = QComboBox()
        self.num_mode_cb.addItem("通篇连续编号（图 1、表 1）", "continuous")
        self.num_mode_cb.addItem("按章自动编号（图 1-1、表 2-1，依赖一级标题）", "chapter")
        mode_row.addWidget(self.num_mode_cb)

        mode_row.addWidget(QLabel("分隔符："))
        self.cap_sep_cb = QComboBox()
        self.cap_sep_cb.addItem("空格（图 1）", " ")
        self.cap_sep_cb.addItem("无空格（图1）", "")
        mode_row.addWidget(self.cap_sep_cb)
        mode_row.addStretch()
        cg.addLayout(mode_row)

        self.add_missing_cap_chk = QCheckBox("为没有题注的图片/表格自动补占位题注（谨慎开启，可能给装饰图编号）")
        cg.addWidget(self.add_missing_cap_chk)
        lay.addWidget(cap_grp)

        ref_grp = QGroupBox("正文图表交叉引用处理")
        rg = QVBoxLayout(ref_grp)
        self.enable_xref_chk = QCheckBox("启用正文图表交叉引用替换（扫描“如图1”“见表2-1”等）")
        rg.addWidget(self.enable_xref_chk)

        self.xref_btn_group = QButtonGroup(self)
        self.rb_exact = QRadioButton("精确 Word 动态交叉引用（REF 域）：按原编号精确映射，找不到对应题注时跳过并在日志高亮告警")
        self.rb_relative = QRadioButton("统一改为相对位置表述（见上图 / 见下图、见上表 / 见下表）：适合编号混乱的草稿报告")
        self.rb_hybrid = QRadioButton("混合容错模式：优先转为动态 REF 域，未匹配到的引用自动降级替换为“见上图 / 见下图”")
        self.xref_btn_group.addButton(self.rb_exact)
        self.xref_btn_group.addButton(self.rb_relative)
        self.xref_btn_group.addButton(self.rb_hybrid)

        rg.addWidget(self.rb_exact)
        rg.addWidget(self.rb_relative)
        rg.addWidget(self.rb_hybrid)
        lay.addWidget(ref_grp)
        lay.addStretch()
        return w

    def _build_formula_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)

        mt_grp = QGroupBox("公式转 MathType（调用本机 Word + MathType 插件静默转换）")
        mg = QVBoxLayout(mt_grp)
        self.conv_mt_chk = QCheckBox("启用公式批量转为 MathType 对象")
        self.conv_omml_chk = QCheckBox("转换 Word 原生公式（OMML，如通过 Word 插入的公式）")
        self.conv_latex_chk = QCheckBox("转换 LaTeX 文本公式（支持行内 $...$ 与独立 $$...$$ / \\[...\\]）")
        self.conv_plain_eq_chk = QCheckBox("识别并转换纯文本公式（含独立公式及正文行内如 T_k(·)、A_norm=...）")
        self.fix_base_chk = QCheckBox("保护公式段落行距（防止固定行距裁切分式/积分公式）")
        mg.addWidget(self.conv_mt_chk)
        mg.addWidget(self.conv_omml_chk)
        mg.addWidget(self.conv_latex_chk)
        mg.addWidget(self.conv_plain_eq_chk)
        mg.addWidget(self.fix_base_chk)
        lay.addWidget(mt_grp)

        eq_grp = QGroupBox("独立公式自动编号与交叉引用")
        eg = QVBoxLayout(eq_grp)
        self.auto_num_eq_chk = QCheckBox("独立公式自动居中显示，并添加右对齐自动编号（跟随编号规则：(1) 或 (1-1)）")
        self.eq_xref_chk = QCheckBox("正文中的公式引用（如“式(1)”“公式(2-1)”）自动转为 Word 动态交叉引用域")
        eg.addWidget(self.auto_num_eq_chk)
        eg.addWidget(self.eq_xref_chk)
        lay.addWidget(eq_grp)

        word_grp = QGroupBox("Word 域更新")
        wg = QVBoxLayout(word_grp)
        self.update_fields_chk = QCheckBox("处理末尾自动调用 Word 全篇刷新所有域（确保编号与交叉引用打开即生效）")
        wg.addWidget(self.update_fields_chk)
        lay.addWidget(word_grp)
        lay.addStretch()
        return w

    # --- 预设管理 ---
    def _state_file(self) -> Path:
        return self.presets_dir / "_state.json"

    def _save_last_preset_key(self, key: str) -> None:
        try:
            self.presets_dir.mkdir(parents=True, exist_ok=True)
            self._state_file().write_text(
                json.dumps({"last_preset_key": key}, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except Exception:
            pass

    def _load_last_preset_key(self) -> Optional[str]:
        sf = self._state_file()
        if not sf.exists():
            return None
        try:
            data = json.loads(sf.read_text(encoding="utf-8"))
            val = data.get("last_preset_key")
            return str(val) if val else None
        except Exception:
            return None

    def _restore_last_preset(self) -> None:
        last_key = self._load_last_preset_key()
        if last_key and last_key in self._presets_cache:
            idx = self.preset_cb.findData(last_key)
            if idx >= 0:
                self.preset_cb.blockSignals(True)
                self.preset_cb.setCurrentIndex(idx)
                self.preset_cb.blockSignals(False)
                self._apply_config_to_ui(self._presets_cache[last_key])
                return
        if self.preset_cb.count() > 0:
            first_key = self.preset_cb.itemData(0)
            if first_key in self._presets_cache:
                self._apply_config_to_ui(self._presets_cache[first_key])
                return
        self._apply_config_to_ui(FormatConfig())

    def _load_preset_list(self) -> None:
        self.preset_cb.blockSignals(True)
        self.preset_cb.clear()
        self._presets_cache: Dict[str, FormatConfig] = {}

        for name, cfg in get_builtin_presets().items():
            self._presets_cache[name] = cfg
            self.preset_cb.addItem(f"[内置] {name}", name)

        for p in sorted(self.presets_dir.glob("*.json")):
            if p.name.startswith("_"):
                continue
            try:
                cfg = FormatConfig.load_preset(p)
                key = f"custom::{p.stem}"
                self._presets_cache[key] = cfg
                self.preset_cb.addItem(f"[自定义] {p.stem}", key)
            except Exception:
                pass
        self.preset_cb.blockSignals(False)

    def _on_preset_selected(self, idx: int) -> None:
        key = self.preset_cb.itemData(idx)
        if key in self._presets_cache:
            self._apply_config_to_ui(self._presets_cache[key])
            self._save_last_preset_key(str(key))
            self._append_log("info", f"已加载模板预设：{self.preset_cb.currentText()}")

    def _update_current_preset(self) -> None:
        key = self.preset_cb.currentData()
        if not key or not str(key).startswith("custom::"):
            self._save_custom_preset()
            return
        stem = str(key).split("custom::", 1)[1]
        cfg = self._collect_config_from_ui()
        target = self.presets_dir / f"{stem}.json"
        cfg.save_preset(target)
        self._presets_cache[str(key)] = cfg
        self._save_last_preset_key(str(key))
        self._append_log("ok", f"已更新自定义预设：{stem}")

    def _save_custom_preset(self) -> None:
        name, ok = QInputDialog.getText(self, "另存为预设", "请输入预设名称（例如：某某大学硕士论文）：")
        name = name.strip()
        if not ok or not name:
            return
        safe_name = name.lstrip("_") or name
        cfg = self._collect_config_from_ui()
        target = self.presets_dir / f"{safe_name}.json"
        cfg.save_preset(target)
        self._load_preset_list()
        key = f"custom::{safe_name}"
        idx = self.preset_cb.findData(key)
        if idx >= 0:
            self.preset_cb.blockSignals(True)
            self.preset_cb.setCurrentIndex(idx)
            self.preset_cb.blockSignals(False)
        self._save_last_preset_key(key)
        self._append_log("ok", f"已保存自定义预设：{target.name}")

    def _rename_custom_preset(self) -> None:
        key = self.preset_cb.currentData()
        if not key or not str(key).startswith("custom::"):
            QMessageBox.information(self, "提示", "内置预设不可重命名，请选择一个自定义预设。")
            return
        old_stem = str(key).split("custom::", 1)[1]
        new_name, ok = QInputDialog.getText(self, "重命名预设", "请输入新的预设名称：", text=old_stem)
        new_name = new_name.strip().lstrip("_")
        if not ok or not new_name or new_name == old_stem:
            return
        old_path = self.presets_dir / f"{old_stem}.json"
        new_path = self.presets_dir / f"{new_name}.json"
        if new_path.exists():
            QMessageBox.warning(self, "重命名失败", f"预设“{new_name}”已存在，请换一个名称。")
            return
        if old_path.exists():
            old_path.rename(new_path)
        self._load_preset_list()
        new_key = f"custom::{new_name}"
        idx = self.preset_cb.findData(new_key)
        if idx >= 0:
            self.preset_cb.blockSignals(True)
            self.preset_cb.setCurrentIndex(idx)
            self.preset_cb.blockSignals(False)
        self._save_last_preset_key(new_key)
        self._append_log("ok", f"已将预设“{old_stem}”重命名为“{new_name}”。")

    def _delete_custom_preset(self) -> None:
        key = self.preset_cb.currentData()
        if not key or not str(key).startswith("custom::"):
            QMessageBox.information(self, "提示", "内置预设不可删除，请选择一个自定义预设。")
            return
        stem = str(key).split("custom::", 1)[1]
        target = self.presets_dir / f"{stem}.json"
        if target.exists():
            target.unlink()
        self._load_preset_list()
        if self.preset_cb.count() > 0:
            self._save_last_preset_key(str(self.preset_cb.itemData(0)))
        self._append_log("info", f"已删除自定义预设：{stem}")

    def _import_preset_json(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(self, "导入预设文件", "", "预设文件 (*.json)")
        if not file_path:
            return
        src = Path(file_path)
        try:
            cfg = FormatConfig.load_preset(src)
        except Exception as exc:
            QMessageBox.critical(self, "导入失败", f"无法解析预设 JSON：{exc}")
            return
        stem = src.stem.lstrip("_") or "导入预设"
        target = self.presets_dir / f"{stem}.json"
        cfg.save_preset(target)
        self._load_preset_list()
        key = f"custom::{stem}"
        idx = self.preset_cb.findData(key)
        if idx >= 0:
            self.preset_cb.setCurrentIndex(idx)
        self._apply_config_to_ui(cfg)
        self._save_last_preset_key(key)
        self._append_log("ok", f"已导入并应用预设：{stem}")

    def _export_preset_json(self) -> None:
        default_name = "自定义格式预设.json"
        key = self.preset_cb.currentData()
        if key and str(key).startswith("custom::"):
            default_name = f"{str(key).split('custom::', 1)[1]}.json"
        file_path, _ = QFileDialog.getSaveFileName(self, "导出当前预设", default_name, "预设文件 (*.json)")
        if not file_path:
            return
        cfg = self._collect_config_from_ui()
        try:
            cfg.save_preset(Path(file_path))
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", f"保存文件失败：{exc}")
            return
        self._append_log("ok", f"已导出当前预设至：{file_path}")

    def apply_styles_from_template_file(self, template_path: Path) -> int:
        """从 .docx / .dotx 模板提取六类字体段落样式并直接应用到界面，返回成功提取的项数。"""
        cur_cfg = self._collect_config_from_ui()
        res = extract_styles_from_template(template_path, base_config=cur_cfg)
        editor_map = {
            "heading1": self.h1_editor,
            "heading2": self.h2_editor,
            "heading3": self.h3_editor,
            "body": self.body_editor,
            "caption": self.caption_editor,
            "table_text": self.table_text_editor,
        }
        for role, st in res.styles.items():
            if role in editor_map:
                editor_map[role].load_style(st)
        for line in res.summary_lines():
            self._append_log("ok" if line.startswith("已从模板") else "info", line)
        return len(res.styles)

    def _import_from_word_template(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "选择参考 Word 模板或已排版文档",
            "",
            "Word 文档或模板 (*.docx *.dotx)",
        )
        if not file_path:
            return
        try:
            count = self.apply_styles_from_template_file(Path(file_path))
        except Exception as exc:
            QMessageBox.critical(self, "读取模板失败", f"无法解析模板文件：{exc}")
            return
        if count == 0:
            self._append_log("warn", "模板中未提取到可用的字体或段落样式，已保持当前界面设置。")
        else:
            self._append_log("info", "提示：如需长期复用本次读取的格式，可点击顶部“另存为预设”。")

    @staticmethod
    def _parse_keywords(text: str) -> List[str]:
        parts = [p.strip() for p in text.replace("，", ",").replace("；", ",").replace(";", ",").split(",")]
        return [p for p in parts if p]

    # --- UI <-> Config 双向绑定 ---
    def _apply_config_to_ui(self, cfg: FormatConfig) -> None:
        self.skip_cover_toc_chk.setChecked(cfg.skip_cover_and_toc)
        self.apply_typo_chk.setChecked(cfg.apply_typography)
        self.detect_heading_chk.setChecked(cfg.detect_headings_by_regex)
        self.detect_visual_chk.setChecked(cfg.detect_headings_by_visual)
        self.detect_numpr_chk.setChecked(cfg.detect_headings_by_numpr)
        self.custom_h1_edit.setText(", ".join(cfg.custom_h1_keywords))
        self.custom_h2_edit.setText(", ".join(cfg.custom_h2_keywords))
        self.custom_h3_edit.setText(", ".join(cfg.custom_h3_keywords))
        self.custom_regex_edit.setPlainText(cfg.custom_heading_regex)
        self.h1_editor.load_style(cfg.heading1)
        self.h2_editor.load_style(cfg.heading2)
        self.h3_editor.load_style(cfg.heading3)
        self.body_editor.load_style(cfg.body)
        self.caption_editor.load_style(cfg.caption)

        self.center_fig_chk.setChecked(cfg.center_figures)
        self.center_tbl_chk.setChecked(cfg.center_tables)
        self.three_line_chk.setChecked(cfg.three_line_table)
        self.fmt_tbl_font_chk.setChecked(cfg.format_table_font)
        self.table_text_editor.load_style(cfg.table_text)

        self.auto_num_cap_chk.setChecked(cfg.auto_number_captions)
        idx = self.num_mode_cb.findData(cfg.numbering_mode)
        if idx >= 0:
            self.num_mode_cb.setCurrentIndex(idx)
        sidx = self.cap_sep_cb.findData(cfg.caption_separator)
        if sidx >= 0:
            self.cap_sep_cb.setCurrentIndex(sidx)
        self.add_missing_cap_chk.setChecked(cfg.add_missing_captions)

        self.enable_xref_chk.setChecked(cfg.enable_cross_ref)
        if cfg.cross_ref_mode == "relative_pos":
            self.rb_relative.setChecked(True)
        elif cfg.cross_ref_mode == "hybrid_fallback":
            self.rb_hybrid.setChecked(True)
        else:
            self.rb_exact.setChecked(True)

        self.conv_mt_chk.setChecked(cfg.convert_to_mathtype)
        self.conv_omml_chk.setChecked(cfg.convert_omml_equations)
        self.conv_latex_chk.setChecked(cfg.convert_latex_equations)
        self.conv_plain_eq_chk.setChecked(cfg.convert_plain_text_equations)
        self.fix_base_chk.setChecked(cfg.fix_equation_baseline)
        self.auto_num_eq_chk.setChecked(cfg.auto_number_equations)
        self.eq_xref_chk.setChecked(cfg.enable_equation_cross_ref)
        self.update_fields_chk.setChecked(cfg.update_fields_via_word)
        self.suffix_edit.setText(cfg.output_suffix)

    def _collect_config_from_ui(self) -> FormatConfig:
        if self.rb_relative.isChecked():
            xref_mode = "relative_pos"
        elif self.rb_hybrid.isChecked():
            xref_mode = "hybrid_fallback"
        else:
            xref_mode = "exact_ref"

        return FormatConfig(
            skip_cover_and_toc=self.skip_cover_toc_chk.isChecked(),
            detect_headings_by_regex=self.detect_heading_chk.isChecked(),
            detect_headings_by_visual=self.detect_visual_chk.isChecked(),
            detect_headings_by_numpr=self.detect_numpr_chk.isChecked(),
            custom_h1_keywords=self._parse_keywords(self.custom_h1_edit.text()),
            custom_h2_keywords=self._parse_keywords(self.custom_h2_edit.text()),
            custom_h3_keywords=self._parse_keywords(self.custom_h3_edit.text()),
            custom_heading_regex=self.custom_regex_edit.toPlainText().strip(),
            apply_typography=self.apply_typo_chk.isChecked(),
            heading1=self.h1_editor.dump_style(),
            heading2=self.h2_editor.dump_style(),
            heading3=self.h3_editor.dump_style(),
            body=self.body_editor.dump_style(),
            caption=self.caption_editor.dump_style(),
            center_figures=self.center_fig_chk.isChecked(),
            center_tables=self.center_tbl_chk.isChecked(),
            format_table_font=self.fmt_tbl_font_chk.isChecked(),
            table_text=self.table_text_editor.dump_style(),
            three_line_table=self.three_line_chk.isChecked(),
            auto_number_captions=self.auto_num_cap_chk.isChecked(),
            numbering_mode=self.num_mode_cb.currentData(),
            caption_separator=self.cap_sep_cb.currentData(),
            add_missing_captions=self.add_missing_cap_chk.isChecked(),
            enable_cross_ref=self.enable_xref_chk.isChecked(),
            cross_ref_mode=xref_mode,
            convert_to_mathtype=self.conv_mt_chk.isChecked(),
            convert_omml_equations=self.conv_omml_chk.isChecked(),
            convert_latex_equations=self.conv_latex_chk.isChecked(),
            convert_plain_text_equations=self.conv_plain_eq_chk.isChecked(),
            fix_equation_baseline=self.fix_base_chk.isChecked(),
            auto_number_equations=self.auto_num_eq_chk.isChecked(),
            enable_equation_cross_ref=self.eq_xref_chk.isChecked(),
            update_fields_via_word=self.update_fields_chk.isChecked(),
            output_suffix=self.suffix_edit.text().strip() or "_已格式化",
        )

    # --- 文件列表操作 ---
    def _browse_files(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(self, "选择 Word 文档", "", "Word 文档 (*.docx)")
        self._add_file_paths([Path(f) for f in files])

    def _add_file_paths(self, paths: List[Path]) -> None:
        existing = {self.file_list.item(i).data(Qt.UserRole) for i in range(self.file_list.count())}
        added = 0
        for p in paths:
            s = str(p.resolve())
            if s not in existing:
                item = QListWidgetItem(f"{p.name}   ({p.parent})")
                item.setData(Qt.UserRole, s)
                self.file_list.addItem(item)
                existing.add(s)
                added += 1
        if added:
            self._append_log("info", f"已添加 {added} 个待处理文件。")

    def _remove_selected_files(self) -> None:
        for item in self.file_list.selectedItems():
            self.file_list.takeItem(self.file_list.row(item))

    def _browse_output_dir(self) -> None:
        d = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if d:
            self.out_dir_edit.setText(d)

    def _open_output_dir(self) -> None:
        target = self.out_dir_edit.text().strip()
        if target and Path(target).exists():
            os.startfile(target)
        elif self.last_output_dir and self.last_output_dir.exists():
            os.startfile(str(self.last_output_dir))
        else:
            QMessageBox.information(self, "提示", "暂无可打开的输出目录，请先运行一次或指定输出目录。")

    # --- 执行与日志 ---
    def _append_log(self, level: str, msg: str) -> None:
        color_map = {
            "info": "#1f2937",
            "warn": "#b45309",
            "error": "#dc2626",
            "ok": "#15803d",
        }
        color = color_map.get(level, "#1f2937")
        self.log_view.setTextColor(QColor(color))
        self.log_view.append(msg)
        self.log_view.moveCursor(QTextCursor.End)

    def _open_preview_dialog(self) -> None:
        if self.file_list.count() == 0:
            QMessageBox.warning(self, "提示", "请先拖入或添加一个 .docx 文件再预览识别结果。")
            return
        selected = self.file_list.selectedItems()
        item = selected[0] if selected else self.file_list.item(0)
        file_key = item.data(Qt.UserRole)
        docx_path = Path(file_key)
        cfg = self._collect_config_from_ui()

        try:
            dlg = PreviewDialog(docx_path, cfg, existing_overrides=self.file_overrides.get(file_key), parent=self)
        except Exception as exc:
            QMessageBox.critical(self, "读取失败", f"无法解析文档：{exc}")
            return

        if dlg.exec_() == QDialog.Accepted:
            # 将弹窗中勾选“加入自定义规则库”的新关键词合并回主界面
            if dlg.added_custom_keywords:
                edits = {1: self.custom_h1_edit, 2: self.custom_h2_edit, 3: self.custom_h3_edit}
                for lvl, kw in dlg.added_custom_keywords:
                    cur = self._parse_keywords(edits[lvl].text())
                    if kw not in cur:
                        cur.append(kw)
                        edits[lvl].setText(", ".join(cur))
                self._append_log("info", f"已将 {len(dlg.added_custom_keywords)} 条自定义标题词加入规则库。")

            if dlg.overrides:
                self.file_overrides[file_key] = dict(dlg.overrides)
                self._append_log("info", f"已为 {docx_path.name} 保存 {len(dlg.overrides)} 处手动段落分类微调。")
            else:
                self.file_overrides.pop(file_key, None)
                self._append_log("info", f"已清除 {docx_path.name} 的手动微调标记。")
            if dlg.run_immediately:
                self._start_processing()

    def _start_processing(self) -> None:
        if self.file_list.count() == 0:
            QMessageBox.warning(self, "提示", "请先拖入或添加至少一个 .docx 文件。")
            return

        files = [Path(self.file_list.item(i).data(Qt.UserRole)) for i in range(self.file_list.count())]
        out_text = self.out_dir_edit.text().strip()
        out_dir = Path(out_text) if out_text else None
        cfg = self._collect_config_from_ui()

        self.log_view.clear()
        self.progress_bar.setMaximum(len(files))
        self.progress_bar.setValue(0)
        self.run_btn.setEnabled(False)
        self.run_btn.setText("正在处理中…")

        self.worker = FormatWorker(files, cfg, out_dir, file_overrides=self.file_overrides)
        self.worker.log_signal.connect(self._append_log)
        self.worker.progress_signal.connect(lambda cur, tot: self.progress_bar.setValue(cur))
        self.worker.finished_signal.connect(self._on_finished)
        self.worker.start()

    def _on_finished(self, results: List[FileProcessResult]) -> None:
        self.run_btn.setEnabled(True)
        self.run_btn.setText("开始一键刷格式")

        ok_cnt = sum(1 for r in results if r.success)
        warn_cnt = sum(len(r.warnings) for r in results)
        if results and results[-1].output_path.parent.exists():
            self.last_output_dir = results[-1].output_path.parent

        self._append_log(
            "ok" if ok_cnt == len(results) else "warn",
            f"\n全部任务结束：成功 {ok_cnt}/{len(results)} 个文件，共 {warn_cnt} 条告警。",
        )
        QMessageBox.information(
            self,
            "处理完成",
            f"已完成 {ok_cnt}/{len(results)} 个文档的格式刷处理。\n告警数：{warn_cnt}（详情见下方日志）。",
        )


def run_gui() -> int:
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    app.setStyleSheet(APP_QSS)
    win = MainWindow()
    win.show()
    return app.exec_()
