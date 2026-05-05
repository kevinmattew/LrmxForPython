# LrmxForPython/ui/sequoia_window.py (优化版)
import sys
import os
import base64
import tempfile
import re
from datetime import datetime
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFrame, QSplitter, QScrollArea,
    QGroupBox, QFormLayout, QGridLayout, QLineEdit, QTextEdit,
    QTableWidget, QTableWidgetItem, QHeaderView, QSizePolicy, QSpacerItem,
    QFileDialog, QMessageBox, QListWidget, QListWidgetItem, QComboBox,
    QDialog, QDialogButtonBox, QTabWidget, QMenuBar, QToolBar, QStatusBar,
    QInputDialog, QCheckBox, QDateEdit, QRadioButton, QButtonGroup
)
from PySide6.QtGui import QIcon, QPixmap, QFont, QFontMetrics, QDesktopServices, QAction, QKeySequence
from typing import List, Optional
from PySide6.QtCore import Qt, QSize, Signal, QThread, QDate

from core.lrmx_parser import parse_lrmx
from core.lrmx_writer import write_lrmx, create_empty_ganbu
from core.word_writer_docx import create_word_doc_docx
from core.excel_writer import create_excel_export
from models.ganbu import GanBu
from models.jianli import JianLi
from models.jiatingchengyuan import JiaTingChengYuan
from ui.main_window import scan_directory
from utils.tools import calculate_age, get_date_from_id, is_start_with_number

# 优化的样式表
OPTIMIZED_STYLE_SHEET = """
QWidget {
    font-family: "Microsoft YaHei", "PingFang SC", "Helvetica Neue", Arial, sans-serif;
    font-size: 13px;
    background-color: #F0F2F5;
    color: #333333;
}
QMainWindow { background-color: #E5E7EB; }

/* 菜单栏 */
QMenuBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #D1D5DB;
}
QMenuBar::item {
    padding: 8px 16px;
    background-color: transparent;
    border-radius: 4px;
    margin: 2px;
}
QMenuBar::item:selected {
    background-color: #2563EB;
    color: white;
}
QMenu {
    background-color: #FFFFFF;
    border: 1px solid #D1D5DB;
    border-radius: 6px;
    padding: 4px;
}
QMenu::item {
    padding: 8px 24px;
    border-radius: 4px;
}
QMenu::item:selected {
    background-color: #2563EB;
    color: white;
}

/* 工具栏 */
QToolBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #D1D5DB;
    spacing: 4px;
    padding: 4px;
}
QToolBar QToolButton {
    background-color: transparent;
    border: none;
    padding: 8px 12px;
    border-radius: 6px;
}
QToolBar QToolButton:hover {
    background-color: #E5E7EB;
}

/* 分组框 */
QGroupBox {
    background-color: #FFFFFF;
    border: 1px solid #E5E7EB;
    border-radius: 8px;
    margin-top: 16px;
    padding-top: 20px;
    font-weight: 600;
    color: #1F2937;
}
QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    padding: 4px 12px;
}

/* 输入框 */
QLineEdit, QTextEdit, QPlainTextEdit, QComboBox {
    border: 1px solid #D1D5DB;
    border-radius: 6px;
    padding: 8px 10px;
    background-color: #FFFFFF;
    selection-background-color: #2563EB;
    selection-color: white;
}
QLineEdit:focus, QTextEdit:focus, QPlainTextEdit:focus, QComboBox:focus {
    border: 1px solid #2563EB;
}
QLineEdit:hover, QTextEdit:hover, QPlainTextEdit:hover, QComboBox:hover {
    border: 1px solid #9CA3AF;
}
QComboBox {
    padding: 6px 10px;
}
QComboBox::drop-down {
    border: none;
    width: 24px;
}
QComboBox::down-arrow {
    image: none;
    border-left: 5px solid transparent;
    border-right: 5px solid transparent;
    border-top: 5px solid #6B7280;
    width: 0;
    height: 0;
}

/* 按钮 */
QPushButton {
    background-color: #F3F4F6;
    border: 1px solid #D1D5DB;
    border-radius: 6px;
    padding: 8px 18px;
    font-size: 13px;
}
QPushButton:hover {
    background-color: #E5E7EB;
    border-color: #9CA3AF;
}
QPushButton:pressed {
    background-color: #D1D5DB;
}
QPushButton#primaryBtn {
    background-color: #2563EB;
    color: white;
    border: none;
}
QPushButton#primaryBtn:hover {
    background-color: #1D4ED8;
}

/* 表格 */
QTableWidget {
    background-color: #FFFFFF;
    border: 1px solid #E5E7EB;
    border-radius: 8px;
    gridline-color: #F3F4F6;
}
QHeaderView::section {
    background-color: #F9FAFB;
    padding: 10px;
    border: none;
    border-bottom: 1px solid #E5E7EB;
    border-right: 1px solid #E5E7EB;
    font-weight: 600;
    color: #374151;
}
QTableWidget::item {
    padding: 8px;
}
QTableWidget::item:selected {
    background-color: #2563EB;
    color: white;
}
QTableWidget::item:hover {
    background-color: #F3F4F6;
}

/* 列表 */
QListWidget {
    border: 1px solid #E5E7EB;
    border-radius: 8px;
    background-color: #FFFFFF;
}
QListWidget::item {
    padding: 10px 14px;
    border-bottom: 1px solid #F3F4F6;
}
QListWidget::item:selected {
    background-color: #2563EB;
    color: white;
}
QListWidget::item:hover {
    background-color: #F3F4F6;
}

/* 状态栏 */
QStatusBar {
    background-color: #FFFFFF;
    border-top: 1px solid #E5E7EB;
}

/* 滚动条 */
QScrollBar:vertical {
    background-color: #F3F4F6;
    width: 14px;
    border-radius: 7px;
}
QScrollBar::handle:vertical {
    background-color: #9CA3AF;
    min-height: 30px;
    border-radius: 7px;
    margin: 3px;
}
QScrollBar::handle:vertical:hover {
    background-color: #6B7280;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}
"""


class JianLiEditDialog(QDialog):
    def __init__(self, parent=None, jianli=None):
        super().__init__(parent)
        self.setWindowTitle("编辑简历条目")
        self.setMinimumWidth(450)
        self.setMaximumWidth(600)
        self.jianli = jianli if jianli else JianLi()
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        
        form = QFormLayout()
        
        self.start_edit = QLineEdit(self.jianli.KaiShiNianYue)
        self.start_edit.setPlaceholderText("例如: 2015.07 或 2015-07")
        form.addRow("开始年月:", self.start_edit)
        
        self.end_edit = QLineEdit(self.jianli.JieSuNianYue)
        self.end_edit.setPlaceholderText("例如: 2020.03 或 至今")
        form.addRow("结束年月:", self.end_edit)
        
        self.content_edit = QTextEdit()
        self.content_edit.setPlainText(self.jianli.JingLi)
        self.content_edit.setPlaceholderText("请输入经历描述...")
        self.content_edit.setMaximumHeight(120)
        form.addRow("经历:", self.content_edit)
        
        layout.addLayout(form)
        
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        
    def get_jianli(self):
        jl = JianLi()
        jl.KaiShiNianYue = self.start_edit.text().strip()
        jl.JieSuNianYue = self.end_edit.text().strip()
        jl.JingLi = self.content_edit.toPlainText().strip()
        return jl


class JiaTingEditDialog(QDialog):
    def __init__(self, parent=None, jtcy=None, calc_date=None):
        super().__init__(parent)
        self.setWindowTitle("编辑家庭成员")
        self.setMinimumWidth(480)
        self.setMaximumWidth(600)
        self.jtcy = jtcy if jtcy else JiaTingChengYuan()
        self.calc_date = calc_date
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        
        form = QFormLayout()
        
        # 称谓
        self.chengwei_combo = QComboBox()
        self.chengwei_combo.setEditable(True)
        common_relations = ["", "父亲", "母亲", "配偶", "儿子", "女儿", "兄弟", "姐妹", "其他"]
        self.chengwei_combo.addItems(common_relations)
        if self.jtcy.ChengWei:
            self.chengwei_combo.setCurrentText(self.jtcy.ChengWei)
        form.addRow("称谓:", self.chengwei_combo)
        
        # 姓名
        self.xingming_edit = QLineEdit(self.jtcy.XingMing)
        form.addRow("姓名:", self.xingming_edit)
        
        # 出生年月
        self.birth_edit = QLineEdit(self.jtcy.ChuShengRiQi)
        self.birth_edit.setPlaceholderText("例如: 1980.05 或 198005")
        form.addRow("出生年月:", self.birth_edit)
        
        # 政治面貌
        self.zzmm_combo = QComboBox()
        self.zzmm_combo.setEditable(True)
        zzmm_options = ["", "中共党员", "中共预备党员", "共青团员", "群众", "民主党派成员"]
        self.zzmm_combo.addItems(zzmm_options)
        if self.jtcy.ZhengZhiMianMao:
            self.zzmm_combo.setCurrentText(self.jtcy.ZhengZhiMianMao)
        form.addRow("政治面貌:", self.zzmm_combo)
        
        # 工作单位及职务
        self.gzdw_edit = QLineEdit(self.jtcy.GongZuoDanWeiJiZhiWu)
        self.gzdw_edit.setPlaceholderText("请输入工作单位及职务")
        form.addRow("工作单位及职务:", self.gzdw_edit)
        
        layout.addLayout(form)
        
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        
    def get_jtcy(self):
        jtcy = JiaTingChengYuan()
        jtcy.ChengWei = self.chengwei_combo.currentText().strip()
        jtcy.XingMing = self.xingming_edit.text().strip()
        jtcy.ChuShengRiQi = self.birth_edit.text().strip()
        jtcy.ZhengZhiMianMao = self.zzmm_combo.currentText().strip()
        jtcy.GongZuoDanWeiJiZhiWu = self.gzdw_edit.text().strip()
        
        if jtcy.ChuShengRiQi and len(jtcy.ChuShengRiQi) >= 6:
            jtcy.NianLing = calculate_age(jtcy.ChuShengRiQi, self.calc_date, "")
        
        return jtcy


class BatchModifyDialog(QDialog):
    def __init__(self, parent, ganbu_list):
        super().__init__(parent)
        self.setWindowTitle("批量修改")
        self.setMinimumWidth(550)
        self.setMaximumWidth(700)
        self.ganbu_list = ganbu_list
        self.selected_indices = []
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        
        info_label = QLabel("请选择要修改的人员和字段：")
        layout.addWidget(info_label)
        
        self.ganbu_list_widget = QListWidget()
        self.ganbu_list_widget.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        self.ganbu_list_widget.setMaximumHeight(200)
        for i, ganbu in enumerate(self.ganbu_list):
            if ganbu:
                name = ganbu.XingMing or f"未命名 {i+1}"
                item_text = f"{name} (档案 {i+1})"
                item = QListWidgetItem(item_text)
                item.setData(Qt.ItemDataRole.UserRole, i)
                self.ganbu_list_widget.addItem(item)
        layout.addWidget(self.ganbu_list_widget)
        
        btn_select_all = QPushButton("全选")
        btn_select_all.clicked.connect(self.select_all)
        btn_select_all.setMaximumWidth(100)
        layout.addWidget(btn_select_all)
        
        field_group = QGroupBox("修改字段")
        field_layout = QVBoxLayout(field_group)
        
        # 呈报单位
        self.cbdw_check = QCheckBox("呈报单位")
        self.cbdw_edit = QLineEdit()
        cbdw_hbox = QHBoxLayout()
        cbdw_hbox.addWidget(self.cbdw_check)
        cbdw_hbox.addWidget(self.cbdw_edit)
        field_layout.addLayout(cbdw_hbox)
        
        # 年龄计算至
        self.jsnl_check = QCheckBox("年龄计算至")
        self.jsnl_edit = QLineEdit()
        jsnl_hbox = QHBoxLayout()
        jsnl_hbox.addWidget(self.jsnl_check)
        jsnl_hbox.addWidget(self.jsnl_edit)
        field_layout.addLayout(jsnl_hbox)
        
        # 填表时间
        self.tbsj_check = QCheckBox("填表时间")
        self.tbsj_edit = QLineEdit()
        tbsj_hbox = QHBoxLayout()
        tbsj_hbox.addWidget(self.tbsj_check)
        tbsj_hbox.addWidget(self.tbsj_edit)
        field_layout.addLayout(tbsj_hbox)
        
        # 填表人
        self.tbr_check = QCheckBox("填表人")
        self.tbr_edit = QLineEdit()
        tbr_hbox = QHBoxLayout()
        tbr_hbox.addWidget(self.tbr_check)
        tbr_hbox.addWidget(self.tbr_edit)
        field_layout.addLayout(tbr_hbox)
        
        layout.addWidget(field_group)
        
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept_and_modify)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
    
    def select_all(self):
        self.ganbu_list_widget.selectAll()
    
    def accept_and_modify(self):
        selected_items = self.ganbu_list_widget.selectedItems()
        if not selected_items:
            QMessageBox.warning(self, "警告", "请至少选择一个人员")
            return
        
        has_check = self.cbdw_check.isChecked() or self.jsnl_check.isChecked() or \
                   self.tbsj_check.isChecked() or self.tbr_check.isChecked()
        if not has_check:
            QMessageBox.warning(self, "警告", "请至少选择一个字段进行修改")
            return
        
        self.selected_indices = [item.data(Qt.ItemDataRole.UserRole) for item in selected_items]
        self.apply_changes()
        self.accept()
    
    def apply_changes(self):
        for idx in self.selected_indices:
            if 0 <= idx < len(self.ganbu_list) and self.ganbu_list[idx]:
                g = self.ganbu_list[idx]
                if self.cbdw_check.isChecked():
                    g.ChengBaoDanWei = self.cbdw_edit.text()
                if self.jsnl_check.isChecked():
                    g.JiSuanNianLingShiJian = self.jsnl_edit.text()
                if self.tbsj_check.isChecked():
                    g.TianBiaoShiJian = self.tbsj_edit.text()
                if self.tbr_check.isChecked():
                    g.TianBiaoRen = self.tbr_edit.text()


class BatchExportDialog(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("批量导出Word")
        self.setMinimumWidth(400)
        self.export_mode = "separate"
        self.output_filename = ""
        self.setup_ui()

    def setup_ui(self):
        layout = QVBoxLayout(self)

        label = QLabel("请选择导出方式：")
        layout.addWidget(label)

        self.mode_group = QButtonGroup(self)

        self.radio_separate = QRadioButton("分开导出（每个人员一个Word文件）")
        self.radio_separate.setChecked(True)
        self.mode_group.addButton(self.radio_separate, 1)
        layout.addWidget(self.radio_separate)

        self.radio_single = QRadioButton("合并导出（所有人员合并到一个Word文件）")
        self.mode_group.addButton(self.radio_single, 2)
        layout.addWidget(self.radio_single)

        self.filename_layout = QHBoxLayout()
        self.filename_label = QLabel("文件名：")
        self.filename_edit = QLineEdit("干部任免审批表汇总.docx")
        self.filename_layout.addWidget(self.filename_label)
        self.filename_layout.addWidget(self.filename_edit)
        self.filename_layout.addStretch()
        layout.addLayout(self.filename_layout)

        self.filename_edit.setEnabled(False)
        self.radio_single.toggled.connect(lambda checked: self.filename_edit.setEnabled(checked))

        info_label = QLabel("提示：合并导出时，所有人员的审批表将按顺序合并到一个Word文档中。")
        info_label.setStyleSheet("color: #666; font-size: 12px;")
        layout.addWidget(info_label)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def accept(self):
        if self.radio_single.isChecked():
            self.export_mode = "single"
            self.output_filename = self.filename_edit.text().strip()
            if not self.output_filename:
                QMessageBox.warning(self, "警告", "请输入文件名")
                return
        else:
            self.export_mode = "separate"
            self.output_filename = ""
        super().accept()


class GanbuDraggableListWidget(QListWidget):
    item_reordered = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDropIndicatorShown(True)
        self.setDragDropMode(QListWidget.DragDropMode.InternalMove)
        self.setSelectionMode(QListWidget.SelectionMode.SingleSelection)

    def dropEvent(self, event):
        super().dropEvent(event)
        self.item_reordered.emit()


class GanbuDetailView(QScrollArea):
    data_changed = Signal()
    
    def __init__(self):
        super().__init__()
        self.setObjectName("MainContentWidget")
        self.setWidgetResizable(True)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.content_widget = QWidget()
        self.setWidget(self.content_widget)
        self.main_layout = QVBoxLayout(self.content_widget)
        self.main_layout.setContentsMargins(20, 20, 20, 20)
        self.main_layout.setSpacing(12)
        self._current_ganbu = None
        self._create_basic_info_group()
        self._create_education_group()
        self._create_zhiwu_group()
        self._create_jianli_group()
        self._create_jiating_group()
        self._create_submission_info_group()
        self.main_layout.addStretch()

    def _create_field(self):
        field = QLineEdit()
        field.textChanged.connect(self._on_data_changed)
        return field
    
    def _create_combo_field(self, items, editable=True):
        combo = QComboBox()
        combo.setEditable(editable)
        combo.addItems(items)
        combo.currentTextChanged.connect(self._on_data_changed)
        return combo
    
    def _set_combo_text(self, combo, text):
        index = combo.findText(text)
        if index >= 0:
            combo.setCurrentIndex(index)
        else:
            combo.addItem(text)
            combo.setCurrentIndex(combo.count() - 1)

    def _create_grid_field_helper(self, label_text):
        label = QLabel(label_text + ":")
        label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        field = self._create_field()
        return label, field

    def _create_date_field_helper(self, label_text):
        label = QLabel(label_text + ":")
        label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

        date_widget = QWidget()
        date_layout = QHBoxLayout(date_widget)
        date_layout.setContentsMargins(0, 0, 0, 0)
        date_layout.setSpacing(4)

        date_edit = QDateEdit()
        date_edit.setCalendarPopup(True)
        date_edit.setDisplayFormat("yyyy.MM")
        date_edit.setDate(QDate.currentDate())
        date_edit.dateChanged.connect(self._on_data_changed)

        clear_btn = QPushButton("×")
        clear_btn.setFixedSize(24, 24)
        clear_btn.setStyleSheet("border: none; font-size: 14px; color: #999;")
        clear_btn.clicked.connect(lambda: date_edit.setDate(QDate()))
        clear_btn.clicked.connect(self._on_data_changed)

        date_layout.addWidget(date_edit)
        date_layout.addWidget(clear_btn)

        return label, date_edit, date_widget

    def _parse_date_str(self, date_str):
        if not date_str:
            return QDate()
        date_str = str(date_str).replace("-", ".").replace("/", ".")
        
        if len(date_str) == 6 and date_str.isdigit():
            try:
                year = int(date_str[:4])
                month = int(date_str[4:])
                return QDate(year, month, 1)
            except:
                pass
                
        parts = date_str.split(".")
        if len(parts) >= 2:
            try:
                year = int(parts[0])
                month = int(parts[1])
                return QDate(year, month, 1)
            except:
                return QDate()
        return QDate()

    def _date_to_str(self, qdate):
        if not qdate or not qdate.isValid():
            return ""
        return qdate.toString("yyyy.MM")

    def _create_grid_combo_helper(self, label_text, items, editable=True):
        label = QLabel(label_text + ":")
        label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        combo = self._create_combo_field(items, editable)
        return label, combo

    def _create_basic_info_group(self):
        group = QGroupBox("基本信息")
        group_layout = QVBoxLayout(group)
        top_hbox = QHBoxLayout()
        
        grid_widget = QWidget()
        grid_layout = QGridLayout(grid_widget)
        grid_layout.setContentsMargins(0, 0, 0, 0)
        grid_layout.setHorizontalSpacing(15)
        grid_layout.setVerticalSpacing(10)
        
        l_xingming, self.f_xingming = self._create_grid_field_helper("姓名")
        self.f_xingming.setPlaceholderText("请输入姓名")
        l_xingbie, self.f_xingbie = self._create_grid_combo_helper("性别", ["", "男", "女"])
        l_csny, self.f_csny, csny_widget = self._create_date_field_helper("出生年月")
        l_nianling, self.f_nianling = self._create_grid_field_helper("年龄")
        self.f_nianling.setReadOnly(True)
        self.f_nianling.setStyleSheet("background-color: #F8F8F8;")

        grid_layout.addWidget(l_xingming, 0, 0)
        grid_layout.addWidget(self.f_xingming, 0, 1)
        grid_layout.addWidget(l_xingbie, 0, 2)
        grid_layout.addWidget(self.f_xingbie, 0, 3)
        grid_layout.addWidget(l_csny, 0, 4)
        grid_layout.addWidget(csny_widget, 0, 5)
        grid_layout.addWidget(l_nianling, 1, 0)
        grid_layout.addWidget(self.f_nianling, 1, 1)
        
        minzu_list = ["", "汉族", "蒙古族", "回族", "藏族", "维吾尔族", "苗族", "彝族", 
                     "壮族", "布依族", "朝鲜族", "满族", "侗族", "瑶族", "白族", 
                     "土家族", "哈尼族", "哈萨克族", "傣族", "黎族", "傈僳族", "佤族", 
                     "畲族", "高山族", "拉祜族", "水族", "东乡族", "纳西族", "景颇族", 
                     "柯尔克孜族", "土族", "达斡尔族", "仫佬族", "羌族", "布朗族", 
                     "撒拉族", "毛南族", "仡佬族", "锡伯族", "阿昌族", "普米族", 
                     "塔吉克族", "怒族", "乌孜别克族", "俄罗斯族", "鄂温克族", 
                     "德昂族", "保安族", "裕固族", "京族", "塔塔尔族", "独龙族", 
                     "鄂伦春族", "赫哲族", "门巴族", "珞巴族", "基诺族"]
        l_minzu, self.f_minzu = self._create_grid_combo_helper("民族", minzu_list)
        l_jiguan, self.f_jiguan = self._create_grid_field_helper("籍贯")
        self.f_jiguan.setPlaceholderText("如：北京市东城区")
        l_csd, self.f_csd = self._create_grid_field_helper("出生地")
        self.f_csd.setPlaceholderText("如：北京市东城区")
        grid_layout.addWidget(l_minzu, 1, 2)
        grid_layout.addWidget(self.f_minzu, 1, 3)
        grid_layout.addWidget(l_jiguan, 1, 4)
        grid_layout.addWidget(self.f_jiguan, 1, 5)
        grid_layout.addWidget(l_csd, 2, 0)
        grid_layout.addWidget(self.f_csd, 2, 1)
        
        l_rdsj, self.f_rdsj, rdsj_widget = self._create_date_field_helper("入党时间")
        l_cjgzsj, self.f_cjgzsj, cjgzsj_widget = self._create_date_field_helper("参加工作时间")
        jiankang_list = ["", "健康", "良好", "一般", "较弱", "残疾"]
        l_jkzk, self.f_jkzk = self._create_grid_combo_helper("健康状况", jiankang_list)
        grid_layout.addWidget(l_rdsj, 2, 2)
        grid_layout.addWidget(rdsj_widget, 2, 3)
        grid_layout.addWidget(l_cjgzsj, 2, 4)
        grid_layout.addWidget(cjgzsj_widget, 2, 5)
        grid_layout.addWidget(l_jkzk, 3, 0)
        grid_layout.addWidget(self.f_jkzk, 3, 1)
        
        l_zyjszw, self.f_zyjszw = self._create_grid_field_helper("专业技术职务")
        l_sxzy, self.f_sxzy = self._create_grid_field_helper("熟悉专业专长")
        grid_layout.addWidget(l_zyjszw, 3, 2)
        grid_layout.addWidget(self.f_zyjszw, 3, 3)
        grid_layout.addWidget(l_sxzy, 3, 4)
        grid_layout.addWidget(self.f_sxzy, 3, 5, 1, 2)
        
        grid_layout.setColumnStretch(1, 1)
        grid_layout.setColumnStretch(3, 1)
        grid_layout.setColumnStretch(5, 1)
        
        top_hbox.addWidget(grid_widget, 4)
        
        photo_widget = QWidget()
        photo_layout = QVBoxLayout(photo_widget)
        photo_layout.setContentsMargins(0, 0, 0, 0)
        photo_layout.setSpacing(8)
        photo_layout.setAlignment(Qt.AlignmentFlag.AlignTop)
        
        photo_label = QLabel("照片")
        photo_label.setFixedSize(140, 185)
        photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        photo_label.setStyleSheet("border: 2px dashed #C0C0C0; background-color: #F8F8F8; border-radius: 4px;")
        self.f_zhaopian = photo_label
        photo_layout.addWidget(photo_label)
        
        btn_load_photo = QPushButton("选择照片")
        btn_load_photo.clicked.connect(self._load_photo)
        photo_layout.addWidget(btn_load_photo)
        
        top_hbox.addWidget(photo_widget)
        group_layout.addLayout(top_hbox)
        self.main_layout.addWidget(group)

    def _create_education_group(self):
        group = QGroupBox("学历学位")
        layout = QGridLayout(group)
        layout.setHorizontalSpacing(15)
        layout.setVerticalSpacing(8)
        
        def create_edu_label(text):
            label = QLabel(text + ":")
            label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            return label
        
        def create_two_line_widget():
            w = QWidget()
            vl = QVBoxLayout(w)
            vl.setContentsMargins(0, 0, 0, 0)
            vl.setSpacing(4)
            line1 = self._create_field()
            line2 = self._create_field()
            vl.addWidget(line1)
            vl.addWidget(line2)
            return w, line1, line2
        
        qrz_label = create_edu_label("全日制教育")
        qrz_widget, self.f_qrz_xl, self.f_qrz_xw = create_two_line_widget()
        qrz_byyx_label = create_edu_label("毕业院校系")
        qrz_byyx_widget, self.f_qrz_byyx_xl, self.f_qrz_byyx_xw = create_two_line_widget()
        
        layout.addWidget(qrz_label, 0, 0, 2, 1)
        layout.addWidget(qrz_widget, 0, 1, 2, 1)
        layout.addWidget(qrz_byyx_label, 0, 2, 2, 1)
        layout.addWidget(qrz_byyx_widget, 0, 3, 2, 1)
        
        zz_label = create_edu_label("在职教育")
        zz_widget, self.f_zz_xl, self.f_zz_xw = create_two_line_widget()
        zz_byyx_label = create_edu_label("毕业院校系")
        zz_byyx_widget, self.f_zz_byyx_xl, self.f_zz_byyx_xw = create_two_line_widget()
        
        layout.addWidget(zz_label, 2, 0, 2, 1)
        layout.addWidget(zz_widget, 2, 1, 2, 1)
        layout.addWidget(zz_byyx_label, 2, 2, 2, 1)
        layout.addWidget(zz_byyx_widget, 2, 3, 2, 1)
        
        layout.setColumnStretch(1, 1)
        layout.setColumnStretch(3, 3)
        
        self.main_layout.addWidget(group)

    def _create_zhiwu_group(self):
        group = QGroupBox("职务信息")
        layout = QFormLayout(group)
        layout.setHorizontalSpacing(15)
        layout.setVerticalSpacing(10)
        layout.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
        layout.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)
        
        self.f_xrzw = self._create_field()
        self.f_nrzw = self._create_field()
        self.f_nmzw = self._create_field()
        
        layout.addRow("现任职务:", self.f_xrzw)
        layout.addRow("拟任职务:", self.f_nrzw)
        layout.addRow("拟免职务:", self.f_nmzw)
        
        self.f_jiangcheng = QTextEdit()
        self.f_jiangcheng.setMaximumHeight(80)
        self.f_jiangcheng.textChanged.connect(self._on_data_changed)
        layout.addRow("奖惩情况:", self.f_jiangcheng)
        
        self.f_ndkhjg = self._create_field()
        layout.addRow("年度考核结果:", self.f_ndkhjg)
        
        self.f_rmly = QTextEdit()
        self.f_rmly.setMaximumHeight(80)
        self.f_rmly.textChanged.connect(self._on_data_changed)
        layout.addRow("任免理由:", self.f_rmly)
        
        self.main_layout.addWidget(group)

    def _create_jianli_group(self):
        group = QGroupBox("简历")
        layout = QVBoxLayout(group)

        btn_layout = QHBoxLayout()
        btn_add = QPushButton("➕ 添加")
        btn_add.clicked.connect(self._add_jianli_item)
        btn_edit = QPushButton("✏️ 编辑")
        btn_edit.clicked.connect(self._edit_jianli_item)
        btn_up = QPushButton("⬆️ 上移")
        btn_up.clicked.connect(self._move_jianli_up)
        btn_down = QPushButton("⬇️ 下移")
        btn_down.clicked.connect(self._move_jianli_down)
        btn_del = QPushButton("🗑️ 删除")
        btn_del.clicked.connect(self._del_jianli_item)

        btn_layout.addWidget(btn_add)
        btn_layout.addWidget(btn_edit)
        btn_layout.addWidget(btn_up)
        btn_layout.addWidget(btn_down)
        btn_layout.addWidget(btn_del)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)

        self.f_jianli = QTableWidget()
        self.f_jianli.setColumnCount(3)
        self.f_jianli.setHorizontalHeaderLabels(["开始年月", "结束年月", "经历"])
        self.f_jianli.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.f_jianli.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.f_jianli.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.f_jianli.setAlternatingRowColors(True)
        self.f_jianli.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.f_jianli.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.f_jianli.setMinimumHeight(180)
        self.f_jianli.doubleClicked.connect(self._edit_jianli_item)
        self.f_jianli.setToolTip("双击条目可以编辑")
        layout.addWidget(self.f_jianli)

        self.main_layout.addWidget(group)

    def _create_jiating_group(self):
        group = QGroupBox("家庭成员")
        layout = QVBoxLayout(group)
        
        btn_layout = QHBoxLayout()
        btn_add = QPushButton("➕ 添加成员")
        btn_add.clicked.connect(self._add_jiating_item)
        btn_edit = QPushButton("✏️ 编辑")
        btn_edit.clicked.connect(self._edit_jiating_item)
        btn_del = QPushButton("🗑️ 删除")
        btn_del.clicked.connect(self._del_jiating_item)
        
        btn_layout.addWidget(btn_add)
        btn_layout.addWidget(btn_edit)
        btn_layout.addWidget(btn_del)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)
        
        self.f_jiating = QTableWidget()
        self.f_jiating.setColumnCount(5)
        self.f_jiating.setHorizontalHeaderLabels(["称谓", "姓名", "出生年月", "政治面貌", "工作单位及职务"])
        self.f_jiating.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.f_jiating.setAlternatingRowColors(True)
        self.f_jiating.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.f_jiating.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.f_jiating.setMinimumHeight(180)
        self.f_jiating.doubleClicked.connect(self._edit_jiating_item)
        self.f_jiating.setToolTip("双击条目可以编辑")
        layout.addWidget(self.f_jiating)
        
        self.main_layout.addWidget(group)

    def _create_submission_info_group(self):
        group = QGroupBox("呈报单位及填报信息")
        layout = QGridLayout(group)
        layout.setHorizontalSpacing(15)
        layout.setVerticalSpacing(10)
        
        l_chengbaodanwei, self.f_chengbaodanwei = self._create_grid_field_helper("呈报单位")
        layout.addWidget(l_chengbaodanwei, 0, 0)
        layout.addWidget(self.f_chengbaodanwei, 0, 1, 1, 7)
        
        l_shenfenzheng, self.f_shenfenzheng = self._create_grid_field_helper("身份证号")
        self.f_shenfenzheng.setPlaceholderText("输入15或18位身份证号")
        l_jisuanageshijian, self.f_jisuanageshijian = self._create_grid_field_helper("年龄计算至")
        self.f_jisuanageshijian.setPlaceholderText("如：2024.06")
        l_tianbiaoshijian, self.f_tianbiaoshijian = self._create_grid_field_helper("填表时间")
        self.f_tianbiaoshijian.setPlaceholderText("如：2024.06")
        l_tianbiaoren, self.f_tianbiaoren = self._create_grid_field_helper("填表人")
        
        layout.addWidget(l_shenfenzheng, 1, 0)
        layout.addWidget(self.f_shenfenzheng, 1, 1)
        layout.addWidget(l_jisuanageshijian, 1, 2)
        layout.addWidget(self.f_jisuanageshijian, 1, 3)
        layout.addWidget(l_tianbiaoshijian, 1, 4)
        layout.addWidget(self.f_tianbiaoshijian, 1, 5)
        layout.addWidget(l_tianbiaoren, 1, 6)
        layout.addWidget(self.f_tianbiaoren, 1, 7)
        
        layout.setColumnStretch(1, 3)
        layout.setColumnStretch(3, 1)
        layout.setColumnStretch(5, 1)
        layout.setColumnStretch(7, 1)
        
        self.main_layout.addWidget(group)

    def _on_data_changed(self):
        if self._current_ganbu:
            self._sync_ui_to_ganbu()
            self.data_changed.emit()

    def _load_photo(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "选择照片", "", "图片文件 (*.png *.jpg *.jpeg *.bmp *.gif)"
        )
        if file_path:
            try:
                with open(file_path, 'rb') as f:
                    image_data = f.read()
                base64_str = base64.b64encode(image_data).decode('utf-8')
                if self._current_ganbu:
                    self._current_ganbu.ZhaoPian = base64_str
                pixmap = QPixmap()
                pixmap.loadFromData(image_data)
                self.f_zhaopian.setPixmap(pixmap.scaled(
                    self.f_zhaopian.size(),
                    Qt.AspectRatioMode.KeepAspectRatio,
                    Qt.TransformationMode.SmoothTransformation
                ))
                self.data_changed.emit()
            except Exception as e:
                QMessageBox.warning(self, "错误", f"加载照片失败: {e}")

    def _add_jianli_item(self):
        dialog = JianLiEditDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            jl = dialog.get_jianli()
            if self._current_ganbu:
                self._current_ganbu.JianLi.append(jl)
                self._refresh_jianli_table()
                self.data_changed.emit()

    def _edit_jianli_item(self):
        row = self.f_jianli.currentRow()
        if row < 0:
            QMessageBox.information(self, "提示", "请先选择要编辑的简历条目")
            return
        if self._current_ganbu and row < len(self._current_ganbu.JianLi):
            jl = self._current_ganbu.JianLi[row]
            dialog = JianLiEditDialog(self, jl)
            if dialog.exec() == QDialog.DialogCode.Accepted:
                new_jl = dialog.get_jianli()
                self._current_ganbu.JianLi[row] = new_jl
                self._refresh_jianli_table()
                self.data_changed.emit()

    def _move_jianli_up(self):
        row = self.f_jianli.currentRow()
        if row <= 0:
            return
        if self._current_ganbu:
            self._current_ganbu.JianLi[row], self._current_ganbu.JianLi[row-1] = \
                self._current_ganbu.JianLi[row-1], self._current_ganbu.JianLi[row]
            self._refresh_jianli_table()
            self.f_jianli.selectRow(row-1)
            self.data_changed.emit()

    def _move_jianli_down(self):
        row = self.f_jianli.currentRow()
        if row < 0 or row >= len(self._current_ganbu.JianLi) - 1:
            return
        if self._current_ganbu:
            self._current_ganbu.JianLi[row], self._current_ganbu.JianLi[row+1] = \
                self._current_ganbu.JianLi[row+1], self._current_ganbu.JianLi[row]
            self._refresh_jianli_table()
            self.f_jianli.selectRow(row+1)
            self.data_changed.emit()

    def _del_jianli_item(self):
        row = self.f_jianli.currentRow()
        if row < 0:
            QMessageBox.information(self, "提示", "请先选择要删除的简历条目")
            return
        if self._current_ganbu and row < len(self._current_ganbu.JianLi):
            reply = QMessageBox.question(
                self, "确认", "确定要删除该简历条目吗?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.Yes:
                del self._current_ganbu.JianLi[row]
                self._refresh_jianli_table()
                self.data_changed.emit()

    def _add_jiating_item(self):
        calc_date = self._current_ganbu.JiSuanNianLingShiJian if self._current_ganbu else ""
        dialog = JiaTingEditDialog(self, calc_date=calc_date)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            jtcy = dialog.get_jtcy()
            if self._current_ganbu:
                self._current_ganbu.JiaTingChengYuan.append(jtcy)
                self._refresh_jiating_table()
                self.data_changed.emit()

    def _edit_jiating_item(self):
        row = self.f_jiating.currentRow()
        if row < 0:
            QMessageBox.information(self, "提示", "请先选择要编辑的家庭成员")
            return
        if self._current_ganbu and row < len(self._current_ganbu.JiaTingChengYuan):
            jtcy = self._current_ganbu.JiaTingChengYuan[row]
            calc_date = self._current_ganbu.JiSuanNianLingShiJian if self._current_ganbu else ""
            dialog = JiaTingEditDialog(self, jtcy, calc_date=calc_date)
            if dialog.exec() == QDialog.DialogCode.Accepted:
                new_jtcy = dialog.get_jtcy()
                self._current_ganbu.JiaTingChengYuan[row] = new_jtcy
                self._refresh_jiating_table()
                self.data_changed.emit()

    def _del_jiating_item(self):
        row = self.f_jiating.currentRow()
        if row < 0:
            QMessageBox.information(self, "提示", "请先选择要删除的家庭成员")
            return
        if self._current_ganbu and row < len(self._current_ganbu.JiaTingChengYuan):
            reply = QMessageBox.question(
                self, "确认", f"确定要删除 {self._current_ganbu.JiaTingChengYuan[row].XingMing or '该成员'} 吗?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.Yes:
                del self._current_ganbu.JiaTingChengYuan[row]
                self._refresh_jiating_table()
                self.data_changed.emit()

    def _refresh_jianli_table(self):
        if not self._current_ganbu:
            return
        row_count = max(6, len(self._current_ganbu.JianLi))
        self.f_jianli.setRowCount(row_count)
        for row, jl in enumerate(self._current_ganbu.JianLi):
            self.f_jianli.setItem(row, 0, QTableWidgetItem(jl.KaiShiNianYue or ""))
            self.f_jianli.setItem(row, 1, QTableWidgetItem(jl.JieSuNianYue or ""))
            self.f_jianli.setItem(row, 2, QTableWidgetItem(jl.JingLi or ""))
        self._update_jianli_table_height()

    def _update_jianli_table_height(self):
        row_count = self.f_jianli.rowCount()
        visible_rows = max(6, row_count)
        row_height = 30
        header_height = self.f_jianli.horizontalHeader().height()
        total_height = header_height + (visible_rows * row_height) + 5
        self.f_jianli.setMaximumHeight(total_height)

    def _refresh_jiating_table(self):
        if not self._current_ganbu:
            return
        row_count = max(6, len(self._current_ganbu.JiaTingChengYuan))
        self.f_jiating.setRowCount(row_count)
        for row, jtcy in enumerate(self._current_ganbu.JiaTingChengYuan):
            self.f_jiating.setItem(row, 0, QTableWidgetItem(jtcy.ChengWei or ""))
            self.f_jiating.setItem(row, 1, QTableWidgetItem(jtcy.XingMing or ""))
            self.f_jiating.setItem(row, 2, QTableWidgetItem(jtcy.ChuShengRiQi or ""))
            self.f_jiating.setItem(row, 3, QTableWidgetItem(jtcy.ZhengZhiMianMao or ""))
            self.f_jiating.setItem(row, 4, QTableWidgetItem(jtcy.GongZuoDanWeiJiZhiWu or ""))
        self._update_jiating_table_height()

    def _update_jiating_table_height(self):
        row_count = self.f_jiating.rowCount()
        visible_rows = max(6, row_count)
        row_height = 30
        header_height = self.f_jiating.horizontalHeader().height()
        total_height = header_height + (visible_rows * row_height) + 5
        self.f_jiating.setMaximumHeight(total_height)

    def _sync_ui_to_ganbu(self):
        if not self._current_ganbu:
            return
        g = self._current_ganbu
        
        g.XingMing = self.f_xingming.text()
        g.XingBie = self.f_xingbie.currentText()
        g.ChuShengNianYue = self._date_to_str(self.f_csny.date())
        g.MinZu = self.f_minzu.currentText()
        g.JiGuan = self.f_jiguan.text()
        g.ChuShengDi = self.f_csd.text()
        g.RuDangShiJian = self._date_to_str(self.f_rdsj.date())
        g.CanJiaGongZuoShiJian = self._date_to_str(self.f_cjgzsj.date())
        g.JianKangZhuangKuang = self.f_jkzk.currentText()
        g.ZhuanYeJiShuZhiWu = self.f_zyjszw.text()
        g.ShuXiZhuanYeYouHeZhuanChang = self.f_sxzy.text()
        
        g.QuanRiZhiJiaoYu_XueLi = self.f_qrz_xl.text()
        g.QuanRiZhiJiaoYu_XueWei = self.f_qrz_xw.text()
        g.QuanRiZhiJiaoYu_XueLi_BiYeYuanXiaoXi = self.f_qrz_byyx_xl.text()
        g.QuanRiZhiJiaoYu_XueWei_BiYeYuanXiaoXi = self.f_qrz_byyx_xw.text()
        g.ZaiZhiJiaoYu_XueLi = self.f_zz_xl.text()
        g.ZaiZhiJiaoYu_XueWei = self.f_zz_xw.text()
        g.ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi = self.f_zz_byyx_xl.text()
        g.ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi = self.f_zz_byyx_xw.text()
        
        g.XianRenZhiWu = self.f_xrzw.text()
        g.NiRenZhiWu = self.f_nrzw.text()
        g.NiMianZhiWu = self.f_nmzw.text()
        g.JiangChengQingKuang = self.f_jiangcheng.toPlainText()
        g.NianDuKaoHeJieGuo = self.f_ndkhjg.text()
        g.RenMianLiYou = self.f_rmly.toPlainText()
        
        g.ChengBaoDanWei = self.f_chengbaodanwei.text()
        g.ShenFenZheng = self.f_shenfenzheng.text()
        g.JiSuanNianLingShiJian = self.f_jisuanageshijian.text()
        g.TianBiaoShiJian = self.f_tianbiaoshijian.text()
        g.TianBiaoRen = self.f_tianbiaoren.text()
        
        if g.ShenFenZheng and len(g.ShenFenZheng) >= 15 and not g.ChuShengNianYue:
            g.ChuShengNianYue = get_date_from_id(g.ShenFenZheng)
        
        if g.ChuShengNianYue:
            g.NianLing = calculate_age(g.ChuShengNianYue, g.JiSuanNianLingShiJian, g.TianBiaoShiJian)
            self.f_nianling.setText(str(g.NianLing) if g.NianLing else "")

    def display_ganbu(self, ganbu: GanBu):
        self._current_ganbu = ganbu
        if not ganbu:
            self.clear_view()
            return
        
        line_fields = [
            self.f_xingming, self.f_csny, self.f_jiguan, self.f_csd,
            self.f_rdsj, self.f_cjgzsj, self.f_zyjszw, self.f_sxzy,
            self.f_qrz_xl, self.f_qrz_xw, self.f_qrz_byyx_xl, self.f_qrz_byyx_xw,
            self.f_zz_xl, self.f_zz_xw, self.f_zz_byyx_xl, self.f_zz_byyx_xw,
            self.f_xrzw, self.f_nrzw, self.f_nmzw, self.f_ndkhjg,
            self.f_chengbaodanwei, self.f_shenfenzheng, self.f_jisuanageshijian,
            self.f_tianbiaoshijian, self.f_tianbiaoren
        ]
        combo_fields = [self.f_xingbie, self.f_minzu, self.f_jkzk]
        
        for field in line_fields + combo_fields:
            field.blockSignals(True)
        
        self.f_xingming.setText(ganbu.XingMing or "")
        self._set_combo_text(self.f_xingbie, ganbu.XingBie or "")
        self.f_csny.setDate(self._parse_date_str(ganbu.ChuShengNianYue))
        self.f_nianling.setText(str(ganbu.NianLing) if ganbu.NianLing else "")
        self._set_combo_text(self.f_minzu, ganbu.MinZu or "")
        self.f_jiguan.setText(ganbu.JiGuan or "")
        self.f_csd.setText(ganbu.ChuShengDi or "")
        self.f_rdsj.setDate(self._parse_date_str(ganbu.RuDangShiJian))
        self.f_cjgzsj.setDate(self._parse_date_str(ganbu.CanJiaGongZuoShiJian))
        self._set_combo_text(self.f_jkzk, ganbu.JianKangZhuangKuang or "")
        self.f_zyjszw.setText(ganbu.ZhuanYeJiShuZhiWu or "")
        self.f_sxzy.setText(ganbu.ShuXiZhuanYeYouHeZhuanChang or "")
        
        self.f_qrz_xl.setText(ganbu.QuanRiZhiJiaoYu_XueLi or "")
        self.f_qrz_xw.setText(ganbu.QuanRiZhiJiaoYu_XueWei or "")
        self.f_qrz_byyx_xl.setText(ganbu.QuanRiZhiJiaoYu_XueLi_BiYeYuanXiaoXi or "")
        self.f_qrz_byyx_xw.setText(ganbu.QuanRiZhiJiaoYu_XueWei_BiYeYuanXiaoXi or "")
        self.f_zz_xl.setText(ganbu.ZaiZhiJiaoYu_XueLi or "")
        self.f_zz_xw.setText(ganbu.ZaiZhiJiaoYu_XueWei or "")
        self.f_zz_byyx_xl.setText(ganbu.ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi or "")
        self.f_zz_byyx_xw.setText(ganbu.ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi or "")
        
        self.f_xrzw.setText(ganbu.XianRenZhiWu or "")
        self.f_nrzw.setText(ganbu.NiRenZhiWu or "")
        self.f_nmzw.setText(ganbu.NiMianZhiWu or "")
        self.f_jiangcheng.setPlainText(ganbu.JiangChengQingKuang or "")
        self.f_ndkhjg.setText(ganbu.NianDuKaoHeJieGuo or "")
        self.f_rmly.setPlainText(ganbu.RenMianLiYou or "")
        
        self.f_chengbaodanwei.setText(ganbu.ChengBaoDanWei or "")
        self.f_shenfenzheng.setText(ganbu.ShenFenZheng or "")
        self.f_jisuanageshijian.setText(ganbu.JiSuanNianLingShiJian or "")
        self.f_tianbiaoshijian.setText(ganbu.TianBiaoShiJian or "")
        self.f_tianbiaoren.setText(ganbu.TianBiaoRen or "")
        
        for field in line_fields + combo_fields:
            field.blockSignals(False)
        
        self._refresh_jianli_table()
        self._refresh_jiating_table()
        
        try:
            if ganbu.ZhaoPian:
                image_data = base64.b64decode(ganbu.ZhaoPian.replace("\r", "").replace("\n", ""))
                pixmap = QPixmap()
                pixmap.loadFromData(image_data)
                self.f_zhaopian.setPixmap(pixmap.scaled(
                    self.f_zhaopian.size(),
                    Qt.AspectRatioMode.KeepAspectRatio,
                    Qt.TransformationMode.SmoothTransformation
                ))
            else:
                self.f_zhaopian.setText("照片")
                self.f_zhaopian.setPixmap(QPixmap())
        except Exception as e:
            self.f_zhaopian.setText("加载失败")
            self.f_zhaopian.setPixmap(QPixmap())

    def clear_view(self):
        self._current_ganbu = None
        all_widgets = self.findChildren(QLineEdit) + self.findChildren(QTextEdit)
        for w in all_widgets:
            if isinstance(w, QLineEdit):
                w.clear()
            elif isinstance(w, QTextEdit):
                w.clear()
        
        self.f_jianli.setRowCount(0)
        self.f_jiating.setRowCount(0)
        self.f_zhaopian.setText("照片")
        self.f_zhaopian.setPixmap(QPixmap())

    def get_current_ganbu(self):
        if self._current_ganbu:
            self._sync_ui_to_ganbu()
        return self._current_ganbu


class WorkerThread(QThread):
    progress = Signal(int, str)
    finished = Signal(str)
    
    def __init__(self, files, base_path, task_type, output_dir):
        super().__init__()
        self.files = files
        self.base_path = base_path
        self.task_type = task_type
        self.output_dir = output_dir
    
    def run(self):
        template_path = "./resources/spbmb1.docx"
        ganbu_list = []
        has_errors = False
        
        try:
            for idx, file_path in enumerate(self.files):
                self.progress.emit(idx, f"解析中: {os.path.basename(file_path)}")
                ganbu = parse_lrmx(file_path)
                if ganbu:
                    ganbu_list.append(ganbu)
                    if self.task_type == "word":
                        rel_path = os.path.relpath(os.path.dirname(file_path), start=self.base_path) if self.base_path else ""
                        if rel_path == ".":
                            rel_path = ""
                        output_filename = f"{os.path.splitext(os.path.basename(file_path))[0]}-任免审批表.docx"
                        output_subdir = os.path.join(self.output_dir, rel_path)
                        os.makedirs(output_subdir, exist_ok=True)
                        output_path = os.path.join(output_subdir, output_filename)
                        if create_word_doc_docx(ganbu, template_path, output_path):
                            self.progress.emit(idx, f"已生成: {output_filename}")
                        else:
                            has_errors = True
                            self.progress.emit(idx, f"生成失败")
                else:
                    has_errors = True
                
                QThread.msleep(20)
            
            if self.task_type == "excel" and ganbu_list:
                self.progress.emit(len(self.files), "导出 Excel 中...")
                output_path = os.path.join(self.output_dir, "简历导出.xlsx")
                create_excel_export(ganbu_list, output_path)
                self.progress.emit(len(self.files), f"已导出: {output_path}")
            
            result_msg = "任务完成！" + (" (部分文件处理失败)" if has_errors else "")
            self.finished.emit(result_msg)
        except Exception as e:
            self.finished.emit(f"任务出错: {e}")


class OptimizedMainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("干部任免审批表编辑器")
        self.setGeometry(100, 100, 1300, 850)
        self.setStyleSheet(OPTIMIZED_STYLE_SHEET)
        
        self.lrmx_files = []
        self.ganbu_data_list = []
        self.current_index = -1
        self.base_folder_path = ""
        self.worker = None
        self._has_unsaved_changes = False
        
        self._create_menu_bar()
        self._create_tool_bar()
        self._create_main_ui()
        self.statusBar().showMessage("就绪")

    def _create_menu_bar(self):
        menu_bar = self.menuBar()
        
        file_menu = menu_bar.addMenu("文件(&F)")
        
        new_action = QAction("新建(&N)", self)
        new_action.setShortcut(QKeySequence.StandardKey.New)
        new_action.triggered.connect(self._new_file)
        file_menu.addAction(new_action)
        
        open_folder_action = QAction("打开文件夹(&O)...", self)
        open_folder_action.setShortcut("Ctrl+O")
        open_folder_action.triggered.connect(self.open_folder)
        file_menu.addAction(open_folder_action)
        
        file_menu.addSeparator()
        
        save_action = QAction("保存(&S)", self)
        save_action.setShortcut(QKeySequence.StandardKey.Save)
        save_action.triggered.connect(self._save_current)
        file_menu.addAction(save_action)
        
        save_as_action = QAction("另存为(&A)...", self)
        save_as_action.setShortcut(QKeySequence.StandardKey.SaveAs)
        save_as_action.triggered.connect(self._save_as)
        file_menu.addAction(save_as_action)
        
        file_menu.addSeparator()
        
        export_word_action = QAction("导出当前 Word(&W)...", self)
        export_word_action.setShortcut("Ctrl+E")
        export_word_action.triggered.connect(self._export_current_word)
        file_menu.addAction(export_word_action)
        
        preview_action = QAction("打印预览(&P)...", self)
        preview_action.setShortcut("Ctrl+P")
        preview_action.triggered.connect(self._print_preview)
        file_menu.addAction(preview_action)
        
        file_menu.addSeparator()
        
        exit_action = QAction("退出(&X)", self)
        exit_action.setShortcut("Alt+F4")
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)
        
        edit_menu = menu_bar.addMenu("编辑(&E)")
        
        add_person_action = QAction("添加人员(&A)", self)
        add_person_action.setShortcut("Ctrl+N")
        add_person_action.triggered.connect(self._new_file)
        edit_menu.addAction(add_person_action)
        
        edit_menu.addSeparator()
        
        add_jianli_action = QAction("添加简历条目(&J)", self)
        add_jianli_action.setShortcut("Ctrl+J")
        add_jianli_action.triggered.connect(lambda: self.detail_view._add_jianli_item())
        edit_menu.addAction(add_jianli_action)
        
        add_family_action = QAction("添加家庭成员(&M)", self)
        add_family_action.setShortcut("Ctrl+M")
        add_family_action.triggered.connect(lambda: self.detail_view._add_jiating_item())
        edit_menu.addAction(add_family_action)
        
        edit_menu.addSeparator()
        
        delete_current_action = QAction("删除当前人员(&D)", self)
        delete_current_action.setShortcut("Delete")
        delete_current_action.triggered.connect(self._delete_current)
        edit_menu.addAction(delete_current_action)
        
        tools_menu = menu_bar.addMenu("工具(&T)")
        
        batch_modify_action = QAction("批量修改(&B)...", self)
        batch_modify_action.setShortcut("Ctrl+B")
        batch_modify_action.triggered.connect(self._batch_modify)
        tools_menu.addAction(batch_modify_action)
        
        sort_action = QAction("人员排序(&S)...", self)
        sort_action.setShortcut("Ctrl+Shift+S")
        sort_action.triggered.connect(self._sort_items)
        tools_menu.addAction(sort_action)
        
        tools_menu.addSeparator()
        
        batch_word_action = QAction("批量导出 Word(&W)...", self)
        batch_word_action.setShortcut("Ctrl+Shift+E")
        batch_word_action.triggered.connect(self.start_batch_word)
        tools_menu.addAction(batch_word_action)
        
        export_excel_action = QAction("导出 Excel(&X)...", self)
        export_excel_action.setShortcut("Ctrl+Shift+X")
        export_excel_action.triggered.connect(self.export_excel)
        tools_menu.addAction(export_excel_action)
        
        view_menu = menu_bar.addMenu("查看(&V)")
        
        prev_action = QAction("上一个(&P)", self)
        prev_action.setShortcut("PageUp")
        prev_action.triggered.connect(lambda: self.show_ganbu(self.current_index - 1))
        view_menu.addAction(prev_action)
        
        next_action = QAction("下一个(&N)", self)
        next_action.setShortcut("PageDown")
        next_action.triggered.connect(lambda: self.show_ganbu(self.current_index + 1))
        view_menu.addAction(next_action)
        
        goto_first_action = QAction("第一个(&F)", self)
        goto_first_action.setShortcut("Home")
        goto_first_action.triggered.connect(lambda: self.show_ganbu(0))
        view_menu.addAction(goto_first_action)
        
        goto_last_action = QAction("最后一个(&L)", self)
        goto_last_action.setShortcut("End")
        goto_last_action.triggered.connect(lambda: self.show_ganbu(len(self.ganbu_data_list) - 1) if self.ganbu_data_list else None)
        view_menu.addAction(goto_last_action)
        
        help_menu = menu_bar.addMenu("帮助(&H)")
        
        about_action = QAction("关于(&A)", self)
        about_action.triggered.connect(self._show_about)
        help_menu.addAction(about_action)

    def _create_tool_bar(self):
        toolbar = QToolBar("主工具栏")
        toolbar.setMovable(False)
        self.addToolBar(toolbar)
        
        new_action = QAction("新建", self)
        new_action.triggered.connect(self._new_file)
        toolbar.addAction(new_action)
        
        open_folder_action = QAction("打开文件夹", self)
        open_folder_action.triggered.connect(self.open_folder)
        toolbar.addAction(open_folder_action)
        
        save_action = QAction("保存", self)
        save_action.triggered.connect(self._save_current)
        toolbar.addAction(save_action)
        
        toolbar.addSeparator()
        
        prev_action = QAction("上一个", self)
        prev_action.triggered.connect(lambda: self.show_ganbu(self.current_index - 1))
        toolbar.addAction(prev_action)
        
        next_action = QAction("下一个", self)
        next_action.triggered.connect(lambda: self.show_ganbu(self.current_index + 1))
        toolbar.addAction(next_action)
        
        toolbar.addSeparator()
        
        export_word_action = QAction("导出 Word", self)
        export_word_action.triggered.connect(self._export_current_word)
        toolbar.addAction(export_word_action)
        
        preview_action = QAction("预览", self)
        preview_action.triggered.connect(self._print_preview)
        toolbar.addAction(preview_action)

    def _create_main_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QHBoxLayout(central_widget)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)
        
        splitter = QSplitter(Qt.Orientation.Horizontal)
        
        left_widget = QWidget()
        left_widget.setMaximumWidth(280)
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(8, 8, 8, 8)
        
        list_label = QLabel("人员列表（可拖拽排序）")
        list_label.setStyleSheet("font-weight: 600; font-size: 14px; padding: 4px 0;")
        left_layout.addWidget(list_label)

        self.file_list = GanbuDraggableListWidget()
        self.file_list.itemClicked.connect(self._on_list_clicked)
        self.file_list.item_reordered.connect(self._on_list_reordered)
        left_layout.addWidget(self.file_list)
        
        nav_layout = QHBoxLayout()
        btn_prev = QPushButton("上一个")
        btn_prev.clicked.connect(lambda: self.show_ganbu(self.current_index - 1))
        btn_next = QPushButton("下一个")
        btn_next.clicked.connect(lambda: self.show_ganbu(self.current_index + 1))
        nav_layout.addWidget(btn_prev)
        nav_layout.addWidget(btn_next)
        left_layout.addLayout(nav_layout)
        
        splitter.addWidget(left_widget)
        
        self.detail_view = GanbuDetailView()
        self.detail_view.data_changed.connect(self._on_data_changed)
        splitter.addWidget(self.detail_view)
        
        splitter.setSizes([260, 1040])
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        
        main_layout.addWidget(splitter)

    def _on_list_clicked(self, item):
        index = self.file_list.row(item)
        if index != self.current_index:
            if self._has_unsaved_changes:
                reply = QMessageBox.question(
                    self, "未保存的更改",
                    "当前有未保存的更改，是否保存?",
                    QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel
                )
                if reply == QMessageBox.StandardButton.Save:
                    self._save_current()
                elif reply == QMessageBox.StandardButton.Cancel:
                    return
            self.show_ganbu(index)

    def _on_list_reordered(self):
        old_files = self.lrmx_files.copy()
        old_data = self.ganbu_data_list.copy()

        new_order = []
        for i in range(self.file_list.count()):
            new_order.append(i)

        self.lrmx_files = [old_files[i] for i in new_order]
        self.ganbu_data_list = [old_data[i] for i in new_order]

        self._has_unsaved_changes = True
        self._update_title()
        self.statusBar().showMessage("人员顺序已调整")

    def _on_data_changed(self):
        self._has_unsaved_changes = True
        self._update_title()

    def _update_title(self):
        if self.current_index >= 0 and self.current_index < len(self.ganbu_data_list):
            ganbu = self.ganbu_data_list[self.current_index]
            file_name = os.path.basename(self.lrmx_files[self.current_index]) if self.lrmx_files and self.lrmx_files[self.current_index] else "新建"
            modified_mark = "*" if self._has_unsaved_changes else ""
            self.setWindowTitle(f"{ganbu.XingMing or '未命名'} - {file_name}{modified_mark} ({self.current_index + 1}/{len(self.ganbu_data_list)}) - 干部任免审批表编辑器")
        else:
            self.setWindowTitle("干部任免审批表编辑器")

    def _new_file(self):
        if self._has_unsaved_changes:
            reply = QMessageBox.question(
                self, "未保存的更改",
                "当前有未保存的更改，是否保存?",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel
            )
            if reply == QMessageBox.StandardButton.Save:
                self._save_current()
            elif reply == QMessageBox.StandardButton.Cancel:
                return
        
        ganbu = create_empty_ganbu()
        ganbu.TianBiaoShiJian = datetime.now().strftime("%Y.%m")
        ganbu.JiSuanNianLingShiJian = datetime.now().strftime("%Y.%m")
        self.lrmx_files.append("")
        self.ganbu_data_list.append(ganbu)
        
        self._refresh_list()
        self.show_ganbu(len(self.ganbu_data_list) - 1)
        self._has_unsaved_changes = True
        self._update_title()

    def _refresh_list(self):
        self.file_list.clear()
        for i, ganbu in enumerate(self.ganbu_data_list):
            name = ganbu.XingMing or f"未命名 {i+1}"
            item = QListWidgetItem(f"{name} ({i+1})")
            if not self.lrmx_files[i]:
                item.setForeground(Qt.GlobalColor.blue)
            self.file_list.addItem(item)
        if self.current_index >= 0:
            self.file_list.setCurrentRow(self.current_index)

    def _save_current(self):
        if self.current_index < 0 or self.current_index >= len(self.ganbu_data_list):
            QMessageBox.information(self, "提示", "没有可保存的内容")
            return
        
        ganbu = self.detail_view.get_current_ganbu()
        if not ganbu:
            return
        
        file_path = self.lrmx_files[self.current_index]
        if not file_path:
            default_name = f"{ganbu.XingMing or '未命名'}.lrmx"
            file_path, _ = QFileDialog.getSaveFileName(
                self, "保存文件", default_name, "LRMX 文件 (*.lrmx)"
            )
            if not file_path:
                return
            self.lrmx_files[self.current_index] = file_path
        
        if write_lrmx(ganbu, file_path):
            self._has_unsaved_changes = False
            self._refresh_list()
            self._update_title()
            self.statusBar().showMessage(f"已保存: {os.path.basename(file_path)}")
        else:
            QMessageBox.critical(self, "错误", "保存失败")

    def _save_as(self):
        if self.current_index < 0 or self.current_index >= len(self.ganbu_data_list):
            QMessageBox.information(self, "提示", "没有可保存的内容")
            return
        
        ganbu = self.detail_view.get_current_ganbu()
        if not ganbu:
            return
        
        default_name = f"{ganbu.XingMing or '未命名'}.lrmx"
        file_path, _ = QFileDialog.getSaveFileName(
            self, "另存为", default_name, "LRMX 文件 (*.lrmx)"
        )
        if not file_path:
            return
        
        if write_lrmx(ganbu, file_path):
            self.lrmx_files[self.current_index] = file_path
            self._has_unsaved_changes = False
            self._refresh_list()
            self._update_title()
            self.statusBar().showMessage(f"已保存: {os.path.basename(file_path)}")
        else:
            QMessageBox.critical(self, "错误", "保存失败")

    def _export_current_word(self):
        if self.current_index < 0 or self.current_index >= len(self.ganbu_data_list):
            QMessageBox.information(self, "提示", "请先选择要导出的干部")
            return
        
        ganbu = self.detail_view.get_current_ganbu()
        if not ganbu:
            return
        
        default_name = f"{ganbu.XingMing or '未命名'}-任免审批表.docx"
        file_path, _ = QFileDialog.getSaveFileName(
            self, "导出Word", default_name, "Word文档 (*.docx)"
        )
        if not file_path:
            return
        
        template_path = "./resources/spbmb1.docx"
        if create_word_doc_docx(ganbu, template_path, file_path):
            self.statusBar().showMessage(f"已导出: {os.path.basename(file_path)}")
            QMessageBox.information(self, "成功", f"Word文档已导出:\\n{file_path}")
        else:
            QMessageBox.critical(self, "错误", "导出失败")

    def _print_preview(self):
        if self.current_index < 0 or self.current_index >= len(self.ganbu_data_list):
            QMessageBox.information(self, "提示", "请先选择要预览的干部")
            return
        
        ganbu = self.detail_view.get_current_ganbu()
        if not ganbu:
            return
        
        temp_dir = tempfile.gettempdir()
        temp_file = os.path.join(temp_dir, f"{ganbu.XingMing or 'preview'}-preview.docx")
        template_path = "./resources/spbmb1.docx"
        
        if create_word_doc_docx(ganbu, template_path, temp_file):
            QDesktopServices.openUrl(QUrl.fromLocalFile(temp_file))
            self.statusBar().showMessage("已打开预览")
        else:
            QMessageBox.critical(self, "错误", "生成预览失败")

    def _batch_modify(self):
        if not self.ganbu_data_list:
            QMessageBox.information(self, "提示", "请先打开包含人员的文件夹")
            return
        
        dialog = BatchModifyDialog(self, self.ganbu_data_list)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self._refresh_list()
            if self.current_index >= 0:
                self.show_ganbu(self.current_index)
            self._has_unsaved_changes = True
            self._update_title()
            QMessageBox.information(self, "成功", "批量修改已完成")

    def _sort_items(self):
        if not self.ganbu_data_list:
            QMessageBox.information(self, "提示", "没有可排序的内容")
            return
        
        sort_options = ["按姓名排序", "按年龄排序", "按参加工作时间排序"]
        choice, ok = QInputDialog.getItem(self, "排序", "选择排序方式:", sort_options, 0, False)
        if not ok:
            return
        
        combined = list(zip(self.lrmx_files, self.ganbu_data_list))
        
        if choice == "按姓名排序":
            combined.sort(key=lambda x: x[1].XingMing if x[1] and x[1].XingMing else "")
        elif choice == "按年龄排序":
            combined.sort(key=lambda x: x[1].NianLing if x[1] else 0, reverse=True)
        elif choice == "按参加工作时间排序":
            combined.sort(key=lambda x: x[1].CanJiaGongZuoShiJian if x[1] and x[1].CanJiaGongZuoShiJian else "")
        
        self.lrmx_files = [x[0] for x in combined]
        self.ganbu_data_list = [x[1] for x in combined]
        
        self._refresh_list()
        if self.ganbu_data_list:
            self.show_ganbu(0)

    def open_folder(self):
        if self._has_unsaved_changes:
            reply = QMessageBox.question(
                self, "未保存的更改",
                "是否保存当前的更改?",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel
            )
            if reply == QMessageBox.StandardButton.Save:
                self._save_current()
            elif reply == QMessageBox.StandardButton.Cancel:
                return
        
        folder_path = QFileDialog.getExistingDirectory(self, "选择LRMX文件的目录")
        if folder_path:
            self.base_folder_path = folder_path
            self.statusBar().showMessage("扫描中...")
            QApplication.processEvents()
            self.lrmx_files = scan_directory(folder_path)
            self.ganbu_data_list = []
            if not self.lrmx_files:
                QMessageBox.information(self, "提示", "该目录下没有找到LRMX文件")
                self.statusBar().showMessage("未找到文件")
                return
            self.statusBar().showMessage("解析中...")
            for f_path in self.lrmx_files:
                ganbu = parse_lrmx(f_path)
                self.ganbu_data_list.append(ganbu)
            self._refresh_list()
            first_valid_idx = next((i for i, g in enumerate(self.ganbu_data_list) if g), -1)
            if first_valid_idx != -1:
                self.show_ganbu(first_valid_idx)
            self.statusBar().showMessage(f"已加载 {len(self.ganbu_data_list)} 个文件")
            self._has_unsaved_changes = False

    def show_ganbu(self, index):
        if not 0 <= index < len(self.ganbu_data_list):
            return
        self.current_index = index
        ganbu = self.ganbu_data_list[index]
        if ganbu:
            self.detail_view.display_ganbu(ganbu)
        else:
            self.detail_view.clear_view()
        self._has_unsaved_changes = False
        self._update_title()
        self.file_list.setCurrentRow(index)

    def start_batch_word(self):
        if not self.lrmx_files:
            QMessageBox.information(self, "提示", "没有文件可导出")
            return

        dialog = BatchExportDialog(self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        output_dir = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if not output_dir:
            return

        if dialog.export_mode == "single":
            self._export_batch_merged(dialog.output_filename, output_dir)
        else:
            self.statusBar().showMessage("正在导出...")
            self.worker = WorkerThread(self.lrmx_files, self.base_folder_path, "word", output_dir)
            self.worker.progress.connect(lambda idx, msg: self.statusBar().showMessage(f"{msg}"))
            self.worker.finished.connect(lambda result: QMessageBox.information(self, "完成", result))
            self.worker.start()

    def _export_batch_merged(self, filename, output_dir):
        if not self.ganbu_data_list:
            QMessageBox.information(self, "提示", "没有可导出的人员数据")
            return

        template_path = "./resources/spbmb1.docx"
        output_path = os.path.join(output_dir, filename)

        from docx import Document
        from docx.oxml.ns import qn

        try:
            merged_doc = Document()
            merged_doc.core_properties.title = "干部任免审批表汇总"

            for idx, ganbu in enumerate(self.ganbu_data_list):
                if not ganbu:
                    continue

                self.statusBar().showMessage(f"正在处理: {ganbu.XingMing or f'人员{idx+1}'}")
                QApplication.processEvents()

                template_doc = Document(template_path)

                for p in template_doc.paragraphs:
                    if "填表人：" in "".join(run.text for run in p.runs):
                        for r_idx in range(len(p.runs)-1, -1, -1):
                            p._element.remove(p.runs[r_idx]._element)
                        p.add_run(f"填表人：{ganbu.TianBiaoRen or ''}")
                        break

                if len(template_doc.tables) >= 3:
                    from core.word_writer_docx import (
                        add_picture_to_cell_preserve_format, set_cell_text_preserve_paragraph,
                        set_edu_cell_preserve_format, fill_jianli_cell_autofit,
                        fill_jiangcheng_cell_autofit, set_edu_data_in_cell_preserve_format,
                        set_cell_text_and_format, set_cell_border, clean_text_for_match,
                        WD_PARAGRAPH_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT, WD_LINE_SPACING,
                        WD_ROW_HEIGHT_RULE, Pt, Cm
                    )

                    main_table, other_table = template_doc.tables[1], template_doc.tables[2]

                    add_picture_to_cell_preserve_format(main_table, 0, 7, ganbu.ZhaoPian)
                    set_cell_text_preserve_paragraph(main_table, 0, 2, ganbu.XingMing)
                    set_cell_text_preserve_paragraph(main_table, 0, 4, ganbu.XingBie)
                    csny_text = f"{ganbu.ChuShengNianYue[0:6]}（{ganbu.NianLing}岁）" if len(ganbu.ChuShengNianYue or "") >= 6 else f"（{ganbu.NianLing}岁）"
                    set_cell_text_preserve_paragraph(main_table, 0, 6, csny_text)
                    set_cell_text_preserve_paragraph(main_table, 1, 2, ganbu.MinZu)
                    set_cell_text_preserve_paragraph(main_table, 1, 4, ganbu.JiGuan)
                    set_cell_text_preserve_paragraph(main_table, 1, 6, ganbu.ChuShengDi)
                    set_cell_text_preserve_paragraph(main_table, 2, 2, ganbu.RuDangShiJian)
                    set_cell_text_preserve_paragraph(main_table, 2, 4, ganbu.CanJiaGongZuoShiJian)
                    set_cell_text_preserve_paragraph(main_table, 2, 6, ganbu.JianKangZhuangKuang)
                    set_cell_text_preserve_paragraph(main_table, 3, 2, ganbu.ZhuanYeJiShuZhiWu)
                    set_cell_text_preserve_paragraph(main_table, 3, 5, ganbu.ShuXiZhuanYeYouHeZhuanChang)
                    set_edu_cell_preserve_format(main_table, 6, 3, ganbu.ZaiZhiJiaoYu_XueLi, ganbu.ZaiZhiJiaoYu_XueWei)
                    set_edu_cell_preserve_format(main_table, 6, 6, ganbu.ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi, ganbu.ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi)
                    set_cell_text_preserve_paragraph(main_table, 8, 3, ganbu.XianRenZhiWu)
                    set_cell_text_preserve_paragraph(main_table, 9, 3, ganbu.NiRenZhiWu)
                    set_cell_text_preserve_paragraph(main_table, 10, 3, ganbu.NiMianZhiWu)
                    fill_jianli_cell_autofit(main_table, 11, 1, ganbu.JianLi)

                    qrz_edu_xlxw_filled, qrz_edu_byyx_filled = False, False
                    zz_edu_xlxw_filled, zz_edu_byyx_filled = False, False
                    for i, row in enumerate(main_table.rows):
                        if not (4 <= i <= 7): continue
                        cells = row.cells
                        for j, cell in enumerate(cells):
                            text = clean_text_for_match(cell.text)
                            if not text: continue
                            if text == "全日制教育" and not qrz_edu_xlxw_filled and j + 1 < len(cells):
                                set_edu_data_in_cell_preserve_format(cells[j + 1], ganbu.QuanRiZhiJiaoYu_XueLi, ganbu.QuanRiZhiJiaoYu_XueWei); qrz_edu_xlxw_filled = True
                            elif text == "毕业院校系及专业" and not qrz_edu_byyx_filled and j + 1 < len(cells):
                                set_edu_data_in_cell_preserve_format(cells[j + 1], ganbu.QuanRiZhiJiaoYu_XueLi_BiYeYuanXiaoXi, ganbu.QuanRiZhiJiaoYu_XueWei_BiYeYuanXiaoXi); qrz_edu_byyx_filled = True
                            elif text == "在职教育" and not zz_edu_xlxw_filled and j + 1 < len(cells):
                                set_edu_data_in_cell_preserve_format(cells[j + 1], ganbu.ZaiZhiJiaoYu_XueLi, ganbu.ZaiZhiJiaoYu_XueWei); zz_edu_xlxw_filled = True
                            elif text == "毕业院校系及专业" and qrz_edu_byyx_filled and not zz_edu_byyx_filled and j + 1 < len(cells):
                                set_edu_data_in_cell_preserve_format(cells[j + 1], ganbu.ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi, ganbu.ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi); zz_edu_byyx_filled = True

                    fill_jiangcheng_cell_autofit(other_table, 0, 1, ganbu.JiangChengQingKuang)
                    set_cell_text_preserve_paragraph(other_table, 1, 1, ganbu.NianDuKaoHeJieGuo)
                    set_cell_text_preserve_paragraph(other_table, 2, 1, ganbu.RenMianLiYou)

                    for element in template_doc.element.body:
                        merged_doc.element.body.append(element)

                    if idx < len(self.ganbu_data_list) - 1:
                        merged_doc.add_page_break()

            merged_doc.save(output_path)
            self.statusBar().showMessage("导出完成")
            QMessageBox.information(self, "成功", f"已导出合并文档:\n{output_path}")
        except Exception as e:
            self.statusBar().showMessage("导出失败")
            QMessageBox.critical(self, "错误", f"导出失败:\n{str(e)}")
            import traceback
            traceback.print_exc()

    def export_excel(self):
        if not self.lrmx_files:
            QMessageBox.information(self, "提示", "没有文件可导出")
            return
        output_dir = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if not output_dir:
            return
        self.statusBar().showMessage("正在导出Excel...")
        self.worker = WorkerThread(self.lrmx_files, self.base_folder_path, "excel", output_dir)
        self.worker.progress.connect(lambda idx, msg: self.statusBar().showMessage(msg))
        self.worker.finished.connect(lambda result: QMessageBox.information(self, "完成", result))
        self.worker.start()

    def _show_about(self):
        about_text = """
        干部任免审批表编辑器 - 优化版

        功能:
        - 读取和编辑LRMX文件
        - 导出Word文档
        - 批量处理
        - 排序等功能
        
        技术: PyQt 6
        """
        QMessageBox.about(self, "关于", about_text)

    def _delete_current(self):
        if self.current_index < 0 or self.current_index >= len(self.ganbu_data_list):
            QMessageBox.information(self, "提示", "没有可删除的内容")
            return
        
        ganbu = self.ganbu_data_list[self.current_index]
        name = ganbu.XingMing if ganbu and ganbu.XingMing else "未命名人员"
        
        reply = QMessageBox.question(
            self, "确认删除",
            f"确定要删除人员 \"{name}\" 吗？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        
        # 删除当前项
        del self.ganbu_data_list[self.current_index]
        del self.lrmx_files[self.current_index]
        
        # 更新索引
        if len(self.ganbu_data_list) > 0:
            if self.current_index >= len(self.ganbu_data_list):
                self.current_index = len(self.ganbu_data_list) - 1
            self.show_ganbu(self.current_index)
        else:
            self.current_index = -1
            self.detail_view.clear_view()
        
        self._refresh_list()
        self._has_unsaved_changes = True
        self._update_title()
        self.statusBar().showMessage("已删除当前人员")
    
    def closeEvent(self, event):
        if self._has_unsaved_changes:
            reply = QMessageBox.question(
                self, "未保存的更改",
                "是否保存当前的更改?",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel
            )
            if reply == QMessageBox.StandardButton.Save:
                self._save_current()
            elif reply == QMessageBox.StandardButton.Cancel:
                event.ignore()
                return
        if self.worker and self.worker.isRunning():
            self.worker.terminate()
            self.worker.wait()
        event.accept()


def run_optimized_app():
    app = QApplication(sys.argv)
    window = OptimizedMainWindow()
    window.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    run_optimized_app()