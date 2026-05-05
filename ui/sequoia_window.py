# LrmxForPython/ui/sequoia_window.py (完整版 - 支持编辑、新建、保存等功能)
import sys
import os
import base64
import tempfile
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFrame, QSplitter, QScrollArea,
    QGroupBox, QFormLayout, QGridLayout, QLineEdit, QTextEdit,
    QTableWidget, QTableWidgetItem, QHeaderView, QSizePolicy, QSpacerItem,
    QFileDialog, QMessageBox, QListWidget, QListWidgetItem, QComboBox,
    QDateEdit, QSpinBox, QCheckBox, QDialog, QDialogButtonBox, QTabWidget
)
from PySide6.QtGui import QIcon, QPixmap, QFont, QFontMetrics, QDesktopServices
from PySide6.QtCore import Qt, QSize, Signal, QThread, QDate

from core.lrmx_parser import parse_lrmx
from core.lrmx_writer import write_lrmx, create_empty_ganbu
from core.word_writer_docx import create_word_doc_docx
from core.excel_writer import create_excel_export
from models.ganbu import GanBu
from models.jianli import JianLi
from models.jiatingchengyuan import JiaTingChengYuan
from ui.main_window import scan_directory
from utils.tools import calculate_age, get_date_from_id

MACOS_STYLE_SHEET = """
QWidget {
    font-family: ".SF NS Text", "PingFang SC", "Helvetica Neue", "Arial", sans-serif;
    background-color: #F9F9F9;
    color: #333333;
}
QMainWindow { background-color: #ECECEC; }
#SidebarWidget { background-color: #E8E8EC; border-right: 1px solid #D1D1D6; }
#SidebarWidget QPushButton {
    background-color: transparent; border: none; color: #333333;
    padding: 10px 15px; text-align: left; font-size: 13px;
    border-radius: 6px; margin: 2px 8px;
}
#SidebarWidget QPushButton:hover { background-color: #DCDCE0; }
#SidebarWidget QPushButton:checked { background-color: #007AFF; color: white; font-weight: bold; }
#SidebarWidget QPushButton::icon { padding-right: 10px; }
#SidebarWidget QLabel {
    color: #8A8A8E; font-size: 11px; font-weight: bold;
    padding: 15px 15px 5px 15px; text-transform: uppercase;
}
#MainContentWidget, QScrollArea { background-color: #FFFFFF; border: none; }
QGroupBox {
    background-color: #FFFFFF; border: 1px solid #E0E0E0;
    border-radius: 8px; margin-top: 15px; font-size: 14px; font-weight: bold;
}
QGroupBox::title {
    subcontrol-origin: margin; subcontrol-position: top left;
    padding: 5px 10px; color: #1C1C1E;
}
QLineEdit, QTextEdit {
    border: 1px solid #D0D0D0; border-radius: 5px; padding: 8px;
    background-color: #FFFFFF; font-size: 13px;
}
QLineEdit:read-only, QTextEdit:read-only { background-color: #F0F0F0; border: 1px solid #E0E0E0; }
QTextEdit[readOnly="true"] { padding-top: 6px; padding-bottom: 6px; }
QTableWidget {
    border: 1px solid #E0E0E0; border-radius: 5px; gridline-color: #E0E0E0; font-size: 13px;
}
QHeaderView::section {
    background-color: #F2F2F7; padding: 6px; border: none;
    border-bottom: 1px solid #E0E0E0; font-weight: bold;
}
QPushButton {
    background-color: #F0F0F0; border: 1px solid #C0C0C0;
    border-radius: 6px; padding: 8px 15px; font-size: 13px;
}
QPushButton:hover { background-color: #E0E0E0; }
QPushButton:pressed { background-color: #D0D0D0; }
QPushButton:disabled { background-color: #F8F8F8; color: #B0B0B0; }
QPushButton#primaryBtn {
    background-color: #007AFF; color: white; border: none;
}
QPushButton#primaryBtn:hover { background-color: #0062CC; }
QListWidget {
    border: 1px solid #E0E0E0; border-radius: 5px; background-color: #FFFFFF;
}
QListWidget::item { padding: 8px; border-bottom: 1px solid #F0F0F0; }
QListWidget::item:selected { background-color: #007AFF; color: white; }
QListWidget::item:hover { background-color: #F0F0F0; }
QTabWidget::pane { border: 1px solid #E0E0E0; border-radius: 5px; }
QTabBar::tab { padding: 8px 16px; margin-right: 2px; }
QTabBar::tab:selected { background-color: #FFFFFF; border-bottom: 2px solid #007AFF; }
QTabBar::tab:!selected { background-color: #F0F0F0; }
"""

def get_icon(name):
    return QIcon()

class SidebarButton(QPushButton):
    def __init__(self, text, icon_name=""):
        super().__init__(text)
        if icon_name: self.setIcon(get_icon(icon_name))
        self.setCheckable(True)
        self.setAutoExclusive(True)
        self.setIconSize(QSize(18, 18))
        self.setCursor(Qt.CursorShape.PointingHandCursor)

class SidebarWidget(QWidget):
    action_triggered = Signal(str)
    def __init__(self):
        super().__init__()
        self.setObjectName("SidebarWidget")
        self.layout = QVBoxLayout(self)
        self.layout.setContentsMargins(0, 10, 0, 10)
        self.layout.setSpacing(0)
        self._add_group("文件", [
            ("新建", "new", "new_file"), ("打开文件夹", "open", "open_file"),
            ("保存", "save", "save_file"), ("另存为", "save_as", "save_as_file"),
            ("导出Word", "word", "export_word"), ("打印预览", "print", "print_preview"),
        ])
        self._add_group("编辑", [
            ("添加简历条目", "add_jianli", "add_jianli"),
            ("添加家庭成员", "add_jiating", "add_jiating"),
            ("删除简历条目", "del_jianli", "del_jianli"),
            ("删除家庭成员", "del_jiating", "del_jiating"),
        ])
        self._add_group("处理", [
            ("批量修改", "edit", "batch_modify"), ("批量导出 Word", "word", "batch_word"),
            ("输出 Excel", "excel", "export_excel"),
        ])
        self._add_group("导航", [
            ("上一个", "prev", "prev_item"), ("下一个", "next", "next_item"),
            ("人员排序", "sort", "sort_items"),
        ])
        self.layout.addStretch()
        first_button = self.findChild(QPushButton)
        if first_button: first_button.setChecked(True)

    def _add_group(self, title, buttons_info):
        self.layout.addWidget(QLabel(title))
        for text, icon, action_id in buttons_info:
            btn = SidebarButton(text, icon)
            btn.clicked.connect(lambda checked, aid=action_id: self.action_triggered.emit(aid))
            self.layout.addWidget(btn)

class JianLiEditDialog(QDialog):
    def __init__(self, parent=None, jianli=None):
        super().__init__(parent)
        self.setWindowTitle("编辑简历条目")
        self.setMinimumWidth(400)
        self.jianli = jianli if jianli else JianLi()
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        
        self.start_edit = QLineEdit(self.jianli.KaiShiNianYue)
        self.start_edit.setPlaceholderText("如: 2000.09")
        form.addRow("开始年月:", self.start_edit)
        
        self.end_edit = QLineEdit(self.jianli.JieSuNianYue)
        self.end_edit.setPlaceholderText("如: 2004.07 或 至今")
        form.addRow("结束年月:", self.end_edit)
        
        self.content_edit = QTextEdit()
        self.content_edit.setPlainText(self.jianli.JingLi)
        self.content_edit.setPlaceholderText("经历描述...")
        self.content_edit.setMaximumHeight(100)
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
    def __init__(self, parent=None, jtcy=None):
        super().__init__(parent)
        self.setWindowTitle("编辑家庭成员")
        self.setMinimumWidth(450)
        self.jtcy = jtcy if jtcy else JiaTingChengYuan()
        self.setup_ui()
        
    def setup_ui(self):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        
        self.chengwei_edit = QLineEdit(self.jtcy.ChengWei)
        self.chengwei_edit.setPlaceholderText("如: 妻子、儿子、父亲等")
        form.addRow("称谓:", self.chengwei_edit)
        
        self.xingming_edit = QLineEdit(self.jtcy.XingMing)
        form.addRow("姓名:", self.xingming_edit)
        
        self.birth_edit = QLineEdit(self.jtcy.ChuShengRiQi)
        self.birth_edit.setPlaceholderText("如: 198001")
        form.addRow("出生年月:", self.birth_edit)
        
        self.zzmm_combo = QComboBox()
        self.zzmm_combo.setEditable(True)
        self.zzmm_items = ["中共党员", "中共预备党员", "共青团员", "群众", "民主党派成员"]
        self.zzmm_combo.addItems(self.zzmm_items)
        if self.jtcy.ZhengZhiMianMao:
            self.zzmm_combo.setCurrentText(self.jtcy.ZhengZhiMianMao)
        form.addRow("政治面貌:", self.zzmm_combo)
        
        self.gzdw_edit = QLineEdit(self.jtcy.GongZuoDanWeiJiZhiWu)
        self.gzdw_edit.setPlaceholderText("工作单位及职务")
        form.addRow("工作单位及职务:", self.gzdw_edit)
        
        layout.addLayout(form)
        
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        
    def get_jtcy(self):
        jtcy = JiaTingChengYuan()
        jtcy.ChengWei = self.chengwei_edit.text().strip()
        jtcy.XingMing = self.xingming_edit.text().strip()
        jtcy.ChuShengRiQi = self.birth_edit.text().strip()
        jtcy.ZhengZhiMianMao = self.zzmm_combo.currentText().strip()
        jtcy.GongZuoDanWeiJiZhiWu = self.gzdw_edit.text().strip()
        return jtcy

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
        self.main_layout.setSpacing(15)
        self._is_edit_mode = True
        self._current_ganbu = None
        self._create_basic_info_group()
        self._create_education_group()
        self._create_zhiwu_group()
        self._create_jianli_group()
        self._create_jiating_group()
        self._create_submission_info_group()
        self.main_layout.addStretch()

    def _create_field(self, read_only=False):
        field = QLineEdit()
        field.setReadOnly(read_only)
        field.textChanged.connect(self._on_data_changed)
        return field

    def _create_grid_field_helper(self, label_text):
        label = QLabel(label_text + ":")
        label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        field = self._create_field()
        return label, field

    def _create_basic_info_group(self):
        group = QGroupBox("基本信息")
        group_layout = QVBoxLayout(group)
        top_h_layout = QHBoxLayout()
        grid_widget = QWidget()
        grid_layout = QGridLayout(grid_widget)
        grid_layout.setContentsMargins(0, 0, 0, 0)
        grid_layout.setHorizontalSpacing(15); grid_layout.setVerticalSpacing(12)

        l_xingming, self.f_xingming = self._create_grid_field_helper("姓名")
        l_xingbie, self.f_xingbie = self._create_grid_field_helper("性别")
        l_csny, self.f_csny = self._create_grid_field_helper("出生年月")
        grid_layout.addWidget(l_xingming, 0, 0); grid_layout.addWidget(self.f_xingming, 0, 1)
        grid_layout.addWidget(l_xingbie, 0, 2); grid_layout.addWidget(self.f_xingbie, 0, 3)
        grid_layout.addWidget(l_csny, 0, 4); grid_layout.addWidget(self.f_csny, 0, 5)

        l_minzu, self.f_minzu = self._create_grid_field_helper("民族")
        l_jiguan, self.f_jiguan = self._create_grid_field_helper("籍贯")
        l_csd, self.f_csd = self._create_grid_field_helper("出生地")
        grid_layout.addWidget(l_minzu, 1, 0); grid_layout.addWidget(self.f_minzu, 1, 1)
        grid_layout.addWidget(l_jiguan, 1, 2); grid_layout.addWidget(self.f_jiguan, 1, 3)
        grid_layout.addWidget(l_csd, 1, 4); grid_layout.addWidget(self.f_csd, 1, 5)

        l_rdsj, self.f_rdsj = self._create_grid_field_helper("入党时间")
        l_cjgzsj, self.f_cjgzsj = self._create_grid_field_helper("参加工作")
        l_jkzk, self.f_jkzk = self._create_grid_field_helper("健康状况")
        grid_layout.addWidget(l_rdsj, 2, 0); grid_layout.addWidget(self.f_rdsj, 2, 1)
        grid_layout.addWidget(l_cjgzsj, 2, 2); grid_layout.addWidget(self.f_cjgzsj, 2, 3)
        grid_layout.addWidget(l_jkzk, 2, 4); grid_layout.addWidget(self.f_jkzk, 2, 5)

        l_zyjszw, self.f_zyjszw = self._create_grid_field_helper("专业技术职务")
        l_sxzy, self.f_sxzy = self._create_grid_field_helper("熟悉专业专长")
        grid_layout.addWidget(l_zyjszw, 3, 0); grid_layout.addWidget(self.f_zyjszw, 3, 1)
        grid_layout.addWidget(l_sxzy, 3, 2); grid_layout.addWidget(self.f_sxzy, 3, 3, 1, 3)

        grid_layout.setColumnStretch(1, 1); grid_layout.setColumnStretch(3, 1)
        grid_layout.setColumnStretch(5, 1); grid_layout.setColumnStretch(0, 0)
        grid_layout.setColumnStretch(2, 0); grid_layout.setColumnStretch(4, 0)

        top_h_layout.addWidget(grid_widget, 4)
        
        photo_container = QWidget()
        photo_layout = QVBoxLayout(photo_container)
        photo_layout.setContentsMargins(0, 0, 0, 0)
        photo_label = QLabel("照片")
        photo_label.setFixedSize(130, 173)
        photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        photo_label.setStyleSheet("border: 1px dashed #AAAAAA; background-color: #F0F0F0;")
        self.f_zhaopian = photo_label
        photo_layout.addWidget(photo_label)
        
        btn_load_photo = QPushButton("选择照片")
        btn_load_photo.setMaximumWidth(130)
        btn_load_photo.clicked.connect(self._load_photo)
        photo_layout.addWidget(btn_load_photo)
        
        top_h_layout.addWidget(photo_container, 0, Qt.AlignmentFlag.AlignTop)
        group_layout.addLayout(top_h_layout)
        self.main_layout.addWidget(group)

    def _create_education_group(self):
        group = QGroupBox("学历学位")
        layout = QGridLayout(group)
        layout.setHorizontalSpacing(15); layout.setVerticalSpacing(6)

        def create_edu_label(text):
            label = QLabel(text + ":")
            label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            return label
        def create_two_line_field_widget():
            widget = QWidget(); v_layout = QVBoxLayout(widget)
            v_layout.setContentsMargins(0,0,0,0); v_layout.setSpacing(2)
            line1 = self._create_field(); line2 = self._create_field()
            v_layout.addWidget(line1); v_layout.addWidget(line2)
            return widget, line1, line2

        qrz_label = create_edu_label("全日制教育")
        qrz_field_widget, self.f_qrz_xl, self.f_qrz_xw = create_two_line_field_widget()
        qrz_byyx_label = create_edu_label("毕业院校系")
        qrz_byyx_widget, self.f_qrz_byyx_xl, self.f_qrz_byyx_xw = create_two_line_field_widget()
        layout.addWidget(qrz_label, 0,0,2,1); layout.addWidget(qrz_field_widget,0,1,2,1)
        layout.addWidget(qrz_byyx_label,0,2,2,1); layout.addWidget(qrz_byyx_widget,0,3,2,1)

        zz_label = create_edu_label("在职教育")
        zz_field_widget, self.f_zz_xl, self.f_zz_xw = create_two_line_field_widget()
        zz_byyx_label = create_edu_label("毕业院校系")
        zz_byyx_widget, self.f_zz_byyx_xl, self.f_zz_byyx_xw = create_two_line_field_widget()
        layout.addWidget(zz_label,2,0,2,1); layout.addWidget(zz_field_widget,2,1,2,1)
        layout.addWidget(zz_byyx_label,2,2,2,1); layout.addWidget(zz_byyx_widget,2,3,2,1)
        layout.setColumnStretch(1,1); layout.setColumnStretch(3,3)
        self.main_layout.addWidget(group)

    def _create_zhiwu_group(self):
        group = QGroupBox("职务信息")
        layout = QFormLayout(group)
        layout.setHorizontalSpacing(20); layout.setVerticalSpacing(10)
        layout.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
        layout.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)
        self.f_xrzw = self._create_field(); self.f_nrzw = self._create_field()
        self.f_nmzw = self._create_field()
        layout.addRow("现任职务:", self.f_xrzw); layout.addRow("拟任职务:", self.f_nrzw)
        layout.addRow("拟免职务:", self.f_nmzw)
        
        self.f_jiangcheng = QTextEdit()
        self.f_jiangcheng.setMaximumHeight(60)
        self.f_jiangcheng.textChanged.connect(self._on_data_changed)
        layout.addRow("奖惩情况:", self.f_jiangcheng)
        
        self.f_ndkhjg = self._create_field()
        layout.addRow("年度考核结果:", self.f_ndkhjg)
        
        self.f_rmly = QTextEdit()
        self.f_rmly.setMaximumHeight(60)
        self.f_rmly.textChanged.connect(self._on_data_changed)
        layout.addRow("任免理由:", self.f_rmly)
        
        self.main_layout.addWidget(group)

    def _create_jianli_group(self):
        group = QGroupBox("简    历")
        layout = QVBoxLayout(group)
        
        btn_layout = QHBoxLayout()
        btn_add = QPushButton("添加条目")
        btn_add.clicked.connect(self._add_jianli_item)
        btn_edit = QPushButton("编辑选中")
        btn_edit.clicked.connect(self._edit_jianli_item)
        btn_del = QPushButton("删除选中")
        btn_del.clicked.connect(self._del_jianli_item)
        btn_layout.addWidget(btn_add)
        btn_layout.addWidget(btn_edit)
        btn_layout.addWidget(btn_del)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)
        
        self.f_jianli = QTextEdit()
        self.f_jianli.setMinimumHeight(200)
        self.f_jianli.textChanged.connect(self._on_data_changed)
        layout.addWidget(self.f_jianli)
        self.main_layout.addWidget(group)

    def _create_jiating_group(self):
        group = QGroupBox("家庭成员")
        layout = QVBoxLayout(group)
        
        btn_layout = QHBoxLayout()
        btn_add = QPushButton("添加成员")
        btn_add.clicked.connect(self._add_jiating_item)
        btn_edit = QPushButton("编辑选中")
        btn_edit.clicked.connect(self._edit_jiating_item)
        btn_del = QPushButton("删除选中")
        btn_del.clicked.connect(self._del_jiating_item)
        btn_layout.addWidget(btn_add)
        btn_layout.addWidget(btn_edit)
        btn_layout.addWidget(btn_del)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)
        
        self.f_jiating = QTableWidget()
        self.f_jiating.setColumnCount(5)
        self.f_jiating.setHorizontalHeaderLabels(["称谓","姓名","年龄","政治面貌","工作单位及职务"])
        self.f_jiating.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.f_jiating.horizontalHeader().setStretchLastSection(True)
        self.f_jiating.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.f_jiating.setAlternatingRowColors(True)
        self.f_jiating.setMinimumHeight(150)
        self.f_jiating.cellDoubleClicked.connect(self._edit_jiating_item)
        layout.addWidget(self.f_jiating)
        self.main_layout.addWidget(group)

    def _create_submission_info_group(self):
        group = QGroupBox("呈报单位及填报信息")
        layout = QGridLayout(group)
        layout.setHorizontalSpacing(15)
        layout.setVerticalSpacing(12)

        l_chengbaodanwei, self.f_chengbaodanwei = self._create_grid_field_helper("呈报单位")
        layout.addWidget(l_chengbaodanwei, 0, 0)
        layout.addWidget(self.f_chengbaodanwei, 0, 1, 1, 7)

        l_shenfenzheng, self.f_shenfenzheng = self._create_grid_field_helper("身份证号")
        l_jisuanageshijian, self.f_jisuanageshijian = self._create_grid_field_helper("年龄计算至")
        l_tianbiaoshijian, self.f_tianbiaoshijian = self._create_grid_field_helper("填表时间")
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
        layout.setColumnStretch(0, 0)
        layout.setColumnStretch(2, 0)
        layout.setColumnStretch(4, 0)
        layout.setColumnStretch(6, 0)

        self.main_layout.addWidget(group)

    def _on_data_changed(self):
        if self._current_ganbu:
            self._sync_ui_to_ganbu()
            self.data_changed.emit()

    def _load_photo(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "选择照片", "", "图片文件 (*.png *.jpg *.jpeg *.bmp)"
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
            current_text = self.f_jianli.toPlainText()
            new_line = f"{jl.KaiShiNianYue}--{jl.JieSuNianYue}  {jl.JingLi}"
            if current_text:
                self.f_jianli.setPlainText(current_text + "\n" + new_line)
            else:
                self.f_jianli.setPlainText(new_line)

    def _edit_jianli_item(self):
        QMessageBox.information(self, "提示", "请直接在文本框中编辑简历内容，或删除后重新添加。")

    def _del_jianli_item(self):
        self.f_jianli.clear()

    def _add_jiating_item(self):
        dialog = JiaTingEditDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            jtcy = dialog.get_jtcy()
            if self._current_ganbu:
                if jtcy.ChuShengRiQi and len(jtcy.ChuShengRiQi) >= 6:
                    jtcy.NianLing = calculate_age(
                        jtcy.ChuShengRiQi,
                        self._current_ganbu.JiSuanNianLingShiJian,
                        self._current_ganbu.TianBiaoShiJian
                    )
                self._current_ganbu.JiaTingChengYuan.append(jtcy)
                self._refresh_jiating_table()
                self.data_changed.emit()

    def _edit_jiating_item(self):
        row = self.f_jiating.currentRow()
        if row < 0:
            QMessageBox.warning(self, "警告", "请先选择要编辑的成员。")
            return
        if self._current_ganbu and row < len(self._current_ganbu.JiaTingChengYuan):
            jtcy = self._current_ganbu.JiaTingChengYuan[row]
            dialog = JiaTingEditDialog(self, jtcy)
            if dialog.exec() == QDialog.DialogCode.Accepted:
                new_jtcy = dialog.get_jtcy()
                jtcy.ChengWei = new_jtcy.ChengWei
                jtcy.XingMing = new_jtcy.XingMing
                jtcy.ChuShengRiQi = new_jtcy.ChuShengRiQi
                jtcy.ZhengZhiMianMao = new_jtcy.ZhengZhiMianMao
                jtcy.GongZuoDanWeiJiZhiWu = new_jtcy.GongZuoDanWeiJiZhiWu
                if jtcy.ChuShengRiQi and len(jtcy.ChuShengRiQi) >= 6:
                    jtcy.NianLing = calculate_age(
                        jtcy.ChuShengRiQi,
                        self._current_ganbu.JiSuanNianLingShiJian,
                        self._current_ganbu.TianBiaoShiJian
                    )
                self._refresh_jiating_table()
                self.data_changed.emit()

    def _del_jiating_item(self):
        row = self.f_jiating.currentRow()
        if row < 0:
            QMessageBox.warning(self, "警告", "请先选择要删除的成员。")
            return
        if self._current_ganbu and row < len(self._current_ganbu.JiaTingChengYuan):
            reply = QMessageBox.question(
                self, "确认", f"确定要删除 {self._current_ganbu.JiaTingChengYuan[row].XingMing} 吗?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.Yes:
                del self._current_ganbu.JiaTingChengYuan[row]
                self._refresh_jiating_table()
                self.data_changed.emit()

    def _refresh_jiating_table(self):
        if not self._current_ganbu:
            return
        self.f_jiating.setRowCount(len(self._current_ganbu.JiaTingChengYuan))
        for row, jtcy in enumerate(self._current_ganbu.JiaTingChengYuan):
            self.f_jiating.setItem(row, 0, QTableWidgetItem(jtcy.ChengWei))
            self.f_jiating.setItem(row, 1, QTableWidgetItem(jtcy.XingMing))
            self.f_jiating.setItem(row, 2, QTableWidgetItem(str(jtcy.NianLing or '')))
            self.f_jiating.setItem(row, 3, QTableWidgetItem(jtcy.ZhengZhiMianMao))
            self.f_jiating.setItem(row, 4, QTableWidgetItem(jtcy.GongZuoDanWeiJiZhiWu))

    def _sync_ui_to_ganbu(self):
        if not self._current_ganbu:
            return
        g = self._current_ganbu
        g.XingMing = self.f_xingming.text()
        g.XingBie = self.f_xingbie.text()
        g.ChuShengNianYue = self.f_csny.text()
        g.MinZu = self.f_minzu.text()
        g.JiGuan = self.f_jiguan.text()
        g.ChuShengDi = self.f_csd.text()
        g.RuDangShiJian = self.f_rdsj.text()
        g.CanJiaGongZuoShiJian = self.f_cjgzsj.text()
        g.JianKangZhuangKuang = self.f_jkzk.text()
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
        
        if g.ShenFenZheng and len(g.ShenFenZheng) >= 15:
            if not g.ChuShengNianYue:
                g.ChuShengNianYue = get_date_from_id(g.ShenFenZheng)
        
        if g.ChuShengNianYue:
            g.NianLing = calculate_age(g.ChuShengNianYue, g.JiSuanNianLingShiJian, g.TianBiaoShiJian)

    def display_ganbu(self, ganbu: GanBu):
        self._current_ganbu = ganbu
        if not ganbu:
            self.clear_view()
            return
        
        self.f_xingming.blockSignals(True)
        self.f_xingbie.blockSignals(True)
        self.f_csny.blockSignals(True)
        
        self.f_xingming.setText(ganbu.XingMing)
        self.f_xingbie.setText(ganbu.XingBie)
        csny_text = f"{ganbu.ChuShengNianYue[0:6] if len(ganbu.ChuShengNianYue or '') >= 6 else ''}"
        self.f_csny.setText(csny_text)
        self.f_minzu.setText(ganbu.MinZu)
        self.f_jiguan.setText(ganbu.JiGuan)
        self.f_csd.setText(ganbu.ChuShengDi)
        self.f_rdsj.setText(ganbu.RuDangShiJian)
        self.f_cjgzsj.setText(ganbu.CanJiaGongZuoShiJian)
        self.f_jkzk.setText(ganbu.JianKangZhuangKuang)
        self.f_zyjszw.setText(ganbu.ZhuanYeJiShuZhiWu)
        self.f_sxzy.setText(ganbu.ShuXiZhuanYeYouHeZhuanChang)
        
        self.f_qrz_xl.setText(ganbu.QuanRiZhiJiaoYu_XueLi)
        self.f_qrz_xw.setText(ganbu.QuanRiZhiJiaoYu_XueWei)
        self.f_qrz_byyx_xl.setText(ganbu.QuanRiZhiJiaoYu_XueLi_BiYeYuanXiaoXi)
        self.f_qrz_byyx_xw.setText(ganbu.QuanRiZhiJiaoYu_XueWei_BiYeYuanXiaoXi)
        self.f_zz_xl.setText(ganbu.ZaiZhiJiaoYu_XueLi)
        self.f_zz_xw.setText(ganbu.ZaiZhiJiaoYu_XueWei)
        self.f_zz_byyx_xl.setText(ganbu.ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi)
        self.f_zz_byyx_xw.setText(ganbu.ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi)
        
        self.f_xrzw.setText(ganbu.XianRenZhiWu)
        self.f_nrzw.setText(ganbu.NiRenZhiWu)
        self.f_nmzw.setText(ganbu.NiMianZhiWu)
        self.f_jiangcheng.setPlainText(ganbu.JiangChengQingKuang)
        self.f_ndkhjg.setText(ganbu.NianDuKaoHeJieGuo)
        self.f_rmly.setPlainText(ganbu.RenMianLiYou)

        self.f_chengbaodanwei.setText(ganbu.ChengBaoDanWei)
        self.f_shenfenzheng.setText(ganbu.ShenFenZheng)
        self.f_jisuanageshijian.setText(ganbu.JiSuanNianLingShiJian)
        self.f_tianbiaoshijian.setText(ganbu.TianBiaoShiJian)
        self.f_tianbiaoren.setText(ganbu.TianBiaoRen)
        
        self.f_xingming.blockSignals(False)
        self.f_xingbie.blockSignals(False)
        self.f_csny.blockSignals(False)

        jianli_text = "\n".join([f"{jl.KaiShiNianYue}--{jl.JieSuNianYue}  {jl.JingLi}" for jl in ganbu.JianLi])
        self.f_jianli.blockSignals(True)
        self.f_jianli.setPlainText(jianli_text)
        self.f_jianli.blockSignals(False)
        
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
                self.f_zhaopian.setText("无照片")
                self.f_zhaopian.setPixmap(QPixmap())
        except Exception as e:
            print(f"Error loading photo: {e}")
            self.f_zhaopian.setText("照片加载失败")
            self.f_zhaopian.setPixmap(QPixmap())

    def clear_view(self):
        self._current_ganbu = None
        fields_to_clear_names = [
            'f_xingming', 'f_xingbie', 'f_csny', 'f_minzu', 'f_jiguan', 'f_csd',
            'f_rdsj', 'f_cjgzsj', 'f_jkzk', 'f_zyjszw', 'f_sxzy',
            'f_qrz_xl', 'f_qrz_xw', 'f_qrz_byyx_xl', 'f_qrz_byyx_xw',
            'f_zz_xl', 'f_zz_xw', 'f_zz_byyx_xl', 'f_zz_byyx_xw',
            'f_xrzw', 'f_nrzw', 'f_nmzw', 'f_ndkhjg',
            'f_chengbaodanwei', 'f_shenfenzheng', 'f_jisuanageshijian',
            'f_tianbiaoshijian', 'f_tianbiaoren'
        ]
        for field_name_str in fields_to_clear_names:
            if hasattr(self, field_name_str):
                field = getattr(self, field_name_str)
                if isinstance(field, QLineEdit):
                    field.clear()
        
        if hasattr(self, 'f_jianli'):
            self.f_jianli.clear()
        if hasattr(self, 'f_jiangcheng'):
            self.f_jiangcheng.clear()
        if hasattr(self, 'f_rmly'):
            self.f_rmly.clear()
        if hasattr(self, 'f_jiating'):
            self.f_jiating.setRowCount(0)
        if hasattr(self, 'f_zhaopian'):
            self.f_zhaopian.setText("照片")
            self.f_zhaopian.setPixmap(QPixmap())

    def get_current_ganbu(self):
        if self._current_ganbu:
            self._sync_ui_to_ganbu()
            
            jianli_text = self.f_jianli.toPlainText()
            lines = jianli_text.strip().split('\n')
            self._current_ganbu.JianLi = []
            for line in lines:
                line = line.strip()
                if not line:
                    continue
                import re
                parts = re.split(r'\s{2,}|--|——', line, 1)
                if len(parts) >= 1:
                    jl = JianLi()
                    time_part = parts[0].strip()
                    time_split = re.split(r'-|—', time_part, 1)
                    jl.KaiShiNianYue = time_split[0].strip().replace(" ", "")
                    jl.JieSuNianYue = time_split[1].strip().replace(" ", "") if len(time_split) > 1 else ""
                    jl.JingLi = parts[1].strip() if len(parts) > 1 else ""
                    self._current_ganbu.JianLi.append(jl)
        
        return self._current_ganbu

class SimpleWorkerThread(QThread):
    progress = Signal(int, str, str)
    finished = Signal(str)
    def __init__(self, files_to_process, base_path, task_type, output_base_dir):
        super().__init__()
        self.files_to_process = files_to_process
        self.base_path = base_path
        self.task_type = task_type
        self.output_base_dir = output_base_dir

    def run(self):
        template_path = "./resources/spbmb1.docx"
        ganbu_list_for_excel = []
        has_errors = False
        try:
            if self.task_type in ['convert', 'export']:
                for index, lrmx_path in enumerate(self.files_to_process):
                    self.progress.emit(index, "status", f"解析中 {os.path.basename(lrmx_path)}...")
                    ganbu = parse_lrmx(lrmx_path)
                    if ganbu:
                        ganbu_list_for_excel.append(ganbu)
                        if self.task_type == 'convert':
                            self.progress.emit(index, "status", f"生成中 {os.path.basename(lrmx_path)}...")
                            try:
                                relative_path = os.path.relpath(os.path.dirname(lrmx_path), start=self.base_path)
                            except ValueError:
                                relative_path = ""
                            if relative_path == ".":
                                relative_path = ""
                            file_name = os.path.basename(lrmx_path)
                            output_file_name = file_name.rsplit('.', 1)[0] + "-任免审批表.docx"
                            output_dir = os.path.join(self.output_base_dir, relative_path)
                            os.makedirs(output_dir, exist_ok=True)
                            output_path = os.path.join(output_dir, output_file_name)
                            create_word_doc_docx(ganbu, template_path, output_path)
                            self.progress.emit(index, "status", f"已生成: {output_file_name}")
                        else:
                            self.progress.emit(index, "status", f"已解析: {os.path.basename(lrmx_path)}")
                    else:
                        self.progress.emit(index, "status", f"解析失败: {os.path.basename(lrmx_path)}")
                        has_errors = True
                    QThread.msleep(20)
                if self.task_type == 'export' and ganbu_list_for_excel:
                    self.progress.emit(len(self.files_to_process), "status", "导出 Excel...")
                    output_path = os.path.join(self.output_base_dir, "JianLi_Export.xlsx")
                    os.makedirs(os.path.dirname(output_path), exist_ok=True)
                    create_excel_export(ganbu_list_for_excel, output_path)
                    self.progress.emit(len(self.files_to_process), "status", f"已导出: {output_path}")
            msg = "任务完成！" + (" (部分失败)" if has_errors else "")
            self.finished.emit(msg)
        except Exception as e:
            self.finished.emit(f"任务错误: {e}")

class SequoiaMainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("干部任免审批表编辑器")
        self.setGeometry(100, 100, 1200, 800)
        self.setStyleSheet(MACOS_STYLE_SHEET)
        self.lrmx_files = []
        self.ganbu_data_list = []
        self.current_index = -1
        self.base_folder_path = ""
        self.worker_thread = None
        self._has_unsaved_changes = False
        self._current_file_path = ""
        
        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.main_layout = QHBoxLayout(self.central_widget)
        self.main_layout.setContentsMargins(0, 0, 0, 0)
        self.main_layout.setSpacing(0)
        
        self._create_main_splitter()
        self.statusBar().showMessage("准备就绪。")

    def _create_main_splitter(self):
        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        
        sidebar_widget = QWidget()
        sidebar_layout = QVBoxLayout(sidebar_widget)
        sidebar_layout.setContentsMargins(0, 0, 0, 0)
        
        self.sidebar = SidebarWidget()
        self.sidebar.action_triggered.connect(self.handle_action)
        sidebar_layout.addWidget(self.sidebar)
        
        self.file_list = QListWidget()
        self.file_list.setMaximumWidth(200)
        self.file_list.itemClicked.connect(self._on_file_list_item_clicked)
        sidebar_layout.addWidget(self.file_list, 1)
        
        self.splitter.addWidget(sidebar_widget)
        
        self.detail_view = GanbuDetailView()
        self.detail_view.data_changed.connect(self._on_data_changed)
        self.splitter.addWidget(self.detail_view)
        
        self.splitter.setSizes([200, 1000])
        self.splitter.setStretchFactor(0, 0)
        self.splitter.setStretchFactor(1, 1)
        
        self.main_layout.addWidget(self.splitter)

    def _on_file_list_item_clicked(self, item):
        index = self.file_list.row(item)
        if index != self.current_index:
            if self._has_unsaved_changes:
                reply = QMessageBox.question(
                    self, "未保存的更改",
                    "当前有未保存的更改，是否保存？",
                    QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel
                )
                if reply == QMessageBox.StandardButton.Save:
                    self._save_current()
                elif reply == QMessageBox.StandardButton.Cancel:
                    return
            self.show_ganbu(index)

    def _on_data_changed(self):
        self._has_unsaved_changes = True
        self._update_window_title()

    def _update_window_title(self):
        if self.current_index >= 0 and self.current_index < len(self.ganbu_data_list):
            ganbu = self.ganbu_data_list[self.current_index]
            file_name = os.path.basename(self.lrmx_files[self.current_index]) if self.lrmx_files else "新建"
            modified = " *" if self._has_unsaved_changes else ""
            self.setWindowTitle(f"{ganbu.XingMing or '未命名'} - {file_name}{modified} ({self.current_index + 1}/{len(self.lrmx_files)})")
        else:
            self.setWindowTitle("干部任免审批表编辑器")

    def handle_action(self, action_id):
        if action_id == "new_file":
            self._new_file()
        elif action_id == "open_file":
            self.open_folder()
        elif action_id == "save_file":
            self._save_current()
        elif action_id == "save_as_file":
            self._save_as()
        elif action_id == "export_word":
            self._export_current_word()
        elif action_id == "print_preview":
            self._print_preview()
        elif action_id == "add_jianli":
            self.detail_view._add_jianli_item()
        elif action_id == "add_jiating":
            self.detail_view._add_jiating_item()
        elif action_id == "del_jianli":
            self.detail_view._del_jianli_item()
        elif action_id == "del_jiating":
            self.detail_view._del_jiating_item()
        elif action_id == "prev_item":
            self.show_ganbu(self.current_index - 1)
        elif action_id == "next_item":
            self.show_ganbu(self.current_index + 1)
        elif action_id == "batch_word":
            self.start_conversion()
        elif action_id == "export_excel":
            self.export_resumes()
        elif action_id == "batch_modify":
            self._batch_modify()
        elif action_id == "sort_items":
            self._sort_items()
        else:
            QMessageBox.information(self, "提示", f"功能 '{action_id}' 尚未实现。")

    def _new_file(self):
        if self._has_unsaved_changes:
            reply = QMessageBox.question(
                self, "未保存的更改",
                "当前有未保存的更改，是否保存？",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel
            )
            if reply == QMessageBox.StandardButton.Save:
                self._save_current()
            elif reply == QMessageBox.StandardButton.Cancel:
                return
        
        ganbu = create_empty_ganbu()
        self.lrmx_files.append("")
        self.ganbu_data_list.append(ganbu)
        
        self._refresh_file_list()
        self.show_ganbu(len(self.ganbu_data_list) - 1)
        self._has_unsaved_changes = True
        self._update_window_title()

    def _refresh_file_list(self):
        self.file_list.clear()
        for i, ganbu in enumerate(self.ganbu_data_list):
            name = ganbu.XingMing if ganbu and ganbu.XingMing else f"未命名 {i+1}"
            item = QListWidgetItem(name)
            if not self.lrmx_files[i]:
                item.setForeground(Qt.GlobalColor.blue)
            self.file_list.addItem(item)
        if self.current_index >= 0:
            self.file_list.setCurrentRow(self.current_index)

    def _save_current(self):
        if self.current_index < 0 or self.current_index >= len(self.ganbu_data_list):
            QMessageBox.warning(self, "警告", "没有可保存的内容。")
            return
        
        ganbu = self.detail_view.get_current_ganbu()
        if not ganbu:
            return
        
        file_path = self.lrmx_files[self.current_index]
        if not file_path:
            file_path, _ = QFileDialog.getSaveFileName(
                self, "保存文件", f"{ganbu.XingMing or '未命名'}.lrmx", "LRMX文件 (*.lrmx)"
            )
            if not file_path:
                return
            self.lrmx_files[self.current_index] = file_path
        
        if write_lrmx(ganbu, file_path):
            self._has_unsaved_changes = False
            self._refresh_file_list()
            self._update_window_title()
            self.statusBar().showMessage(f"已保存: {file_path}")
        else:
            QMessageBox.critical(self, "错误", f"保存失败: {file_path}")

    def _save_as(self):
        if self.current_index < 0 or self.current_index >= len(self.ganbu_data_list):
            QMessageBox.warning(self, "警告", "没有可保存的内容。")
            return
        
        ganbu = self.detail_view.get_current_ganbu()
        if not ganbu:
            return
        
        file_path, _ = QFileDialog.getSaveFileName(
            self, "另存为", f"{ganbu.XingMing or '未命名'}.lrmx", "LRMX文件 (*.lrmx)"
        )
        if not file_path:
            return
        
        if write_lrmx(ganbu, file_path):
            self.lrmx_files[self.current_index] = file_path
            self._has_unsaved_changes = False
            self._refresh_file_list()
            self._update_window_title()
            self.statusBar().showMessage(f"已保存: {file_path}")
        else:
            QMessageBox.critical(self, "错误", f"保存失败: {file_path}")

    def _export_current_word(self):
        if self.current_index < 0 or self.current_index >= len(self.ganbu_data_list):
            QMessageBox.warning(self, "警告", "请先选择要导出的干部。")
            return
        
        ganbu = self.detail_view.get_current_ganbu()
        if not ganbu:
            return
        
        file_path, _ = QFileDialog.getSaveFileName(
            self, "导出Word", f"{ganbu.XingMing or '未命名'}-任免审批表.docx", "Word文档 (*.docx)"
        )
        if not file_path:
            return
        
        template_path = "./resources/spbmb1.docx"
        if create_word_doc_docx(ganbu, template_path, file_path):
            self.statusBar().showMessage(f"已导出: {file_path}")
            QMessageBox.information(self, "成功", f"Word文档已导出:\n{file_path}")
        else:
            QMessageBox.critical(self, "错误", f"导出失败: {file_path}")

    def _print_preview(self):
        if self.current_index < 0 or self.current_index >= len(self.ganbu_data_list):
            QMessageBox.warning(self, "警告", "请先选择要预览的干部。")
            return
        
        ganbu = self.detail_view.get_current_ganbu()
        if not ganbu:
            return
        
        temp_dir = tempfile.gettempdir()
        temp_file = os.path.join(temp_dir, f"{ganbu.XingMing or 'preview'}_preview.docx")
        
        template_path = "./resources/spbmb1.docx"
        if create_word_doc_docx(ganbu, template_path, temp_file):
            QDesktopServices.openUrl(QUrl.fromLocalFile(temp_file))
            self.statusBar().showMessage(f"已打开预览: {temp_file}")
        else:
            QMessageBox.critical(self, "错误", "生成预览失败。")

    def _batch_modify(self):
        if not self.ganbu_data_list:
            QMessageBox.warning(self, "警告", "请先打开包含干部信息的文件夹。")
            return
        
        dialog = BatchModifyDialog(self, self.ganbu_data_list)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self._refresh_file_list()
            if self.current_index >= 0:
                self.show_ganbu(self.current_index)
            self._has_unsaved_changes = True
            self._update_window_title()
            QMessageBox.information(self, "完成", "批量修改已完成。")

    def _sort_items(self):
        if not self.ganbu_data_list:
            QMessageBox.warning(self, "警告", "没有可排序的内容。")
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
        
        self._refresh_file_list()
        if self.ganbu_data_list:
            self.show_ganbu(0)

    def open_folder(self):
        if self._has_unsaved_changes:
            reply = QMessageBox.question(
                self, "未保存的更改",
                "当前有未保存的更改，是否保存？",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel
            )
            if reply == QMessageBox.StandardButton.Save:
                self._save_current()
            elif reply == QMessageBox.StandardButton.Cancel:
                return
        
        folder_path = QFileDialog.getExistingDirectory(self, "选择包含 .lrmx 文件的文件夹")
        if folder_path:
            self.base_folder_path = folder_path
            self.statusBar().showMessage("扫描中...")
            QApplication.processEvents()
            self.lrmx_files = scan_directory(folder_path)
            self.ganbu_data_list = []
            if not self.lrmx_files:
                QMessageBox.information(self, "提示", "未找到 .lrmx 文件。")
                self.statusBar().showMessage("未找到 .lrmx 文件。")
                return
            self.statusBar().showMessage(f"找到 {len(self.lrmx_files)} 个，解析中...")
            QApplication.processEvents()
            for f_path in self.lrmx_files:
                self.ganbu_data_list.append(parse_lrmx(f_path))
            self._refresh_file_list()
            first_valid_index = next((i for i, v in enumerate(self.ganbu_data_list) if v), -1)
            if first_valid_index != -1:
                self.show_ganbu(first_valid_index)
            else:
                self.statusBar().showMessage("所有文件解析失败。")
                self.detail_view.clear_view()
            self.statusBar().showMessage(f"已加载 {len(self.lrmx_files)} 个文件。")
            self._has_unsaved_changes = False

    def show_ganbu(self, index):
        if not 0 <= index < len(self.ganbu_data_list):
            return
        self.current_index = index
        ganbu = self.ganbu_data_list[index]
        file_name = os.path.basename(self.lrmx_files[index]) if self.lrmx_files and self.lrmx_files[index] else "新建"
        if ganbu:
            self.detail_view.display_ganbu(ganbu)
        else:
            self.detail_view.clear_view()
        self._has_unsaved_changes = False
        self._update_window_title()
        self.file_list.setCurrentRow(index)

    def update_status(self, index, col_key, value):
        self.statusBar().showMessage(f"进度: {value}")
        QApplication.processEvents()

    def task_finished(self, message):
        QMessageBox.information(self, "完成", message)
        self.statusBar().showMessage(message)
        self.worker_thread = None

    def _start_worker(self, task_type):
        if not self.lrmx_files:
            QMessageBox.warning(self, "警告", "请先打开文件夹。")
            return
        if self.worker_thread and self.worker_thread.isRunning():
            QMessageBox.warning(self, "警告", "任务正在运行。")
            return
        default_path = f"./output/{'docx' if task_type == 'convert' else 'excel'}"
        prompt = "选择 Word 输出文件夹" if task_type == 'convert' else "选择 Excel 输出文件夹"
        output_base_dir = QFileDialog.getExistingDirectory(self, prompt, default_path)
        if not output_base_dir:
            return
        self.statusBar().showMessage("任务开始...")
        self.worker_thread = SimpleWorkerThread(self.lrmx_files, self.base_folder_path, task_type, output_base_dir)
        self.worker_thread.progress.connect(self.update_status)
        self.worker_thread.finished.connect(self.task_finished)
        self.worker_thread.start()

    def start_conversion(self):
        self._start_worker('convert')

    def export_resumes(self):
        self._start_worker('export')

    def closeEvent(self, event):
        if self._has_unsaved_changes:
            reply = QMessageBox.question(
                self, '未保存的更改',
                "当前有未保存的更改，是否保存？",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel
            )
            if reply == QMessageBox.StandardButton.Save:
                self._save_current()
            elif reply == QMessageBox.StandardButton.Cancel:
                event.ignore()
                return
        
        if self.worker_thread and self.worker_thread.isRunning():
            reply = QMessageBox.question(
                self, '退出',
                "任务正在运行，确定要退出吗？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.Yes:
                self.worker_thread.requestInterruption()
                self.worker_thread.wait(3000)
                event.accept()
            else:
                event.ignore()
        else:
            event.accept()


class BatchModifyDialog(QDialog):
    def __init__(self, parent, ganbu_list):
        super().__init__(parent)
        self.setWindowTitle("批量修改")
        self.setMinimumWidth(500)
        self.ganbu_list = ganbu_list
        self.setup_ui()
    
    def setup_ui(self):
        layout = QVBoxLayout(self)
        
        label = QLabel("选择要修改的干部:")
        layout.addWidget(label)
        
        self.ganbu_list_widget = QListWidget()
        self.ganbu_list_widget.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        for i, ganbu in enumerate(self.ganbu_list):
            if ganbu:
                item = QListWidgetItem(f"{ganbu.XingMing or '未命名'} ({i+1})")
                item.setData(Qt.ItemDataRole.UserRole, i)
                self.ganbu_list_widget.addItem(item)
        layout.addWidget(self.ganbu_list_widget)
        
        btn_select_all = QPushButton("全选")
        btn_select_all.clicked.connect(self.ganbu_list_widget.selectAll)
        layout.addWidget(btn_select_all)
        
        form_group = QGroupBox("修改内容")
        form_layout = QFormLayout(form_group)
        
        self.field_combo = QComboBox()
        self.field_combo.addItems([
            "呈报单位", "填表人", "填表时间", "年龄计算时点"
        ])
        form_layout.addRow("修改字段:", self.field_combo)
        
        self.value_edit = QLineEdit()
        form_layout.addRow("新值:", self.value_edit)
        
        layout.addWidget(form_group)
        
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
    
    def accept(self):
        selected_indices = []
        for item in self.ganbu_list_widget.selectedItems():
            selected_indices.append(item.data(Qt.ItemDataRole.UserRole))
        
        if not selected_indices:
            QMessageBox.warning(self, "警告", "请至少选择一个干部。")
            return
        
        field_map = {
            "呈报单位": "ChengBaoDanWei",
            "填表人": "TianBiaoRen",
            "填表时间": "TianBiaoShiJian",
            "年龄计算时点": "JiSuanNianLingShiJian"
        }
        
        field_name = field_map.get(self.field_combo.currentText())
        new_value = self.value_edit.text()
        
        if not field_name:
            return
        
        for idx in selected_indices:
            if 0 <= idx < len(self.ganbu_list) and self.ganbu_list[idx]:
                setattr(self.ganbu_list[idx], field_name, new_value)
        
        super().accept()


from PySide6.QtWidgets import QInputDialog
from PySide6.QtCore import QUrl


def run_sequoia_app():
    app = QApplication(sys.argv)
    window = SequoiaMainWindow()
    window.show()
    sys.exit(app.exec())
