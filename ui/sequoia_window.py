# LrmxForPython/ui/sequoia_window.py (修正版 v10 - 调整底部信息布局)
import sys
import os
import base64
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFrame, QSplitter, QScrollArea,
    QGroupBox, QFormLayout, QGridLayout, QLineEdit, QTextEdit,
    QTableWidget, QTableWidgetItem, QHeaderView, QSizePolicy, QSpacerItem,
    QFileDialog, QMessageBox
)
from PySide6.QtGui import QIcon, QPixmap, QFont, QFontMetrics
from PySide6.QtCore import Qt, QSize, Signal, QThread

# 导入您现有的核心逻辑
from core.lrmx_parser import parse_lrmx
from core.word_writer_docx import create_word_doc_docx
from core.excel_writer import create_excel_export
from models.ganbu import GanBu, JiaTingChengYuan, JianLi
from ui.main_window import scan_directory

# --- macOS 风格 QSS (简化版) ---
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
            ("新建", "new", "new_file"), ("打开", "open", "open_file"),
            ("保存", "save", "save_file"), ("另存为", "save_as", "save_as_file"),
            ("打印预览", "print", "print_preview"),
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

class GanbuDetailView(QScrollArea):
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
        self._create_basic_info_group()
        self._create_education_group()
        self._create_zhiwu_group()
        self._create_jianli_group()
        self._create_jiating_group()
        self._create_submission_info_group() # <-- 新增方法调用
        self.main_layout.addStretch()

    def _create_field_read_only(self):
        field = QLineEdit()
        field.setReadOnly(True)
        return field

    def _create_grid_field_helper(self, label_text):
        label = QLabel(label_text + ":")
        label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        field = self._create_field_read_only()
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
        photo_label = QLabel("照片"); photo_label.setFixedSize(130, 173)
        photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        photo_label.setStyleSheet("border: 1px dashed #AAAAAA; background-color: #F0F0F0;")
        self.f_zhaopian = photo_label
        top_h_layout.addWidget(photo_label, 0, Qt.AlignmentFlag.AlignTop)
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
            line1 = self._create_field_read_only(); line2 = self._create_field_read_only()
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
        self.f_xrzw = self._create_field_read_only(); self.f_nrzw = self._create_field_read_only()
        self.f_nmzw = self._create_field_read_only()
        layout.addRow("现任职务:", self.f_xrzw); layout.addRow("拟任职务:", self.f_nrzw)
        layout.addRow("拟免职务:", self.f_nmzw)
        self.main_layout.addWidget(group)

    def _create_jianli_group(self):
        group = QGroupBox("简    历")
        layout = QVBoxLayout(group)
        self.f_jianli = QTextEdit(); self.f_jianli.setReadOnly(True); self.f_jianli.setMinimumHeight(200)
        layout.addWidget(self.f_jianli)
        self.main_layout.addWidget(group)

    def _create_jiating_group(self):
        group = QGroupBox("家庭成员")
        layout = QVBoxLayout(group)
        self.f_jiating = QTableWidget(); self.f_jiating.setColumnCount(5)
        self.f_jiating.setHorizontalHeaderLabels(["称谓","姓名","年龄","政治面貌","工作单位及职务"])
        self.f_jiating.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.f_jiating.horizontalHeader().setStretchLastSection(True)
        self.f_jiating.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.f_jiating.setAlternatingRowColors(True); self.f_jiating.setMinimumHeight(150)
        layout.addWidget(self.f_jiating)
        self.main_layout.addWidget(group)

    # --- 新增方法：创建呈报单位及填报信息组 ---
    def _create_submission_info_group(self):
        group = QGroupBox("呈报单位及填报信息")
        layout = QGridLayout(group) # 使用 QGridLayout
        layout.setHorizontalSpacing(15)
        layout.setVerticalSpacing(12)

        # 第 0 行: 呈报单位
        l_chengbaodanwei, self.f_chengbaodanwei = self._create_grid_field_helper("呈报单位")
        layout.addWidget(l_chengbaodanwei, 0, 0)
        layout.addWidget(self.f_chengbaodanwei, 0, 1, 1, 7) # 跨越后续所有列 (假设共8列: 0-1标, 2-3 值, 4-5标, 6-7值)

        # 第 1 行: 身份证号, 年龄计算时点, 填表时间, 填表人
        l_shenfenzheng, self.f_shenfenzheng = self._create_grid_field_helper("身份证号")
        l_jisuanageshijian, self.f_jisuanageshijian = self._create_grid_field_helper("年龄计算至") # 标签改为“年龄计算至”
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

        # 设置列拉伸
        layout.setColumnStretch(1, 3) # 身份证号字段
        layout.setColumnStretch(3, 1) # 年龄计算时点字段
        layout.setColumnStretch(5, 1) # 填表时间字段
        layout.setColumnStretch(7, 1) # 填表人字段
        # 确保标签列不拉伸
        layout.setColumnStretch(0, 0)
        layout.setColumnStretch(2, 0)
        layout.setColumnStretch(4, 0)
        layout.setColumnStretch(6, 0)

        self.main_layout.addWidget(group)

    def display_ganbu(self, ganbu: GanBu):
        if not ganbu: self.clear_view(); return
        self.f_xingming.setText(ganbu.XingMing); self.f_xingbie.setText(ganbu.XingBie)
        csny_text = f"{ganbu.ChuShengNianYue[0:6]} ({ganbu.NianLing}岁)" if len(ganbu.ChuShengNianYue or "") >= 6 else f"({ganbu.NianLing}岁)"
        self.f_csny.setText(csny_text)
        self.f_minzu.setText(ganbu.MinZu); self.f_jiguan.setText(ganbu.JiGuan)
        self.f_csd.setText(ganbu.ChuShengDi); self.f_rdsj.setText(ganbu.RuDangShiJian)
        self.f_cjgzsj.setText(ganbu.CanJiaGongZuoShiJian); self.f_jkzk.setText(ganbu.JianKangZhuangKuang)
        self.f_zyjszw.setText(ganbu.ZhuanYeJiShuZhiWu); self.f_sxzy.setText(ganbu.ShuXiZhuanYeYouHeZhuanChang)
        
        self.f_qrz_xl.setText(ganbu.QuanRiZhiJiaoYu_XueLi); self.f_qrz_xw.setText(ganbu.QuanRiZhiJiaoYu_XueWei)
        self.f_qrz_byyx_xl.setText(ganbu.QuanRiZhiJiaoYu_XueLi_BiYeYuanXiaoXi); self.f_qrz_byyx_xw.setText(ganbu.QuanRiZhiJiaoYu_XueWei_BiYeYuanXiaoXi)
        self.f_zz_xl.setText(ganbu.ZaiZhiJiaoYu_XueLi); self.f_zz_xw.setText(ganbu.ZaiZhiJiaoYu_XueWei)
        self.f_zz_byyx_xl.setText(ganbu.ZaiZhiJiaoYu_XueLi_BiYeYuanXiaoXi); self.f_zz_byyx_xw.setText(ganbu.ZaiZhiJiaoYu_XueWei_BiYeYuanXiaoXi)
        
        self.f_xrzw.setText(ganbu.XianRenZhiWu); self.f_nrzw.setText(ganbu.NiRenZhiWu)
        self.f_nmzw.setText(ganbu.NiMianZhiWu)

        # --- 新增：填充呈报单位及填报信息 ---
        self.f_chengbaodanwei.setText(ganbu.ChengBaoDanWei)
        self.f_shenfenzheng.setText(ganbu.ShenFenZheng)
        self.f_jisuanageshijian.setText(ganbu.JiSuanNianLingShiJian)
        self.f_tianbiaoshijian.setText(ganbu.TianBiaoShiJian)
        self.f_tianbiaoren.setText(ganbu.TianBiaoRen)
        # --- 结束新增 ---

        jianli_text = "\n".join([f"{jl.KaiShiNianYue}--{jl.JieSuNianYue}  {jl.JingLi}" for jl in ganbu.JianLi])
        self.f_jianli.setText(jianli_text)
        self.f_jiating.setRowCount(len(ganbu.JiaTingChengYuan))
        for row, jtcy in enumerate(ganbu.JiaTingChengYuan):
            self.f_jiating.setItem(row, 0, QTableWidgetItem(jtcy.ChengWei))
            self.f_jiating.setItem(row, 1, QTableWidgetItem(jtcy.XingMing))
            self.f_jiating.setItem(row, 2, QTableWidgetItem(str(jtcy.NianLing)))
            self.f_jiating.setItem(row, 3, QTableWidgetItem(jtcy.ZhengZhiMianMao))
            self.f_jiating.setItem(row, 4, QTableWidgetItem(jtcy.GongZuoDanWeiJiZhiWu))
        try:
            if ganbu.ZhaoPian:
                image_data = base64.b64decode(ganbu.ZhaoPian.replace("\r", "").replace("\n", ""))
                pixmap = QPixmap(); pixmap.loadFromData(image_data)
                self.f_zhaopian.setPixmap(pixmap.scaled(self.f_zhaopian.size(), Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
            else: self.f_zhaopian.setText("无照片"); self.f_zhaopian.setPixmap(QPixmap())
        except Exception as e: print(f"Error loading photo: {e}"); self.f_zhaopian.setText("照片加载失败"); self.f_zhaopian.setPixmap(QPixmap())

    def clear_view(self):
        # List all QLineEdit attributes that need to be cleared
        fields_to_clear_names = [
            'f_xingming', 'f_xingbie', 'f_csny', 'f_minzu', 'f_jiguan', 'f_csd',
            'f_rdsj', 'f_cjgzsj', 'f_jkzk', 'f_zyjszw', 'f_sxzy',
            'f_qrz_xl', 'f_qrz_xw', 'f_qrz_byyx_xl', 'f_qrz_byyx_xw',
            'f_zz_xl', 'f_zz_xw', 'f_zz_byyx_xl', 'f_zz_byyx_xw',
            'f_xrzw', 'f_nrzw', 'f_nmzw',
            'f_chengbaodanwei', 'f_shenfenzheng', 'f_jisuanageshijian',
            'f_tianbiaoshijian', 'f_tianbiaoren'
        ]
        for field_name_str in fields_to_clear_names:
            if hasattr(self, field_name_str):
                field = getattr(self, field_name_str)
                if isinstance(field, QLineEdit):
                    field.clear()
        
        if hasattr(self, 'f_jianli'): self.f_jianli.clear()
        if hasattr(self, 'f_jiating'): self.f_jiating.setRowCount(0)
        if hasattr(self, 'f_zhaopian'):
            self.f_zhaopian.setText("照片"); self.f_zhaopian.setPixmap(QPixmap())

class SimpleWorkerThread(QThread):
    progress = Signal(int, str, str)
    finished = Signal(str)
    def __init__(self, files_to_process, base_path, task_type, output_base_dir):
        super().__init__()
        self.files_to_process = files_to_process; self.base_path = base_path
        self.task_type = task_type; self.output_base_dir = output_base_dir

    def run(self):
        template_path = "./resources/spbmb1.docx"; ganbu_list_for_excel = []; has_errors = False
        try:
            if self.task_type in ['convert', 'export']:
                for index, lrmx_path in enumerate(self.files_to_process):
                    self.progress.emit(index, "status", f"解析中 {os.path.basename(lrmx_path)}...")
                    ganbu = parse_lrmx(lrmx_path)
                    if ganbu:
                        ganbu_list_for_excel.append(ganbu)
                        if self.task_type == 'convert':
                            self.progress.emit(index, "status", f"生成中 {os.path.basename(lrmx_path)}...")
                            try: relative_path = os.path.relpath(os.path.dirname(lrmx_path), start=self.base_path)
                            except ValueError: relative_path = ""
                            if relative_path == ".": relative_path = ""
                            file_name = os.path.basename(lrmx_path)
                            output_file_name = file_name.rsplit('.', 1)[0] + "-任免审批表.docx"
                            output_dir = os.path.join(self.output_base_dir, relative_path)
                            os.makedirs(output_dir, exist_ok=True)
                            output_path = os.path.join(output_dir, output_file_name)
                            create_word_doc_docx(ganbu, template_path, output_path)
                            self.progress.emit(index, "status", f"已生成: {output_file_name}")
                        else: self.progress.emit(index, "status", f"已解析: {os.path.basename(lrmx_path)}")
                    else: self.progress.emit(index, "status", f"解析失败: {os.path.basename(lrmx_path)}"); has_errors = True
                    QThread.msleep(20)
                if self.task_type == 'export' and ganbu_list_for_excel:
                    self.progress.emit(len(self.files_to_process), "status", "导出 Excel...")
                    output_path = os.path.join(self.output_base_dir, "JianLi_Export.xlsx")
                    os.makedirs(os.path.dirname(output_path), exist_ok=True)
                    create_excel_export(ganbu_list_for_excel, output_path)
                    self.progress.emit(len(self.files_to_process), "status", f"已导出: {output_path}")
            msg = "任务完成！" + (" (部分失败)" if has_errors else "")
            self.finished.emit(msg)
        except Exception as e: self.finished.emit(f"任务错误: {e}")

class SequoiaMainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("干部任免审批表转换 (Sequoia 风格)")
        self.setGeometry(100, 100, 1000, 750)
        self.setStyleSheet(MACOS_STYLE_SHEET)
        self.lrmx_files = []; self.ganbu_data_list = []; self.current_index = -1
        self.base_folder_path = ""; self.worker_thread = None
        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.main_layout = QHBoxLayout(self.central_widget)
        self.main_layout.setContentsMargins(0, 0, 0, 0); self.main_layout.setSpacing(0)
        self.sidebar = SidebarWidget(); self.sidebar.action_triggered.connect(self.handle_action)
        self.detail_view = GanbuDetailView()
        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.splitter.addWidget(self.sidebar); self.splitter.addWidget(self.detail_view)
        self.splitter.setSizes([180, 820]); self.splitter.setStretchFactor(0, 0)
        self.splitter.setStretchFactor(1, 1)
        self.sidebar.setMinimumWidth(160); self.sidebar.setMaximumWidth(300)
        self.main_layout.addWidget(self.splitter)
        self.statusBar().showMessage("准备就绪。")

    def handle_action(self, action_id):
        print(f"Action triggered: {action_id}")
        if action_id == "open_file": self.open_folder()
        elif action_id == "prev_item": self.show_ganbu(self.current_index - 1)
        elif action_id == "next_item": self.show_ganbu(self.current_index + 1)
        elif action_id == "batch_word": self.start_conversion()
        elif action_id == "export_excel": self.export_resumes()
        else: QMessageBox.information(self, "提示", f"功能 '{action_id}' 尚未实现。")

    def open_folder(self):
        folder_path = QFileDialog.getExistingDirectory(self, "选择包含 .lrmx 文件的文件夹")
        if folder_path:
            self.base_folder_path = folder_path
            self.statusBar().showMessage(f"扫描中..."); QApplication.processEvents()
            self.lrmx_files = scan_directory(folder_path)
            self.ganbu_data_list = []
            if not self.lrmx_files:
                QMessageBox.information(self, "提示", "未找到 .lrmx 文件。")
                self.statusBar().showMessage("未找到 .lrmx 文件."); return
            self.statusBar().showMessage(f"找到 {len(self.lrmx_files)} 个，解析中..."); QApplication.processEvents()
            for f_path in self.lrmx_files: self.ganbu_data_list.append(parse_lrmx(f_path))
            first_valid_index = next((i for i, v in enumerate(self.ganbu_data_list) if v), -1)
            if first_valid_index != -1: self.show_ganbu(first_valid_index)
            else: self.statusBar().showMessage("所有文件解析失败。"); self.detail_view.clear_view()
            self.statusBar().showMessage(f"已加载 {len(self.lrmx_files)} 个文件。")

    def show_ganbu(self, index):
        if not 0 <= index < len(self.ganbu_data_list): return
        self.current_index = index
        ganbu = self.ganbu_data_list[index]
        file_name = os.path.basename(self.lrmx_files[index])
        if ganbu:
            self.detail_view.display_ganbu(ganbu)
            self.setWindowTitle(f"{ganbu.XingMing} - {file_name} ({index + 1}/{len(self.lrmx_files)})")
        else:
            self.detail_view.clear_view()
            self.setWindowTitle(f"解析失败 - {file_name} ({index + 1}/{len(self.lrmx_files)})")

    def update_status(self, index, col_key, value):
        self.statusBar().showMessage(f"进度: {value}"); QApplication.processEvents()

    def task_finished(self, message):
        QMessageBox.information(self, "完成", message)
        self.statusBar().showMessage(message); self.worker_thread = None

    def _start_worker(self, task_type):
        if not self.lrmx_files: QMessageBox.warning(self, "警告", "请先打开文件夹。"); return
        if self.worker_thread and self.worker_thread.isRunning(): QMessageBox.warning(self, "警告", "任务正在运行。"); return
        default_path = f"./output/{'docx' if task_type == 'convert' else 'excel'}"
        prompt = "选择 Word 输出文件夹" if task_type == 'convert' else "选择 Excel 输出文件夹"
        output_base_dir = QFileDialog.getExistingDirectory(self, prompt, default_path)
        if not output_base_dir: return
        self.statusBar().showMessage("任务开始...")
        self.worker_thread = SimpleWorkerThread(self.lrmx_files, self.base_folder_path, task_type, output_base_dir)
        self.worker_thread.progress.connect(self.update_status)
        self.worker_thread.finished.connect(self.task_finished)
        self.worker_thread.start()

    def start_conversion(self): self._start_worker('convert')
    def export_resumes(self): self._start_worker('export')

    def closeEvent(self, event):
        if self.worker_thread and self.worker_thread.isRunning():
            reply = QMessageBox.question(self, '退出', "任务正在运行，确定要退出吗？",
                                       QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                       QMessageBox.StandardButton.No)
            if reply == QMessageBox.StandardButton.Yes:
                self.worker_thread.requestInterruption(); self.worker_thread.wait(3000); event.accept()
            else: event.ignore()
        else: event.accept()

# --- 运行主程序 ---
def run_sequoia_app():
    app = QApplication(sys.argv)
    window = SequoiaMainWindow()
    window.show()
    sys.exit(app.exec())