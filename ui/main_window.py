# LrmxToWord_Python/ui/main_window.py

import sys
import os
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGroupBox, QLabel, QLineEdit, QPushButton, QTableWidget,
    QTableWidgetItem, QFileDialog, QHeaderView, QMessageBox
)
from PySide6.QtCore import Qt, QThread, Signal

from core.lrmx_parser import parse_lrmx
from core.word_writer_docx import create_word_doc_docx
from core.excel_writer import create_excel_export
from models.ganbu import GanBu

def scan_directory(path: str) -> list[str]:
    """递归扫描 .lrmx 文件。"""
    lrmx_files = []
    try:
        for entry in os.scandir(path):
            if entry.is_dir():
                lrmx_files.extend(scan_directory(entry.path))
            elif entry.is_file() and entry.name.lower().endswith(".lrmx"):
                lrmx_files.append(os.path.abspath(entry.path)) # 使用绝对路径
    except OSError as e:
        print(f"扫描目录时出错: {path} - {e}")
    return lrmx_files

class WorkerThread(QThread):
    progress = Signal(int, str, str)
    finished = Signal(str)

    def __init__(self, files_to_process, base_path, task_type, output_base_dir):
        super().__init__()
        self.files_to_process = files_to_process
        self.base_path = base_path # 需要基准路径来计算相对路径
        self.task_type = task_type
        self.output_base_dir = output_base_dir

    def run(self):
        try:
            if self.task_type == 'convert':
                self._run_conversion()
            elif self.task_type == 'export':
                self._run_export()
            self.finished.emit("任务完成！")
        except Exception as e:
            self.finished.emit(f"任务出错: {e}")

    def _run_conversion(self):
        template_path = "./resources/spbmb1.docx"
        output_base_dir = self.output_base_dir

        for index, lrmx_path in enumerate(self.files_to_process):
            self.progress.emit(index, "word", "正在处理...")
            ganbu = parse_lrmx(lrmx_path)
            if ganbu:
                try:
                    relative_path = os.path.relpath(os.path.dirname(lrmx_path), start=self.base_path)
                    if relative_path == ".": relative_path = "" # 避免输出 ".\"
                except ValueError:
                    # 如果不在同一驱动器或无法计算相对路径，则使用无子目录结构
                    relative_path = ""
                    
                file_name = os.path.basename(lrmx_path)
                output_file_name = file_name.rsplit('.', 1)[0] + "-任免审批表.docx"
                output_dir = os.path.join(output_base_dir, relative_path)
                output_path = os.path.join(output_dir, output_file_name)
                
                create_word_doc_docx(ganbu, template_path, output_path)
                
                if os.path.exists(output_path):
                    self.progress.emit(index, "word", os.path.abspath(output_path))
                else:
                    self.progress.emit(index, "word", "转换失败")
            else:
                self.progress.emit(index, "word", "解析失败")
            QThread.msleep(50)

    def _run_export(self):
        ganbu_list = []
        for index, lrmx_path in enumerate(self.files_to_process):
            self.progress.emit(index, "word", "正在解析...")
            ganbu = parse_lrmx(lrmx_path)
            if ganbu:
                ganbu_list.append(ganbu)
                self.progress.emit(index, "word", "已解析")
            else:
                 self.progress.emit(index, "word", "解析失败")
            QThread.msleep(50)

        if ganbu_list:
            output_path = "./output/excel/JianLi_Export.xlsx"
            create_excel_export(ganbu_list, output_path)

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("干部任免审批表转换 (Python版)")
        self.setGeometry(100, 100, 750, 600) # 稍微加宽

        self.lrmx_files = []
        self.base_folder_path = "" # 存储选择的根目录
        self.worker_thread = None

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)

        self._create_selection_groupbox(main_layout)
        self._create_progress_groupbox(main_layout)

    def _create_selection_groupbox(self, parent_layout):
        group_box = QGroupBox("选择目录")
        layout = QHBoxLayout()

        label = QLabel("选择文件夹:")
        self.path_textbox = QLineEdit()
        self.path_textbox.setReadOnly(True)

        self.select_btn = QPushButton("选择文件夹")
        self.select_btn.clicked.connect(self.select_folder)

        self.convert_btn = QPushButton("开始转换")
        self.convert_btn.clicked.connect(self.start_conversion)
        self.convert_btn.setEnabled(False)

        self.export_btn = QPushButton("导出简历")
        self.export_btn.clicked.connect(self.export_resumes)
        self.export_btn.setEnabled(False)

        layout.addWidget(label)
        layout.addWidget(self.path_textbox, 1)
        layout.addWidget(self.select_btn)
        layout.addWidget(self.convert_btn)
        layout.addWidget(self.export_btn)

        group_box.setLayout(layout)
        parent_layout.addWidget(group_box)

    def _create_progress_groupbox(self, parent_layout):
        group_box = QGroupBox("转换进度")
        layout = QVBoxLayout()

        self.table_widget = QTableWidget()
        self.table_widget.setColumnCount(2)
        self.table_widget.setHorizontalHeaderLabels(["中组部格式 (.lrmx)", "Word 文件 (.docx)"])
        self.table_widget.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table_widget.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)

        layout.addWidget(self.table_widget)
        group_box.setLayout(layout)
        parent_layout.addWidget(group_box, 1)

    def select_folder(self):
        folder_path = QFileDialog.getExistingDirectory(self, "选择包含 .lrmx 文件的文件夹")
        if folder_path:
            self.base_folder_path = folder_path # 保存基准路径
            self.path_textbox.setText(folder_path)
            self.lrmx_files = scan_directory(folder_path)
            self.populate_table()
            is_enabled = bool(self.lrmx_files)
            self.convert_btn.setEnabled(is_enabled)
            self.export_btn.setEnabled(is_enabled)
            if not is_enabled:
                 QMessageBox.information(self, "提示", "所选目录及其子目录中未找到 .lrmx 文件。")

    def populate_table(self):
        self.table_widget.setRowCount(0)
        self.table_widget.setRowCount(len(self.lrmx_files))
        for row, file_path in enumerate(self.lrmx_files):
            self.table_widget.setItem(row, 0, QTableWidgetItem(file_path))
            self.table_widget.setItem(row, 1, QTableWidgetItem(""))

    def update_table_progress(self, row, column_key, value):
        col_index = 1 # 我们只更新第二列
        item = self.table_widget.item(row, col_index)
        if item:
            item.setText(value)
        else:
            self.table_widget.setItem(row, col_index, QTableWidgetItem(value))

    def task_finished(self, message):
        QMessageBox.information(self, "完成", message)
        self.select_btn.setEnabled(True)
        is_enabled = bool(self.lrmx_files)
        self.convert_btn.setEnabled(is_enabled)
        self.export_btn.setEnabled(is_enabled)
        self.worker_thread = None

    def _start_worker(self, task_type):
        if not self.lrmx_files:
            QMessageBox.warning(self, "警告", "请先选择包含 .lrmx 文件的文件夹。")
            return
        if self.worker_thread and self.worker_thread.isRunning():
            QMessageBox.warning(self, "警告", "已有任务正在运行，请稍候。")
            return

        files = [self.table_widget.item(row, 0).text() for row in range(self.table_widget.rowCount())]

        # 新增：如果是转换任务，弹出选择输出文件夹
        output_base_dir = "./output/docx"
        if task_type == 'convert':
            folder_path = QFileDialog.getExistingDirectory(self, "选择输出文件夹")
            if not folder_path:
                return  # 用户取消
            output_base_dir = folder_path

        self.select_btn.setEnabled(False)
        self.convert_btn.setEnabled(False)
        self.export_btn.setEnabled(False)

        self.worker_thread = WorkerThread(files, self.base_folder_path, task_type, output_base_dir)
        self.worker_thread.progress.connect(self.update_table_progress)
        self.worker_thread.finished.connect(self.task_finished)
        self.worker_thread.start()

    def start_conversion(self):
        self._start_worker('convert')
    def export_resumes(self): self._start_worker('export')

    def closeEvent(self, event):
        if self.worker_thread and self.worker_thread.isRunning():
            reply = QMessageBox.question(self, '退出',
                                       "任务正在运行，确定要退出吗？",
                                       QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                       QMessageBox.StandardButton.No)
            if reply == QMessageBox.StandardButton.Yes:
                self.worker_thread.requestInterruption()
                self.worker_thread.wait(5000)
                event.accept()
            else:
                event.ignore()
        else:
            event.accept()