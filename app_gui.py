import sys
import os
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QLabel, QPushButton, QProgressBar, 
                             QTextEdit, QFileDialog, QMessageBox, QFrame, QGroupBox, QGridLayout)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QIcon, QColor, QPalette

from backend import WorkOrderProcessor
from agent_logger import send_static_log

AGENT_NAME = "实物工单处理智能体"

class WorkerThread(QThread):
    progress_update = pyqtSignal(int, int, str) # step, total, msg
    log_signal = pyqtSignal(str, str) # message, level
    finished_signal = pyqtSignal(bool, str)

    def __init__(self, file_config):
        super().__init__()
        self.file_config = file_config

    def run(self):
        try:
            # Wrapper for backend logger
            def log_wrapper(msg, level="INFO"):
                self.log_signal.emit(msg, level)
            
            # Wrapper for progress
            def progress_wrapper(step, total, msg):
                self.progress_update.emit(step, total, msg)

            processor = WorkOrderProcessor(
                file_config=self.file_config,
                logger=log_wrapper,
                progress_callback=progress_wrapper
            )
            
            # Step 0: Validate (Pre-check)
            missing = processor.validate_files()
            if missing:
                raise Exception(f"缺少以下关键文件: {', '.join(missing)}")
            
            # Process
            output_path = processor.process()
            self.finished_signal.emit(True, output_path)
            
        except Exception as e:
            self.finished_signal.emit(False, str(e))

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("实物工单处理智能体 v3.2")
        self.resize(1000, 850)
        self.file_paths = {
            'brm_txt': '',
            'group_txt': '',
            'auth_txt': '',
            'asp_txt': '',
            'iot_xlsx': '',
            'offline_xlsx': '',
            'group_xlsx': '',
            'emp_xlsx': ''
        }
        self.setup_ui()
        
        # Lifecycle Log: Start
        send_static_log(AGENT_NAME, "启动", "成功", 0, internal=False)
        
    def closeEvent(self, event):
        # Lifecycle Log: Exit
        send_static_log(AGENT_NAME, "退出", "成功", 0, internal=False)
        event.accept()

    def setup_ui(self):
        # Modern Palette
        palette = QPalette()
        palette.setColor(QPalette.Window, QColor(240, 245, 250))
        palette.setColor(QPalette.WindowText, QColor(50, 50, 50))
        self.setPalette(palette)

        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        layout = QVBoxLayout(main_widget)
        layout.setSpacing(15)
        layout.setContentsMargins(25, 25, 25, 25)
        
        # Header
        header = QLabel("实物工单处理智能体")
        header.setFont(QFont("Microsoft YaHei", 18, QFont.Bold))
        header.setStyleSheet("color: #005A9E; margin-bottom: 10px;")
        header.setAlignment(Qt.AlignCenter)
        layout.addWidget(header)
        
        # Section 1: Instructions
        instr_group = QGroupBox("操作指引")
        instr_group.setFont(QFont("Microsoft YaHei", 10, QFont.Bold))
        instr_group.setStyleSheet("""
            QGroupBox { 
                background-color: white; 
                border: 1px solid #dcdcdc; 
                border-radius: 5px; 
                margin-top: 10px; 
                padding-top: 15px;
            }
        """)
        instr_layout = QVBoxLayout(instr_group)
        instr_text = QLabel(
            "1. 请手动选择以下 8 个指定文件，确保一一对应。\n"
            "2. ⚠️ 注意：所有 TXT 和 Excel 文件必须正确选择，否则无法开始处理。"
        )
        instr_text.setFont(QFont("Microsoft YaHei", 9))
        instr_text.setStyleSheet("color: #555;")
        instr_layout.addWidget(instr_text)
        layout.addWidget(instr_group)
        
        # Section 2: File Selection (Grid Layout)
        file_group = QGroupBox("数据源选择 (共 8 个)")
        file_group.setFont(QFont("Microsoft YaHei", 10, QFont.Bold))
        file_group.setStyleSheet("QGroupBox { background-color: white; border: 1px solid #dcdcdc; border-radius: 5px; margin-top: 10px; padding-top: 15px; }")
        file_grid = QGridLayout(file_group)
        file_grid.setSpacing(10)
        
        # Define file items
        self.file_items = [
            ('brm_txt', 'BRM 工单 (TXT)', 'TXT files (*.txt)'),
            ('group_txt', '集团类工单 (TXT)', 'TXT files (*.txt)'),
            ('auth_txt', '账务授权书 (TXT)', 'TXT files (*.txt)'),
            ('asp_txt', 'ASP 工单 (TXT)', 'TXT files (*.txt)'),
            ('iot_xlsx', '物联网台账 (Excel)', 'Excel files (*.xlsx *.xls)'),
            ('offline_xlsx', '线下台账 (Excel)', 'Excel files (*.xlsx *.xls)'),
            ('group_xlsx', '集团关系表 (Excel)', 'Excel files (*.xlsx *.xls)'),
            ('emp_xlsx', '工号信息表 (Excel)', 'Excel files (*.xlsx *.xls)')
        ]
        
        self.file_labels = {}
        self.file_buttons = {}
        
        for i, (key, label, filter_str) in enumerate(self.file_items):
            # Label
            lbl_name = QLabel(label + ":")
            lbl_name.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
            file_grid.addWidget(lbl_name, i, 0)
            
            # Path Display
            lbl_path = QLabel("未选择")
            lbl_path.setStyleSheet("border: 1px dashed #aaa; padding: 4px; background: #f9f9f9; color: #aaa; border-radius: 4px;")
            lbl_path.setFixedHeight(30)
            self.file_labels[key] = lbl_path
            file_grid.addWidget(lbl_path, i, 1)
            
            # Button
            btn = QPushButton("选择文件")
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(lambda checked, k=key, f=filter_str: self.browse_file(k, f))
            self.file_buttons[key] = btn
            file_grid.addWidget(btn, i, 2)

        layout.addWidget(file_group)
        
        # Section 3: Log Area
        self.log_area = QTextEdit()
        self.log_area.setReadOnly(True)
        self.log_area.setPlaceholderText("等待开始...")
        self.log_area.setStyleSheet("""
            QTextEdit {
                background-color: #1E1E1E; 
                color: #D4D4D4; 
                font-family: Consolas, "Microsoft YaHei"; 
                font-size: 10pt;
                border-radius: 5px;
                padding: 8px;
            }
        """)
        layout.addWidget(self.log_area, 1)
        
        # Section 4: Progress & Action
        self.progress_bar = QProgressBar()
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border: none;
                background-color: #E0E0E0;
                height: 8px;
                border-radius: 4px;
                text-align: center;
            }
            QProgressBar::chunk {
                background-color: #0078d7;
                border-radius: 4px;
            }
        """)
        self.progress_bar.setFormat("%p%")
        layout.addWidget(self.progress_bar)
        
        btn_layout = QHBoxLayout()
        self.status_label = QLabel("请选择所有文件")
        self.status_label.setFont(QFont("Microsoft YaHei", 9))
        
        self.btn_start = QPushButton("🚀 开始智能处理")
        self.btn_start.setMinimumHeight(45)
        self.btn_start.setFont(QFont("Microsoft YaHei", 11, QFont.Bold))
        self.btn_start.setCursor(Qt.PointingHandCursor)
        self.btn_start.setEnabled(False)
        self.btn_start.setStyleSheet("""
            QPushButton {
                background-color: #0078d7; 
                color: white; 
                border-radius: 5px;
            }
            QPushButton:hover { background-color: #1084e3; }
            QPushButton:disabled { background-color: #cccccc; color: #888; }
        """)
        self.btn_start.clicked.connect(self.start_process)
        
        btn_layout.addWidget(self.status_label, 1)
        btn_layout.addWidget(self.btn_start)
        layout.addLayout(btn_layout)

    def browse_file(self, key, filter_str):
        path, _ = QFileDialog.getOpenFileName(self, "选择文件", "", filter_str)
        if path:
            self.file_paths[key] = path
            lbl = self.file_labels[key]
            lbl.setText(os.path.basename(path))
            lbl.setStyleSheet("border: 1px solid #4CAF50; padding: 4px; background: #F1F8E9; color: #333; border-radius: 4px;")
            self.check_all_files_selected()

    def check_all_files_selected(self):
        all_selected = all(self.file_paths.values())
        self.btn_start.setEnabled(all_selected)
        if all_selected:
            self.status_label.setText("就绪")
        else:
            missing_count = list(self.file_paths.values()).count('')
            self.status_label.setText(f"还需选择 {missing_count} 个文件")

    def append_log(self, msg, level):
        color_map = {
            "INFO": "#D4D4D4",
            "SUCCESS": "#4CAF50",
            "WARN": "#FFC107",
            "ERROR": "#FF5252",
            "STEP": "#00B0FF"
        }
        color = color_map.get(level, "#D4D4D4")
        
        # HTML formatting for color
        html_msg = f'<span style="color:{color};">{msg}</span>'
        self.log_area.append(html_msg)
        
        # Auto scroll
        cursor = self.log_area.textCursor()
        cursor.movePosition(cursor.End)
        self.log_area.setTextCursor(cursor)

    def update_progress(self, step, total, msg):
        percent = int((step / total) * 100)
        self.progress_bar.setValue(percent)
        self.status_label.setText(f"执行中: {msg}")

    def start_process(self):
        if not all(self.file_paths.values()):
            QMessageBox.warning(self, "错误", "请先选择所有必需的文件！")
            return
            
        self.btn_start.setEnabled(False)
        self.progress_bar.setValue(0)
        self.log_area.clear()
        
        self.worker = WorkerThread(self.file_paths)
        self.worker.log_signal.connect(self.append_log)
        self.worker.progress_update.connect(self.update_progress)
        self.worker.finished_signal.connect(self.process_finished)
        self.worker.start()

    def process_finished(self, success, result):
        self.btn_start.setEnabled(True)
        if success:
            self.progress_bar.setValue(100)
            self.status_label.setText("处理完成")
            QMessageBox.information(self, "成功", f"处理完成！\n文件路径: {result}")
            os.startfile(os.path.dirname(result))
        else:
            self.status_label.setText("处理失败")
            QMessageBox.critical(self, "错误", f"发生错误:\n{result}")

if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())
