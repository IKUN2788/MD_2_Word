import sys
import os
import pypandoc
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QListWidget, QFileDialog, QMessageBox,
    QProgressBar, QAbstractItemView, QFrame, QLineEdit
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QIcon, QColor

class ConvertThread(QThread):
    progress = pyqtSignal(int)
    finished = pyqtSignal(int, int)  # success_count, fail_count
    error = pyqtSignal(str, str)  # file_path, error_msg

    def __init__(self, files, output_dir=None):
        super().__init__()
        self.files = files
        self.output_dir = output_dir

    def run(self):
        success = 0
        fail = 0
        total = len(self.files)
        
        for i, file_path in enumerate(self.files):
            try:
                if self.output_dir and os.path.isdir(self.output_dir):
                    # 保存到指定目录
                    base_name = os.path.basename(file_path)
                    name_without_ext = os.path.splitext(base_name)[0]
                    output_file = os.path.join(self.output_dir, name_without_ext + '.docx')
                else:
                    # 生成同目录下的 .docx 路径
                    output_file = os.path.splitext(file_path)[0] + '.docx'
                
                # 执行转换，pypandoc 能够很好地保留 md 格式
                pypandoc.convert_file(file_path, 'docx', outputfile=output_file)
                success += 1
            except Exception as e:
                fail += 1
                self.error.emit(os.path.basename(file_path), str(e))
            
            # 更新进度
            self.progress.emit(int(((i + 1) / total) * 100))
            
        self.finished.emit(success, fail)


class DropListWidget(QListWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setAlternatingRowColors(True)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()

    def dropEvent(self, event):
        files = [u.toLocalFile() for u in event.mimeData().urls()]
        for file_path in files:
            # 只接受 .md 文件
            if file_path.lower().endswith('.md'):
                # 避免重复添加
                items = [self.item(i).text() for i in range(self.count())]
                if file_path not in items:
                    self.addItem(file_path)


class MarkdownToWordApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.init_ui()
        self.check_pandoc()

    def check_pandoc(self):
        """检查系统中是否安装了 pandoc，pypandoc 依赖它"""
        try:
            pypandoc.get_pandoc_version()
        except OSError:
            reply = QMessageBox.question(
                self, '依赖缺失',
                '系统未检测到 Pandoc，Markdown 转换依赖此工具。\n是否自动下载并安装 Pandoc？（这可能需要一些时间）',
                QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes
            )
            if reply == QMessageBox.Yes:
                self.status_label.setText("正在下载 Pandoc，请稍候...")
                QApplication.processEvents()
                try:
                    pypandoc.download_pandoc()
                    QMessageBox.information(self, '成功', 'Pandoc 下载成功！')
                    self.status_label.setText("就绪")
                except Exception as e:
                    QMessageBox.critical(self, '错误', f'Pandoc 下载失败:\n{e}\n请手动下载安装。')
                    self.status_label.setText("Pandoc 缺失，转换可能失败")

    def init_ui(self):
        self.setWindowTitle('Markdown 转 Word 工具')
        self.resize(650, 450)
        self.setMinimumSize(500, 350)
        
        # 居中显示
        screen = QApplication.primaryScreen().geometry()
        size = self.geometry()
        self.move((screen.width() - size.width()) // 2, (screen.height() - size.height()) // 2)

        # 主部件和布局
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QVBoxLayout(main_widget)
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(15)

        # 标题区域
        title_label = QLabel("Markdown 批量转 Word")
        title_label.setObjectName("titleLabel")
        title_label.setAlignment(Qt.AlignCenter)
        main_layout.addWidget(title_label)

        # 拖拽列表
        self.list_widget = DropListWidget()
        self.list_widget.setObjectName("dropList")
        main_layout.addWidget(self.list_widget)

        # 提示标签
        hint_label = QLabel("提示: 可以直接将多个 .md 文件拖拽到上方列表中，或点击“添加文件”按钮。")
        hint_label.setObjectName("hintLabel")
        main_layout.addWidget(hint_label)

        # 输出目录选择
        out_layout = QHBoxLayout()
        out_label = QLabel("输出目录:")
        out_label.setObjectName("outLabel")
        self.out_dir_input = QLineEdit()
        self.out_dir_input.setPlaceholderText("默认保存在源文件所在目录")
        self.out_dir_input.setReadOnly(True)
        self.out_dir_input.setObjectName("outDirInput")
        
        self.out_btn = QPushButton("选择目录")
        self.out_btn.setObjectName("actionBtn")
        self.out_btn.setCursor(Qt.PointingHandCursor)
        self.out_btn.clicked.connect(self.select_out_dir)

        self.reset_out_btn = QPushButton("默认目录")
        self.reset_out_btn.setObjectName("clearBtn")
        self.reset_out_btn.setCursor(Qt.PointingHandCursor)
        self.reset_out_btn.clicked.connect(self.out_dir_input.clear)

        out_layout.addWidget(out_label)
        out_layout.addWidget(self.out_dir_input)
        out_layout.addWidget(self.out_btn)
        out_layout.addWidget(self.reset_out_btn)
        main_layout.addLayout(out_layout)

        # 进度条
        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFixedHeight(20)
        self.progress_bar.hide()  # 默认隐藏
        main_layout.addWidget(self.progress_bar)

        # 按钮布局
        btn_layout = QHBoxLayout()
        btn_layout.setSpacing(10)

        self.add_btn = QPushButton("添加文件")
        self.add_btn.setObjectName("actionBtn")
        self.add_btn.setCursor(Qt.PointingHandCursor)
        self.add_btn.clicked.connect(self.add_files)

        self.clear_btn = QPushButton("清空列表")
        self.clear_btn.setObjectName("clearBtn")
        self.clear_btn.setCursor(Qt.PointingHandCursor)
        self.clear_btn.clicked.connect(self.clear_files)

        self.convert_btn = QPushButton("开始转换")
        self.convert_btn.setObjectName("convertBtn")
        self.convert_btn.setCursor(Qt.PointingHandCursor)
        self.convert_btn.clicked.connect(self.start_conversion)

        btn_layout.addWidget(self.add_btn)
        btn_layout.addWidget(self.clear_btn)
        btn_layout.addStretch()
        btn_layout.addWidget(self.convert_btn)

        main_layout.addLayout(btn_layout)

        # 状态栏
        self.status_label = QLabel("就绪")
        self.status_label.setObjectName("statusLabel")
        main_layout.addWidget(self.status_label)

        self.apply_styles()

    def apply_styles(self):
        # 使用 QSS 实现现代化美观的界面
        style_sheet = """
        QWidget {
            background-color: #F8F9FA;
            font-family: 'Segoe UI', 'Microsoft YaHei', sans-serif;
        }
        QLabel#titleLabel {
            font-size: 22px;
            font-weight: bold;
            color: #2C3E50;
            padding: 10px 0;
        }
        QListWidget#dropList {
            background-color: #FFFFFF;
            border: 2px dashed #BDC3C7;
            border-radius: 8px;
            font-size: 14px;
            color: #34495E;
            padding: 5px;
            outline: none;
        }
        QListWidget#dropList:focus {
            border: 2px dashed #3498DB;
        }
        QListWidget::item {
            padding: 8px;
            border-bottom: 1px solid #ECF0F1;
        }
        QListWidget::item:selected {
            background-color: #E8F8F5;
            color: #16A085;
            border-radius: 4px;
        }
        QLabel#hintLabel {
            font-size: 12px;
            color: #7F8C8D;
        }
        QLabel#statusLabel {
            font-size: 12px;
            color: #95A5A6;
        }
        QLabel#outLabel {
            font-size: 14px;
            font-weight: bold;
            color: #34495E;
        }
        QLineEdit#outDirInput {
            padding: 6px;
            border: 1px solid #BDC3C7;
            border-radius: 4px;
            background-color: #ECF0F1;
            color: #2C3E50;
        }
        QPushButton {
            font-size: 14px;
            font-weight: 500;
            padding: 8px 16px;
            border-radius: 6px;
            border: none;
            color: white;
        }
        QPushButton#actionBtn {
            background-color: #3498DB;
        }
        QPushButton#actionBtn:hover {
            background-color: #2980B9;
        }
        QPushButton#clearBtn {
            background-color: #E74C3C;
        }
        QPushButton#clearBtn:hover {
            background-color: #C0392B;
        }
        QPushButton#convertBtn {
            background-color: #2ECC71;
            padding: 8px 30px;
            font-size: 15px;
            font-weight: bold;
        }
        QPushButton#convertBtn:hover {
            background-color: #27AE60;
        }
        QPushButton:disabled {
            background-color: #BDC3C7;
            color: #ECF0F1;
        }
        QProgressBar {
            border: none;
            background-color: #ECF0F1;
            border-radius: 10px;
            text-align: center;
            color: #2C3E50;
            font-weight: bold;
        }
        QProgressBar::chunk {
            background-color: #2ECC71;
            border-radius: 10px;
        }
        """
        self.setStyleSheet(style_sheet)

    def add_files(self):
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "选择 Markdown 文件",
            "",
            "Markdown Files (*.md);;All Files (*)"
        )
        if files:
            existing_items = [self.list_widget.item(i).text() for i in range(self.list_widget.count())]
            for f in files:
                if f not in existing_items:
                    self.list_widget.addItem(f)

    def clear_files(self):
        self.list_widget.clear()
        self.progress_bar.setValue(0)
        self.progress_bar.hide()
        self.status_label.setText("就绪")

    def select_out_dir(self):
        dir_path = QFileDialog.getExistingDirectory(self, "选择输出目录")
        if dir_path:
            self.out_dir_input.setText(dir_path)

    def start_conversion(self):
        count = self.list_widget.count()
        if count == 0:
            QMessageBox.warning(self, "警告", "列表中没有要转换的文件！")
            return

        files = [self.list_widget.item(i).text() for i in range(count)]
        output_dir = self.out_dir_input.text().strip()
        
        # 禁用 UI
        self.set_ui_enabled(False)
        self.progress_bar.show()
        self.progress_bar.setValue(0)
        self.status_label.setText(f"正在转换 {count} 个文件...")

        # 启动转换线程
        self.thread = ConvertThread(files, output_dir)
        self.thread.progress.connect(self.update_progress)
        self.thread.error.connect(self.handle_error)
        self.thread.finished.connect(self.conversion_finished)
        self.thread.start()

    def update_progress(self, value):
        self.progress_bar.setValue(value)

    def handle_error(self, filename, error_msg):
        QMessageBox.warning(self, "转换错误", f"文件: {filename}\n错误: {error_msg}")

    def conversion_finished(self, success, fail):
        self.set_ui_enabled(True)
        self.status_label.setText(f"转换完成: 成功 {success} 个，失败 {fail} 个。")
        
        output_dir = self.out_dir_input.text().strip()
        save_msg = f"Word 文档已保存在指定目录:\n{output_dir}" if output_dir else "Word 文档已保存在原 Markdown 文件所在目录。"
        
        QMessageBox.information(
            self, "完成",
            f"转换任务结束！\n成功: {success}\n失败: {fail}\n\n{save_msg}"
        )
        self.progress_bar.hide()

    def set_ui_enabled(self, enabled):
        self.add_btn.setEnabled(enabled)
        self.clear_btn.setEnabled(enabled)
        self.convert_btn.setEnabled(enabled)
        self.list_widget.setEnabled(enabled)
        self.out_btn.setEnabled(enabled)
        self.reset_out_btn.setEnabled(enabled)


if __name__ == '__main__':
    app = QApplication(sys.argv)
    
    # 增加高 DPI 支持
    app.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    app.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    
    window = MarkdownToWordApp()
    window.show()
    sys.exit(app.exec_())
