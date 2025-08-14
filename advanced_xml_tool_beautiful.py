import sys
import csv
import xml.etree.ElementTree as ET
from datetime import datetime
import numpy as np
import os

from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QDoubleSpinBox, QFileDialog, QMessageBox,
    QGroupBox, QFormLayout, QCheckBox, QDesktopWidget, QFrame,
    QScrollArea, QSizePolicy, QSpacerItem # 新增导入
)
from PyQt5.QtCore import Qt, QUrl, QPropertyAnimation, QRect, QEasingCurve, QTimer, pyqtProperty
from PyQt5.QtGui import QDesktopServices, QFont, QPalette, QColor, QPixmap, QPainter, QBrush, QLinearGradient, QIcon

# 尝试导入pandas和openpyxl用于Excel导出
try:
    import pandas as pd
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False

# === Constants ===
NAMESPACE = {'witsml': 'http://www.witsml.org/schemas/1series'}
ORIGINAL_FORMAT = "%Y-%m-%dT%H:%M:%S.%f%z"
NEW_FORMAT = "%Y/%m/%d %H:%M:%S"

# 数据字段定义 - 支持双端和单端模式
DATA_FIELDS = {
    'LAF': {'name': 'LAF (光纤长度)', 'unit': 'm', 'description': '沿光纤长度'},
    'ST': {'name': 'ST (斯托克斯强度)', 'unit': 'none', 'description': '斯托克斯强度'},
    'AST': {'name': 'AST (反斯托克斯强度)', 'unit': 'none', 'description': '反斯托克斯强度'},
    'REV-ST': {'name': 'REV-ST (反向斯托克斯强度)', 'unit': 'none', 'description': '反向斯托克斯强度'},
    'REV-AST': {'name': 'REV-AST (反向反斯托克斯强度)', 'unit': 'none', 'description': '反向反斯托克斯强度'},
    'TMP': {'name': 'TMP (DTS温度)', 'unit': '°C', 'description': 'DTS温度'}
}

# 文件类型定义
FILE_TYPES = {
    'double_ended': ['LAF', 'ST', 'AST', 'REV-ST', 'REV-AST', 'TMP'],
    'single_ended': ['LAF', 'ST', 'AST', 'TMP']
}

class AnimatedButton(QPushButton):
    """带动画效果的按钮"""
    def __init__(self, text, parent=None):
        super().__init__(text, parent)
        self.setMinimumHeight(40)
        self.setCursor(Qt.PointingHandCursor)
        
    def enterEvent(self, event):
        self.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #5dade2, stop: 1 #3498db);
                border: none;
                border-radius: 8px;
                color: white;
                font-weight: bold;
                font-size: 11px;
                padding: 8px 16px;
            }
            QPushButton:hover {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #85c1e9, stop: 1 #5dade2);
            }
        """)
        super().enterEvent(event)
        
    def leaveEvent(self, event):
        self.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #3498db, stop: 1 #2980b9);
                border: none;
                border-radius: 8px;
                color: white;
                font-weight: bold;
                font-size: 11px;
                padding: 8px 16px;
            }
            QPushButton:pressed {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #2980b9, stop: 1 #1f618d);
            }
        """)
        super().leaveEvent(event)

class ModernGroupBox(QGroupBox):
    """现代化的分组框"""
    def __init__(self, title, parent=None):
        super().__init__(title, parent)
        self.setStyleSheet("""
            QGroupBox {
                font-weight: bold;
                font-size: 14px;
                color: #2c3e50;
                border: 2px solid #bdc3c7;
                border-radius: 12px;
                margin-top: 12px;
                padding-top: 15px;
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #ffffff, stop: 1 #f8f9fa);
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                left: 15px;
                padding: 5px 10px;
                background: #3498db;
                color: white;
                border-radius: 6px;
                border: none;
            }
        """)

class StatusLabel(QLabel):
    """带动画效果的状态标签"""
    def __init__(self, text="", parent=None):
        super().__init__(text, parent)
        self.setAlignment(Qt.AlignCenter)
        self.setWordWrap(True)
        self.setMinimumHeight(50)
        self.setStyleSheet("""
            QLabel {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #ecf0f1, stop: 1 #d5dbdb);
                border: 1px solid #bdc3c7;
                border-radius: 8px;
                padding: 10px;
                font-size: 13px;
                color: #2c3e50;
            }
        """)
    
    def setSuccessStyle(self):
        self.setStyleSheet("""
            QLabel {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #d5f4e6, stop: 1 #a9dfbf);
                border: 1px solid #58d68d;
                border-radius: 8px;
                padding: 10px;
                font-size: 13px;
                color: #145a32;
                font-weight: bold;
            }
        """)
    
    def setErrorStyle(self):
        self.setStyleSheet("""
            QLabel {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #fadbd8, stop: 1 #f1948a);
                border: 1px solid #e74c3c;
                border-radius: 8px;
                padding: 10px;
                font-size: 13px;
                color: #922b21;
                font-weight: bold;
            }
        """)
    
    def setProcessingStyle(self):
        self.setStyleSheet("""
            QLabel {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #d6eaf8, stop: 1 #aed6f1);
                border: 1px solid #3498db;
                border-radius: 8px;
                padding: 10px;
                font-size: 13px;
                color: #1b4f72;
                font-weight: bold;
            }
        """)

class SimpleXmlApp(QWidget):
    def __init__(self):
        super().__init__()
        self.xml_files = []
        self.original_data_for_csv = None
        self.processed_data_for_csv = None
        self.data_field_checkboxes = {}  # 存储复选框
        self.file_type = None  # 存储检测到的文件类型
        self.available_fields = []  # 存储当前文件可用的字段
        self.initUI()

    def detect_file_type(self, file_path):
        """检测XML文件类型（single_ended或double_ended）"""
        try:
            tree = ET.parse(file_path)
            root = tree.getroot()
            
            # 查找mnemonicList元素
            mnemonic_list_element = root.find('.//witsml:mnemonicList', namespaces=NAMESPACE)
            if mnemonic_list_element is not None and mnemonic_list_element.text:
                # 解析字段列表
                fields = [field.strip() for field in mnemonic_list_element.text.split(',')]
                
                # 根据字段数量和类型判断文件类型
                if set(fields) == set(FILE_TYPES['double_ended']):
                    return 'double_ended', FILE_TYPES['double_ended']
                elif set(fields) == set(FILE_TYPES['single_ended']):
                    return 'single_ended', FILE_TYPES['single_ended']
                else:
                    # 如果不匹配预定义类型，返回检测到的字段
                    return 'custom', fields
            
            return None, []
        except Exception as e:
            print(f"检测文件类型时出错: {e}")
            return None, []

    def initUI(self):
        self.setWindowTitle('Silixa_DTS XML文件处理工具')
        
        # 设置窗口图标
        icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'icon.jpg')
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
        
        # 设置窗口大小
        window_width = 700
        window_height = 650
        self.resize(window_width, window_height)
        
        # 获取屏幕尺寸并计算居中位置
        screen = QApplication.desktop().screenGeometry()
        x = (screen.width() - window_width) // 2
        y = (screen.height() - window_height) // 2
        self.move(x, y)
        
        # 设置窗口样式
        self.setStyleSheet("""
            QWidget {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #f8f9fa, stop: 1 #e9ecef);
                font-family: 'Microsoft YaHei', 'Segoe UI', Arial, sans-serif;
            }
            QDoubleSpinBox {
                border: 2px solid #bdc3c7;
                border-radius: 6px;
                padding: 8px;
                font-size: 13px;
                background: white;
                selection-background-color: #3498db;
            }
            QDoubleSpinBox:focus {
                border-color: #3498db;
            }
            QCheckBox {
                font-size: 13px;
                color: #2c3e50;
                spacing: 8px;
                padding: 5px;
            }
            QCheckBox::indicator {
                width: 18px;
                height: 18px;
                border-radius: 3px;
                border: 2px solid #bdc3c7;
                background: white;
            }
            QCheckBox::indicator:checked {
                background: #3498db;
                border-color: #2980b9;
                image: url(data:image/svg+xml;base64,PHN2ZyB3aWR0aD0iMTAiIGhlaWdodD0iMTAiIHZpZXdCb3g9IjAgMCAxMCAxMCIgZmlsbD0ibm9uZSIgeG1sbnM9Imh0dHA6Ly93d3cudzMub3JnLzIwMDAvc3ZnIj4KPHBhdGggZD0iTTIuNSA1TDQgNi41TDcuNSAzIiBzdHJva2U9IndoaXRlIiBzdHJva2Utd2lkdGg9IjIiIHN0cm9rZS1saW5lY2FwPSJyb3VuZCIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPgo8L3N2Zz4K);
            }
            QCheckBox::indicator:hover {
                border-color: #3498db;
            }
            QScrollArea {
                border: none;
                background: transparent;
            }
        """)

        # 创建滚动区域
        scroll_area = QScrollArea(self)
        scroll_area.setWidgetResizable(True)
        scroll_area.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        
        # 创建滚动内容容器
        scroll_widget = QWidget()
        scroll_area.setWidget(scroll_widget)
        
        # 主垂直布局
        main_layout = QVBoxLayout(scroll_widget)

        # 添加标题和描述
        title_frame = QFrame()
        title_frame.setStyleSheet("""
            QFrame {
                background: qlineargradient(x1: 0, y1: 0, x2: 1, y2: 0,
                    stop: 0 #3498db, stop: 1 #2980b9);
                border-radius: 12px;
                padding: 15px;
                margin-bottom: 10px;
            }
        """)
        title_layout = QVBoxLayout(title_frame)
        
        title_label = QLabel("🔬 Silixa DTS 数据处理工具")
        title_label.setAlignment(Qt.AlignCenter)
        title_label.setStyleSheet("""
            QLabel {
                color: white;
                font-size: 24px;
                font-weight: bold;
                background: transparent;
                border: none;
                padding: 5px;
            }
        """)
        
        subtitle_label = QLabel("支持单端和双端DTS XML文件的预处理")
        subtitle_label.setAlignment(Qt.AlignCenter)
        subtitle_label.setStyleSheet("""
            QLabel {
                color: #ecf0f1;
                font-size: 14px;
                background: transparent;
                border: none;
                padding: 2px;
            }
        """)
        
        title_layout.addWidget(title_label)
        title_layout.addWidget(subtitle_label)
        main_layout.addWidget(title_frame)

        # --- 1. 文件导入区 ---
        import_group = ModernGroupBox("📁 文件操作")
        import_layout = QVBoxLayout()
        
        # 添加文件导入说明
        import_info = QLabel("选择一个或多个DTS XML文件进行处理")
        import_info.setStyleSheet("""
            QLabel {
                color: #7f8c8d;
                font-size: 12px;
                margin: 5px 0;
                background: transparent;
                border: none;
            }
        """)
        import_layout.addWidget(import_info)
        
        self.btn_import_xml = AnimatedButton('📂 导入XML文件')
        self.btn_import_xml.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #27ae60, stop: 1 #229954);
                border: none;
                border-radius: 8px;
                color: white;
                font-weight: bold;
                font-size: 14px;
                padding: 12px 20px;
                margin: 5px 0;
            }
            QPushButton:hover {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #2ecc71, stop: 1 #27ae60);
            }
            QPushButton:pressed {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #229954, stop: 1 #1e8449);
            }
        """)
        self.btn_import_xml.clicked.connect(self.import_xml_files)
        import_layout.addWidget(self.btn_import_xml)
        import_group.setLayout(import_layout)
        main_layout.addWidget(import_group)

        # --- 2. 数据字段选择区 ---
        self.data_selection_group = ModernGroupBox("🎯 数据字段选择")
        self.data_selection_layout = QVBoxLayout()
        
        # 添加说明标签
        self.selection_info = QLabel("请先导入XML文件以显示可用的数据字段")
        self.selection_info.setStyleSheet("""
            QLabel {
                color: #7f8c8d;
                font-size: 13px;
                margin: 5px 0;
                background: transparent;
                border: none;
                font-style: italic;
            }
        """)
        self.data_selection_layout.addWidget(self.selection_info)
        
        # 添加格式选择说明
        self.format_info = QLabel("💡 提示：LAF（深度）为必选字段。选择1个字段时生成CSV文件，选择2个以上字段时生成Excel文件。")
        self.format_info.setWordWrap(True)
        self.format_info.setStyleSheet("""
            QLabel {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #fff3cd, stop: 1 #fce4a6);
                border: 1px solid #f39c12;
                border-radius: 6px;
                padding: 8px;
                color: #b7950b;
                font-size: 12px;
                margin: 5px 0;
            }
        """)
        self.data_selection_layout.addWidget(self.format_info)
        
        # 复选框容器（将在导入文件后动态创建）
        self.checkboxes_container = QFrame()
        self.checkboxes_container.setStyleSheet("""
            QFrame {
                background: white;
                border: 1px solid #e1e8ed;
                border-radius: 8px;
                padding: 10px;
                margin: 5px 0;
            }
        """)
        self.checkboxes_layout = QVBoxLayout(self.checkboxes_container)
        self.data_selection_layout.addWidget(self.checkboxes_container)
        
        # 添加全选/全不选按钮
        self.selection_buttons_layout = QHBoxLayout()
        self.btn_select_all = AnimatedButton('✅ 全选')
        self.btn_select_all.clicked.connect(self.select_all_fields)
        self.btn_select_all.setEnabled(False)
        self.btn_select_all.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #f39c12, stop: 1 #d68910);
                border: none;
                border-radius: 6px;
                color: white;
                font-weight: bold;
                font-size: 12px;
                padding: 8px 16px;
                margin: 2px;
            }
            QPushButton:hover {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #f4a82a, stop: 1 #f39c12);
            }
            QPushButton:disabled {
                background: #bdc3c7;
                color: #7f8c8d;
            }
        """)
        
        self.btn_select_temp_only = AnimatedButton('🌡️ 仅温度')
        self.btn_select_temp_only.clicked.connect(self.select_temp_only)
        self.btn_select_temp_only.setEnabled(False)
        self.btn_select_temp_only.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #e74c3c, stop: 1 #c0392b);
                border: none;
                border-radius: 6px;
                color: white;
                font-weight: bold;
                font-size: 12px;
                padding: 8px 16px;
                margin: 2px;
            }
            QPushButton:hover {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #ec7063, stop: 1 #e74c3c);
            }
            QPushButton:disabled {
                background: #bdc3c7;
                color: #7f8c8d;
            }
        """)
        
        self.selection_buttons_layout.addWidget(self.btn_select_all)
        self.selection_buttons_layout.addWidget(self.btn_select_temp_only)
        
        self.data_selection_layout.addLayout(self.selection_buttons_layout)
        self.data_selection_group.setLayout(self.data_selection_layout)
        main_layout.addWidget(self.data_selection_group)

        # --- 3. 参数输入区 ---
        params_group = ModernGroupBox("⚙️ 钻孔参数设置")
        form_layout = QFormLayout()

        # 起始位置
        self.lbl_start_pos = QLabel('📍 钻孔起始位置 (深度米):')
        self.lbl_start_pos.setStyleSheet("""
            QLabel {
                color: #2c3e50;
                font-weight: bold;
                font-size: 13px;
                background: transparent;
                border: none;
                padding: 5px 0;
            }
        """)
        self.spin_start_pos = QDoubleSpinBox()
        self.spin_start_pos.setRange(-99999.99, 99999.99)
        self.spin_start_pos.setDecimals(3)
        self.spin_start_pos.setValue(-221.613)
        self.spin_start_pos.setMinimumHeight(35)
        form_layout.addRow(self.lbl_start_pos, self.spin_start_pos)

        # 结束位置
        self.lbl_end_pos = QLabel('🎯 钻孔结束位置 (深度米):')
        self.lbl_end_pos.setStyleSheet("""
            QLabel {
                color: #2c3e50;
                font-weight: bold;
                font-size: 13px;
                background: transparent;
                border: none;
                padding: 5px 0;
            }
        """)
        self.spin_end_pos = QDoubleSpinBox()
        self.spin_end_pos.setRange(-99999.99, 99999.99)
        self.spin_end_pos.setDecimals(3)
        self.spin_end_pos.setValue(330.508)
        self.spin_end_pos.setMinimumHeight(35)
        form_layout.addRow(self.lbl_end_pos, self.spin_end_pos)
        
        form_layout.setSpacing(15)
        form_layout.setContentsMargins(20, 10, 20, 10)
        params_group.setLayout(form_layout)
        main_layout.addWidget(params_group)

        # --- 4. 状态显示区 ---
        self.lbl_status = StatusLabel("🚀 准备就绪！请导入XML文件开始处理。")
        main_layout.addWidget(self.lbl_status)

        # --- 5. 导出操作区 ---
        export_group = ModernGroupBox("📊 导出选项")
        export_buttons_layout = QHBoxLayout()

        self.btn_export_original = AnimatedButton('📄 导出原始数据')
        self.btn_export_original.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #8e44ad, stop: 1 #7d3c98);
                border: none;
                border-radius: 8px;
                color: white;
                font-weight: bold;
                font-size: 13px;
                padding: 12px 16px;
                margin: 5px;
            }
            QPushButton:hover {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #9b59b6, stop: 1 #8e44ad);
            }
            QPushButton:pressed {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #7d3c98, stop: 1 #6c3483);
            }
        """)
        self.btn_export_original.clicked.connect(self.export_original_data)
        export_buttons_layout.addWidget(self.btn_export_original)

        self.btn_export_processed = AnimatedButton('🎯 导出深度过滤数据')
        self.btn_export_processed.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #e67e22, stop: 1 #d35400);
                border: none;
                border-radius: 8px;
                color: white;
                font-weight: bold;
                font-size: 13px;
                padding: 12px 16px;
                margin: 5px;
            }
            QPushButton:hover {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #f39c12, stop: 1 #e67e22);
            }
            QPushButton:pressed {
                background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                    stop: 0 #d35400, stop: 1 #ba4a00);
            }
        """)
        self.btn_export_processed.clicked.connect(self.export_processed_data)
        export_buttons_layout.addWidget(self.btn_export_processed)
        
        export_group.setLayout(export_buttons_layout)
        main_layout.addWidget(export_group)

        # 添加伸缩，将版权信息推到底部
        main_layout.addStretch(1)

        # --- 6. 版权信息 ---
        copyright_frame = QFrame()
        copyright_frame.setStyleSheet("""
            QFrame {
                background: qlineargradient(x1: 0, y1: 0, x2: 1, y2: 0,
                    stop: 0 #34495e, stop: 1 #2c3e50);
                border-radius: 8px;
                padding: 10px;
                margin-top: 15px;
            }
        """)
        copyright_layout = QVBoxLayout(copyright_frame)
        
        self.lbl_copyright = QLabel()
        copyright_text = ('© 2024 wfy. All rights reserved. '
                          'Contact: <a href="mailto:wfy22500@smail.nju.edu.cn" style="color: #3498db; text-decoration: none;">'
                          'wfy22500@smail.nju.edu.cn</a>')
        self.lbl_copyright.setText(copyright_text)
        self.lbl_copyright.setAlignment(Qt.AlignCenter)
        self.lbl_copyright.setOpenExternalLinks(True)
        self.lbl_copyright.setStyleSheet("""
            QLabel {
                color: #ecf0f1;
                font-size: 11px;
                background: transparent;
                border: none;
                padding: 5px;
            }
        """)
        
        version_label = QLabel("Version 2.0 - Beautiful Edition ✨")
        version_label.setAlignment(Qt.AlignCenter)
        version_label.setStyleSheet("""
            QLabel {
                color: #bdc3c7;
                font-size: 10px;
                background: transparent;
                border: none;
                font-style: italic;
            }
        """)
        
        copyright_layout.addWidget(self.lbl_copyright)
        copyright_layout.addWidget(version_label)
        main_layout.addWidget(copyright_frame)

        # 设置主布局的边距和间距
        main_layout.setContentsMargins(20, 15, 20, 15)
        main_layout.setSpacing(15)

        # 设置滚动区域为主窗口布局
        window_layout = QVBoxLayout(self)
        window_layout.setContentsMargins(0, 0, 0, 0)
        window_layout.addWidget(scroll_area)
        
        self.show()

    def create_field_checkboxes(self):
        """根据检测到的字段动态创建复选框"""
        # 清理现有的复选框
        for i in reversed(range(self.checkboxes_layout.count())):
            self.checkboxes_layout.itemAt(i).widget().setParent(None)
        self.data_field_checkboxes.clear()
        
        # 根据可用字段创建复选框
        for field_key in self.available_fields:
            if field_key in DATA_FIELDS:
                field_info = DATA_FIELDS[field_key]
                checkbox = QCheckBox(f"  {field_info['name']} ({field_info['unit']})")
                checkbox.setToolTip(field_info['description'])
                
                # LAF（深度）是必需的，默认选中并禁用取消选择
                if field_key == 'LAF':
                    checkbox.setChecked(True)
                    checkbox.setEnabled(False)  # 禁用LAF复选框
                    checkbox.setStyleSheet("""
                        QCheckBox {
                            color: #2c3e50;
                            font-weight: bold;
                            font-size: 13px;
                            spacing: 8px;
                            padding: 8px;
                            background: qlineargradient(x1: 0, y1: 0, x2: 0, y2: 1,
                                stop: 0 #e8f5e8, stop: 1 #d4edda);
                            border-radius: 4px;
                            margin: 2px 0;
                        }
                    """)
                # 默认选中TMP（温度）
                elif field_key == 'TMP':
                    checkbox.setChecked(True)
                    checkbox.setStyleSheet("""
                        QCheckBox {
                            color: #2c3e50;
                            font-size: 13px;
                            spacing: 8px;
                            padding: 8px;
                            margin: 2px 0;
                        }
                        QCheckBox:hover {
                            background: #f8f9fa;
                            border-radius: 4px;
                        }
                    """)
                else:
                    checkbox.setStyleSheet("""
                        QCheckBox {
                            color: #2c3e50;
                            font-size: 13px;
                            spacing: 8px;
                            padding: 8px;
                            margin: 2px 0;
                        }
                        QCheckBox:hover {
                            background: #f8f9fa;
                            border-radius: 4px;
                        }
                    """)
                
                self.data_field_checkboxes[field_key] = checkbox
                self.checkboxes_layout.addWidget(checkbox)
        
        # 启用按钮
        self.btn_select_all.setEnabled(True)
        self.btn_select_temp_only.setEnabled(True)
        
        # 更新说明文本
        file_type_text = "双端" if self.file_type == 'double_ended' else "单端" if self.file_type == 'single_ended' else "自定义"
        self.selection_info.setText(f"✅ 检测到{file_type_text}DTS文件，请选择要提取的数据字段：")

    def select_all_fields(self):
        """全选所有数据字段"""
        for field, checkbox in self.data_field_checkboxes.items():
            if field != 'LAF':  # LAF不能取消选择
                checkbox.setChecked(True)

    def select_temp_only(self):
        """仅选择温度字段"""
        for field, checkbox in self.data_field_checkboxes.items():
            if field == 'TMP':
                checkbox.setChecked(True)
            elif field != 'LAF':  # LAF始终选中，其他取消
                checkbox.setChecked(False)

    def import_xml_files(self):
        options = QFileDialog.Options()
        files, _ = QFileDialog.getOpenFileNames(
            self, "请选择一个或多个XML文件", "",
            "XML Files (*.xml);;All Files (*)", options=options
        )
        if files:
            # 检测第一个文件的类型来确定整体文件类型
            first_file_type, first_file_fields = self.detect_file_type(files[0])
            
            if first_file_type is None:
                QMessageBox.warning(self, "文件格式错误", f"无法识别文件 {files[0]} 的格式。")
                return
            
            # 验证所有文件是否为同一类型
            all_same_type = True
            for file_path in files[1:]:
                file_type, file_fields = self.detect_file_type(file_path)
                if file_type != first_file_type or set(file_fields) != set(first_file_fields):
                    all_same_type = False
                    break
            
            if not all_same_type:
                QMessageBox.warning(self, "文件类型不一致", 
                                  "所选择的XML文件包含不同的数据字段格式。\n"
                                  "请确保所有文件具有相同的数据结构。")
                return
            
            self.xml_files = files
            self.file_type = first_file_type
            self.available_fields = first_file_fields
            
            # 动态创建字段选择复选框
            self.create_field_checkboxes()
            
            file_type_text = "双端" if first_file_type == 'double_ended' else "单端" if first_file_type == 'single_ended' else "自定义"
            self.lbl_status.setText(f"✅ 已成功导入 {len(self.xml_files)} 个{file_type_text}XML文件。请设置参数并处理。")
            self.lbl_status.setSuccessStyle()
            QMessageBox.information(self, "导入成功", 
                                  f"已选择 {len(self.xml_files)} 个{file_type_text}XML文件。\n"
                                  f"检测到的数据字段: {', '.join(first_file_fields)}")
            self.original_data_for_csv = None
            self.processed_data_for_csv = None
        else:
            self.lbl_status.setText("❌ 未选择任何XML文件。")

    def _parse_single_xml_file(self, file_path, selected_fields):
        tree = ET.parse(file_path)
        root = tree.getroot()
        
        data_elements = root.findall('.//witsml:data', namespaces=NAMESPACE)
        start_time_element = root.find('.//witsml:startDateTimeIndex', namespaces=NAMESPACE)
        
        if not data_elements or start_time_element is None or start_time_element.text is None:
            raise ValueError(f"文件 {file_path.split('/')[-1]} 缺少必要的witsml:data或startDateTimeIndex元素。")

        # 获取文件中字段的顺序（通过mnemonicList）
        mnemonic_list_element = root.find('.//witsml:mnemonicList', namespaces=NAMESPACE)
        if mnemonic_list_element is None or not mnemonic_list_element.text:
            raise ValueError(f"文件 {file_path.split('/')[-1]} 缺少mnemonicList元素。")
        
        # 解析字段列表并创建字段到索引的映射
        file_fields = [field.strip() for field in mnemonic_list_element.text.split(',')]
        field_to_index = {field: idx for idx, field in enumerate(file_fields)}
        
        # 验证所选字段是否在文件中存在
        for field in selected_fields:
            if field not in field_to_index:
                raise ValueError(f"所选字段 {field} 在文件 {file_path.split('/')[-1]} 中不存在。")

        # 存储所有选中字段的数据
        field_values = {field: [] for field in selected_fields}
        valid_data_lines = 0
        
        expected_columns = len(file_fields)
        
        for i, d_elem in enumerate(data_elements):
            if d_elem.text:
                parts = d_elem.text.split(',')
                if len(parts) >= expected_columns:  # 确保有足够的列
                    try:
                        # 根据选中的字段提取对应的数据
                        for field in selected_fields:
                            if field in field_to_index:
                                index = field_to_index[field]
                                field_values[field].append(float(parts[index]))
                        valid_data_lines += 1
                    except (ValueError, IndexError) as e:
                        print(f"警告: 文件 {file_path.split('/')[-1]} 的第 {i+1} 行数据 '{d_elem.text}' 格式无效，已跳过。错误: {e}")
                else:
                    print(f"警告: 文件 {file_path.split('/')[-1]} 的第 {i+1} 行数据 '{d_elem.text}' 列数不足，已跳过。期望{expected_columns}列，实际{len(parts)}列。")
            else:
                print(f"警告: 文件 {file_path.split('/')[-1]} 的第 {i+1} 行数据为空，已跳过。")

        if not valid_data_lines:
            raise ValueError(f"文件 {file_path.split('/')[-1]} 未能提取到任何有效数据。")
        
        formatted_time = datetime.strptime(start_time_element.text.strip(), ORIGINAL_FORMAT).strftime(NEW_FORMAT)
        
        return field_values, formatted_time

    def process_imported_files(self):
        if not self.xml_files:
            QMessageBox.warning(self, "处理错误", "请先导入XML文件！")
            return False

        # 获取用户选择的数据字段
        selected_fields = [field for field, checkbox in self.data_field_checkboxes.items() if checkbox.isChecked()]
        
        if not selected_fields:
            QMessageBox.warning(self, "选择错误", "请至少选择一个数据字段！")
            return False

        ui_start_depth = self.spin_start_pos.value()
        ui_end_depth = self.spin_end_pos.value()

        if ui_start_depth >= ui_end_depth:
            QMessageBox.warning(self, "输入错误", "钻孔起始位置必须小于结束位置！")
            return False

        self.lbl_status.setText("⚙️ 正在处理XML文件，请稍候...")
        self.lbl_status.setProcessingStyle()
        QApplication.processEvents()

        all_data_dict = {field: [] for field in selected_fields}
        start_times_list = []
        master_depth_array = None
        files_processed_count = 0

        try:
            for i, file_path in enumerate(self.xml_files):
                current_file_name = file_path.split('/')[-1]
                self.lbl_status.setText(f"⚙️ 处理中: {current_file_name} ({i+1}/{len(self.xml_files)})...")
                QApplication.processEvents()
                try:
                    field_values, time_str = self._parse_single_xml_file(file_path, selected_fields)
                except ValueError as e_parse:
                    QMessageBox.warning(self, "文件解析错误", f"解析文件 {current_file_name} 失败:\n{str(e_parse)}\n将跳过此文件。")
                    continue

                # 将当前文件的数据添加到总的数据字典中
                for field in selected_fields:
                    all_data_dict[field].append(field_values[field])
                
                start_times_list.append(time_str)
                files_processed_count += 1

                # 使用 LAF （深度）作为主轴，如果没有选择LAF，则使用第一个文件的第一个字段的长度
                if 'LAF' in selected_fields:
                    current_depth = np.array(field_values['LAF'])
                    if master_depth_array is None:
                        master_depth_array = current_depth
                    elif not np.array_equal(master_depth_array, current_depth):
                        msg_box = QMessageBox(self)
                        msg_box.setIcon(QMessageBox.Warning)
                        msg_box.setWindowTitle("数据不一致警告")
                        msg_box.setText(f"文件 {current_file_name} 的深度轴与之前文件不一致。")
                        msg_box.setInformativeText("这将可能导致后续数据对齐问题。")
                        msg_box.setStandardButtons(QMessageBox.Ok)
                        msg_box.exec_()
                elif master_depth_array is None:
                    # 如果没有选择LAF，使用数据长度来判断
                    first_field = list(field_values.keys())[0]
                    master_depth_array = np.arange(len(field_values[first_field]))

            if files_processed_count == 0:
                QMessageBox.critical(self, "处理失败", "未能从任何文件中成功提取有效数据。")
                self.lbl_status.setText("❌ 处理失败：无有效数据。")
                self.lbl_status.setErrorStyle()
                return False
            
            # --- Original Data ---
            # 为每个非LAF字段创建独立的数据集
            self.original_data_for_csv = {}
            data_fields_except_laf = [field for field in selected_fields if field != 'LAF']
            
            for field in data_fields_except_laf:
                field_info = DATA_FIELDS[field]
                
                # 创建时间行：第一列空，其他列为时间
                time_row = ['']  # 第一列空着，对应深度列位置
                for time_str in start_times_list:
                    time_row.append(time_str)
                
                # 创建列标题：第一列为Depth，其他列根据字段类型决定
                headers = ['Depth']
                for _ in start_times_list:
                    # TMP字段使用Temperature，其他字段使用字段名
                    if field == 'TMP':
                        headers.append('Temperature')
                    else:
                        headers.append(field)  # 使用字段缩写如ST、AST等
                
                # 创建数据矩阵
                num_rows = len(master_depth_array)
                data_matrix = []
                
                for row_idx in range(num_rows):
                    # 第一列：深度数据
                    row_data = [master_depth_array[row_idx]]
                    # 其他列：各个时间点的当前字段数据
                    for file_idx in range(files_processed_count):
                        if row_idx < len(all_data_dict[field][file_idx]):
                            row_data.append(all_data_dict[field][file_idx][row_idx])
                        else:
                            row_data.append(np.nan)
                    data_matrix.append(row_data)
                
                # 存储该字段的数据
                self.original_data_for_csv[field] = {
                    "time_row": time_row,
                    "headers": headers,
                    "data": data_matrix,
                    "field_name": field_info["name"]
                }

            # --- Processed Data (基于深度过滤) ---
            self.processed_data_for_csv = {}
            depth_vector = master_depth_array
            
            # 计算深度过滤索引
            start_indices = np.where(np.isclose(depth_vector, ui_start_depth, atol=1e-4))[0]
            if not start_indices.size > 0:
                start_idx = (np.abs(depth_vector - ui_start_depth)).argmin()
            else:
                start_idx = start_indices[0]

            end_indices = np.where(np.isclose(depth_vector, ui_end_depth, atol=1e-4))[0]
            if not end_indices.size > 0:
                end_idx_inclusive = (np.abs(depth_vector - ui_end_depth)).argmin()
            else:
                end_idx_inclusive = end_indices[0]

            if start_idx <= end_idx_inclusive:
                for field in data_fields_except_laf:
                    field_info = DATA_FIELDS[field]
                    
                    # 创建时间行：第一列空，其他列为时间
                    time_row_processed = ['']  # 第一列空着，对应深度列位置
                    for time_str in start_times_list:
                        time_row_processed.append(time_str)
                    
                    # 创建处理后数据的列标题
                    headers_processed = ['Depth']
                    for _ in start_times_list:
                        # TMP字段使用Temperature，其他字段使用字段名
                        if field == 'TMP':
                            headers_processed.append('Temperature')
                        else:
                            headers_processed.append(field)  # 使用字段缩写如ST、AST等
                    
                    filtered_data_matrix = []
                    for row_idx in range(start_idx, end_idx_inclusive + 1):
                        # 第一列：深度数据
                        row_data = [depth_vector[row_idx]]
                        # 其他列：各个时间点的当前字段数据
                        for file_idx in range(files_processed_count):
                            if row_idx < len(all_data_dict[field][file_idx]):
                                row_data.append(all_data_dict[field][file_idx][row_idx])
                            else:
                                row_data.append(np.nan)
                        filtered_data_matrix.append(row_data)
                    
                    self.processed_data_for_csv[field] = {
                        "time_row": time_row_processed,
                        "headers": headers_processed,
                        "data": filtered_data_matrix,
                        "field_name": field_info["name"]
                    }
            else:
                # 如果深度范围无效，为每个字段返回空数据
                for field in data_fields_except_laf:
                    field_info = DATA_FIELDS[field]
                    
                    # 创建时间行：第一列空，其他列为时间
                    time_row_processed = ['']  # 第一列空着，对应深度列位置
                    for time_str in start_times_list:
                        time_row_processed.append(time_str)
                    
                    headers_processed = ['Depth']
                    for _ in start_times_list:
                        # TMP字段使用Temperature，其他字段使用字段名
                        if field == 'TMP':
                            headers_processed.append('Temperature')
                        else:
                            headers_processed.append(field)  # 使用字段缩写如ST、AST等
                    
                    self.processed_data_for_csv[field] = {
                        "time_row": time_row_processed,
                        "headers": headers_processed,
                        "data": [],
                        "field_name": field_info["name"]
                    }

            QMessageBox.information(self, "处理完成", f"成功处理 {files_processed_count} 个XML文件。\n选择的字段: {', '.join([DATA_FIELDS[f]['name'] for f in selected_fields])}\n共生成 {len(data_fields_except_laf)} 个数据集。")
            self.lbl_status.setText(f"✅ {files_processed_count} 个文件已处理完成。可以导出数据了！")
            self.lbl_status.setSuccessStyle()
            return True

        except Exception as e:
            QMessageBox.critical(self, "处理失败", f"处理XML文件时发生未知错误：\n{str(e)}")
            self.lbl_status.setText(f"❌ 处理失败: {str(e)}")
            self.lbl_status.setErrorStyle()
            self.original_data_for_csv = None
            self.processed_data_for_csv = None
            return False

    def export_original_data(self):
        """根据选择的字段数量决定导出格式"""
        if not self.original_data_for_csv:
            if self.xml_files:
                if not self.process_imported_files():
                    return
                if not self.original_data_for_csv:
                    QMessageBox.warning(self, "导出错误", "未能生成原始数据。")
                    return
            else:
                QMessageBox.warning(self, "导出错误", "请先导入XML文件。")
                return
        
        # 根据字段数量决定导出格式
        field_count = len(self.original_data_for_csv)
        if field_count == 1:
            self._export_single_field_csv(self.original_data_for_csv, "original_data")
        else:
            self._export_multiple_fields_excel(self.original_data_for_csv, "original_data")

    def export_processed_data(self):
        """根据选择的字段数量决定导出格式"""
        if not self.processed_data_for_csv:
            if self.xml_files:
                if not self.process_imported_files():
                    return
                if not self.processed_data_for_csv:
                    QMessageBox.warning(self, "导出错误", "未能生成处理后数据。")
                    return
            else:
                QMessageBox.warning(self, "导出错误", "请先导入XML文件。")
                return
        
        # 根据字段数量决定导出格式
        field_count = len(self.processed_data_for_csv)
        if field_count == 1:
            self._export_single_field_csv(self.processed_data_for_csv, "processed_data")
        else:
            self._export_multiple_fields_excel(self.processed_data_for_csv, "processed_data")

    def _export_single_field_csv(self, data_dict, default_filename_prefix):
        """导出单个字段到CSV文件"""
        field_data = list(data_dict.values())[0]
        field_name = list(data_dict.keys())[0]
        
        options = QFileDialog.Options()
        fileName, _ = QFileDialog.getSaveFileName(
            self, f"导出 {default_filename_prefix} CSV文件",
            f"{default_filename_prefix}_{field_name}.csv",
            "CSV Files (*.csv);;All Files (*)", options=options
        )

        if fileName:
            if not fileName.endswith('.csv'):
                fileName += '.csv'
            
            try:
                with open(fileName, 'w', newline='', encoding='utf-8-sig') as csvfile:
                    writer = csv.writer(csvfile)
                    # 写入时间行（第一行）
                    writer.writerow(field_data["time_row"])
                    # 写入列标题行（第二行）
                    writer.writerow(field_data["headers"])
                    # 写入数据行
                    writer.writerows(field_data["data"])
                
                QMessageBox.information(self, "导出成功", f"CSV文件已成功导出到：\n{fileName}")
            except Exception as e:
                QMessageBox.critical(self, "导出失败", f"导出CSV文件时发生错误：\n{str(e)}")

    def _export_multiple_fields_excel(self, data_dict, default_filename_prefix):
        """导出多个字段到Excel文件"""
        if not EXCEL_AVAILABLE:
            QMessageBox.warning(self, "导出错误", "Excel导出功能需要安装pandas和openpyxl库。\n请运行: pip install pandas openpyxl")
            return

        # 获取选中的字段信息用于文件名
        selected_fields = [field for field, checkbox in self.data_field_checkboxes.items() if checkbox.isChecked() and field != 'LAF']
        field_names = "_".join(selected_fields) if selected_fields else "data"
        filename_with_fields = f"{default_filename_prefix}_{field_names}"

        options = QFileDialog.Options()
        fileName, _ = QFileDialog.getSaveFileName(
            self, f"导出 {default_filename_prefix} Excel文件",
            f"{filename_with_fields}_output.xlsx",
            "Excel Files (*.xlsx);;All Files (*)", options=options
        )

        if fileName:
            if not fileName.endswith('.xlsx'):
                fileName += '.xlsx'
            
            try:
                with pd.ExcelWriter(fileName, engine='openpyxl') as writer:
                    for field, field_data in data_dict.items():
                        # 创建时间行和标题行的数据
                        time_row = field_data["time_row"]
                        
                        # 创建字段特定的列标题：第一列为Depth，其他列为字段名
                        field_headers = ['Depth']
                        for _ in range(len(time_row) - 1):  # 减1因为第一列是空的
                            field_headers.append(field)  # 使用字段缩写如TMP、ST等
                        
                        # 创建完整的数据矩阵（包含时间行和标题行）
                        all_data = []
                        all_data.append(time_row)  # 第一行：时间信息
                        all_data.append(field_headers)  # 第二行：列标题
                        all_data.extend(field_data["data"])  # 数据行
                        
                        # 创建DataFrame（不使用列标题，因为我们手动管理前两行）
                        df = pd.DataFrame(all_data)
                        
                        # 使用字段名作为工作表名（限制长度）
                        sheet_name = field_data["field_name"][:31]  # Excel工作表名称限制31字符
                        
                        # 写入工作表（不包含索引和列标题）
                        df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
                
                QMessageBox.information(self, "导出成功", f"Excel文件已成功导出到：\n{fileName}\n包含 {len(data_dict)} 个工作表。")
            except Exception as e:
                QMessageBox.critical(self, "导出失败", f"导出Excel文件时发生错误：\n{str(e)}")

if __name__ == '__main__':
    app = QApplication(sys.argv)
    ex = SimpleXmlApp()
    sys.exit(app.exec_())