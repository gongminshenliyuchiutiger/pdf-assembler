"""現代化亮色質感主題樣式表 (Minimal Light Editorial QSS)。"""

LIGHT_THEME_QSS = """
QMainWindow, QDialog {
    background-color: #f4f6f9;
    color: #1e293b;
}
QWidget {
    font-family: 'Microsoft JhengHei UI', 'Microsoft JhengHei', 'Segoe UI';
    font-size: 13px;
    color: #1e293b;
}
QWidget#MainCentral, QWidget#RightPanel {
    background-color: #f4f6f9;
}
QScrollArea, QWidget#SidebarContent {
    border: none;
    background-color: #ffffff;
}
QFrame#SidebarFrame {
    background-color: #ffffff;
    border-right: 1px solid #e2e8f0;
}
QFrame#ToolbarStrip {
    background-color: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 8px;
}
QFrame#FooterBar {
    background-color: #ffffff;
    border-top: 1px solid #e2e8f0;
}
QLabel, QCheckBox {
    background-color: transparent;
}
QListWidget {
    background-color: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 10px;
    padding: 8px;
    outline: none;
}
QListWidget:focus {
    border: 1px solid #2563eb;
}
QListWidget::item {
    background-color: #f8fafc;
    border: 1px solid #e2e8f0;
    margin: 4px;
    padding: 6px;
    border-radius: 8px;
    color: #334155;
}
QListWidget::item:hover {
    background-color: #f1f5f9;
    border: 1px solid #94a3b8;
}
QListWidget::item:selected {
    background-color: #eff6ff;
    border: 2px solid #2563eb;
    color: #1d4ed8;
    font-weight: 600;
}
QGroupBox {
    background-color: #f8fafc;
    border: 1px solid #e2e8f0;
    border-radius: 8px;
    margin-top: 10px;
    padding: 10px 8px 8px 8px;
    font-weight: 600;
    color: #475569;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 5px;
    background-color: #ffffff;
}
QPushButton {
    background-color: #ffffff;
    color: #334155;
    border: 1px solid #cbd5e1;
    padding: 5px 8px;
    border-radius: 6px;
    font-weight: 500;
}
QPushButton:hover {
    background-color: #f1f5f9;
    border-color: #94a3b8;
    color: #0f172a;
}
QPushButton:pressed {
    background-color: #e2e8f0;
}
QPushButton:disabled {
    background-color: #f8fafc;
    color: #94a3b8;
    border-color: #e2e8f0;
}
QPushButton#PrimaryBtn {
    background-color: #2563eb;
    border: 1px solid #2563eb;
    color: #ffffff;
    font-weight: 600;
    padding: 7px 10px;
}
QPushButton#PrimaryBtn:hover {
    background-color: #1d4ed8;
    border-color: #1d4ed8;
    color: #ffffff;
}
QPushButton#PrimaryBtn:pressed {
    background-color: #1e40af;
    color: #ffffff;
}
QPushButton#SuccessBtn {
    background-color: #0f766e;
    border: 1px solid #0f766e;
    color: #ffffff;
    font-weight: 600;
    padding: 7px 10px;
}
QPushButton#SuccessBtn:hover {
    background-color: #115e59;
    border-color: #115e59;
    color: #ffffff;
}
QPushButton#SuccessBtn:pressed {
    background-color: #134e4a;
    color: #ffffff;
}
QPushButton#DangerBtn {
    background-color: #fef2f2;
    border: 1px solid #fca5a5;
    color: #b91c1c;
    font-weight: 600;
}
QPushButton#DangerBtn:hover {
    background-color: #fee2e2;
    border-color: #ef4444;
    color: #991b1b;
}
QPushButton#CompactBtn {
    padding: 5px 4px;
    font-size: 12px;
    border-radius: 6px;
}
QPushButton#MiniBtn {
    padding: 4px 8px;
    font-size: 12px;
    border-radius: 5px;
}
QLineEdit, QComboBox {
    background-color: #ffffff;
    color: #1e293b;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 3px 8px;
    min-height: 20px;
}
QLineEdit:focus, QComboBox:focus {
    border: 1px solid #2563eb;
}
QLineEdit:disabled, QComboBox:disabled {
    background-color: #f1f5f9;
    color: #94a3b8;
    border-color: #e2e8f0;
}
QFrame#ModernStepper {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
}
QFrame#ModernStepper:disabled {
    background-color: #f1f5f9;
    border-color: #e2e8f0;
}
QSpinBox#StepperInnerSpin {
    background-color: transparent;
    border: none;
    color: #1e293b;
    padding: 0 2px;
    font-weight: 500;
}
QSpinBox#StepperInnerSpin:disabled {
    color: #94a3b8;
}
QPushButton#StepperBtn {
    background-color: transparent;
    border: none;
    border-radius: 4px;
    padding: 0;
}
QPushButton#StepperBtn:hover {
    background-color: #e2e8f0;
}
QPushButton#StepperBtn:pressed {
    background-color: #cbd5e1;
}
QPushButton#StepperBtn:disabled {
    background-color: transparent;
}
QComboBox::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: top right;
    width: 20px;
    border-left: 1px solid #e2e8f0;
    border-top-right-radius: 6px;
    border-bottom-right-radius: 6px;
    background-color: #f8fafc;
}
QComboBox::drop-down:hover {
    background-color: #e2e8f0;
}
QComboBox QAbstractItemView {
    background-color: #ffffff;
    color: #1e293b;
    border: 1px solid #cbd5e1;
    selection-background-color: #eff6ff;
    selection-color: #1d4ed8;
    outline: none;
    padding: 2px;
}
QComboBox QAbstractItemView::item {
    background-color: #ffffff;
    color: #1e293b;
    padding: 5px 8px;
    min-height: 22px;
}
QComboBox QAbstractItemView::item:selected {
    background-color: #eff6ff;
    color: #1d4ed8;
}
QCheckBox {
    spacing: 6px;
    color: #334155;
}
QCheckBox::indicator {
    width: 15px;
    height: 15px;
    border-radius: 4px;
    border: 1px solid #94a3b8;
    background-color: #ffffff;
}
QCheckBox::indicator:checked {
    background-color: #2563eb;
    border-color: #2563eb;
}
QSlider {
    background-color: transparent;
}
QSlider::groove:horizontal {
    height: 4px;
    background: #cbd5e1;
    border-radius: 2px;
}
QSlider::sub-page:horizontal {
    background: #2563eb;
    border-radius: 2px;
}
QSlider::handle:horizontal {
    background: #ffffff;
    border: 2px solid #2563eb;
    width: 12px;
    height: 12px;
    margin: -5px 0;
    border-radius: 7px;
}
QProgressBar {
    background-color: #e2e8f0;
    border: none;
    border-radius: 5px;
    text-align: center;
    height: 16px;
    color: #1e293b;
    font-size: 11px;
}
QProgressBar::chunk {
    background-color: #2563eb;
    border-radius: 5px;
}
QLabel#AppTitle {
    font-size: 18px;
    font-weight: 700;
    color: #0f172a;
}
QLabel#SectionHeader {
    color: #0f172a;
    font-weight: 600;
    font-size: 14px;
}
QLabel#BadgeLabel {
    background-color: #e2e8f0;
    color: #475569;
    border-radius: 10px;
    padding: 2px 10px;
    font-size: 12px;
    font-weight: 600;
}
QLabel#StatusLabel {
    color: #64748b;
    font-size: 12px;
}
QLabel#CopyrightLabel {
    color: #94a3b8;
    font-size: 11px;
    padding: 0;
}
QPushButton#SocialLinkBtn {
    background-color: transparent;
    border: none;
    color: #94a3b8;
    font-size: 11px;
    font-weight: 500;
    padding: 1px 6px;
}
QPushButton#SocialLinkBtn:hover {
    color: #475569;
    text-decoration: none;
    background-color: transparent;
}
QPushButton#SocialLinkBtn:pressed {
    color: #334155;
    background-color: transparent;
}
QSplitter::handle {
    background-color: #e2e8f0;
    height: 4px;
    border-radius: 2px;
}
QSplitter::handle:hover {
    background-color: #94a3b8;
}
QScrollBar:vertical {
    background: transparent;
    width: 8px;
    margin: 2px 0;
}
QScrollBar::handle:vertical {
    background: #cbd5e1;
    min-height: 28px;
    border-radius: 4px;
}
QScrollBar::handle:vertical:hover {
    background: #94a3b8;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}
QScrollBar:horizontal {
    background: transparent;
    height: 8px;
    margin: 0 2px;
}
QScrollBar::handle:horizontal {
    background: #cbd5e1;
    min-width: 28px;
    border-radius: 4px;
}
QScrollBar::handle:horizontal:hover {
    background: #94a3b8;
}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
    width: 0;
}
QMenu {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 4px;
}
QMenu::item {
    padding: 6px 18px;
    border-radius: 4px;
    color: #1e293b;
    background-color: #ffffff;
}
QMenu::item:selected {
    background-color: #eff6ff;
    color: #1d4ed8;
}
QMenu::separator {
    height: 1px;
    background: #e2e8f0;
    margin: 4px 8px;
}
"""
