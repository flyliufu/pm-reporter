"""Modern enterprise QSS stylesheet for the PySide6 desktop application."""

APP_QSS = """
QMainWindow, QDialog, QWidget {
    background-color: #F4F6F8;
    color: #111827;
    font-family: "Microsoft YaHei UI", "PingFang SC", "Noto Sans CJK SC", "WenQuanYi Micro Hei", sans-serif;
    font-size: 13px;
}

QLabel, QCheckBox, QRadioButton, QGroupBox {
    color: #111827;
    background-color: transparent;
}

QMenu {
    background-color: #FFFFFF;
    color: #111827;
    border: 1px solid #CBD5E1;
}

QMenu::item:selected {
    background-color: #DCFCE7;
    color: #14532D;
}

QToolBar {
    background-color: #FFFFFF;
    border-bottom: 1px solid #DCE3EA;
    spacing: 8px;
    padding: 6px 10px;
}

QToolBar QToolButton, QPushButton {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 5px 12px;
    color: #1E293B;
    font-weight: 500;
}

QToolBar QToolButton:hover, QPushButton:hover {
    background-color: #F1F5F9;
    border-color: #94A3B8;
}

QPushButton[class="primary"] {
    background-color: #1F7A4C;
    border: 1px solid #19643E;
    color: #FFFFFF;
}

QPushButton[class="primary"]:hover {
    background-color: #19643E;
}

QPushButton[class="danger"] {
    background-color: #FFF5F5;
    border: 1px solid #FCA5A5;
    color: #B91C1C;
}

QPushButton[class="danger"]:hover {
    background-color: #FEE2E2;
}

QLineEdit, QComboBox, QDoubleSpinBox, QSpinBox, QTextEdit {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 5px;
    padding: 4px 8px;
    color: #111827;
}

QLineEdit:focus, QComboBox:focus, QDoubleSpinBox:focus, QSpinBox:focus, QTextEdit:focus {
    border: 1px solid #1F7A4C;
}

QTreeWidget, QListWidget {
    background-color: #FFFFFF;
    color: #111827;
    border: 1px solid #DCE3EA;
    border-radius: 6px;
    outline: none;
    padding: 4px;
}

QTreeWidget::item, QListWidget::item {
    color: #111827;
    padding: 5px 4px;
    border-radius: 4px;
}

QTreeWidget::item:selected, QListWidget::item:selected {
    background-color: #DCFCE7;
    color: #14532D;
    font-weight: 600;
}

QTableWidget {
    background-color: #FFFFFF;
    alternate-background-color: #F8FAFC;
    color: #111827;
    border: 1px solid #DCE3EA;
    border-radius: 6px;
    gridline-color: #E2E8F0;
    selection-background-color: #DBEAFE;
    selection-color: #0F172A;
}

QTableWidget::item:selected {
    background-color: #DBEAFE;
}

QComboBox QAbstractItemView {
    background-color: #FFFFFF;
    color: #111827;
    selection-background-color: #DCFCE7;
    selection-color: #14532D;
}

QHeaderView::section {
    background-color: #E8F1E4;
    color: #1F2937;
    font-weight: 600;
    padding: 6px 6px;
    border: 0px;
    border-right: 1px solid #CBD5E1;
    border-bottom: 1px solid #CBD5E1;
}

QTabWidget::pane {
    border: 1px solid #DCE3EA;
    border-radius: 6px;
    background-color: #FFFFFF;
    top: -1px;
}

QTabBar::tab {
    background-color: #E9EEF3;
    color: #475569;
    padding: 8px 18px;
    margin-right: 4px;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    font-weight: 600;
}

QTabBar::tab:selected {
    background-color: #FFFFFF;
    color: #1F7A4C;
    border: 1px solid #DCE3EA;
    border-bottom: 2px solid #1F7A4C;
}

QFrame[class="card"] {
    background-color: #FFFFFF;
    border: 1px solid #DCE3EA;
    border-radius: 8px;
}

QLabel[class="kpi-title"] {
    color: #64748B;
    font-size: 11px;
}

QLabel[class="kpi-value"] {
    color: #0F172A;
    font-size: 16px;
    font-weight: 700;
}

QLabel[class="badge-pkg"] {
    background-color: #FEF3C7;
    color: #92400E;
    border: 1px solid #FCD34D;
    border-radius: 5px;
    padding: 4px 10px;
    font-weight: 600;
}

QLabel[class="badge-std"] {
    background-color: #DCFCE7;
    color: #166534;
    border: 1px solid #86EFAC;
    border-radius: 5px;
    padding: 4px 10px;
    font-weight: 600;
}

QStatusBar {
    background-color: #FFFFFF;
    border-top: 1px solid #DCE3EA;
    color: #475569;
}
"""
