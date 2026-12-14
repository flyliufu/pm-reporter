"""Application entry point for Contract Quotation & Monthly Revenue Manager (PySide6)."""
from __future__ import annotations

import sys

from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication

from app.ui.main_window import MainWindow
from app.ui.styles import APP_QSS


def _apply_light_palette(app: QApplication) -> None:
    """Force a crisp light palette so system dark themes don't render white text on white cells."""
    app.setStyle("Fusion")
    pal = QPalette()
    pal.setColor(QPalette.Window, QColor("#F4F6F8"))
    pal.setColor(QPalette.WindowText, QColor("#111827"))
    pal.setColor(QPalette.Base, QColor("#FFFFFF"))
    pal.setColor(QPalette.AlternateBase, QColor("#F8FAFC"))
    pal.setColor(QPalette.ToolTipBase, QColor("#FFFFFF"))
    pal.setColor(QPalette.ToolTipText, QColor("#111827"))
    pal.setColor(QPalette.Text, QColor("#111827"))
    pal.setColor(QPalette.Button, QColor("#FFFFFF"))
    pal.setColor(QPalette.ButtonText, QColor("#111827"))
    pal.setColor(QPalette.BrightText, QColor("#B91C1C"))
    pal.setColor(QPalette.Highlight, QColor("#DBEAFE"))
    pal.setColor(QPalette.HighlightedText, QColor("#0F172A"))
    pal.setColor(QPalette.PlaceholderText, QColor("#94A3B8"))
    app.setPalette(pal)


def main() -> int:
    app = QApplication(sys.argv)
    app.setApplicationName("合同报价与月度收入确认管理工具")
    _apply_light_palette(app)
    app.setStyleSheet(APP_QSS)

    win = MainWindow()
    win.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
