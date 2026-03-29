"""
VEHDD Heated Desiccant Dryer Sizing - Standalone Windows application.
Run with: python -m app.main
"""
import sys
from pathlib import Path

# Ensure app root is on path when running as module
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PyQt6.QtWidgets import QApplication
from PyQt6.QtCore import Qt
from app.ui.main_window import MainWindow


def main():
    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )
    app = QApplication(sys.argv)
    app.setApplicationName("VEHDD Dryer Sizing")
    app.setOrganizationName("AIRFILTER ENGINEERING")
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
