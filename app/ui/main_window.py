"""
Main window: simple 4-parameter dryer sizing. Heatless mode outputs all possible models.
"""
from PyQt6.QtWidgets import (
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QGroupBox,
    QFormLayout,
    QLineEdit,
    QPushButton,
    QTextEdit,
    QLabel,
    QComboBox,
)
from PyQt6.QtGui import QFont

from app.engine.sizing_engine import SizingEngine
from app.engine.heatless_engine import HeatlessEngine


# The 4 core parameters for dryer selection (extend later)
INPUT_SPEC = [
    ("flow_m3h", "Flow rate", "m³/h"),
    ("pressure_bara", "Operating pressure", "bara"),
    ("inlet_temp_c", "Inlet temperature", "°C"),
    ("dewpoint_c", "Required pressure dew point", "°C"),
]


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Dryer Sizing")
        self.setMinimumSize(480, 420)
        self.resize(560, 500)
        self._heated_engine = SizingEngine()
        self._heatless_engine = HeatlessEngine()
        self._build_ui()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setSpacing(16)

        # Dryer type: Heated (VEHDD) or Heatless (C-HDD-N / HDD)
        mode_group = QGroupBox("Dryer type")
        mode_layout = QVBoxLayout(mode_group)
        self._mode_combo = QComboBox()
        self._mode_combo.addItems(["Heated (VEHDD)", "Heatless (C-HDD-N / HDD)"])
        mode_layout.addWidget(self._mode_combo)
        layout.addWidget(mode_group)

        title = QLabel("Desiccant dryer – sizing")
        title.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        layout.addWidget(title)

        # Inputs: only the 4 parameters
        input_group = QGroupBox("Operating conditions")
        input_layout = QFormLayout(input_group)
        self._inputs = {}
        for key, label, unit in INPUT_SPEC:
            le = QLineEdit()
            le.setPlaceholderText(f"e.g. {unit}")
            input_layout.addRow(f"{label} ({unit})", le)
            self._inputs[key] = le
        layout.addWidget(input_group)

        btn = QPushButton("Calculate")
        btn.setMinimumHeight(32)
        btn.clicked.connect(self._on_calculate)
        layout.addWidget(btn)

        results_group = QGroupBox("Results")
        results_layout = QVBoxLayout(results_group)
        self._results = QTextEdit()
        self._results.setReadOnly(True)
        self._results.setPlaceholderText("Enter the 4 values above and click Calculate.")
        results_layout.addWidget(self._results)
        layout.addWidget(results_group)

        self._status = QLabel("Ready.")
        self._status.setStyleSheet("color: #666;")
        layout.addWidget(self._status)

    def _on_calculate(self):
        try:
            values = {}
            for key in self._inputs:
                text = self._inputs[key].text().strip()
                try:
                    values[key] = float(text) if text else None
                except ValueError:
                    values[key] = None
            is_heatless = self._mode_combo.currentIndex() == 1
            if is_heatless:
                result = self._heatless_engine.calculate(
                    values.get("flow_m3h") or 0,
                    values.get("pressure_bara") or 0,
                    values.get("inlet_temp_c") or 0,
                    values.get("dewpoint_c") or 0,
                )
            else:
                result = self._heated_engine.calculate(values)
            self._results.setPlainText(result.get("report", ""))
            all_models = result.get("all_models") or []
            if all_models:
                self._status.setText(f"Done. {len(all_models)} possible model(s): {', '.join(all_models)}")
            else:
                self._status.setText("Done.")
        except Exception as e:
            self._results.setPlainText(f"Error: {e}")
            self._status.setText("Failed.")
