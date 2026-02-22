from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout, QHBoxLayout,
    QLineEdit, QDoubleSpinBox, QComboBox, QLabel,
    QDialogButtonBox, QGroupBox, QMessageBox,
)

from app.models.modelo import obtener_modelo
from app.models.envolvente import Envolvente, obtener_envolvente
from app.models.material import listar_materiales, tension_admisible

_STYLE_CALC   = "background-color: #ffffc0; font-weight: bold;"
_STYLE_RESULT = "background-color: #c0ffc0; font-weight: bold;"

_EFICIENCIAS = [
    (1.00, "1.00 — Radiografiado total (ASME Clase 1)"),
    (0.85, "0.85 — Radiografiado parcial (ASME Clase 2)"),
    (0.70, "0.70 — Sin radiografiar (ASME Clase 3)"),
]

_TIPOS_SOLD = [
    "A tope — Doble pasada (Tipo 1)",
    "A tope — Simple pasada (Tipo 2)",
    "Solape (Tipo 3)",
    "Otra",
]

_METODOS_SOLD = [
    "SMAW — Electrodo Revestido",
    "GMAW — MIG/MAG",
    "GTAW — TIG",
    "SAW — Arco Sumergido",
    "Otra",
]


class EnvolventeForm(QDialog):
    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo = obtener_modelo(modelo_id)
        self._env = obtener_envolvente(modelo_id) or Envolvente(modelo_id=modelo_id)

        nombre = self._modelo.nombre if self._modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Envolvente Cilíndrica — {nombre}")
        self.setMinimumWidth(560)
        self._setup_ui()
        self._load_data()

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------
    def _setup_ui(self):
        layout = QVBoxLayout(self)

        # Design conditions (from modelo, read-only)
        gb_cond = QGroupBox("Condiciones de Diseño")
        fl = QFormLayout(gb_cond)
        self.lbl_P = QLabel()
        self.lbl_T = QLabel()
        fl.addRow("Presión de Diseño:", self.lbl_P)
        fl.addRow("Temperatura de Diseño:", self.lbl_T)
        if self._modelo:
            p_mpa = self._modelo.presion_max * 0.1
            self.lbl_P.setText(f"{self._modelo.presion_max:.2f} bar  ({p_mpa:.3f} MPa)")
            self.lbl_T.setText(f"{self._modelo.temp_max} °C")
        layout.addWidget(gb_cond)

        # Geometry
        gb_geo = QGroupBox("Geometría")
        gf = QFormLayout(gb_geo)

        self.sp_diam = QDoubleSpinBox()
        self.sp_diam.setRange(1.0, 100_000.0)
        self.sp_diam.setDecimals(1)
        self.sp_diam.setSuffix(" mm")
        self.sp_diam.valueChanged.connect(self._recalcular)
        gf.addRow("Diámetro Interior (D):", self.sp_diam)

        self.sp_long = QDoubleSpinBox()
        self.sp_long.setRange(1.0, 100_000.0)
        self.sp_long.setDecimals(1)
        self.sp_long.setSuffix(" mm")
        self.sp_long.valueChanged.connect(self._recalcular)
        gf.addRow("Longitud (L):", self.sp_long)

        layout.addWidget(gb_geo)

        # Material & weld
        gb_mat = QGroupBox("Material y Soldadura")
        mf = QFormLayout(gb_mat)

        self.cb_mat = QComboBox()
        self.cb_mat.addItems(listar_materiales())
        self.cb_mat.currentTextChanged.connect(self._recalcular)
        mf.addRow("Material ASTM:", self.cb_mat)

        self.ed_tension = QLineEdit()
        self.ed_tension.setReadOnly(True)
        self.ed_tension.setStyleSheet(_STYLE_CALC)
        mf.addRow("Tensión Admisible S (MPa):", self.ed_tension)

        self.cb_eta = QComboBox()
        for _, desc in _EFICIENCIAS:
            self.cb_eta.addItem(desc)
        self.cb_eta.currentIndexChanged.connect(self._recalcular)
        mf.addRow("Eficiencia de Junta (η):", self.cb_eta)

        self.cb_tipo_sold = QComboBox()
        self.cb_tipo_sold.addItems(_TIPOS_SOLD)
        mf.addRow("Tipo de Soldadura:", self.cb_tipo_sold)

        self.cb_met_sold = QComboBox()
        self.cb_met_sold.addItems(_METODOS_SOLD)
        mf.addRow("Método de Soldadura:", self.cb_met_sold)

        layout.addWidget(gb_mat)

        # Results
        gb_res = QGroupBox("Resultados — ASME VIII-Div.1 UG-27(c)(1)  [t = P·R / (S·η − 0.6·P)]")
        rf = QFormLayout(gb_res)

        self.ed_t_calc = QLineEdit()
        self.ed_t_calc.setReadOnly(True)
        self.ed_t_calc.setStyleSheet(_STYLE_RESULT)
        rf.addRow("Espesor Mínimo Calculado (mm):", self.ed_t_calc)

        self.sp_t_nom = QDoubleSpinBox()
        self.sp_t_nom.setRange(0.0, 2000.0)
        self.sp_t_nom.setDecimals(2)
        self.sp_t_nom.setSuffix(" mm")
        self.sp_t_nom.valueChanged.connect(self._recalcular)
        rf.addRow("Espesor Nominal Adoptado (mm):", self.sp_t_nom)

        self.ed_desarrollo = QLineEdit()
        self.ed_desarrollo.setReadOnly(True)
        self.ed_desarrollo.setStyleSheet(_STYLE_CALC)
        rf.addRow("Superficie Lateral (m²):", self.ed_desarrollo)

        self.ed_capacidad = QLineEdit()
        self.ed_capacidad.setReadOnly(True)
        self.ed_capacidad.setStyleSheet(_STYLE_CALC)
        rf.addRow("Capacidad Interior (m³):", self.ed_capacidad)

        self.ed_peso = QLineEdit()
        self.ed_peso.setReadOnly(True)
        self.ed_peso.setStyleSheet(_STYLE_CALC)
        rf.addRow("Peso Aproximado (kg):", self.ed_peso)

        layout.addWidget(gb_res)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    # ------------------------------------------------------------------
    # Logic
    # ------------------------------------------------------------------
    def _eta(self) -> float:
        return _EFICIENCIAS[self.cb_eta.currentIndex()][0]

    def _recalcular(self):
        if self._modelo is None:
            return
        P = self._modelo.presion_max * 0.1  # bar → MPa
        T = self._modelo.temp_max
        D = self.sp_diam.value()
        S = tension_admisible(self.cb_mat.currentText(), T)

        if S is None or S <= 0:
            self.ed_tension.setText("N/D")
            self.ed_t_calc.setText("—")
            return

        self.ed_tension.setText(f"{S:.2f}")
        eta = self._eta()
        t_calc = Envolvente.calcular_espesor(P, D, S, eta)
        self.ed_t_calc.setText(f"{t_calc:.3f}")

        L = self.sp_long.value()
        t_use = self.sp_t_nom.value() if self.sp_t_nom.value() > 0 else t_calc
        if D > 0 and L > 0:
            self.ed_desarrollo.setText(
                f"{Envolvente.calcular_desarrollo(D, L, t_use):.4f}"
            )
            self.ed_capacidad.setText(
                f"{Envolvente.calcular_capacidad(D, L):.5f}"
            )
            self.ed_peso.setText(
                f"{Envolvente.calcular_peso(D, L, t_use):.1f}"
            )

    def _load_data(self):
        e = self._env
        if e.diametro:
            self.sp_diam.setValue(e.diametro)
        if e.longitud:
            self.sp_long.setValue(e.longitud)
        if e.material:
            idx = self.cb_mat.findText(e.material)
            if idx >= 0:
                self.cb_mat.setCurrentIndex(idx)
        for i, (val, _) in enumerate(_EFICIENCIAS):
            if abs(val - e.eficiencia) < 0.01:
                self.cb_eta.setCurrentIndex(i)
                break
        if e.tipo_soldadura:
            idx = self.cb_tipo_sold.findText(e.tipo_soldadura)
            if idx >= 0:
                self.cb_tipo_sold.setCurrentIndex(idx)
        if e.metodo_soldadura:
            idx = self.cb_met_sold.findText(e.metodo_soldadura)
            if idx >= 0:
                self.cb_met_sold.setCurrentIndex(idx)
        if e.espesor_nom:
            self.sp_t_nom.setValue(e.espesor_nom)
        self._recalcular()

    def _save(self):
        e = self._env
        e.diametro         = self.sp_diam.value()
        e.longitud         = self.sp_long.value()
        e.material         = self.cb_mat.currentText()
        e.eficiencia       = self._eta()
        e.tipo_soldadura   = self.cb_tipo_sold.currentText()
        e.metodo_soldadura = self.cb_met_sold.currentText()
        e.espesor_nom      = self.sp_t_nom.value()
        e.espesor_calc     = _parse_float(self.ed_t_calc.text())
        e.desarrollo       = _parse_float(self.ed_desarrollo.text())
        e.capacidad        = _parse_float(self.ed_capacidad.text())
        e.peso             = _parse_float(self.ed_peso.text())
        e.save()
        QMessageBox.information(self, "Guardado", "Envolvente guardada correctamente.")
        self.accept()


def _parse_float(text: str) -> float:
    try:
        return float(text)
    except (ValueError, TypeError):
        return 0.0
