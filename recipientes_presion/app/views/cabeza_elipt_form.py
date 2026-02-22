from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QSpinBox, QComboBox, QLabel,
    QDialogButtonBox, QGroupBox, QMessageBox,
)

from app.models.modelo import obtener_modelo
from app.models.cabeza_elipt import CabezaElipt, obtener_cabeza_elipt
from app.models.material import listar_materiales, tension_admisible

_STYLE_CALC   = "background-color: #ffffc0; font-weight: bold;"
_STYLE_RESULT = "background-color: #c0ffc0; font-weight: bold;"

_EFICIENCIAS = [
    (1.00, "1.00 — Radiografiado total"),
    (0.85, "0.85 — Radiografiado parcial"),
    (0.70, "0.70 — Sin radiografiar"),
]


class CabezaEliptForm(QDialog):
    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo = obtener_modelo(modelo_id)
        self._cab = obtener_cabeza_elipt(modelo_id) or CabezaElipt(modelo_id=modelo_id)

        nombre = self._modelo.nombre if self._modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Cabeza Elíptica 2:1 — {nombre}")
        self.setMinimumWidth(560)
        self._setup_ui()
        self._load_data()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        # Design conditions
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
        gb_geo = QGroupBox("Geometría (cabeza elíptica 2:1 estándar)")
        gf = QFormLayout(gb_geo)

        self.sp_cant = QSpinBox()
        self.sp_cant.setRange(1, 10)
        self.sp_cant.valueChanged.connect(self._recalcular)
        gf.addRow("Cantidad de Cabezas:", self.sp_cant)

        self.sp_diam = QDoubleSpinBox()
        self.sp_diam.setRange(1.0, 100_000.0)
        self.sp_diam.setDecimals(1)
        self.sp_diam.setSuffix(" mm")
        self.sp_diam.valueChanged.connect(self._recalcular)
        gf.addRow("Diámetro Interior (D):", self.sp_diam)

        self.sp_pollera = QDoubleSpinBox()
        self.sp_pollera.setRange(0.0, 5000.0)
        self.sp_pollera.setDecimals(1)
        self.sp_pollera.setSuffix(" mm")
        self.sp_pollera.valueChanged.connect(self._recalcular)
        gf.addRow("Altura de Pollera (h_s):", self.sp_pollera)

        # K factor (calculated, shown informatively)
        self.ed_K = QLineEdit("1.000")
        self.ed_K.setReadOnly(True)
        self.ed_K.setStyleSheet(_STYLE_CALC)
        gf.addRow("Factor K (2:1 estándar = 1.000):", self.ed_K)

        layout.addWidget(gb_geo)

        # Material
        gb_mat = QGroupBox("Material")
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

        layout.addWidget(gb_mat)

        # Results
        gb_res = QGroupBox(
            "Resultados — ASME VIII-Div.1 UG-32(d)  [t = P·D·K / (2·S·η − 0.2·P)]"
        )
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
        rf.addRow("Superficie por cabeza (m²):", self.ed_desarrollo)

        self.ed_capacidad = QLineEdit()
        self.ed_capacidad.setReadOnly(True)
        self.ed_capacidad.setStyleSheet(_STYLE_CALC)
        rf.addRow("Capacidad por cabeza (m³):", self.ed_capacidad)

        self.ed_peso = QLineEdit()
        self.ed_peso.setReadOnly(True)
        self.ed_peso.setStyleSheet(_STYLE_CALC)
        rf.addRow("Peso total (kg):", self.ed_peso)

        layout.addWidget(gb_res)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _eta(self) -> float:
        return _EFICIENCIAS[self.cb_eta.currentIndex()][0]

    def _recalcular(self):
        if self._modelo is None:
            return
        P = self._modelo.presion_max * 0.1
        T = self._modelo.temp_max
        D = self.sp_diam.value()
        S = tension_admisible(self.cb_mat.currentText(), T)

        # K for standard 2:1 head
        K = CabezaElipt.factor_K(D, D / 4.0) if D > 0 else 1.0
        self.ed_K.setText(f"{K:.4f}")

        if S is None or S <= 0:
            self.ed_tension.setText("N/D")
            self.ed_t_calc.setText("—")
            return

        self.ed_tension.setText(f"{S:.2f}")
        eta = self._eta()
        t_calc = CabezaElipt.calcular_espesor(P, D, S, eta)
        self.ed_t_calc.setText(f"{t_calc:.3f}")

        t_use = self.sp_t_nom.value() if self.sp_t_nom.value() > 0 else t_calc
        cnt = self.sp_cant.value()
        pollera = self.sp_pollera.value()

        if D > 0:
            self.ed_desarrollo.setText(
                f"{CabezaElipt.calcular_desarrollo(D, t_use):.4f}"
            )
            self.ed_capacidad.setText(
                f"{CabezaElipt.calcular_capacidad(D):.5f}"
            )
            self.ed_peso.setText(
                f"{CabezaElipt.calcular_peso(D, t_use, pollera, cnt):.1f}"
            )

    def _load_data(self):
        c = self._cab
        self.sp_cant.setValue(c.cantidad)
        if c.diametro:
            self.sp_diam.setValue(c.diametro)
        if c.pollera:
            self.sp_pollera.setValue(c.pollera)
        if c.material:
            idx = self.cb_mat.findText(c.material)
            if idx >= 0:
                self.cb_mat.setCurrentIndex(idx)
        for i, (val, _) in enumerate(_EFICIENCIAS):
            if abs(val - c.eficiencia) < 0.01:
                self.cb_eta.setCurrentIndex(i)
                break
        if c.espesor_nom:
            self.sp_t_nom.setValue(c.espesor_nom)
        self._recalcular()

    def _save(self):
        c = self._cab
        c.cantidad     = self.sp_cant.value()
        c.diametro     = self.sp_diam.value()
        c.pollera      = self.sp_pollera.value()
        c.material     = self.cb_mat.currentText()
        c.eficiencia   = self._eta()
        c.espesor_nom  = self.sp_t_nom.value()
        c.espesor_calc = _pf(self.ed_t_calc.text())
        c.desarrollo   = _pf(self.ed_desarrollo.text())
        c.capacidad    = _pf(self.ed_capacidad.text())
        c.peso         = _pf(self.ed_peso.text())
        c.save()
        QMessageBox.information(self, "Guardado", "Cabeza elíptica guardada correctamente.")
        self.accept()


def _pf(text: str) -> float:
    try:
        return float(text)
    except (ValueError, TypeError):
        return 0.0
