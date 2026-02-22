from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QSpinBox, QComboBox, QLabel,
    QDialogButtonBox, QGroupBox, QMessageBox,
)

from app.models.modelo import obtener_modelo
from app.models.cabeza_conic import CabezaConic, obtener_cabeza_conic
from app.models.material import listar_materiales, tension_admisible

_STYLE_CALC   = "background-color: #ffffc0; font-weight: bold;"
_STYLE_RESULT = "background-color: #c0ffc0; font-weight: bold;"
_STYLE_WARN   = "background-color: #ffc0c0; font-weight: bold;"

_EFICIENCIAS = [
    (1.00, "1.00 — Radiografiado total"),
    (0.85, "0.85 — Radiografiado parcial"),
    (0.70, "0.70 — Sin radiografiar"),
]


class CabezaConicForm(QDialog):
    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo = obtener_modelo(modelo_id)
        self._cab = obtener_cabeza_conic(modelo_id) or CabezaConic(modelo_id=modelo_id)

        nombre = self._modelo.nombre if self._modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Cabeza Cónica — {nombre}")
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
        gb_geo = QGroupBox("Geometría")
        gf = QFormLayout(gb_geo)

        self.sp_cant = QSpinBox()
        self.sp_cant.setRange(1, 10)
        self.sp_cant.valueChanged.connect(self._recalcular)
        gf.addRow("Cantidad:", self.sp_cant)

        self.sp_d_may = QDoubleSpinBox()
        self.sp_d_may.setRange(0.0, 100_000.0)
        self.sp_d_may.setDecimals(1)
        self.sp_d_may.setSuffix(" mm")
        self.sp_d_may.valueChanged.connect(self._recalcular)
        gf.addRow("Diámetro Mayor Interior (D):", self.sp_d_may)

        self.sp_d_men = QDoubleSpinBox()
        self.sp_d_men.setRange(0.0, 100_000.0)
        self.sp_d_men.setDecimals(1)
        self.sp_d_men.setSuffix(" mm")
        self.sp_d_men.valueChanged.connect(self._recalcular)
        gf.addRow("Diámetro Menor Interior (d, 0=cono completo):", self.sp_d_men)

        self.sp_altura = QDoubleSpinBox()
        self.sp_altura.setRange(1.0, 100_000.0)
        self.sp_altura.setDecimals(1)
        self.sp_altura.setSuffix(" mm")
        self.sp_altura.valueChanged.connect(self._recalcular)
        gf.addRow("Altura (H):", self.sp_altura)

        self.ed_alpha = QLineEdit()
        self.ed_alpha.setReadOnly(True)
        self.ed_alpha.setStyleSheet(_STYLE_CALC)
        gf.addRow("Semi-ángulo de vértice α (°):", self.ed_alpha)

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
            "Resultados — ASME VIII-Div.1 UG-32(f)  [t = P·D / (2·cos α·(S·η − 0.6·P))]"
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
        rf.addRow("Superficie lateral (m²):", self.ed_desarrollo)

        self.ed_capacidad = QLineEdit()
        self.ed_capacidad.setReadOnly(True)
        self.ed_capacidad.setStyleSheet(_STYLE_CALC)
        rf.addRow("Capacidad (m³):", self.ed_capacidad)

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
        D1 = self.sp_d_may.value()
        D2 = self.sp_d_men.value()
        H  = self.sp_altura.value()

        alpha = CabezaConic.angulo_semiapice(D1, D2, H) if H > 0 else 0.0
        style = _STYLE_WARN if alpha > 30.0 else _STYLE_CALC
        self.ed_alpha.setStyleSheet(style)
        self.ed_alpha.setText(f"{alpha:.2f}{'  ⚠ α > 30°, revisar ASME UG-32(g)' if alpha > 30 else ''}")

        S = tension_admisible(self.cb_mat.currentText(), T)
        if S is None or S <= 0:
            self.ed_tension.setText("N/D")
            self.ed_t_calc.setText("—")
            return

        self.ed_tension.setText(f"{S:.2f}")
        eta = self._eta()
        t_calc = CabezaConic.calcular_espesor(P, D1, S, eta, alpha)
        self.ed_t_calc.setText(f"{t_calc:.3f}")

        t_use = self.sp_t_nom.value() if self.sp_t_nom.value() > 0 else t_calc
        cnt = self.sp_cant.value()
        if D1 > 0 and H > 0:
            self.ed_desarrollo.setText(
                f"{CabezaConic.calcular_desarrollo(D1, D2, H, t_use):.4f}"
            )
            self.ed_capacidad.setText(
                f"{CabezaConic.calcular_capacidad(D1, D2, H):.5f}"
            )
            self.ed_peso.setText(
                f"{CabezaConic.calcular_peso(D1, D2, H, t_use, cnt):.1f}"
            )

    def _load_data(self):
        c = self._cab
        self.sp_cant.setValue(c.cantidad)
        if c.diam_mayor:
            self.sp_d_may.setValue(c.diam_mayor)
        if c.diam_menor:
            self.sp_d_men.setValue(c.diam_menor)
        if c.altura:
            self.sp_altura.setValue(c.altura)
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
        c.diam_mayor   = self.sp_d_may.value()
        c.diam_menor   = self.sp_d_men.value()
        c.altura       = self.sp_altura.value()
        c.material     = self.cb_mat.currentText()
        c.eficiencia   = self._eta()
        c.espesor_nom  = self.sp_t_nom.value()
        c.espesor_calc = _pf(self.ed_t_calc.text())
        c.desarrollo   = _pf(self.ed_desarrollo.text())
        c.capacidad    = _pf(self.ed_capacidad.text())
        c.peso         = _pf(self.ed_peso.text())
        c.save()
        QMessageBox.information(self, "Guardado", "Cabeza cónica guardada correctamente.")
        self.accept()


def _pf(text: str) -> float:
    try:
        return float(text.split()[0])   # strip any warning suffix
    except (ValueError, TypeError, IndexError):
        return 0.0
