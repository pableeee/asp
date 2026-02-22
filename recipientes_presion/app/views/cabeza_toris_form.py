from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QSpinBox, QComboBox, QLabel,
    QDialogButtonBox, QGroupBox, QMessageBox,
)

from app.models.modelo import obtener_modelo
from app.models.cabeza_toris import CabezaToris, obtener_cabeza_toris
from app.models.material import listar_materiales, tension_admisible

_STYLE_CALC   = "background-color: #ffffc0; font-weight: bold;"
_STYLE_RESULT = "background-color: #c0ffc0; font-weight: bold;"
_STYLE_WARN   = "background-color: #ffd0d0; font-weight: bold;"

_EFICIENCIAS = [
    (1.00, "1.00 — Radiografiado total"),
    (0.85, "0.85 — Radiografiado parcial"),
    (0.70, "0.70 — Sin radiografiar"),
]

_LR_LIMIT = 16.67   # ASME UG-32(i) — warn if L/r > 16.67


class CabezaTorisForm(QDialog):
    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo = obtener_modelo(modelo_id)
        self._cab = obtener_cabeza_toris(modelo_id) or CabezaToris(modelo_id=modelo_id)

        nombre = self._modelo.nombre if self._modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Cabeza Torisférica — {nombre}")
        self.setMinimumWidth(580)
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
        gb_geo = QGroupBox("Geometría — ASME VIII-1 UG-32(i)")
        gf = QFormLayout(gb_geo)

        self.sp_cant = QSpinBox()
        self.sp_cant.setRange(1, 10)
        self.sp_cant.valueChanged.connect(self._recalcular)
        gf.addRow("Cantidad de Cabezas:", self.sp_cant)

        self.sp_diam = QDoubleSpinBox()
        self.sp_diam.setRange(1.0, 100_000.0)
        self.sp_diam.setDecimals(1)
        self.sp_diam.setSuffix(" mm")
        self.sp_diam.valueChanged.connect(self._on_diam_changed)
        gf.addRow("Diámetro Interior (D):", self.sp_diam)

        self.sp_L = QDoubleSpinBox()
        self.sp_L.setRange(1.0, 100_000.0)
        self.sp_L.setDecimals(1)
        self.sp_L.setSuffix(" mm")
        self.sp_L.valueChanged.connect(self._recalcular)
        gf.addRow("Radio de Corona (L, typ. = D):", self.sp_L)

        self.sp_r = QDoubleSpinBox()
        self.sp_r.setRange(0.1, 100_000.0)
        self.sp_r.setDecimals(1)
        self.sp_r.setSuffix(" mm")
        self.sp_r.valueChanged.connect(self._recalcular)
        gf.addRow("Radio Tórico (r, typ. = 0.06·D):", self.sp_r)

        self.ed_lr = QLineEdit()
        self.ed_lr.setReadOnly(True)
        self.ed_lr.setStyleSheet(_STYLE_CALC)
        gf.addRow("Relación L/r:", self.ed_lr)

        self.ed_M = QLineEdit()
        self.ed_M.setReadOnly(True)
        self.ed_M.setStyleSheet(_STYLE_CALC)
        gf.addRow("Factor M = (3 + √(L/r)) / 4:", self.ed_M)

        self.sp_pollera = QDoubleSpinBox()
        self.sp_pollera.setRange(0.0, 5000.0)
        self.sp_pollera.setDecimals(1)
        self.sp_pollera.setSuffix(" mm")
        self.sp_pollera.valueChanged.connect(self._recalcular)
        gf.addRow("Altura de Pollera (h_s):", self.sp_pollera)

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
            "Resultados — t = P·L·M / (2·S·η − 0.2·P)  [UG-32(i)]"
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

    def _on_diam_changed(self, D: float):
        """Auto-set L=D and r=0.06·D when diameter changes."""
        if D > 0:
            self.sp_L.blockSignals(True)
            self.sp_r.blockSignals(True)
            self.sp_L.setValue(D)
            self.sp_r.setValue(round(0.06 * D, 1))
            self.sp_L.blockSignals(False)
            self.sp_r.blockSignals(False)
        self._recalcular()

    def _recalcular(self):
        if self._modelo is None:
            return
        P = self._modelo.presion_max * 0.1   # MPa
        T = self._modelo.temp_max
        L = self.sp_L.value()
        r = self.sp_r.value()
        S = tension_admisible(self.cb_mat.currentText(), T)

        # L/r ratio and M factor
        if r > 0:
            lr = L / r
            M = CabezaToris.factor_M(L, r)
            lr_str = f"{lr:.3f}"
            if lr > _LR_LIMIT:
                lr_str += "  ⚠ L/r > 16.67 (límite ASME UG-32(i))"
                self.ed_lr.setStyleSheet(_STYLE_WARN)
            else:
                self.ed_lr.setStyleSheet(_STYLE_CALC)
            self.ed_lr.setText(lr_str)
            self.ed_M.setText(f"{M:.4f}")
        else:
            self.ed_lr.setText("—")
            self.ed_M.setText("—")
            M = 1.0

        if S is None or S <= 0:
            self.ed_tension.setText("N/D")
            self.ed_t_calc.setText("—")
            return

        self.ed_tension.setText(f"{S:.2f}")
        eta = self._eta()
        t_calc = CabezaToris.calcular_espesor(P, L, r, S, eta)
        self.ed_t_calc.setText(f"{t_calc:.3f}")

        D = self.sp_diam.value()
        t_use = self.sp_t_nom.value() if self.sp_t_nom.value() > 0 else t_calc
        cnt = self.sp_cant.value()
        pollera = self.sp_pollera.value()

        if D > 0:
            self.ed_desarrollo.setText(
                f"{CabezaToris.calcular_desarrollo(D, t_use):.4f}"
            )
            self.ed_capacidad.setText(
                f"{CabezaToris.calcular_capacidad(D):.5f}"
            )
            self.ed_peso.setText(
                f"{CabezaToris.calcular_peso(D, t_use, pollera, cnt):.1f}"
            )

    def _load_data(self):
        c = self._cab
        self.sp_cant.setValue(c.cantidad)
        if c.diametro:
            self.sp_diam.blockSignals(True)
            self.sp_diam.setValue(c.diametro)
            self.sp_diam.blockSignals(False)
        if c.radio_corona:
            self.sp_L.setValue(c.radio_corona)
        elif c.diametro:
            self.sp_L.setValue(c.diametro)
        if c.radio_torico:
            self.sp_r.setValue(c.radio_torico)
        elif c.diametro:
            self.sp_r.setValue(round(0.06 * c.diametro, 1))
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
        c.cantidad      = self.sp_cant.value()
        c.diametro      = self.sp_diam.value()
        c.radio_corona  = self.sp_L.value()
        c.radio_torico  = self.sp_r.value()
        c.pollera       = self.sp_pollera.value()
        c.material      = self.cb_mat.currentText()
        c.eficiencia    = self._eta()
        c.espesor_nom   = self.sp_t_nom.value()
        c.espesor_calc  = _pf(self.ed_t_calc.text())
        c.desarrollo    = _pf(self.ed_desarrollo.text())
        c.capacidad     = _pf(self.ed_capacidad.text())
        c.peso          = _pf(self.ed_peso.text())
        c.save()
        QMessageBox.information(self, "Guardado", "Cabeza torisférica guardada correctamente.")
        self.accept()


def _pf(text: str) -> float:
    try:
        return float(text.split()[0])   # strip any warning suffix
    except (ValueError, TypeError, IndexError):
        return 0.0
