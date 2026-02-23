from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QSpinBox, QComboBox, QLabel,
    QDialogButtonBox, QGroupBox, QMessageBox,
)

from app.models.modelo import obtener_modelo
from app.models.placa import (
    PlacaTubular, obtener_placa, C_PLACA, TIPOS_PLACA, TIPO_KEYS,
)
from app.models.material import listar_materiales, tension_admisible

_STYLE_CALC   = "background-color: #ffffc0; font-weight: bold;"
_STYLE_RESULT = "background-color: #c0ffc0; font-weight: bold;"

_EFICIENCIAS = [
    (1.00, "1.00 — Sin perforaciones / ligamento completo"),
    (0.85, "0.85 — Con perforaciones (radiografiado)"),
    (0.70, "0.70 — Con perforaciones (sin radiografiar)"),
]


class PlacaTubularForm(QDialog):
    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo = obtener_modelo(modelo_id)
        self._placa = obtener_placa(modelo_id) or PlacaTubular(modelo_id=modelo_id)

        nombre = self._modelo.nombre if self._modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Placa Tubular — {nombre}")
        self.setMinimumWidth(620)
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
            self.lbl_P.setText(
                f"{self._modelo.presion_max:.2f} bar  ({p_mpa:.3f} MPa)"
            )
            self.lbl_T.setText(f"{self._modelo.temp_max} °C")
        layout.addWidget(gb_cond)

        # Geometry
        gb_geo = QGroupBox("Geometría")
        gf = QFormLayout(gb_geo)

        self.sp_cant = QSpinBox()
        self.sp_cant.setRange(1, 10)
        self.sp_cant.valueChanged.connect(self._recalcular)
        gf.addRow("Cantidad:", self.sp_cant)

        self.sp_D0 = QDoubleSpinBox()
        self.sp_D0.setRange(1.0, 100_000.0)
        self.sp_D0.setDecimals(1)
        self.sp_D0.setSuffix(" mm")
        self.sp_D0.valueChanged.connect(self._recalcular)
        gf.addRow("Diámetro Total (D0):", self.sp_D0)

        self.sp_d = QDoubleSpinBox()
        self.sp_d.setRange(1.0, 100_000.0)
        self.sp_d.setDecimals(1)
        self.sp_d.setSuffix(" mm")
        self.sp_d.valueChanged.connect(self._recalcular)
        gf.addRow("Diámetro Efectivo (d):", self.sp_d)

        self.cb_tipo = QComboBox()
        for _, desc in TIPOS_PLACA:
            self.cb_tipo.addItem(desc)
        gf.addRow("Configuración:", self.cb_tipo)

        layout.addWidget(gb_geo)

        # Material & efficiency
        gb_mat = QGroupBox("Material y Eficiencia de Junta")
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
        mf.addRow("Eficiencia de Junta (e):", self.cb_eta)

        self.sp_k = QDoubleSpinBox()
        self.sp_k.setRange(0.01, 5.0)
        self.sp_k.setDecimals(3)
        self.sp_k.setSingleStep(0.05)
        self.sp_k.setValue(1.0)
        self.sp_k.valueChanged.connect(self._recalcular)
        mf.addRow("Coeficiente de Refuerzo (k):", self.sp_k)

        self.ed_C = QLineEdit(f"{C_PLACA:.2f}")
        self.ed_C.setReadOnly(True)
        self.ed_C.setStyleSheet(_STYLE_CALC)
        mf.addRow("Factor C (fijo ASME):", self.ed_C)

        layout.addWidget(gb_mat)

        # Results
        gb_res = QGroupBox(
            "Resultados — ASME VIII-Div.1  [t = d · k · √(C · P / (S · e)),  C = 0.33]"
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

        self.sp_t_env = QDoubleSpinBox()
        self.sp_t_env.setRange(0.0, 2000.0)
        self.sp_t_env.setDecimals(2)
        self.sp_t_env.setSuffix(" mm")
        rf.addRow("Espesor Medido / Existente (mm):", self.sp_t_env)

        self.ed_desarrollo = QLineEdit()
        self.ed_desarrollo.setReadOnly(True)
        self.ed_desarrollo.setStyleSheet(_STYLE_CALC)
        rf.addRow("Área de Placa (m²):", self.ed_desarrollo)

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
        P = self._modelo.presion_max * 0.1   # bar → MPa
        T = self._modelo.temp_max
        d = self.sp_d.value()
        D0 = self.sp_D0.value()
        k = self.sp_k.value()
        eta = self._eta()

        S = tension_admisible(self.cb_mat.currentText(), T)
        if S is None or S <= 0:
            self.ed_tension.setText("N/D")
            self.ed_t_calc.setText("—")
            return

        self.ed_tension.setText(f"{S:.2f}")
        t_calc = PlacaTubular.calcular_espesor(P, d, k, S, eta)
        self.ed_t_calc.setText(f"{t_calc:.3f}")

        t_use = self.sp_t_nom.value() if self.sp_t_nom.value() > 0 else t_calc
        cant = self.sp_cant.value()
        if D0 > 0:
            des = PlacaTubular.calcular_desarrollo(D0)
            self.ed_desarrollo.setText(f"{des:.4f}")
            peso = PlacaTubular.calcular_peso(D0, t_use, cant)
            self.ed_peso.setText(f"{peso:.1f}")

    def _load_data(self):
        p = self._placa
        self.sp_cant.setValue(p.cantidad)
        if p.D0:
            self.sp_D0.setValue(p.D0)
        if p.d:
            self.sp_d.setValue(p.d)
        if p.tipo_placa in TIPO_KEYS:
            self.cb_tipo.setCurrentIndex(TIPO_KEYS.index(p.tipo_placa))
        self.sp_k.setValue(p.factor_k)
        if p.material:
            idx = self.cb_mat.findText(p.material)
            if idx >= 0:
                self.cb_mat.setCurrentIndex(idx)
        for i, (val, _) in enumerate(_EFICIENCIAS):
            if abs(val - p.eficiencia) < 0.01:
                self.cb_eta.setCurrentIndex(i)
                break
        if p.espesor_nom:
            self.sp_t_nom.setValue(p.espesor_nom)
        if p.espesor_env:
            self.sp_t_env.setValue(p.espesor_env)
        self._recalcular()

    def _save(self):
        p = self._placa
        p.cantidad     = self.sp_cant.value()
        p.D0           = self.sp_D0.value()
        p.d            = self.sp_d.value()
        p.tipo_placa   = TIPO_KEYS[self.cb_tipo.currentIndex()]
        p.factor_k     = self.sp_k.value()
        p.eficiencia   = self._eta()
        p.material     = self.cb_mat.currentText()
        p.espesor_nom  = self.sp_t_nom.value()
        p.espesor_env  = self.sp_t_env.value()
        p.espesor_calc = _pf(self.ed_t_calc.text())
        p.desarrollo   = _pf(self.ed_desarrollo.text())
        p.peso         = _pf(self.ed_peso.text())
        p.save()
        QMessageBox.information(self, "Guardado", "Placa tubular guardada correctamente.")
        self.accept()


def _pf(text: str) -> float:
    try:
        return float(text)
    except (ValueError, TypeError):
        return 0.0
