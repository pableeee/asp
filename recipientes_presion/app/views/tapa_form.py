from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QSpinBox, QComboBox, QLabel,
    QDialogButtonBox, QGroupBox, QMessageBox,
)

from app.models.modelo import obtener_modelo
from app.models.tapa import TapaPlana, obtener_tapa, C_DESCRIPTIONS
from app.models.material import listar_materiales, tension_admisible

_STYLE_CALC   = "background-color: #ffffc0; font-weight: bold;"
_STYLE_RESULT = "background-color: #c0ffc0; font-weight: bold;"

_EFICIENCIAS = [
    (1.00, "1.00 — Sin aberturas en la tapa"),
    (0.85, "0.85 — Con aberturas"),
    (0.70, "0.70 — Con aberturas (sin radiografiar)"),
]

# Map combo index → tipo_union letter
_TIPOS = list(C_DESCRIPTIONS.keys())


class TapaPlanaForm(QDialog):
    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo = obtener_modelo(modelo_id)
        self._tapa = obtener_tapa(modelo_id) or TapaPlana(modelo_id=modelo_id)

        nombre = self._modelo.nombre if self._modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Tapa Plana — {nombre}")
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

        # Geometry & attachment
        gb_geo = QGroupBox("Geometría y Unión")
        gf = QFormLayout(gb_geo)

        self.sp_cant = QSpinBox()
        self.sp_cant.setRange(1, 10)
        self.sp_cant.valueChanged.connect(self._recalcular)
        gf.addRow("Cantidad:", self.sp_cant)

        self.sp_diam = QDoubleSpinBox()
        self.sp_diam.setRange(1.0, 100_000.0)
        self.sp_diam.setDecimals(1)
        self.sp_diam.setSuffix(" mm")
        self.sp_diam.valueChanged.connect(self._recalcular)
        gf.addRow("Diámetro Interior (d):", self.sp_diam)

        self.cb_tipo = QComboBox()
        for key in _TIPOS:
            self.cb_tipo.addItem(C_DESCRIPTIONS[key])
        self.cb_tipo.currentIndexChanged.connect(self._recalcular)
        gf.addRow("Tipo de Unión (ASME Tabla UG-34):", self.cb_tipo)

        self.ed_C = QLineEdit()
        self.ed_C.setReadOnly(True)
        self.ed_C.setStyleSheet(_STYLE_CALC)
        gf.addRow("Factor C:", self.ed_C)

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
        mf.addRow("Eficiencia (η):", self.cb_eta)

        layout.addWidget(gb_mat)

        # Results
        gb_res = QGroupBox(
            "Resultados — ASME VIII-Div.1 UG-34(c)  [t = d · √(C·P / (S·η))]"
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

    def _tipo_union(self) -> str:
        idx = self.cb_tipo.currentIndex()
        return _TIPOS[idx] if 0 <= idx < len(_TIPOS) else "e"

    def _recalcular(self):
        if self._modelo is None:
            return
        P = self._modelo.presion_max * 0.1
        T = self._modelo.temp_max
        d = self.sp_diam.value()
        tipo = self._tipo_union()
        C = TapaPlana.factor_C(tipo)
        self.ed_C.setText(f"{C:.2f}")

        S = tension_admisible(self.cb_mat.currentText(), T)
        if S is None or S <= 0:
            self.ed_tension.setText("N/D")
            self.ed_t_calc.setText("—")
            return

        self.ed_tension.setText(f"{S:.2f}")
        eta = self._eta()
        t_calc = TapaPlana.calcular_espesor(P, d, S, eta, tipo)
        self.ed_t_calc.setText(f"{t_calc:.3f}")

        t_use = self.sp_t_nom.value() if self.sp_t_nom.value() > 0 else t_calc
        cnt = self.sp_cant.value()
        if d > 0:
            self.ed_peso.setText(
                f"{TapaPlana.calcular_peso(d, t_use, cnt):.1f}"
            )

    def _load_data(self):
        t = self._tapa
        self.sp_cant.setValue(t.cantidad)
        if t.diametro:
            self.sp_diam.setValue(t.diametro)
        if t.tipo_union in _TIPOS:
            self.cb_tipo.setCurrentIndex(_TIPOS.index(t.tipo_union))
        if t.material:
            idx = self.cb_mat.findText(t.material)
            if idx >= 0:
                self.cb_mat.setCurrentIndex(idx)
        for i, (val, _) in enumerate(_EFICIENCIAS):
            if abs(val - t.eficiencia) < 0.01:
                self.cb_eta.setCurrentIndex(i)
                break
        if t.espesor_nom:
            self.sp_t_nom.setValue(t.espesor_nom)
        self._recalcular()

    def _save(self):
        t = self._tapa
        t.cantidad     = self.sp_cant.value()
        t.diametro     = self.sp_diam.value()
        t.tipo_union   = self._tipo_union()
        t.material     = self.cb_mat.currentText()
        t.eficiencia   = self._eta()
        t.espesor_nom  = self.sp_t_nom.value()
        t.espesor_calc = _pf(self.ed_t_calc.text())
        t.peso         = _pf(self.ed_peso.text())
        t.save()
        QMessageBox.information(self, "Guardado", "Tapa plana guardada correctamente.")
        self.accept()


def _pf(text: str) -> float:
    try:
        return float(text)
    except (ValueError, TypeError):
        return 0.0
