"""
Safety valve sizing dialog.

Supports three service types via a tab widget:
  • Gas / Vapor
  • Vapor de Agua (steam, Napier formula)
  • Líquido

Pre-fills set pressure from the vessel's existing valve record if present.
After sizing, offers to write orifice letter and discharge capacity back to
the valve record.
"""
from __future__ import annotations

import math

from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QPushButton, QLabel, QGroupBox, QComboBox,
    QDoubleSpinBox, QTabWidget, QWidget, QMessageBox,
    QFrame,
)
from PySide6.QtCore import Qt
from PySide6.QtGui import QFont

from app.models.modelo import obtener_modelo
from app.models.valvula_seg import obtener_valvula_seg
from app.models.valvula_sizing import (
    API526_ORIFICES,
    size_gas, size_steam, size_liquid,
    calc_C_factor,
)
from app.models.fluido import listar_fluidos, Fluido


# ── helpers ─────────────────────────────────────────────────────────────────

def _dspin(lo=0.0, hi=99999.0, dec=3, suffix="", val=0.0) -> QDoubleSpinBox:
    sb = QDoubleSpinBox()
    sb.setRange(lo, hi)
    sb.setDecimals(dec)
    if suffix:
        sb.setSuffix(f" {suffix}")
    sb.setValue(val)
    return sb


def _bold(text: str) -> QLabel:
    lbl = QLabel(text)
    f = QFont()
    f.setBold(True)
    lbl.setFont(f)
    return lbl


def _separator() -> QFrame:
    line = QFrame()
    line.setFrameShape(QFrame.HLine)
    line.setFrameShadow(QFrame.Sunken)
    return line


# ── Result display widget ────────────────────────────────────────────────────

class _ResultPanel(QGroupBox):
    """Displays sizing results with colour-coded conclusion."""

    def __init__(self):
        super().__init__("Resultados")
        layout = QFormLayout(self)
        layout.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self._rows: dict[str, QLabel] = {}
        labels = [
            ("p1",         "P₁ (presión de alivio):"),
            ("c_factor",   "Factor C  (k-dependiente):"),
            ("flow_type",  "Régimen de flujo:"),
            ("a_req",      "Área requerida:"),
            ("",           ""),   # separator-like gap
            ("orifice",    "Orificio API 526 seleccionado:"),
            ("a_ori",      "Área del orificio:"),
            ("capacity",   "Capacidad del orificio:"),
        ]
        for key, lbl_text in labels:
            if key == "":
                layout.addRow(_separator())
                continue
            val_lbl = QLabel("—")
            val_lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
            if key in ("a_req", "orifice"):
                f = QFont(); f.setBold(True); val_lbl.setFont(f)
            layout.addRow(lbl_text, val_lbl)
            self._rows[key] = val_lbl

    def update(self, data: dict, service: str):
        P1 = data.get("P1_bar_abs", 0)
        self._rows["p1"].setText(f"{P1:.3f} bar abs  ({P1 * 100:.1f} kPa abs)")

        if service == "gas":
            C = data["C_factor"]
            self._rows["c_factor"].setText(f"{C:.5f}")
            flow = "Crítico (sónico)" if data["critical"] else "Subcrítico (subsónico)"
            self._rows["flow_type"].setText(flow)
            cap = f"{data['W_orifice']:.1f} kg/h"
        elif service == "steam":
            Ksh = data.get("Ksh", 1.0)
            self._rows["c_factor"].setText(f"Ksh = {Ksh:.4f}  (corrección de sobrecalentamiento)")
            self._rows["flow_type"].setText("Napier (vapor)")
            cap = f"{data['W_orifice']:.1f} kg/h"
        else:  # liquid
            self._rows["c_factor"].setText("—")
            self._rows["flow_type"].setText(f"Líquido  |  ΔP = {data['dP_kPa']:.1f} kPa")
            cap = f"{data['Q_orifice']:.2f} L/min"

        A_req = data["A_req"]
        letter = data["letter"]
        A_ori = data["letter_area"]

        self._rows["a_req"].setText(f"{A_req:.2f} mm²")
        self._rows["orifice"].setText(f"  {letter}  ")
        self._rows["a_ori"].setText(f"{A_ori:.1f} mm²")
        self._rows["capacity"].setText(cap)

        # Colour orifice label
        lbl = self._rows["orifice"]
        lbl.setStyleSheet(
            "background:#d0f0d0; padding:2px 8px; border-radius:4px; font-size:14pt; font-weight:bold;"
        )

    def clear(self):
        for lbl in self._rows.values():
            lbl.setText("—")
            lbl.setStyleSheet("")


# ── Gas / Vapour tab ─────────────────────────────────────────────────────────

class _GasTab(QWidget):
    def __init__(self):
        super().__init__()
        # Load fluids from DB; fall back to empty list if DB not yet initialised
        try:
            self._fluidos: list[Fluido] = listar_fluidos()
        except Exception:
            self._fluidos = []

        layout = QVBoxLayout(self)

        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.cb_fluid = QComboBox()
        for f in self._fluidos:
            self.cb_fluid.addItem(f.nombre, userData=f.id)
        self.cb_fluid.addItem("(Otro — manual)", userData=None)
        self.cb_fluid.currentIndexChanged.connect(self._on_fluid_changed)
        form.addRow("Fluido:", self.cb_fluid)

        self.sp_M = _dspin(0.1, 500.0, 3, "kg/kmol", 28.97)
        form.addRow("Peso molecular (M):", self.sp_M)

        self.sp_k = _dspin(1.0, 2.0, 3, "", 1.40)
        form.addRow("Relación k = Cp/Cv:", self.sp_k)

        self.sp_Z = _dspin(0.01, 2.0, 3, "", 1.0)
        form.addRow("Factor de compresibilidad (Z):", self.sp_Z)

        self.sp_T = _dspin(-100.0, 800.0, 1, "°C", 50.0)
        form.addRow("Temperatura de alivio (T):", self.sp_T)

        self.sp_W = _dspin(0.0, 1e6, 1, "kg/h", 0.0)
        form.addRow("Caudal másico requerido (W):*", self.sp_W)

        layout.addLayout(form)
        layout.addStretch()

        self._on_fluid_changed(self.cb_fluid.currentIndex())

    def _on_fluid_changed(self, index: int):
        fid = self.cb_fluid.itemData(index)
        fluido = next((f for f in self._fluidos if f.id == fid), None)
        manual = fluido is None or fluido.M is None
        self.sp_M.setEnabled(manual)
        self.sp_k.setEnabled(manual)
        self.sp_Z.setEnabled(manual)
        if fluido is not None:
            if fluido.M is not None:
                self.sp_M.setValue(fluido.M)
            if fluido.k is not None:
                self.sp_k.setValue(fluido.k)
            self.sp_Z.setValue(fluido.Z)

    def select_fluid_by_name(self, name: str) -> None:
        """Try to select the combo entry whose name contains `name` (case-insensitive)."""
        name_lower = name.lower()
        for i in range(self.cb_fluid.count()):
            if name_lower in self.cb_fluid.itemText(i).lower():
                self.cb_fluid.setCurrentIndex(i)
                return

    def values(self) -> dict:
        return {
            "M": self.sp_M.value(),
            "k": self.sp_k.value(),
            "Z": self.sp_Z.value(),
            "T_C": self.sp_T.value(),
            "W": self.sp_W.value(),
        }


# ── Steam tab ────────────────────────────────────────────────────────────────

class _SteamTab(QWidget):
    def __init__(self):
        super().__init__()
        layout = QVBoxLayout(self)

        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.sp_T = _dspin(100.0, 500.0, 1, "°C", 180.0)
        form.addRow("Temperatura del vapor (T):", self.sp_T)

        lbl_ksh = QLabel(
            "El Ksh se calcula automáticamente según\n"
            "API 520 Tabla 4 (aproximación)."
        )
        lbl_ksh.setStyleSheet("color: #555; font-size: 8pt;")
        form.addRow("", lbl_ksh)

        self.sp_W = _dspin(0.0, 1e6, 1, "kg/h", 0.0)
        form.addRow("Caudal másico requerido (W):*", self.sp_W)

        layout.addLayout(form)
        layout.addStretch()

    def values(self) -> dict:
        return {"T_C": self.sp_T.value(), "W": self.sp_W.value()}


# ── Liquid tab ───────────────────────────────────────────────────────────────

class _LiquidTab(QWidget):
    def __init__(self):
        super().__init__()
        layout = QVBoxLayout(self)

        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.sp_G = _dspin(0.01, 20.0, 3, "", 1.0)
        form.addRow("Gravedad específica (G):", self.sp_G)

        self.sp_Kw = _dspin(0.1, 1.0, 3, "", 1.0)
        form.addRow("Corrección contrapresión (Kw):", self.sp_Kw)

        self.sp_Kv = _dspin(0.1, 1.0, 3, "", 1.0)
        form.addRow("Corrección viscosidad (Kv):", self.sp_Kv)

        self.sp_Q = _dspin(0.0, 1e6, 2, "L/min", 0.0)
        form.addRow("Caudal volumétrico requerido (Q):*", self.sp_Q)

        layout.addLayout(form)
        layout.addStretch()

    def values(self) -> dict:
        return {
            "G": self.sp_G.value(),
            "Kw": self.sp_Kw.value(),
            "Kv": self.sp_Kv.value(),
            "Q": self.sp_Q.value(),
        }


# ── Main dialog ──────────────────────────────────────────────────────────────

class ValvulaSizingForm(QDialog):
    """PSV sizing calculator for gas/vapour, steam and liquid service."""

    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo_id = modelo_id
        self._modelo = obtener_modelo(modelo_id)
        self._vsv = obtener_valvula_seg(modelo_id)
        self._last_result: dict | None = None
        self._last_service: str = "gas"

        nombre = self._modelo.nombre if self._modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Dimensionamiento Válvula de Seguridad — {nombre}")
        self.setMinimumSize(680, 700)
        self._setup_ui()
        self._prefill()

    # ------------------------------------------------------------------
    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(8)

        # Info bar
        if self._modelo:
            p_bar = self._modelo.presion_max
            info = (f"Recipiente: <b>{self._modelo.nombre}</b> &nbsp;&nbsp; "
                    f"P_diseño = <b>{p_bar:.2f} bar</b> &nbsp;&nbsp; "
                    f"T_diseño = <b>{self._modelo.temp_max} °C</b>")
            lbl = QLabel(info)
            lbl.setTextFormat(Qt.RichText)
            lbl.setStyleSheet("background:#e8f0fe; padding:4px 8px; border-radius:4px;")
            layout.addWidget(lbl)

        # ── Operating conditions ──────────────────────────────────
        gb_op = QGroupBox("Condiciones de Operación")
        f_op = QFormLayout(gb_op)
        f_op.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.sp_Pset = _dspin(0.1, 9999.0, 2, "bar g", 0.0)
        f_op.addRow("Presión de ajuste / apertura (P_set):*", self.sp_Pset)

        self.sp_accum = _dspin(0.0, 50.0, 1, "%", 10.0)
        f_op.addRow("Acumulación:", self.sp_accum)

        self.sp_Pback = _dspin(0.0, 9999.0, 2, "bar g", 0.0)
        f_op.addRow("Contrapresión (P_back):", self.sp_Pback)

        self.sp_Kd = _dspin(0.1, 1.0, 3, "", 0.975)
        self.sp_Kd.setToolTip(
            "Coeficiente de descarga efectivo.\n"
            "API 520: 0.975 para gases; 0.65 para líquidos; 0.975 para vapor."
        )
        f_op.addRow("Coef. de descarga (Kd):", self.sp_Kd)

        layout.addWidget(gb_op)

        # ── Service-specific tabs ─────────────────────────────────
        self._tabs = QTabWidget()
        self._tab_gas   = _GasTab()
        self._tab_steam = _SteamTab()
        self._tab_liq   = _LiquidTab()
        self._tabs.addTab(self._tab_gas,   "Gas / Vapor")
        self._tabs.addTab(self._tab_steam, "Vapor de Agua")
        self._tabs.addTab(self._tab_liq,   "Líquido")
        self._tabs.currentChanged.connect(lambda _: self._result_panel.clear())
        layout.addWidget(self._tabs)

        # ── Calc button ───────────────────────────────────────────
        btn_calc = QPushButton("▶  Calcular")
        btn_calc.setFixedHeight(34)
        btn_calc.setStyleSheet("font-weight:bold; font-size:11pt;")
        btn_calc.clicked.connect(self._calcular)
        layout.addWidget(btn_calc)

        # ── Results ───────────────────────────────────────────────
        self._result_panel = _ResultPanel()
        layout.addWidget(self._result_panel)

        # ── API 526 reference table (compact) ────────────────────
        gb_ref = QGroupBox("Referencia: Orificios normalizados API 526")
        ref_layout = QHBoxLayout(gb_ref)
        cols = [API526_ORIFICES[i::3] for i in range(3)]
        for col in cols:
            lbl_text = ""
            for letter, area in col:
                lbl_text += f"<b>{letter}</b> = {area:.0f} mm²<br>"
            lbl = QLabel(lbl_text)
            lbl.setTextFormat(Qt.RichText)
            lbl.setAlignment(Qt.AlignTop)
            ref_layout.addWidget(lbl)
        layout.addWidget(gb_ref)

        # ── Bottom buttons ────────────────────────────────────────
        btn_row = QHBoxLayout()
        self._btn_apply = QPushButton("Guardar en registro de válvula")
        self._btn_apply.setEnabled(False)
        self._btn_apply.clicked.connect(self._apply_to_valve)
        btn_row.addWidget(self._btn_apply)
        btn_row.addStretch()
        btn_close = QPushButton("Cerrar")
        btn_close.clicked.connect(self.accept)
        btn_row.addWidget(btn_close)
        layout.addLayout(btn_row)

    def _prefill(self):
        """Pre-fill from vessel design pressure and existing valve record."""
        if self._modelo:
            # Prefill with design pressure as starting point
            self.sp_Pset.setValue(self._modelo.presion_max)

        if self._vsv and self._vsv.presion_apertura > 0:
            self.sp_Pset.setValue(self._vsv.presion_apertura)

        if self._modelo and self._modelo.fluido:
            fluido_lower = self._modelo.fluido.lower()
            # Try to pick a sensible tab
            if "agua" in fluido_lower or "water" in fluido_lower:
                self._tabs.setCurrentIndex(1)  # Steam
            elif any(x in fluido_lower for x in ["aceite", "oil", "hidraul"]):
                self._tabs.setCurrentIndex(2)  # Liquid
                self._tab_liq.sp_G.setValue(0.87)
            else:
                # Try to match vessel fluid name in the gas catalog combo
                self._tab_gas.select_fluid_by_name(self._modelo.fluido)

    # ------------------------------------------------------------------
    def _service(self) -> str:
        return ["gas", "steam", "liquid"][self._tabs.currentIndex()]

    def _calcular(self):
        self._result_panel.clear()
        service = self._service()
        Pset = self.sp_Pset.value()
        if Pset <= 0:
            QMessageBox.warning(self, "Error", "Ingrese una presión de ajuste > 0.")
            return

        accum = self.sp_accum.value() / 100.0
        Pback = self.sp_Pback.value()
        Kd = self.sp_Kd.value()

        try:
            if service == "gas":
                v = self._tab_gas.values()
                if v["W"] <= 0:
                    QMessageBox.warning(self, "Error", "Ingrese el caudal másico requerido.")
                    return
                result = size_gas(
                    W_kg_h=v["W"], k=v["k"], M=v["M"],
                    T_C=v["T_C"], Z=v["Z"], Kd=Kd,
                    P_set_bar=Pset, P_back_bar=Pback, accum_pct=accum,
                )

            elif service == "steam":
                v = self._tab_steam.values()
                if v["W"] <= 0:
                    QMessageBox.warning(self, "Error", "Ingrese el caudal másico requerido.")
                    return
                result = size_steam(
                    W_kg_h=v["W"], Kd=Kd,
                    P_set_bar=Pset, T_C=v["T_C"], accum_pct=accum,
                )

            else:  # liquid
                v = self._tab_liq.values()
                if v["Q"] <= 0:
                    QMessageBox.warning(self, "Error", "Ingrese el caudal volumétrico requerido.")
                    return
                result = size_liquid(
                    Q_lmin=v["Q"], G=v["G"], Kd=Kd,
                    P_set_bar=Pset, P_back_bar=Pback, accum_pct=accum,
                    Kw=v["Kw"], Kv=v["Kv"],
                )

        except Exception as exc:
            QMessageBox.critical(self, "Error de cálculo", str(exc))
            return

        self._last_result = result
        self._last_service = service
        self._result_panel.update(result, service)
        self._btn_apply.setEnabled(True)

    def _apply_to_valve(self):
        """Write orifice letter and discharge capacity back to the valve record."""
        if self._last_result is None:
            return

        vsv = self._vsv
        if vsv is None:
            QMessageBox.warning(
                self, "Sin registro de válvula",
                "No hay registro de válvula de seguridad para este recipiente.\n"
                "Créelo primero desde Inspección → Válvula de Seguridad."
            )
            return

        letter = self._last_result["letter"]
        if self._last_service == "liquid":
            cap = self._last_result["Q_orifice"]
            unit = "L/min"
        else:
            cap = self._last_result["W_orifice"]
            unit = "kg/h"

        resp = QMessageBox.question(
            self, "Guardar resultado",
            f"¿Actualizar el registro de válvula con:\n"
            f"  Orificio: {letter}\n"
            f"  Capacidad de descarga: {cap:.1f} {unit}?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            vsv.orificio = letter
            vsv.capacidad_descarga = round(cap, 2)
            vsv.save()
            QMessageBox.information(
                self, "Guardado",
                "Registro de válvula actualizado correctamente."
            )
