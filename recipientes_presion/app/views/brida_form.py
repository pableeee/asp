"""
BridaForm — master-list + edit dialog for ASME VIII App. 2 flange calculations.
"""
from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QSpinBox, QComboBox,
    QDialogButtonBox, QGroupBox, QMessageBox,
    QPushButton, QTableWidget, QTableWidgetItem,
    QLabel, QTabWidget, QWidget, QScrollArea,
    QSizePolicy,
)
from PySide6.QtCore import Qt

from app.models.modelo import obtener_modelo
from app.models.brida import (
    Brida, calcular_brida, listar_bridas, obtener_brida,
    sketch_to_loi, ALL_SKETCHES,
)
from app.models.bulon_catalogo import BulonCatalogo
from app.models.junta_catalogo import JuntaCatalogo
from app.views.bulon_catalogo_form import BulonCatalogoPicker
from app.views.junta_catalogo_form import JuntaCatalogoPicker


# ── Common gasket factors (ASME VIII App. 2, Table 2-5.1) ────────────────────
# (nombre, m, yo MPa, columna)
GASKET_PRESETS = [
    ("Caucho duro (dur > 75)",               6.50, 202.0, "I"),
    ("Caucho blando (dur < 75)",             1.00,   2.0, "II"),
    ("Espiro-metálica, espiral relleno, AS", 3.00,  69.0, "II"),
    ("Espiro-metálica, espiral relleno, SS", 3.00,  69.0, "II"),
    ("Fibra comprimida no metálica",         2.00,  11.0, "II"),
    ("Junta de cartón",                      2.00,  11.0, "II"),
    ("Lámina de PTFE",                       2.00,  11.0, "II"),
    ("Junta metálica oval o de 8",           6.50, 179.0, "II"),
    ("Anillo plano de acero suave",          5.50, 124.0, "I"),
    ("Anillo plano de hierro/acero blando",  5.50, 124.0, "I"),
    ("Anillo metálico de SS 304",            6.50, 179.0, "I"),
    ("Anillo metálico de acero al carbono",  5.50, 124.0, "I"),
]


class BridaForm(QDialog):
    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo_id = modelo_id
        modelo = obtener_modelo(modelo_id)
        nombre = modelo.nombre if modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Bridas — {nombre}")
        self.setMinimumSize(700, 420)
        self._setup_ui()
        self._refresh()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        self._table = QTableWidget(0, 8)
        self._table.setHorizontalHeaderLabels([
            "Nro", "Tipo", "Sketch", "LOI", "P (MPa)", "B/A (mm)", "tc (mm)", "tnom (mm)",
        ])
        self._table.setSelectionBehavior(QTableWidget.SelectRows)
        self._table.setEditTriggers(QTableWidget.NoEditTriggers)
        self._table.doubleClicked.connect(self._editar)
        layout.addWidget(self._table)

        btn_row = QHBoxLayout()
        btn_agregar = QPushButton("Agregar")
        btn_editar  = QPushButton("Editar")
        btn_eliminar = QPushButton("Eliminar")
        btn_agregar.clicked.connect(self._agregar)
        btn_editar.clicked.connect(self._editar)
        btn_eliminar.clicked.connect(self._eliminar)
        btn_row.addWidget(btn_agregar)
        btn_row.addWidget(btn_editar)
        btn_row.addWidget(btn_eliminar)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        buttons = QDialogButtonBox(QDialogButtonBox.Close)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _refresh(self):
        self._bridas = listar_bridas(self._modelo_id)
        self._table.setRowCount(len(self._bridas))
        for row, br in enumerate(self._bridas):
            self._table.setItem(row, 0, QTableWidgetItem(str(br.nro)))
            self._table.setItem(row, 1, QTableWidgetItem(br.tipo_brida or "—"))
            self._table.setItem(row, 2, QTableWidgetItem(br.sketch or "—"))
            self._table.setItem(row, 3, QTableWidgetItem(br.loi or "—"))
            self._table.setItem(row, 4, QTableWidgetItem(f"{br.P:.2f}"))
            self._table.setItem(row, 5, QTableWidgetItem(f"{br.B:.1f} / {br.A:.1f}"))
            self._table.setItem(row, 6, QTableWidgetItem(f"{br.tc:.2f}"))
            self._table.setItem(row, 7, QTableWidgetItem(f"{br.tnom:.2f}"))
        self._table.resizeColumnsToContents()

    def _selected_brida(self) -> Brida | None:
        rows = self._table.selectedItems()
        if not rows:
            return None
        row = self._table.currentRow()
        return self._bridas[row] if row < len(self._bridas) else None

    def _agregar(self):
        nro = max((b.nro for b in self._bridas), default=0) + 1
        br = Brida(modelo_id=self._modelo_id, nro=nro)
        dlg = _BridaEditDialog(br, parent=self)
        if dlg.exec():
            self._refresh()

    def _editar(self):
        br = self._selected_brida()
        if br is None:
            return
        dlg = _BridaEditDialog(br, parent=self)
        if dlg.exec():
            self._refresh()

    def _eliminar(self):
        br = self._selected_brida()
        if br is None:
            return
        if QMessageBox.question(
            self, "Eliminar",
            f"¿Eliminar brida Nº {br.nro}?",
            QMessageBox.Yes | QMessageBox.No,
        ) == QMessageBox.Yes:
            br.delete()
            self._refresh()


# ── Edit / calculate dialog ───────────────────────────────────────────────────

class _BridaEditDialog(QDialog):
    def __init__(self, br: Brida, parent=None):
        super().__init__(parent)
        self._br = br
        self.setWindowTitle(f"Brida Nº {br.nro}")
        self.setMinimumSize(680, 700)
        self._setup_ui()
        self._load()

    # ── UI construction ───────────────────────────────────────────────────────

    def _setup_ui(self):
        root = QVBoxLayout(self)
        tabs = QTabWidget()
        root.addWidget(tabs)

        tabs.addTab(self._tab_general(),   "General")
        tabs.addTab(self._tab_geometria(), "Geometría")
        tabs.addTab(self._tab_materiales(),"Materiales")
        tabs.addTab(self._tab_junta(),     "Junta")
        tabs.addTab(self._tab_bulones(),   "Bulones")
        tabs.addTab(self._tab_resultados(),"Resultados")

        btn_calc = QPushButton("Calcular")
        btn_calc.setFixedHeight(32)
        btn_calc.clicked.connect(self._calcular)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)

        root.addWidget(btn_calc)
        root.addWidget(buttons)

    def _dbl(self, min_=0.0, max_=99999.0, dec=2, suffix="") -> QDoubleSpinBox:
        sb = QDoubleSpinBox()
        sb.setRange(min_, max_)
        sb.setDecimals(dec)
        if suffix:
            sb.setSuffix(suffix)
        return sb

    def _tab_general(self) -> QWidget:
        w  = QWidget()
        fl = QFormLayout(w)

        self.sp_nro  = QSpinBox(); self.sp_nro.setRange(1, 99)
        fl.addRow("Nro:", self.sp_nro)

        self.ed_tipo = QLineEdit()
        fl.addRow("Tipo de brida:", self.ed_tipo)

        self.cb_sketch = QComboBox()
        self.cb_sketch.addItems(ALL_SKETCHES)
        fl.addRow("Sketch:", self.cb_sketch)

        self.lbl_loi = QLabel()
        fl.addRow("LOI:", self.lbl_loi)
        self.cb_sketch.currentTextChanged.connect(
            lambda s: self.lbl_loi.setText(sketch_to_loi(s))
        )

        self.ed_funcion  = QLineEdit()
        fl.addRow("Función:", self.ed_funcion)

        self.ed_plano    = QLineEdit()
        fl.addRow("Plano:", self.ed_plano)

        self.ed_revision = QLineEdit()
        fl.addRow("Revisión:", self.ed_revision)

        self.ed_fecha    = QLineEdit()
        self.ed_fecha.setPlaceholderText("AAAA-MM-DD")
        fl.addRow("Fecha:", self.ed_fecha)

        self.sp_P    = self._dbl(0, 9999, 3, " MPa")
        fl.addRow("Presión de diseño P:", self.sp_P)

        self.sp_temp = QSpinBox(); self.sp_temp.setRange(-200, 1000)
        self.sp_temp.setSuffix(" °C")
        fl.addRow("Temperatura:", self.sp_temp)

        self.sp_cf   = self._dbl(0, 50, 2, " mm")
        fl.addRow("Corrosión cf:", self.sp_cf)

        return w

    def _tab_geometria(self) -> QWidget:
        w  = QWidget()
        fl = QFormLayout(w)

        for attr, label in [
            ("sp_A", "A — OD de brida (mm):"),
            ("sp_B", "B — Agujero (bore, mm):"),
            ("sp_C", "C — Círculo pernos (mm):"),
            ("sp_G", "G — Diámetro reacción junta (mm):"),
            ("sp_go","go — Espesor cuello pequeño (mm):"),
            ("sp_g1","g1 — Espesor cuello grande (mm):"),
            ("sp_h", "h — Altura cuello (mm):"),
        ]:
            sb = self._dbl(0, 9999, 2, " mm")
            setattr(self, attr, sb)
            fl.addRow(label, sb)

        return w

    def _tab_materiales(self) -> QWidget:
        w  = QWidget()
        vl = QVBoxLayout(w)

        def _group(title, prefix) -> QGroupBox:
            gb = QGroupBox(title)
            fl = QFormLayout(gb)
            ed = QLineEdit()
            setattr(self, f"ed_{prefix}_mat", ed)
            fl.addRow("Material:", ed)
            sa = self._dbl(0, 9999, 1, " MPa")
            sd = self._dbl(0, 9999, 1, " MPa")
            setattr(self, f"sp_{prefix}_Sa", sa)
            setattr(self, f"sp_{prefix}_Sd", sd)
            fl.addRow("S admisible (montaje):", sa)
            fl.addRow("S admisible (diseño):", sd)
            return gb

        vl.addWidget(_group("Material de Brida",  "brida"))
        vl.addWidget(_group("Material de Cuello", "cuello"))
        vl.addWidget(_group("Material de Bulon",  "bulon"))
        vl.addStretch()
        return w

    def _tab_junta(self) -> QWidget:
        w  = QWidget()
        fl = QFormLayout(w)

        # Catalog picker button
        btn_junta_cat = QPushButton("Buscar en catálogo de juntas…")
        btn_junta_cat.clicked.connect(self._buscar_junta_catalogo)
        fl.addRow("", btn_junta_cat)

        self.cb_preset = QComboBox()
        self.cb_preset.addItem("— elegir preset —")
        for gp in GASKET_PRESETS:
            self.cb_preset.addItem(gp[0])
        self.cb_preset.currentIndexChanged.connect(self._apply_gasket_preset)
        fl.addRow("Preset de junta:", self.cb_preset)

        self.ed_jta_mat   = QLineEdit()
        fl.addRow("Material junta:", self.ed_jta_mat)

        self.ed_jta_clase = QLineEdit()
        fl.addRow("Clase/tipo:", self.ed_jta_clase)

        self.ed_facing    = QLineEdit()
        fl.addRow("Facing sketch:", self.ed_facing)

        self.sp_m  = self._dbl(0, 20, 2)
        fl.addRow("Factor m:", self.sp_m)

        self.sp_yo = self._dbl(0, 9999, 1, " MPa")
        fl.addRow("Tensión mínima yo:", self.sp_yo)

        self.ed_columna = QLineEdit()
        fl.addRow("Columna (I/II):", self.ed_columna)

        self.sp_N  = self._dbl(0, 999, 2, " mm")
        fl.addRow("N — ancho contacto junta:", self.sp_N)

        self.sp_Wo = self._dbl(0, 999, 2, " mm")
        fl.addRow("Wo — ancho externo:", self.sp_Wo)

        self.sp_Tn = self._dbl(0, 99, 2, " mm")
        fl.addRow("Tn — espesor junta:", self.sp_Tn)

        self.sp_bo = self._dbl(0, 99, 3, " mm")
        fl.addRow("bo — ancho efectivo básico:", self.sp_bo)

        self.sp_b1 = self._dbl(0, 99, 3, " mm")
        fl.addRow("b — ancho efectivo corregido:", self.sp_b1)

        return w

    def _tab_bulones(self) -> QWidget:
        w  = QWidget()
        fl = QFormLayout(w)

        # Catalog picker button
        btn_bulon_cat = QPushButton("Buscar en catálogo de bulones…")
        btn_bulon_cat.clicked.connect(self._buscar_bulon_catalogo)
        fl.addRow("", btn_bulon_cat)

        self.ed_norma = QLineEdit()
        fl.addRow("Norma bulon:", self.ed_norma)

        self.ed_medida = QLineEdit()
        fl.addRow("Medida:", self.ed_medida)

        self.sp_Abu = self._dbl(0, 9999, 2, " mm²")
        fl.addRow("Área por bulon (Abu):", self.sp_Abu)

        self.sp_Nb = QSpinBox()
        self.sp_Nb.setRange(0, 200)
        fl.addRow("Cantidad de bulones (Nb):", self.sp_Nb)

        return w

    def _tab_resultados(self) -> QWidget:
        outer = QWidget()
        vl = QVBoxLayout(outer)

        self._lbl_res = QLabel("Presione «Calcular» para ver resultados.")
        self._lbl_res.setWordWrap(True)
        self._lbl_res.setAlignment(Qt.AlignTop)
        self._lbl_res.setTextFormat(Qt.RichText)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(self._lbl_res)

        vl.addWidget(scroll)
        return outer

    # ── Data load / save ─────────────────────────────────────────────────────

    def _load(self):
        br = self._br
        self.sp_nro.setValue(br.nro)
        self.ed_tipo.setText(br.tipo_brida)
        idx = self.cb_sketch.findText(br.sketch)
        if idx >= 0:
            self.cb_sketch.setCurrentIndex(idx)
        self.lbl_loi.setText(sketch_to_loi(br.sketch))
        self.ed_funcion.setText(br.funcion)
        self.ed_plano.setText(br.plano)
        self.ed_revision.setText(br.revision)
        self.ed_fecha.setText(br.fecha)
        self.sp_P.setValue(br.P)
        self.sp_temp.setValue(br.temp)
        self.sp_cf.setValue(br.cf)

        self.sp_A.setValue(br.A)
        self.sp_B.setValue(br.B)
        self.sp_C.setValue(br.C)
        self.sp_G.setValue(br.G)
        self.sp_go.setValue(br.go)
        self.sp_g1.setValue(br.g1)
        self.sp_h.setValue(br.h)

        self.ed_brida_mat.setText(br.mater_brida)
        self.sp_brida_Sa.setValue(br.Sfa)
        self.sp_brida_Sd.setValue(br.Sfd)
        self.ed_cuello_mat.setText(br.mater_cuello)
        self.sp_cuello_Sa.setValue(br.Sna)
        self.sp_cuello_Sd.setValue(br.Snd)
        self.ed_bulon_mat.setText(br.mater_bulon)
        self.sp_bulon_Sa.setValue(br.Sba)
        self.sp_bulon_Sd.setValue(br.Sbd)

        self.ed_jta_mat.setText(br.mater_junta)
        self.ed_jta_clase.setText(br.clase_junta)
        self.ed_facing.setText(br.facing_sketch)
        self.sp_m.setValue(br.m)
        self.sp_yo.setValue(br.yo)
        self.ed_columna.setText(br.columna)
        self.sp_N.setValue(br.N)
        self.sp_Wo.setValue(br.Wo)
        self.sp_Tn.setValue(br.Tn)
        self.sp_bo.setValue(br.bo)
        self.sp_b1.setValue(br.b1)

        self.ed_norma.setText(br.norma_bulon)
        self.ed_medida.setText(br.medida)
        self.sp_Abu.setValue(br.Abu)
        self.sp_Nb.setValue(br.Nb)

        if br.tc > 0:
            self._mostrar_resultados()

    def _collect(self):
        br = self._br
        br.nro          = self.sp_nro.value()
        br.tipo_brida   = self.ed_tipo.text().strip()
        br.sketch       = self.cb_sketch.currentText()
        br.loi          = sketch_to_loi(br.sketch)
        br.funcion      = self.ed_funcion.text().strip()
        br.plano        = self.ed_plano.text().strip()
        br.revision     = self.ed_revision.text().strip()
        br.fecha        = self.ed_fecha.text().strip()
        br.P            = self.sp_P.value()
        br.temp         = self.sp_temp.value()
        br.cf           = self.sp_cf.value()

        br.A  = self.sp_A.value()
        br.B  = self.sp_B.value()
        br.C  = self.sp_C.value()
        br.G  = self.sp_G.value()
        br.go = self.sp_go.value()
        br.g1 = self.sp_g1.value()
        br.h  = self.sp_h.value()

        br.mater_brida  = self.ed_brida_mat.text().strip()
        br.Sfa          = self.sp_brida_Sa.value()
        br.Sfd          = self.sp_brida_Sd.value()
        br.mater_cuello = self.ed_cuello_mat.text().strip()
        br.Sna          = self.sp_cuello_Sa.value()
        br.Snd          = self.sp_cuello_Sd.value()
        br.mater_bulon  = self.ed_bulon_mat.text().strip()
        br.Sba          = self.sp_bulon_Sa.value()
        br.Sbd          = self.sp_bulon_Sd.value()

        br.mater_junta  = self.ed_jta_mat.text().strip()
        br.clase_junta  = self.ed_jta_clase.text().strip()
        br.facing_sketch= self.ed_facing.text().strip()
        br.m            = self.sp_m.value()
        br.yo           = self.sp_yo.value()
        br.columna      = self.ed_columna.text().strip()
        br.N            = self.sp_N.value()
        br.Wo           = self.sp_Wo.value()
        br.Tn           = self.sp_Tn.value()
        br.bo           = self.sp_bo.value()
        br.b1           = self.sp_b1.value()

        br.norma_bulon  = self.ed_norma.text().strip()
        br.medida       = self.ed_medida.text().strip()
        br.Abu          = self.sp_Abu.value()
        br.Nb           = self.sp_Nb.value()

    def _apply_gasket_preset(self, index: int):
        if index <= 0:
            return
        nombre, m, yo, col = GASKET_PRESETS[index - 1]
        self.ed_jta_mat.setText(nombre)
        self.sp_m.setValue(m)
        self.sp_yo.setValue(yo)
        self.ed_columna.setText(col)

    def _buscar_junta_catalogo(self):
        picker = JuntaCatalogoPicker(parent=self)
        if picker.exec():
            j = picker.selected()
            if j:
                self.ed_jta_mat.setText(j.tipo)
                self.sp_m.setValue(j.factor_m)
                self.sp_yo.setValue(j.yo)
                self.ed_columna.setText(j.columna)
                self.cb_preset.setCurrentIndex(0)   # clear preset combo

    def _buscar_bulon_catalogo(self):
        picker = BulonCatalogoPicker(parent=self)
        if picker.exec():
            b = picker.selected()
            if b:
                self.ed_norma.setText(b.norma)
                self.ed_medida.setText(b.denominacion)
                self.sp_Abu.setValue(b.root_area)

    def _calcular(self):
        self._collect()
        br = self._br

        # Basic geometry checks
        if br.B <= 0 or br.A <= 0 or br.A <= br.B:
            QMessageBox.warning(self, "Datos incompletos",
                                "A y B deben ser positivos y A > B.")
            return
        if br.P <= 0:
            QMessageBox.warning(self, "Datos incompletos", "Ingrese la presión P.")
            return
        if br.Sfd <= 0:
            QMessageBox.warning(self, "Datos incompletos",
                                "Ingrese la tensión admisible de diseño Sfd.")
            return

        try:
            calcular_brida(br)
        except ZeroDivisionError as exc:
            QMessageBox.critical(self, "Error de cálculo",
                                 f"División por cero: {exc}\nRevise los datos.")
            return
        except Exception as exc:
            QMessageBox.critical(self, "Error de cálculo", str(exc))
            return

        self._mostrar_resultados()

    def _mostrar_resultados(self):
        br = self._br
        Sf = br.Sfd or 1.0

        def _ok(val, lim):
            return "<span style='color:green;'>✓</span>" if val < lim else \
                   "<span style='color:red;'>✗</span>"

        lines = [
            "<table border='1' cellspacing='0' cellpadding='3' "
            "style='border-collapse:collapse; font-size:9pt;'>",
            "<tr><th colspan='2'>Resultados ASME VIII App. 2</th></tr>",
            f"<tr><td>LOI</td><td><b>{br.loi}</b></td></tr>",
            f"<tr><td>K = A/B</td><td>{br.A/br.B:.4f}</td></tr>",
            f"<tr><td>T</td><td>{br.T_factor:.4f}</td></tr>",
            f"<tr><td>Y</td><td>{br.Y_factor:.4f}</td></tr>",
            f"<tr><td>Z</td><td>{br.Z_factor:.4f}</td></tr>",
            f"<tr><td>U</td><td>{br.U_factor:.4f}</td></tr>",
            "<tr><td colspan='2'><b>Cargas de bulones (N)</b></td></tr>",
            f"<tr><td>Wm1 (operación)</td><td>{br.Wm1:,.0f}</td></tr>",
            f"<tr><td>Wm2 (asiento)</td><td>{br.Wm2:,.0f}</td></tr>",
            f"<tr><td>Am1 = Wm1/Sbd</td><td>{br.Am1:.2f} mm²</td></tr>",
            f"<tr><td>Am2 = Wm2/Sba</td><td>{br.Am2:.2f} mm²</td></tr>",
            f"<tr><td>Am requerida</td><td>{max(br.Am1, br.Am2):.2f} mm²</td></tr>",
            f"<tr><td>Ad disponible (Nb × Abu)</td><td>{br.Nb * br.Abu:.2f} mm²</td></tr>",
            "<tr><td colspan='2'><b>Momentos (N·mm)</b></td></tr>",
            f"<tr><td>HDo</td><td>{br.HDo:,.0f}</td></tr>",
            f"<tr><td>HTo</td><td>{br.HTo:,.0f}</td></tr>",
            f"<tr><td>HGo</td><td>{br.HGo:,.0f}</td></tr>",
            f"<tr><td>Mo1 (operación)</td><td>{br.Mo1:,.0f}</td></tr>",
            f"<tr><td>Mo2 (asiento)</td><td>{br.Mo2:,.0f}</td></tr>",
            f"<tr><td>Mo (controlante)</td><td><b>{br.mo:,.0f}</b></td></tr>",
        ]

        if br.loi != "LOOSE":
            lines += [
                "<tr><td colspan='2'><b>Factores de cuello</b></td></tr>",
                f"<tr><td>ho = √(B·go)</td><td>{br.ho:.4f} mm</td></tr>",
                f"<tr><td>f</td><td>{br.f_factor:.4f}</td></tr>",
                f"<tr><td>e = FL/ho</td><td>{br.e_factor:.6f}</td></tr>",
                f"<tr><td>d</td><td>{br.d_factor:.4f}</td></tr>",
                f"<tr><td>L</td><td>{br.L_factor:.4f}</td></tr>",
            ]

        ok_SH = _ok(br.SH, 1.5 * Sf)
        ok_SR = _ok(br.SR, Sf)
        ok_ST = _ok(br.ST, Sf)
        lines += [
            "<tr><td colspan='2'><b>Tensiones (MPa) — admisible Sf = "
            f"{Sf:.1f} MPa</b></td></tr>",
            f"<tr><td>SH (hub, lím 1.5·Sf = {1.5*Sf:.1f})</td>"
            f"<td>{br.SH:.2f} {ok_SH}</td></tr>",
            f"<tr><td>SR (radial, lím Sf)</td>"
            f"<td>{br.SR:.2f} {ok_SR}</td></tr>",
            f"<tr><td>ST (tang, lím Sf)</td>"
            f"<td>{br.ST:.2f} {ok_ST}</td></tr>",
            "<tr><td colspan='2'><b>Espesor requerido</b></td></tr>",
            f"<tr><td>tc (calculado)</td><td><b>{br.tc:.3f} mm</b></td></tr>",
            f"<tr><td>cf (corrosión)</td><td>{br.cf:.2f} mm</td></tr>",
            f"<tr><td>tc + cf (mínimo real)</td><td>{br.tc + br.cf:.3f} mm</td></tr>",
            f"<tr><td>tnom (adoptado)</td><td>{br.tnom:.2f} mm</td></tr>",
        ]
        lines.append("</table>")
        self._lbl_res.setText("\n".join(lines))

    def _save(self):
        self._collect()
        self._br.save()
        QMessageBox.information(self, "Guardado", "Brida guardada correctamente.")
        self.accept()
