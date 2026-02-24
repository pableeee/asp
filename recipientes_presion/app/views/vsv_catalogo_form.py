"""
Safety valve catalog browser and editor.

Two tabs:
  • Válvulas   — vsv_catalogo (marca/modelo/tipo + service range + materials)
  • Orificios  — vsv_orificos (marca, orifice letter, diameter, Kd)

VsvCatalogoPicker is a slimmed-down read-only dialog used by ValvulaSegForm
to let the user select an entry and auto-fill Marca / Modelo.
"""
from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QPushButton, QTableWidget, QTableWidgetItem, QLabel,
    QLineEdit, QDoubleSpinBox, QMessageBox, QHeaderView,
    QDialogButtonBox, QTabWidget, QWidget,
)
from PySide6.QtCore import Qt

from app.models.vsv_catalogo import (
    VsvCatalogo, VsvOrificio,
    listar_vsv_catalogo, obtener_vsv_catalogo,
    listar_vsv_orificos, obtener_vsv_orificio,
)


# ── Helpers ──────────────────────────────────────────────────────────────────

def _fmt(val, dec=3) -> str:
    return f"{val:.{dec}f}" if val is not None else "—"


# ── VsvCatalogo edit sub-dialog ───────────────────────────────────────────────

class _VsvEditDialog(QDialog):
    def __init__(self, vsv: VsvCatalogo, parent=None):
        super().__init__(parent)
        self.vsv = vsv
        self.setWindowTitle("Válvula de Seguridad — Catálogo")
        self.setMinimumWidth(420)
        self._build()

    def _build(self):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.le_marca   = QLineEdit(self.vsv.marca)
        self.le_modelo  = QLineEdit(self.vsv.modelo)
        self.le_tipo    = QLineEdit(self.vsv.tipo)
        self.le_presion = QLineEdit(self.vsv.rango_presion)
        self.le_temp    = QLineEdit(self.vsv.rango_temp)
        self.le_cpo     = QLineEdit(self.vsv.material_cpo)
        self.le_int     = QLineEdit(self.vsv.material_int)
        self.le_res     = QLineEdit(self.vsv.material_res)

        form.addRow("Marca:*",              self.le_marca)
        form.addRow("Modelo:*",             self.le_modelo)
        form.addRow("Tipo:",                self.le_tipo)
        form.addRow("Rango de presiones:",  self.le_presion)
        form.addRow("Rango de temperaturas:", self.le_temp)
        form.addRow("Material cuerpo:",     self.le_cpo)
        form.addRow("Material internos:",   self.le_int)
        form.addRow("Material resorte:",    self.le_res)

        layout.addLayout(form)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self._accept)
        bb.rejected.connect(self.reject)
        layout.addWidget(bb)

    def _accept(self):
        marca  = self.le_marca.text().strip()
        modelo = self.le_modelo.text().strip()
        if not marca or not modelo:
            QMessageBox.warning(self, "Aviso", "Marca y Modelo son obligatorios.")
            return
        self.vsv.marca         = marca
        self.vsv.modelo        = modelo
        self.vsv.tipo          = self.le_tipo.text().strip()
        self.vsv.rango_presion = self.le_presion.text().strip()
        self.vsv.rango_temp    = self.le_temp.text().strip()
        self.vsv.material_cpo  = self.le_cpo.text().strip()
        self.vsv.material_int  = self.le_int.text().strip()
        self.vsv.material_res  = self.le_res.text().strip()
        try:
            self.vsv.save()
        except Exception as exc:
            QMessageBox.critical(self, "Error", f"No se pudo guardar:\n{exc}")
            return
        self.accept()


# ── VsvOrificio edit sub-dialog ───────────────────────────────────────────────

class _OrificioEditDialog(QDialog):
    def __init__(self, ori: VsvOrificio, parent=None):
        super().__init__(parent)
        self.ori = ori
        self.setWindowTitle("Orificio")
        self.setMinimumWidth(360)
        self._build()

    def _build(self):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.le_marca    = QLineEdit(self.ori.marca)
        self.le_orificio = QLineEdit(self.ori.orificio)

        self.sp_diam = QDoubleSpinBox()
        self.sp_diam.setRange(0.0, 9999.0)
        self.sp_diam.setDecimals(2)
        self.sp_diam.setSuffix(" mm")
        self.sp_diam.setSpecialValueText("—")
        self.sp_diam.setValue(self.ori.diametro if self.ori.diametro is not None else 0.0)

        self.sp_kd = QDoubleSpinBox()
        self.sp_kd.setRange(0.0, 1.0)
        self.sp_kd.setDecimals(4)
        self.sp_kd.setSpecialValueText("—")
        self.sp_kd.setValue(self.ori.kd if self.ori.kd is not None else 0.0)

        form.addRow("Marca:*",   self.le_marca)
        form.addRow("Orificio:*", self.le_orificio)
        form.addRow("Diámetro:", self.sp_diam)
        form.addRow("Kd:",       self.sp_kd)

        layout.addLayout(form)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self._accept)
        bb.rejected.connect(self.reject)
        layout.addWidget(bb)

    def _accept(self):
        marca    = self.le_marca.text().strip()
        orificio = self.le_orificio.text().strip()
        if not marca or not orificio:
            QMessageBox.warning(self, "Aviso", "Marca y Orificio son obligatorios.")
            return
        self.ori.marca    = marca
        self.ori.orificio = orificio
        self.ori.diametro = self.sp_diam.value() if self.sp_diam.value() > 0 else None
        self.ori.kd       = self.sp_kd.value() if self.sp_kd.value() > 0 else None
        try:
            self.ori.save()
        except Exception as exc:
            QMessageBox.critical(self, "Error", f"No se pudo guardar:\n{exc}")
            return
        self.accept()


# ── Válvulas tab ──────────────────────────────────────────────────────────────

class _ValvulasTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(8)
        self.tabla.setHorizontalHeaderLabels([
            "Marca", "Modelo", "Tipo",
            "Rango Presión", "Rango Temperatura",
            "Mat. Cuerpo", "Mat. Internos", "Mat. Resorte",
        ])
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tabla.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.tabla.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(6, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(7, QHeaderView.ResizeToContents)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.setAlternatingRowColors(True)
        self.tabla.doubleClicked.connect(self._editar)
        layout.addWidget(self.tabla)

        btn_row = QHBoxLayout()
        for label, slot in [("Agregar", self._agregar),
                             ("Editar", self._editar),
                             ("Eliminar", self._eliminar)]:
            b = QPushButton(label)
            b.clicked.connect(slot)
            btn_row.addWidget(b)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        self.cargar()

    def cargar(self):
        self.tabla.setRowCount(0)
        for v in listar_vsv_catalogo():
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(v.marca)
            item.setData(Qt.UserRole, v.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(v.modelo))
            self.tabla.setItem(row, 2, QTableWidgetItem(v.tipo))
            self.tabla.setItem(row, 3, QTableWidgetItem(v.rango_presion))
            self.tabla.setItem(row, 4, QTableWidgetItem(v.rango_temp))
            self.tabla.setItem(row, 5, QTableWidgetItem(v.material_cpo))
            self.tabla.setItem(row, 6, QTableWidgetItem(v.material_int))
            self.tabla.setItem(row, 7, QTableWidgetItem(v.material_res))

    def _selected_id(self) -> int | None:
        row = self.tabla.currentRow()
        if row < 0:
            return None
        item = self.tabla.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _agregar(self):
        dlg = _VsvEditDialog(VsvCatalogo(), parent=self)
        if dlg.exec():
            self.cargar()

    def _editar(self):
        vid = self._selected_id()
        if vid is None:
            QMessageBox.information(self, "Aviso", "Seleccione una entrada primero.")
            return
        vsv = obtener_vsv_catalogo(vid)
        if vsv is None:
            return
        dlg = _VsvEditDialog(vsv, parent=self)
        if dlg.exec():
            self.cargar()

    def _eliminar(self):
        vid = self._selected_id()
        if vid is None:
            QMessageBox.information(self, "Aviso", "Seleccione una entrada primero.")
            return
        vsv = obtener_vsv_catalogo(vid)
        if vsv is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar '{vsv.marca} {vsv.modelo} {vsv.tipo}'?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            vsv.delete()
            self.cargar()


# ── Orificios tab ─────────────────────────────────────────────────────────────

class _OrificiosTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(4)
        self.tabla.setHorizontalHeaderLabels([
            "Marca", "Orificio", "Diámetro (mm)", "Kd",
        ])
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        for col in range(1, 4):
            self.tabla.horizontalHeader().setSectionResizeMode(col, QHeaderView.ResizeToContents)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.setAlternatingRowColors(True)
        self.tabla.doubleClicked.connect(self._editar)
        layout.addWidget(self.tabla)

        btn_row = QHBoxLayout()
        for label, slot in [("Agregar", self._agregar),
                             ("Editar", self._editar),
                             ("Eliminar", self._eliminar)]:
            b = QPushButton(label)
            b.clicked.connect(slot)
            btn_row.addWidget(b)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        self.cargar()

    def cargar(self):
        self.tabla.setRowCount(0)
        for o in listar_vsv_orificos():
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(o.marca)
            item.setData(Qt.UserRole, o.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(o.orificio))
            self.tabla.setItem(row, 2, QTableWidgetItem(_fmt(o.diametro, 2)))
            self.tabla.setItem(row, 3, QTableWidgetItem(_fmt(o.kd, 4)))

    def _selected_id(self) -> int | None:
        row = self.tabla.currentRow()
        if row < 0:
            return None
        item = self.tabla.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _agregar(self):
        dlg = _OrificioEditDialog(VsvOrificio(), parent=self)
        if dlg.exec():
            self.cargar()

    def _editar(self):
        oid = self._selected_id()
        if oid is None:
            QMessageBox.information(self, "Aviso", "Seleccione una entrada primero.")
            return
        ori = obtener_vsv_orificio(oid)
        if ori is None:
            return
        dlg = _OrificioEditDialog(ori, parent=self)
        if dlg.exec():
            self.cargar()

    def _eliminar(self):
        oid = self._selected_id()
        if oid is None:
            QMessageBox.information(self, "Aviso", "Seleccione una entrada primero.")
            return
        ori = obtener_vsv_orificio(oid)
        if ori is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar orificio '{ori.orificio}' de '{ori.marca}'?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            ori.delete()
            self.cargar()


# ── Main catalog dialog ───────────────────────────────────────────────────────

class VsvCatalogoForm(QDialog):
    """Full catalog editor — two tabs: Válvulas and Orificios."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Catálogo de Válvulas de Seguridad")
        self.setMinimumSize(900, 520)
        self._build()

    def _build(self):
        layout = QVBoxLayout(self)

        tabs = QTabWidget()
        self._tab_vsv = _ValvulasTab()
        self._tab_ori = _OrificiosTab()
        tabs.addTab(self._tab_vsv, "Válvulas")
        tabs.addTab(self._tab_ori, "Orificios")
        layout.addWidget(tabs)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        btn_close = QPushButton("Cerrar")
        btn_close.clicked.connect(self.accept)
        btn_row.addWidget(btn_close)
        layout.addLayout(btn_row)


# ── Picker (used by ValvulaSegForm) ───────────────────────────────────────────

class VsvCatalogoPicker(QDialog):
    """
    Read-only selection dialog.  Opens the vsv_catalogo list and returns the
    selected VsvCatalogo entry when the user clicks Seleccionar.

    Usage:
        picker = VsvCatalogoPicker(parent=self)
        if picker.exec():
            vsv = picker.selected()  # VsvCatalogo | None
    """

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Seleccionar Válvula del Catálogo")
        self.setMinimumSize(820, 440)
        self._selected: VsvCatalogo | None = None
        self._build()

    def _build(self):
        layout = QVBoxLayout(self)

        # Filter bar
        filter_row = QHBoxLayout()
        filter_row.addWidget(QLabel("Filtrar por marca:"))
        self.le_filter = QLineEdit()
        self.le_filter.setPlaceholderText("escribe para filtrar…")
        self.le_filter.textChanged.connect(self._apply_filter)
        filter_row.addWidget(self.le_filter)
        layout.addLayout(filter_row)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(5)
        self.tabla.setHorizontalHeaderLabels([
            "Marca", "Modelo", "Tipo", "Rango Presión", "Rango Temperatura",
        ])
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tabla.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.setAlternatingRowColors(True)
        self.tabla.doubleClicked.connect(self._accept)
        layout.addWidget(self.tabla)

        self._all: list[VsvCatalogo] = listar_vsv_catalogo()
        self._populate(self._all)

        btn_row = QHBoxLayout()
        btn_sel = QPushButton("Seleccionar")
        btn_sel.setDefault(True)
        btn_sel.clicked.connect(self._accept)
        btn_cancel = QPushButton("Cancelar")
        btn_cancel.clicked.connect(self.reject)
        btn_row.addStretch()
        btn_row.addWidget(btn_sel)
        btn_row.addWidget(btn_cancel)
        layout.addLayout(btn_row)

    def _populate(self, entries: list[VsvCatalogo]):
        self.tabla.setRowCount(0)
        for v in entries:
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(v.marca)
            item.setData(Qt.UserRole, v.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(v.modelo))
            self.tabla.setItem(row, 2, QTableWidgetItem(v.tipo))
            self.tabla.setItem(row, 3, QTableWidgetItem(v.rango_presion))
            self.tabla.setItem(row, 4, QTableWidgetItem(v.rango_temp))

    def _apply_filter(self, text: str):
        text_lower = text.lower()
        filtered = [v for v in self._all
                    if text_lower in v.marca.lower()
                    or text_lower in v.modelo.lower()
                    or text_lower in v.tipo.lower()]
        self._populate(filtered)

    def _accept(self):
        row = self.tabla.currentRow()
        if row < 0:
            QMessageBox.information(self, "Aviso", "Seleccione una válvula primero.")
            return
        item = self.tabla.item(row, 0)
        if item is None:
            return
        vid = item.data(Qt.UserRole)
        self._selected = obtener_vsv_catalogo(vid)
        self.accept()

    def selected(self) -> VsvCatalogo | None:
        return self._selected
