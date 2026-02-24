"""
Fluid catalog browser and editor.

Master list shows all fluids; Agregar / Editar / Eliminar manage individual records.
"""
from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QPushButton, QTableWidget, QTableWidgetItem, QLabel,
    QLineEdit, QDoubleSpinBox, QMessageBox, QHeaderView,
    QDialogButtonBox, QGroupBox,
)
from PySide6.QtCore import Qt

from app.models.fluido import Fluido, listar_fluidos


# ── Single-record edit sub-dialog ────────────────────────────────────────────

class _FluidoEditDialog(QDialog):
    def __init__(self, fluido: Fluido, parent=None):
        super().__init__(parent)
        self.fluido = fluido
        self.setWindowTitle("Fluido" if fluido.id else "Nuevo Fluido")
        self.setMinimumWidth(400)
        self._build()

    def _spin(self, lo, hi, dec, suffix="", val=None) -> QDoubleSpinBox:
        sb = QDoubleSpinBox()
        sb.setRange(lo, hi)
        sb.setDecimals(dec)
        sb.setSpecialValueText("—")   # lo means "not set"
        if suffix:
            sb.setSuffix(f" {suffix}")
        sb.setValue(val if val is not None else lo)
        return sb

    def _build(self):
        layout = QVBoxLayout(self)

        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.le_nombre = QLineEdit(self.fluido.nombre)
        form.addRow("Nombre:*", self.le_nombre)

        self.sp_M = self._spin(0.0, 500.0, 3, "kg/kmol", self.fluido.M)
        form.addRow("Peso molecular (M):", self.sp_M)

        self.sp_k = self._spin(0.0, 3.0, 4, "", self.fluido.k)
        form.addRow("Relación k = Cp/Cv:", self.sp_k)

        self.sp_Z = self._spin(0.0, 2.0, 4, "", self.fluido.Z)
        self.sp_Z.setValue(self.fluido.Z)
        form.addRow("Factor de compresibilidad (Z):", self.sp_Z)

        self.sp_sgg = self._spin(0.0, 10.0, 4, "(vs aire)", self.fluido.sgg)
        form.addRow("Gravedad específica gas:", self.sp_sgg)

        self.sp_sgl = self._spin(0.0, 20.0, 4, "(vs agua)", self.fluido.sgl)
        form.addRow("Gravedad específica líquido:", self.sp_sgl)

        self.sp_ebul = self._spin(-300.0, 500.0, 1, "°C", self.fluido.punto_ebul)
        form.addRow("Punto de ebullición:", self.sp_ebul)

        self.sp_inf = self._spin(-300.0, 500.0, 1, "°C", self.fluido.punto_inf)
        form.addRow("Punto de inflamación:", self.sp_inf)

        self.sp_den = self._spin(0.0, 9999.0, 3, "kg/m³", self.fluido.densidad)
        form.addRow("Densidad (cond. normales):", self.sp_den)

        lbl = QLabel("Campos en blanco (—) indican dato no disponible.")
        lbl.setStyleSheet("color: #666; font-size: 8pt;")
        form.addRow("", lbl)

        layout.addLayout(form)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self._accept)
        bb.rejected.connect(self.reject)
        layout.addWidget(bb)

    def _optional(self, sb: QDoubleSpinBox) -> float | None:
        """Return None when the spinbox is at its minimum (special 'not set' value)."""
        return None if sb.value() == sb.minimum() else sb.value()

    def _accept(self):
        nombre = self.le_nombre.text().strip()
        if not nombre:
            QMessageBox.warning(self, "Aviso", "El nombre del fluido es obligatorio.")
            return
        self.fluido.nombre = nombre
        self.fluido.M = self._optional(self.sp_M)
        self.fluido.k = self._optional(self.sp_k)
        self.fluido.Z = self.sp_Z.value() if self.sp_Z.value() > 0 else 1.0
        self.fluido.sgg = self._optional(self.sp_sgg)
        self.fluido.sgl = self._optional(self.sp_sgl)
        self.fluido.punto_ebul = self._optional(self.sp_ebul)
        self.fluido.punto_inf = self._optional(self.sp_inf)
        self.fluido.densidad = self._optional(self.sp_den)
        try:
            self.fluido.save()
        except Exception as exc:
            QMessageBox.critical(self, "Error", f"No se pudo guardar:\n{exc}")
            return
        self.accept()


# ── Master catalog dialog ─────────────────────────────────────────────────────

class FluidoForm(QDialog):
    """Catalog browser for the fluidos table."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Catálogo de Fluidos")
        self.setMinimumSize(820, 500)
        self._build()
        self._cargar()

    def _build(self):
        layout = QVBoxLayout(self)

        # Table
        self.tabla = QTableWidget()
        self.tabla.setColumnCount(8)
        self.tabla.setHorizontalHeaderLabels([
            "Nombre", "M (kg/kmol)", "k", "Z",
            "SGG", "SGL", "T_ebul (°C)", "Densidad (kg/m³)",
        ])
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        for col in range(1, 8):
            self.tabla.horizontalHeader().setSectionResizeMode(col, QHeaderView.ResizeToContents)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.setAlternatingRowColors(True)
        self.tabla.doubleClicked.connect(self._editar)
        layout.addWidget(self.tabla)

        # Buttons
        btn_row = QHBoxLayout()
        btn_add = QPushButton("Agregar")
        btn_add.clicked.connect(self._agregar)
        btn_edit = QPushButton("Editar")
        btn_edit.clicked.connect(self._editar)
        btn_del = QPushButton("Eliminar")
        btn_del.clicked.connect(self._eliminar)
        btn_close = QPushButton("Cerrar")
        btn_close.clicked.connect(self.accept)
        btn_row.addWidget(btn_add)
        btn_row.addWidget(btn_edit)
        btn_row.addWidget(btn_del)
        btn_row.addStretch()
        btn_row.addWidget(btn_close)
        layout.addLayout(btn_row)

    def _fmt(self, val, dec=3) -> str:
        return f"{val:.{dec}f}" if val is not None else "—"

    def _cargar(self):
        self.tabla.setRowCount(0)
        for f in listar_fluidos():
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(f.nombre)
            item.setData(Qt.UserRole, f.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(self._fmt(f.M, 2)))
            self.tabla.setItem(row, 2, QTableWidgetItem(self._fmt(f.k, 3)))
            self.tabla.setItem(row, 3, QTableWidgetItem(self._fmt(f.Z, 3)))
            self.tabla.setItem(row, 4, QTableWidgetItem(self._fmt(f.sgg, 3)))
            self.tabla.setItem(row, 5, QTableWidgetItem(self._fmt(f.sgl, 3)))
            self.tabla.setItem(row, 6, QTableWidgetItem(self._fmt(f.punto_ebul, 1)))
            self.tabla.setItem(row, 7, QTableWidgetItem(self._fmt(f.densidad, 3)))

    def _selected_id(self) -> int | None:
        row = self.tabla.currentRow()
        if row < 0:
            return None
        item = self.tabla.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _agregar(self):
        dlg = _FluidoEditDialog(Fluido(), parent=self)
        if dlg.exec():
            self._cargar()

    def _editar(self):
        from app.models.fluido import obtener_fluido
        fid = self._selected_id()
        if fid is None:
            QMessageBox.information(self, "Aviso", "Seleccione un fluido primero.")
            return
        fluido = obtener_fluido(fid)
        if fluido is None:
            return
        dlg = _FluidoEditDialog(fluido, parent=self)
        if dlg.exec():
            self._cargar()

    def _eliminar(self):
        from app.models.fluido import obtener_fluido
        fid = self._selected_id()
        if fid is None:
            QMessageBox.information(self, "Aviso", "Seleccione un fluido primero.")
            return
        fluido = obtener_fluido(fid)
        if fluido is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar el fluido '{fluido.nombre}'?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            fluido.delete()
            self._cargar()
