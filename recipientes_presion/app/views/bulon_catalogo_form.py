"""
BulonCatalogoForm — editor + BulonCatalogoPicker selector.
"""
from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QComboBox,
    QDialogButtonBox, QMessageBox, QPushButton,
    QTableWidget, QTableWidgetItem, QLabel,
)
from PySide6.QtCore import Qt

from app.models.bulon_catalogo import (
    BulonCatalogo, listar_bulones, listar_normas,
    listar_bulones_por_norma, obtener_bulon,
)


# ── Full catalog editor ───────────────────────────────────────────────────────

class BulonCatalogoForm(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Catálogo de Bulones")
        self.setMinimumSize(700, 440)
        self._setup_ui()
        self._refresh()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        self._table = QTableWidget(0, 6)
        self._table.setHorizontalHeaderLabels([
            "Norma", "Denominación", "DiaNom (mm)", "DiaCore (mm)",
            "Paso/Hilos", "Área (mm²)",
        ])
        self._table.setSelectionBehavior(QTableWidget.SelectRows)
        self._table.setEditTriggers(QTableWidget.NoEditTriggers)
        self._table.doubleClicked.connect(self._editar)
        layout.addWidget(self._table)

        btn_row = QHBoxLayout()
        for label, slot in [("Agregar", self._agregar),
                             ("Editar",  self._editar),
                             ("Eliminar",self._eliminar)]:
            b = QPushButton(label)
            b.clicked.connect(slot)
            btn_row.addWidget(b)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        btns = QDialogButtonBox(QDialogButtonBox.Close)
        btns.rejected.connect(self.reject)
        layout.addWidget(btns)

    def _refresh(self):
        self._items = listar_bulones()
        self._table.setRowCount(len(self._items))
        for row, b in enumerate(self._items):
            self._table.setItem(row, 0, QTableWidgetItem(b.norma))
            self._table.setItem(row, 1, QTableWidgetItem(b.denominacion))
            self._table.setItem(row, 2, QTableWidgetItem(f"{b.dia_nom:.2f}"))
            self._table.setItem(row, 3, QTableWidgetItem(f"{b.dia_core:.3f}"))
            self._table.setItem(row, 4, QTableWidgetItem(f"{b.hilos_pulg:.2f}"))
            self._table.setItem(row, 5, QTableWidgetItem(f"{b.root_area:.1f}"))
        self._table.resizeColumnsToContents()

    def _selected(self) -> BulonCatalogo | None:
        row = self._table.currentRow()
        return self._items[row] if 0 <= row < len(self._items) else None

    def _agregar(self):
        dlg = _BulonEditDialog(BulonCatalogo(), parent=self)
        if dlg.exec():
            self._refresh()

    def _editar(self):
        item = self._selected()
        if item is None:
            return
        dlg = _BulonEditDialog(item, parent=self)
        if dlg.exec():
            self._refresh()

    def _eliminar(self):
        item = self._selected()
        if item is None:
            return
        if QMessageBox.question(
            self, "Eliminar",
            f"¿Eliminar {item.norma} {item.denominacion}?",
            QMessageBox.Yes | QMessageBox.No,
        ) == QMessageBox.Yes:
            item.delete()
            self._refresh()


class _BulonEditDialog(QDialog):
    def __init__(self, bulon: BulonCatalogo, parent=None):
        super().__init__(parent)
        self._b = bulon
        self.setWindowTitle("Bulón")
        self.setMinimumWidth(380)
        fl = QFormLayout(self)

        self.ed_norma = QLineEdit(bulon.norma)
        fl.addRow("Norma:", self.ed_norma)

        self.ed_denom = QLineEdit(bulon.denominacion)
        fl.addRow("Denominación:", self.ed_denom)

        def _dbl(val, dec=3):
            sb = QDoubleSpinBox()
            sb.setRange(0, 9999)
            sb.setDecimals(dec)
            sb.setValue(val)
            return sb

        self.sp_nom  = _dbl(bulon.dia_nom, 2)
        fl.addRow("Diámetro nominal (mm):", self.sp_nom)

        self.sp_core = _dbl(bulon.dia_core, 3)
        fl.addRow("Diámetro núcleo (mm):", self.sp_core)

        self.sp_hilos = _dbl(bulon.hilos_pulg, 2)
        fl.addRow("Paso mm / Hilos×pulg:", self.sp_hilos)

        self.sp_area = _dbl(bulon.root_area, 1)
        fl.addRow("Área de rosca (mm²):", self.sp_area)

        btns = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        btns.accepted.connect(self._save)
        btns.rejected.connect(self.reject)
        fl.addRow(btns)

    def _save(self):
        self._b.norma       = self.ed_norma.text().strip()
        self._b.denominacion= self.ed_denom.text().strip()
        self._b.dia_nom     = self.sp_nom.value()
        self._b.dia_core    = self.sp_core.value()
        self._b.hilos_pulg  = self.sp_hilos.value()
        self._b.root_area   = self.sp_area.value()
        self._b.save()
        self.accept()


# ── Read-only picker ──────────────────────────────────────────────────────────

class BulonCatalogoPicker(QDialog):
    """
    Selector de bulón. Uso:
        picker = BulonCatalogoPicker(parent=self)
        if picker.exec():
            b = picker.selected()   # BulonCatalogo | None
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Seleccionar Bulón")
        self.setMinimumSize(680, 440)
        self._sel: BulonCatalogo | None = None
        self._setup_ui()
        self._refresh()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        # Filter row
        filt_row = QHBoxLayout()
        filt_row.addWidget(QLabel("Norma:"))
        self._cb_norma = QComboBox()
        self._cb_norma.addItem("— todas —")
        for n in listar_normas():
            self._cb_norma.addItem(n)
        self._cb_norma.currentIndexChanged.connect(self._refresh)
        filt_row.addWidget(self._cb_norma)

        filt_row.addWidget(QLabel("Filtro:"))
        self._ed_filter = QLineEdit()
        self._ed_filter.setPlaceholderText("denominación…")
        self._ed_filter.textChanged.connect(self._refresh)
        filt_row.addWidget(self._ed_filter)
        layout.addLayout(filt_row)

        self._table = QTableWidget(0, 5)
        self._table.setHorizontalHeaderLabels([
            "Norma", "Denominación", "DiaNom (mm)", "DiaCore (mm)", "Área (mm²)",
        ])
        self._table.setSelectionBehavior(QTableWidget.SelectRows)
        self._table.setEditTriggers(QTableWidget.NoEditTriggers)
        self._table.doubleClicked.connect(self._confirmar)
        layout.addWidget(self._table)

        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(self._confirmar)
        btns.rejected.connect(self.reject)
        layout.addWidget(btns)

    def _refresh(self):
        norma_idx = self._cb_norma.currentIndex()
        norma_sel = self._cb_norma.currentText() if norma_idx > 0 else None
        filtro = self._ed_filter.text().strip().lower()

        if norma_sel:
            items = listar_bulones_por_norma(norma_sel)
        else:
            items = listar_bulones()

        if filtro:
            items = [b for b in items if filtro in b.denominacion.lower()]

        self._items = items
        self._table.setRowCount(len(items))
        for row, b in enumerate(items):
            self._table.setItem(row, 0, QTableWidgetItem(b.norma))
            self._table.setItem(row, 1, QTableWidgetItem(b.denominacion))
            self._table.setItem(row, 2, QTableWidgetItem(f"{b.dia_nom:.2f}"))
            self._table.setItem(row, 3, QTableWidgetItem(f"{b.dia_core:.3f}"))
            self._table.setItem(row, 4, QTableWidgetItem(f"{b.root_area:.1f}"))
        self._table.resizeColumnsToContents()

    def _confirmar(self):
        row = self._table.currentRow()
        if 0 <= row < len(self._items):
            self._sel = self._items[row]
            self.accept()

    def selected(self) -> BulonCatalogo | None:
        return self._sel
