"""
JuntaCatalogoForm — editor + JuntaCatalogoPicker selector.
"""
from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QComboBox,
    QDialogButtonBox, QMessageBox, QPushButton,
    QTableWidget, QTableWidgetItem, QLabel,
)
from PySide6.QtCore import Qt

from app.models.junta_catalogo import (
    JuntaCatalogo, listar_juntas, listar_tipos_junta,
    listar_juntas_por_tipo, obtener_junta,
)


# ── Full catalog editor ───────────────────────────────────────────────────────

class JuntaCatalogoForm(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Catálogo de Juntas")
        self.setMinimumSize(720, 440)
        self._setup_ui()
        self._refresh()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        self._table = QTableWidget(0, 5)
        self._table.setHorizontalHeaderLabels([
            "Tipo", "Espesor (mm)", "Factor m", "yo (MPa)", "Columna",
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
        self._items = listar_juntas()
        self._table.setRowCount(len(self._items))
        for row, j in enumerate(self._items):
            self._table.setItem(row, 0, QTableWidgetItem(j.tipo))
            esp = f"{j.esp_jta:.1f}" if j.esp_jta else "—"
            self._table.setItem(row, 1, QTableWidgetItem(esp))
            self._table.setItem(row, 2, QTableWidgetItem(f"{j.factor_m:.2f}"))
            self._table.setItem(row, 3, QTableWidgetItem(f"{j.yo:.1f}"))
            self._table.setItem(row, 4, QTableWidgetItem(j.columna))
        self._table.resizeColumnsToContents()

    def _selected(self) -> JuntaCatalogo | None:
        row = self._table.currentRow()
        return self._items[row] if 0 <= row < len(self._items) else None

    def _agregar(self):
        dlg = _JuntaEditDialog(JuntaCatalogo(), parent=self)
        if dlg.exec():
            self._refresh()

    def _editar(self):
        item = self._selected()
        if item is None:
            return
        dlg = _JuntaEditDialog(item, parent=self)
        if dlg.exec():
            self._refresh()

    def _eliminar(self):
        item = self._selected()
        if item is None:
            return
        if QMessageBox.question(
            self, "Eliminar",
            f"¿Eliminar «{item.tipo}»?",
            QMessageBox.Yes | QMessageBox.No,
        ) == QMessageBox.Yes:
            item.delete()
            self._refresh()


class _JuntaEditDialog(QDialog):
    def __init__(self, junta: JuntaCatalogo, parent=None):
        super().__init__(parent)
        self._j = junta
        self.setWindowTitle("Junta")
        self.setMinimumWidth(400)
        fl = QFormLayout(self)

        self.ed_tipo = QLineEdit(junta.tipo)
        fl.addRow("Tipo / Material:", self.ed_tipo)

        def _dbl(val, dec=2, max_=9999.0):
            sb = QDoubleSpinBox()
            sb.setRange(0, max_)
            sb.setDecimals(dec)
            sb.setValue(val)
            return sb

        self.sp_esp = _dbl(junta.esp_jta, 1)
        fl.addRow("Espesor mm (0 = no aplica):", self.sp_esp)

        self.sp_m  = _dbl(junta.factor_m, 2)
        fl.addRow("Factor m:", self.sp_m)

        self.sp_yo = _dbl(junta.yo, 1)
        fl.addRow("yo — tensión mínima (MPa):", self.sp_yo)

        self.cb_col = QComboBox()
        self.cb_col.addItems(["I", "II"])
        if junta.columna in ("I", "II"):
            self.cb_col.setCurrentText(junta.columna)
        fl.addRow("Columna ASME:", self.cb_col)

        btns = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        btns.accepted.connect(self._save)
        btns.rejected.connect(self.reject)
        fl.addRow(btns)

    def _save(self):
        self._j.tipo     = self.ed_tipo.text().strip()
        self._j.esp_jta  = self.sp_esp.value()
        self._j.factor_m = self.sp_m.value()
        self._j.yo       = self.sp_yo.value()
        self._j.columna  = self.cb_col.currentText()
        self._j.save()
        self.accept()


# ── Read-only picker ──────────────────────────────────────────────────────────

class JuntaCatalogoPicker(QDialog):
    """
    Selector de junta. Uso:
        picker = JuntaCatalogoPicker(parent=self)
        if picker.exec():
            j = picker.selected()   # JuntaCatalogo | None
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Seleccionar Junta")
        self.setMinimumSize(700, 420)
        self._sel: JuntaCatalogo | None = None
        self._setup_ui()
        self._refresh()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        filt_row = QHBoxLayout()
        filt_row.addWidget(QLabel("Filtro:"))
        self._ed_filter = QLineEdit()
        self._ed_filter.setPlaceholderText("tipo de junta…")
        self._ed_filter.textChanged.connect(self._refresh)
        filt_row.addWidget(self._ed_filter)
        layout.addLayout(filt_row)

        self._table = QTableWidget(0, 5)
        self._table.setHorizontalHeaderLabels([
            "Tipo", "Espesor (mm)", "Factor m", "yo (MPa)", "Columna",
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
        filtro = self._ed_filter.text().strip().lower()
        items = listar_juntas()
        if filtro:
            items = [j for j in items if filtro in j.tipo.lower()]

        self._items = items
        self._table.setRowCount(len(items))
        for row, j in enumerate(items):
            self._table.setItem(row, 0, QTableWidgetItem(j.tipo))
            esp = f"{j.esp_jta:.1f}" if j.esp_jta else "—"
            self._table.setItem(row, 1, QTableWidgetItem(esp))
            self._table.setItem(row, 2, QTableWidgetItem(f"{j.factor_m:.2f}"))
            self._table.setItem(row, 3, QTableWidgetItem(f"{j.yo:.1f}"))
            self._table.setItem(row, 4, QTableWidgetItem(j.columna))
        self._table.resizeColumnsToContents()

    def _confirmar(self):
        row = self._table.currentRow()
        if 0 <= row < len(self._items):
            self._sel = self._items[row]
            self.accept()

    def selected(self) -> JuntaCatalogo | None:
        return self._sel
