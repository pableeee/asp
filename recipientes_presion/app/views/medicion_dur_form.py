"""
Measurement form for hardness readings.

Grid layout:
  Shell (envolvente):  2 zones × 4 points  (E11..E24)
  Heads (cabezas):     2 zones × 4 points  (C11..C24)
"""
from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout, QGridLayout,
    QPushButton, QTableWidget, QTableWidgetItem,
    QHeaderView, QMessageBox, QLineEdit, QComboBox,
    QTextEdit, QDialogButtonBox, QGroupBox, QLabel,
    QDoubleSpinBox,
)
from PySide6.QtCore import Qt
from PySide6.QtGui import QFont

from app.models.modelo import obtener_modelo
from app.models.medicion_dur import (
    MedicionDur, listar_mediciones_dur, obtener_medicion_dur,
    ESCALAS, RESULTADOS,
)


class MedicionDurForm(QDialog):
    """Master list of hardness measurement sessions for one vessel."""

    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo_id = modelo_id
        modelo = obtener_modelo(modelo_id)
        nombre = modelo.nombre if modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Medición de Dureza — {nombre}")
        self.setMinimumSize(820, 400)
        self._setup_ui()
        self._cargar()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(6)
        self.tabla.setHorizontalHeaderLabels(
            ["Fecha", "Inspector", "Equipo", "Escala", "Resultado", "Nº Acta"]
        )
        self.tabla.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.setAlternatingRowColors(True)
        self.tabla.doubleClicked.connect(self._editar)
        layout.addWidget(self.tabla)

        btn_row = QHBoxLayout()
        for label, slot in [("Agregar", self._agregar), ("Editar", self._editar), ("Eliminar", self._eliminar)]:
            b = QPushButton(label)
            b.clicked.connect(slot)
            btn_row.addWidget(b)
        btn_row.addStretch()
        b_close = QPushButton("Cerrar")
        b_close.clicked.connect(self.accept)
        btn_row.addWidget(b_close)
        layout.addLayout(btn_row)

    def _cargar(self):
        self.tabla.setRowCount(0)
        for m in listar_mediciones_dur(self._modelo_id):
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(m.fecha)
            item.setData(Qt.UserRole, m.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(m.inspector))
            self.tabla.setItem(row, 2, QTableWidgetItem(m.equipo_med))
            self.tabla.setItem(row, 3, QTableWidgetItem(m.escala))
            self.tabla.setItem(row, 4, QTableWidgetItem(m.resultado))
            self.tabla.setItem(row, 5, QTableWidgetItem(m.nro_acta))

    def _selected_id(self) -> int | None:
        row = self.tabla.currentRow()
        if row < 0:
            return None
        item = self.tabla.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _agregar(self):
        dlg = _MedicionDurEdit(MedicionDur(modelo_id=self._modelo_id), parent=self)
        if dlg.exec():
            self._cargar()

    def _editar(self):
        mid = self._selected_id()
        if mid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        m = obtener_medicion_dur(mid)
        if m:
            dlg = _MedicionDurEdit(m, parent=self)
            if dlg.exec():
                self._cargar()

    def _eliminar(self):
        mid = self._selected_id()
        if mid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        m = obtener_medicion_dur(mid)
        if m is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar la medición del {m.fecha}?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            m.delete()
            self._cargar()


# ---------------------------------------------------------------------------

def _make_spinbox() -> QDoubleSpinBox:
    sb = QDoubleSpinBox()
    sb.setRange(0.0, 999.0)
    sb.setDecimals(1)
    sb.setSpecialValueText("—")
    sb.setFixedWidth(74)
    return sb


def _grid_group(title: str, n_zones: int, n_points: int) -> tuple[QGroupBox, list[list[QDoubleSpinBox]]]:
    gb = QGroupBox(title)
    grid = QGridLayout(gb)
    grid.setSpacing(3)
    for p in range(n_points):
        lbl = QLabel(f"P{p+1}")
        lbl.setAlignment(Qt.AlignCenter)
        f = QFont(); f.setBold(True); lbl.setFont(f)
        grid.addWidget(lbl, 0, p + 1)
    cells: list[list[QDoubleSpinBox]] = []
    for z in range(n_zones):
        row_cells = []
        lbl = QLabel(f"Z{z+1}")
        lbl.setAlignment(Qt.AlignCenter)
        f = QFont(); f.setBold(True); lbl.setFont(f)
        grid.addWidget(lbl, z + 1, 0)
        for p in range(n_points):
            sb = _make_spinbox()
            grid.addWidget(sb, z + 1, p + 1)
            row_cells.append(sb)
        cells.append(row_cells)
    return gb, cells


class _MedicionDurEdit(QDialog):
    def __init__(self, m: MedicionDur, parent=None):
        super().__init__(parent)
        self._m = m
        self.setWindowTitle("Nueva Medición" if m.id is None else "Editar Medición")
        self.setMinimumSize(660, 560)
        self._setup_ui()
        self._load()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.ed_fecha = QLineEdit()
        self.ed_fecha.setPlaceholderText("AAAA-MM-DD")
        form.addRow("Fecha:*", self.ed_fecha)

        self.ed_inspector = QLineEdit()
        form.addRow("Inspector:", self.ed_inspector)

        self.ed_equipo = QLineEdit()
        form.addRow("Equipo / Instrumento:", self.ed_equipo)

        self.cb_escala = QComboBox()
        self.cb_escala.addItems(ESCALAS)
        form.addRow("Escala de dureza:", self.cb_escala)

        self.ed_acta = QLineEdit()
        form.addRow("Nº Acta:", self.ed_acta)

        self.cb_resultado = QComboBox()
        self.cb_resultado.addItems(RESULTADOS)
        form.addRow("Resultado:", self.cb_resultado)

        layout.addLayout(form)

        self._gb_env, self._cells_env = _grid_group(
            "Envolvente — E (Zonas × Puntos angulares)", 2, 4
        )
        layout.addWidget(self._gb_env)

        self._gb_cab, self._cells_cab = _grid_group(
            "Cabezas — C (Zonas × Puntos radiales)", 2, 4
        )
        layout.addWidget(self._gb_cab)

        self.ed_obs = QTextEdit()
        self.ed_obs.setMaximumHeight(50)
        self.ed_obs.setPlaceholderText("Observaciones…")
        layout.addWidget(self.ed_obs)

        self.lbl_summary = QLabel()
        layout.addWidget(self.lbl_summary)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        for row_cells in self._cells_env + self._cells_cab:
            for sb in row_cells:
                sb.valueChanged.connect(self._update_summary)

    def _load(self):
        m = self._m
        self.ed_fecha.setText(m.fecha)
        self.ed_inspector.setText(m.inspector)
        self.ed_equipo.setText(m.equipo_med)
        idx = self.cb_escala.findText(m.escala)
        if idx >= 0:
            self.cb_escala.setCurrentIndex(idx)
        self.ed_acta.setText(m.nro_acta)
        idx = self.cb_resultado.findText(m.resultado)
        if idx >= 0:
            self.cb_resultado.setCurrentIndex(idx)
        self.ed_obs.setPlainText(m.observaciones)
        for z, row_cells in enumerate(self._cells_env):
            for p, sb in enumerate(row_cells):
                val = getattr(m, f"e{z+1}{p+1}")
                sb.setValue(val if val is not None else 0.0)
        for z, row_cells in enumerate(self._cells_cab):
            for p, sb in enumerate(row_cells):
                val = getattr(m, f"c{z+1}{p+1}")
                sb.setValue(val if val is not None else 0.0)
        self._update_summary()

    def _update_summary(self):
        e_vals = [sb.value() for rc in self._cells_env for sb in rc if sb.value() > 0]
        c_vals = [sb.value() for rc in self._cells_cab for sb in rc if sb.value() > 0]
        parts = []
        escala = self.cb_escala.currentText().split()[0]
        if e_vals:
            parts.append(f"Env.: máx={max(e_vals):.1f}  prom={sum(e_vals)/len(e_vals):.1f} {escala}")
        if c_vals:
            parts.append(f"Cab.: máx={max(c_vals):.1f}  prom={sum(c_vals)/len(c_vals):.1f} {escala}")
        self.lbl_summary.setText("  |  ".join(parts) if parts else "")

    def _save(self):
        fecha = self.ed_fecha.text().strip()
        if not fecha:
            QMessageBox.warning(self, "Error", "La fecha es obligatoria.")
            return
        m = self._m
        m.fecha = fecha
        m.inspector = self.ed_inspector.text().strip()
        m.equipo_med = self.ed_equipo.text().strip()
        m.escala = self.cb_escala.currentText()
        m.nro_acta = self.ed_acta.text().strip()
        m.resultado = self.cb_resultado.currentText()
        m.observaciones = self.ed_obs.toPlainText().strip()
        for z, row_cells in enumerate(self._cells_env):
            for p, sb in enumerate(row_cells):
                setattr(m, f"e{z+1}{p+1}", sb.value() if sb.value() > 0 else None)
        for z, row_cells in enumerate(self._cells_cab):
            for p, sb in enumerate(row_cells):
                setattr(m, f"c{z+1}{p+1}", sb.value() if sb.value() > 0 else None)
        m.save()
        self.accept()
