from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QPushButton, QTableWidget, QTableWidgetItem,
    QHeaderView, QMessageBox, QLineEdit, QComboBox,
    QTextEdit, QDoubleSpinBox, QSpinBox, QDialogButtonBox,
)
from PySide6.QtCore import Qt

from app.models.modelo import obtener_modelo
from app.models.prueba_h import (
    PruebaH, listar_pruebas_h, obtener_prueba_h, RESULTADOS,
)


class PruebaHForm(QDialog):
    """Master list of hydrostatic test records for one vessel model."""

    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo_id = modelo_id
        self._modelo = obtener_modelo(modelo_id)
        nombre = self._modelo.nombre if self._modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Pruebas Hidrostáticas — {nombre}")
        self.setMinimumSize(750, 400)
        self._setup_ui()
        self._cargar()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(6)
        self.tabla.setHorizontalHeaderLabels(
            ["Fecha", "P Prueba (bar)", "Duración (min)", "Fluido", "T fluido (°C)", "Resultado"]
        )
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.setAlternatingRowColors(True)
        self.tabla.doubleClicked.connect(self._editar)
        layout.addWidget(self.tabla)

        btn_row = QHBoxLayout()
        for label, slot in [
            ("Agregar", self._agregar),
            ("Editar", self._editar),
            ("Eliminar", self._eliminar),
        ]:
            b = QPushButton(label)
            b.clicked.connect(slot)
            btn_row.addWidget(b)
        btn_row.addStretch()
        b_close = QPushButton("Cerrar")
        b_close.clicked.connect(self.accept)
        btn_row.addWidget(b_close)
        layout.addLayout(btn_row)

    def _p_prueba_default(self) -> float:
        """Return 1.3 × P_diseño in bar."""
        if self._modelo:
            return round(1.3 * self._modelo.presion_max, 2)
        return 0.0

    def _cargar(self):
        self.tabla.setRowCount(0)
        for ph in listar_pruebas_h(self._modelo_id):
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(ph.fecha)
            item.setData(Qt.UserRole, ph.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(f"{ph.presion_prueba:.2f}"))
            self.tabla.setItem(row, 2, QTableWidgetItem(str(ph.duracion)))
            self.tabla.setItem(row, 3, QTableWidgetItem(ph.fluido))
            self.tabla.setItem(row, 4, QTableWidgetItem(f"{ph.temp_fluido:.1f}"))
            self.tabla.setItem(row, 5, QTableWidgetItem(ph.resultado))

    def _selected_id(self) -> int | None:
        row = self.tabla.currentRow()
        if row < 0:
            return None
        item = self.tabla.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _agregar(self):
        nueva = PruebaH(
            modelo_id=self._modelo_id,
            presion_prueba=self._p_prueba_default(),
        )
        dlg = _PruebaHEdit(nueva, parent=self)
        if dlg.exec():
            self._cargar()

    def _editar(self):
        pid = self._selected_id()
        if pid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        ph = obtener_prueba_h(pid)
        if ph:
            dlg = _PruebaHEdit(ph, parent=self)
            if dlg.exec():
                self._cargar()

    def _eliminar(self):
        pid = self._selected_id()
        if pid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        ph = obtener_prueba_h(pid)
        if ph is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar la prueba hidrostática del {ph.fecha}?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            ph.delete()
            self._cargar()


class _PruebaHEdit(QDialog):
    def __init__(self, ph: PruebaH, parent=None):
        super().__init__(parent)
        self._ph = ph
        self.setWindowTitle("Prueba Hidrostática")
        self.setMinimumWidth(460)
        self._setup_ui()
        self._load()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.ed_fecha = QLineEdit()
        self.ed_fecha.setPlaceholderText("AAAA-MM-DD")
        form.addRow("Fecha:*", self.ed_fecha)

        self.sp_p = QDoubleSpinBox()
        self.sp_p.setRange(0.0, 99999.0)
        self.sp_p.setDecimals(2)
        self.sp_p.setSuffix(" bar")
        form.addRow("Presión de Prueba:", self.sp_p)

        self.sp_dur = QSpinBox()
        self.sp_dur.setRange(1, 9999)
        self.sp_dur.setSuffix(" min")
        form.addRow("Duración:", self.sp_dur)

        self.sp_temp = QDoubleSpinBox()
        self.sp_temp.setRange(-50.0, 200.0)
        self.sp_temp.setDecimals(1)
        self.sp_temp.setSuffix(" °C")
        form.addRow("Temperatura del Fluido:", self.sp_temp)

        self.ed_fluido = QLineEdit()
        form.addRow("Fluido:", self.ed_fluido)

        self.cb_resultado = QComboBox()
        self.cb_resultado.addItems(RESULTADOS)
        form.addRow("Resultado:", self.cb_resultado)

        self.ed_obs = QTextEdit()
        self.ed_obs.setMaximumHeight(68)
        form.addRow("Observaciones:", self.ed_obs)

        layout.addLayout(form)
        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _load(self):
        ph = self._ph
        self.ed_fecha.setText(ph.fecha)
        self.sp_p.setValue(ph.presion_prueba)
        self.sp_dur.setValue(ph.duracion)
        self.sp_temp.setValue(ph.temp_fluido)
        self.ed_fluido.setText(ph.fluido)
        idx = self.cb_resultado.findText(ph.resultado)
        if idx >= 0:
            self.cb_resultado.setCurrentIndex(idx)
        self.ed_obs.setPlainText(ph.observaciones)

    def _save(self):
        fecha = self.ed_fecha.text().strip()
        if not fecha:
            QMessageBox.warning(self, "Error", "La fecha es obligatoria.")
            return
        ph = self._ph
        ph.fecha          = fecha
        ph.presion_prueba = self.sp_p.value()
        ph.duracion       = self.sp_dur.value()
        ph.temp_fluido    = self.sp_temp.value()
        ph.fluido         = self.ed_fluido.text().strip()
        ph.resultado      = self.cb_resultado.currentText()
        ph.observaciones  = self.ed_obs.toPlainText().strip()
        ph.save()
        self.accept()
