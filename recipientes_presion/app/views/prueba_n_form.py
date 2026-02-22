from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QPushButton, QTableWidget, QTableWidgetItem,
    QHeaderView, QMessageBox, QLineEdit, QComboBox,
    QTextEdit, QDoubleSpinBox, QSpinBox, QDialogButtonBox,
)
from PySide6.QtCore import Qt

from app.models.modelo import obtener_modelo
from app.models.prueba_n import (
    PruebaN, listar_pruebas_n, obtener_prueba_n, RESULTADOS,
)


class PruebaNForm(QDialog):
    """Master list of pneumatic test records for one vessel model."""

    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo_id = modelo_id
        self._modelo = obtener_modelo(modelo_id)
        nombre = self._modelo.nombre if self._modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Pruebas Neumáticas — {nombre}")
        self.setMinimumSize(650, 380)
        self._setup_ui()
        self._cargar()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(4)
        self.tabla.setHorizontalHeaderLabels(
            ["Fecha", "P Prueba (bar)", "Duración (min)", "Resultado"]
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
        for pn in listar_pruebas_n(self._modelo_id):
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(pn.fecha)
            item.setData(Qt.UserRole, pn.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(f"{pn.presion_prueba:.2f}"))
            self.tabla.setItem(row, 2, QTableWidgetItem(str(pn.duracion)))
            self.tabla.setItem(row, 3, QTableWidgetItem(pn.resultado))

    def _selected_id(self) -> int | None:
        row = self.tabla.currentRow()
        if row < 0:
            return None
        item = self.tabla.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _agregar(self):
        nueva = PruebaN(
            modelo_id=self._modelo_id,
            presion_prueba=self._p_prueba_default(),
        )
        dlg = _PruebaNEdit(nueva, parent=self)
        if dlg.exec():
            self._cargar()

    def _editar(self):
        pid = self._selected_id()
        if pid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        pn = obtener_prueba_n(pid)
        if pn:
            dlg = _PruebaNEdit(pn, parent=self)
            if dlg.exec():
                self._cargar()

    def _eliminar(self):
        pid = self._selected_id()
        if pid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        pn = obtener_prueba_n(pid)
        if pn is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar la prueba neumática del {pn.fecha}?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            pn.delete()
            self._cargar()


class _PruebaNEdit(QDialog):
    def __init__(self, pn: PruebaN, parent=None):
        super().__init__(parent)
        self._pn = pn
        self.setWindowTitle("Prueba Neumática")
        self.setMinimumWidth(440)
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
        pn = self._pn
        self.ed_fecha.setText(pn.fecha)
        self.sp_p.setValue(pn.presion_prueba)
        self.sp_dur.setValue(pn.duracion)
        idx = self.cb_resultado.findText(pn.resultado)
        if idx >= 0:
            self.cb_resultado.setCurrentIndex(idx)
        self.ed_obs.setPlainText(pn.observaciones)

    def _save(self):
        fecha = self.ed_fecha.text().strip()
        if not fecha:
            QMessageBox.warning(self, "Error", "La fecha es obligatoria.")
            return
        pn = self._pn
        pn.fecha          = fecha
        pn.presion_prueba = self.sp_p.value()
        pn.duracion       = self.sp_dur.value()
        pn.resultado      = self.cb_resultado.currentText()
        pn.observaciones  = self.ed_obs.toPlainText().strip()
        pn.save()
        self.accept()
