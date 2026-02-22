from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QPushButton, QTableWidget, QTableWidgetItem,
    QHeaderView, QMessageBox, QLineEdit, QComboBox,
    QTextEdit, QLabel, QDialogButtonBox,
)
from PySide6.QtCore import Qt

from app.models.modelo import obtener_modelo
from app.models.inspeccion import (
    Inspeccion, listar_inspecciones, obtener_inspeccion,
    TIPOS, RESULTADOS,
)


class InspeccionForm(QDialog):
    """Master list of inspection records for one vessel model."""

    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo_id = modelo_id
        modelo = obtener_modelo(modelo_id)
        nombre = modelo.nombre if modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Inspecciones — {nombre}")
        self.setMinimumSize(800, 450)
        self._setup_ui()
        self._cargar()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(6)
        self.tabla.setHorizontalHeaderLabels(
            ["Fecha", "Tipo", "Inspector", "Resultado", "Vencimiento", "Nº Acta"]
        )
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.tabla.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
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

    def _cargar(self):
        self.tabla.setRowCount(0)
        for ins in listar_inspecciones(self._modelo_id):
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(ins.fecha)
            item.setData(Qt.UserRole, ins.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(ins.tipo))
            self.tabla.setItem(row, 2, QTableWidgetItem(ins.inspector))
            self.tabla.setItem(row, 3, QTableWidgetItem(ins.resultado))
            self.tabla.setItem(row, 4, QTableWidgetItem(ins.fecha_vencimiento))
            self.tabla.setItem(row, 5, QTableWidgetItem(ins.nro_acta))

    def _selected_id(self) -> int | None:
        row = self.tabla.currentRow()
        if row < 0:
            return None
        item = self.tabla.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _agregar(self):
        dlg = _InspeccionEdit(
            Inspeccion(modelo_id=self._modelo_id), parent=self
        )
        if dlg.exec():
            self._cargar()

    def _editar(self):
        iid = self._selected_id()
        if iid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        ins = obtener_inspeccion(iid)
        if ins:
            dlg = _InspeccionEdit(ins, parent=self)
            if dlg.exec():
                self._cargar()

    def _eliminar(self):
        iid = self._selected_id()
        if iid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        ins = obtener_inspeccion(iid)
        if ins is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar la inspección del {ins.fecha}?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            ins.delete()
            self._cargar()


class _InspeccionEdit(QDialog):
    """Sub-dialog to add or edit a single inspection record."""

    def __init__(self, ins: Inspeccion, parent=None):
        super().__init__(parent)
        self._ins = ins
        self.setWindowTitle("Inspección" if ins.id is None else "Editar Inspección")
        self.setMinimumWidth(480)
        self._setup_ui()
        self._load()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.ed_fecha = QLineEdit()
        self.ed_fecha.setPlaceholderText("AAAA-MM-DD")
        form.addRow("Fecha:*", self.ed_fecha)

        self.cb_tipo = QComboBox()
        self.cb_tipo.addItems(TIPOS)
        form.addRow("Tipo:", self.cb_tipo)

        self.ed_inspector = QLineEdit()
        form.addRow("Inspector:", self.ed_inspector)

        self.cb_resultado = QComboBox()
        self.cb_resultado.addItems(RESULTADOS)
        form.addRow("Resultado:", self.cb_resultado)

        self.ed_obs = QTextEdit()
        self.ed_obs.setMaximumHeight(68)
        form.addRow("Observaciones:", self.ed_obs)

        self.ed_venc = QLineEdit()
        self.ed_venc.setPlaceholderText("AAAA-MM-DD")
        form.addRow("Fecha Vencimiento:", self.ed_venc)

        self.ed_acta = QLineEdit()
        form.addRow("Nº Acta:", self.ed_acta)

        layout.addLayout(form)
        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _load(self):
        ins = self._ins
        self.ed_fecha.setText(ins.fecha)
        idx = self.cb_tipo.findText(ins.tipo)
        if idx >= 0:
            self.cb_tipo.setCurrentIndex(idx)
        self.ed_inspector.setText(ins.inspector)
        idx = self.cb_resultado.findText(ins.resultado)
        if idx >= 0:
            self.cb_resultado.setCurrentIndex(idx)
        self.ed_obs.setPlainText(ins.observaciones)
        self.ed_venc.setText(ins.fecha_vencimiento)
        self.ed_acta.setText(ins.nro_acta)

    def _save(self):
        fecha = self.ed_fecha.text().strip()
        if not fecha:
            QMessageBox.warning(self, "Error", "La fecha es obligatoria.")
            return
        ins = self._ins
        ins.fecha             = fecha
        ins.tipo              = self.cb_tipo.currentText()
        ins.inspector         = self.ed_inspector.text().strip()
        ins.resultado         = self.cb_resultado.currentText()
        ins.observaciones     = self.ed_obs.toPlainText().strip()
        ins.fecha_vencimiento = self.ed_venc.text().strip()
        ins.nro_acta          = self.ed_acta.text().strip()
        ins.save()
        self.accept()
