"""
Verification certificate list + edit form.
Links together all other inspection records for a final authorization document.
"""
from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QPushButton, QTableWidget, QTableWidgetItem,
    QHeaderView, QMessageBox, QLineEdit, QComboBox,
    QTextEdit, QDialogButtonBox, QGroupBox,
)
from PySide6.QtCore import Qt

from app.models.modelo import obtener_modelo
from app.models.acta_ver import (
    ActaVer, listar_actas_ver, obtener_acta_ver,
    MARCOS, RESULTADOS,
)


class ActaVerForm(QDialog):
    """Master list of verification certificates for one vessel."""

    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo_id = modelo_id
        modelo = obtener_modelo(modelo_id)
        nombre = modelo.nombre if modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Actas de Verificación — {nombre}")
        self.setMinimumSize(860, 400)
        self._setup_ui()
        self._cargar()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(5)
        self.tabla.setHorizontalHeaderLabels(
            ["Fecha", "Nº Acta", "Inspector", "Marco", "Resultado"]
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
        for a in listar_actas_ver(self._modelo_id):
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(a.fecha)
            item.setData(Qt.UserRole, a.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(a.nro_acta))
            self.tabla.setItem(row, 2, QTableWidgetItem(a.inspector))
            self.tabla.setItem(row, 3, QTableWidgetItem(a.marco))
            self.tabla.setItem(row, 4, QTableWidgetItem(a.resultado))

    def _selected_id(self) -> int | None:
        row = self.tabla.currentRow()
        if row < 0:
            return None
        item = self.tabla.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _agregar(self):
        dlg = _ActaVerEdit(ActaVer(modelo_id=self._modelo_id), parent=self)
        if dlg.exec():
            self._cargar()

    def _editar(self):
        avid = self._selected_id()
        if avid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        a = obtener_acta_ver(avid)
        if a:
            dlg = _ActaVerEdit(a, parent=self)
            if dlg.exec():
                self._cargar()

    def _eliminar(self):
        avid = self._selected_id()
        if avid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un registro primero.")
            return
        a = obtener_acta_ver(avid)
        if a is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar el acta de verificación del {a.fecha}?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            a.delete()
            self._cargar()


class _ActaVerEdit(QDialog):
    def __init__(self, a: ActaVer, parent=None):
        super().__init__(parent)
        self._a = a
        self.setWindowTitle("Nueva Acta de Verificación" if a.id is None else "Editar Acta de Verificación")
        self.setMinimumWidth(560)
        self._setup_ui()
        self._load()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        # Main data
        gb_main = QGroupBox("Datos del Acta")
        form = QFormLayout(gb_main)
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.ed_fecha = QLineEdit()
        self.ed_fecha.setPlaceholderText("AAAA-MM-DD")
        form.addRow("Fecha:*", self.ed_fecha)

        self.ed_nro_acta = QLineEdit()
        form.addRow("Nº Acta:", self.ed_nro_acta)

        self.ed_inspector = QLineEdit()
        form.addRow("Inspector / Profesional:", self.ed_inspector)

        self.ed_matricula = QLineEdit()
        form.addRow("Nº Matrícula:", self.ed_matricula)

        self.cb_marco = QComboBox()
        self.cb_marco.addItems(MARCOS)
        form.addRow("Marco normativo:", self.cb_marco)

        self.cb_resultado = QComboBox()
        self.cb_resultado.addItems(RESULTADOS)
        form.addRow("Conclusión:", self.cb_resultado)

        self.ed_obs = QTextEdit()
        self.ed_obs.setMaximumHeight(60)
        form.addRow("Observaciones:", self.ed_obs)

        layout.addWidget(gb_main)

        # References to other records
        gb_ref = QGroupBox("Referencias a Actas / Registros")
        ref_form = QFormLayout(gb_ref)
        ref_form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.ed_ref_insp = QLineEdit()
        self.ed_ref_insp.setPlaceholderText("Nº acta / fecha")
        ref_form.addRow("Acta de Inspección:", self.ed_ref_insp)

        self.ed_ref_ph = QLineEdit()
        self.ed_ref_ph.setPlaceholderText("Nº acta / fecha")
        ref_form.addRow("Acta Prueba Hidrostática:", self.ed_ref_ph)

        self.ed_ref_pn = QLineEdit()
        self.ed_ref_pn.setPlaceholderText("Nº acta / fecha")
        ref_form.addRow("Acta Prueba Neumática:", self.ed_ref_pn)

        self.ed_ref_esp = QLineEdit()
        self.ed_ref_esp.setPlaceholderText("Nº acta / fecha")
        ref_form.addRow("Acta Medición Espesores:", self.ed_ref_esp)

        self.ed_ref_dur = QLineEdit()
        self.ed_ref_dur.setPlaceholderText("Nº acta / fecha")
        ref_form.addRow("Acta Medición Dureza:", self.ed_ref_dur)

        self.ed_ref_vsv = QLineEdit()
        self.ed_ref_vsv.setPlaceholderText("Cert. calibración / fecha")
        ref_form.addRow("Válvula de Seguridad:", self.ed_ref_vsv)

        layout.addWidget(gb_ref)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _load(self):
        a = self._a
        self.ed_fecha.setText(a.fecha)
        self.ed_nro_acta.setText(a.nro_acta)
        self.ed_inspector.setText(a.inspector)
        self.ed_matricula.setText(a.nro_matricula)
        idx = self.cb_marco.findText(a.marco)
        if idx >= 0:
            self.cb_marco.setCurrentIndex(idx)
        idx = self.cb_resultado.findText(a.resultado)
        if idx >= 0:
            self.cb_resultado.setCurrentIndex(idx)
        self.ed_obs.setPlainText(a.observaciones)
        self.ed_ref_insp.setText(a.ref_inspeccion)
        self.ed_ref_ph.setText(a.ref_prueba_h)
        self.ed_ref_pn.setText(a.ref_prueba_n)
        self.ed_ref_esp.setText(a.ref_espesores)
        self.ed_ref_dur.setText(a.ref_dureza)
        self.ed_ref_vsv.setText(a.ref_valvula)

    def _save(self):
        fecha = self.ed_fecha.text().strip()
        if not fecha:
            QMessageBox.warning(self, "Error", "La fecha es obligatoria.")
            return
        a = self._a
        a.fecha = fecha
        a.nro_acta = self.ed_nro_acta.text().strip()
        a.inspector = self.ed_inspector.text().strip()
        a.nro_matricula = self.ed_matricula.text().strip()
        a.marco = self.cb_marco.currentText()
        a.resultado = self.cb_resultado.currentText()
        a.observaciones = self.ed_obs.toPlainText().strip()
        a.ref_inspeccion = self.ed_ref_insp.text().strip()
        a.ref_prueba_h = self.ed_ref_ph.text().strip()
        a.ref_prueba_n = self.ed_ref_pn.text().strip()
        a.ref_espesores = self.ed_ref_esp.text().strip()
        a.ref_dureza = self.ed_ref_dur.text().strip()
        a.ref_valvula = self.ed_ref_vsv.text().strip()
        a.save()
        self.accept()
