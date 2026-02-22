from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout,
    QPushButton, QTableWidget, QTableWidgetItem,
    QHeaderView, QMessageBox,
)
from PySide6.QtCore import Qt

from app.models.empresa import listar_empresas, obtener_empresa
from app.views.empresa_form import EmpresaForm


class EmpresaList(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Empresas / Clientes")
        self.setMinimumSize(700, 400)
        self._setup_ui()
        self._cargar()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(5)
        self.tabla.setHorizontalHeaderLabels(
            ["Nombre", "Ciudad", "Provincia", "CUIT", "Teléfono"]
        )
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.setAlternatingRowColors(True)
        self.tabla.doubleClicked.connect(self._editar)
        layout.addWidget(self.tabla)

        btn_row = QHBoxLayout()
        for label, slot in [
            ("Nuevo", self._nuevo),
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
        for emp in listar_empresas():
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(emp.nombre)
            item.setData(Qt.UserRole, emp.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(emp.ciudad))
            self.tabla.setItem(row, 2, QTableWidgetItem(emp.provincia))
            self.tabla.setItem(row, 3, QTableWidgetItem(emp.cuit))
            self.tabla.setItem(row, 4, QTableWidgetItem(emp.telefono))

    def _selected_id(self) -> int | None:
        row = self.tabla.currentRow()
        if row < 0:
            return None
        item = self.tabla.item(row, 0)
        return item.data(Qt.UserRole) if item else None

    def _nuevo(self):
        dlg = EmpresaForm(parent=self)
        if dlg.exec():
            self._cargar()

    def _editar(self):
        eid = self._selected_id()
        if eid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione una empresa primero.")
            return
        dlg = EmpresaForm(empresa_id=eid, parent=self)
        if dlg.exec():
            self._cargar()

    def _eliminar(self):
        eid = self._selected_id()
        if eid is None:
            QMessageBox.warning(self, "Aviso", "Seleccione una empresa primero.")
            return
        emp = obtener_empresa(eid)
        if emp is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar la empresa '{emp.nombre}'?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            emp.delete()
            self._cargar()
