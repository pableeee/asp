from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout,
    QLineEdit, QDialogButtonBox, QMessageBox,
)

from app.models.empresa import Empresa, obtener_empresa


class EmpresaForm(QDialog):
    def __init__(self, empresa_id: int | None = None, parent=None):
        super().__init__(parent)
        self._emp = obtener_empresa(empresa_id) if empresa_id else Empresa()
        self.setWindowTitle(
            "Nueva Empresa" if empresa_id is None else "Editar Empresa"
        )
        self.setMinimumWidth(450)
        self._setup_ui()
        self._load_data()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.ed_nombre = QLineEdit()
        form.addRow("Nombre:*", self.ed_nombre)

        self.ed_direccion = QLineEdit()
        form.addRow("Dirección:", self.ed_direccion)

        self.ed_ciudad = QLineEdit()
        form.addRow("Ciudad:", self.ed_ciudad)

        self.ed_provincia = QLineEdit()
        form.addRow("Provincia:", self.ed_provincia)

        self.ed_cuit = QLineEdit()
        form.addRow("CUIT:", self.ed_cuit)

        self.ed_contacto = QLineEdit()
        form.addRow("Contacto:", self.ed_contacto)

        self.ed_telefono = QLineEdit()
        form.addRow("Teléfono:", self.ed_telefono)

        self.ed_email = QLineEdit()
        form.addRow("Email:", self.ed_email)

        self.ed_expediente = QLineEdit()
        form.addRow("Expediente OPDS:", self.ed_expediente)

        self.ed_rubro = QLineEdit()
        form.addRow("Rubro:", self.ed_rubro)

        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _load_data(self):
        e = self._emp
        self.ed_nombre.setText(e.nombre)
        self.ed_direccion.setText(e.direccion)
        self.ed_ciudad.setText(e.ciudad)
        self.ed_provincia.setText(e.provincia)
        self.ed_cuit.setText(e.cuit)
        self.ed_contacto.setText(e.contacto)
        self.ed_telefono.setText(e.telefono)
        self.ed_email.setText(e.email)
        self.ed_expediente.setText(e.expediente)
        self.ed_rubro.setText(e.rubro)

    def _save(self):
        nombre = self.ed_nombre.text().strip()
        if not nombre:
            QMessageBox.warning(self, "Error", "El nombre de la empresa es obligatorio.")
            return
        e = self._emp
        e.nombre    = nombre
        e.direccion = self.ed_direccion.text().strip()
        e.ciudad    = self.ed_ciudad.text().strip()
        e.provincia = self.ed_provincia.text().strip()
        e.cuit      = self.ed_cuit.text().strip()
        e.contacto  = self.ed_contacto.text().strip()
        e.telefono    = self.ed_telefono.text().strip()
        e.email       = self.ed_email.text().strip()
        e.expediente  = self.ed_expediente.text().strip()
        e.rubro       = self.ed_rubro.text().strip()
        e.save()
        self.accept()
