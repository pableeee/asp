from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout, QLineEdit,
    QDialogButtonBox, QTabWidget, QWidget, QMessageBox,
)

from app.models.configuracion import Configuracion


class ConfiguracionForm(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Configuración — Firma y Profesionales")
        self.setMinimumWidth(520)
        self._cfg = Configuracion.cargar()
        self._eds: dict[str, QLineEdit] = {}
        self._setup_ui()
        self._load_data()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        tabs = QTabWidget()

        tabs.addTab(self._make_firma_tab(), "Firma")
        tabs.addTab(self._make_prof_tab("prof1"), "Profesional 1")
        tabs.addTab(self._make_prof_tab("prof2"), "Profesional 2")

        layout.addWidget(tabs)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _make_firma_tab(self) -> QWidget:
        tab = QWidget()
        form = QFormLayout(tab)
        for key, label in [
            ("firma_nombre",    "Nombre de la Firma:"),
            ("firma_domicilio", "Domicilio:"),
            ("firma_telefono",  "Teléfono:"),
            ("firma_email",     "Email:"),
        ]:
            ed = QLineEdit()
            form.addRow(label, ed)
            self._eds[key] = ed
        return tab

    def _make_prof_tab(self, prefix: str) -> QWidget:
        tab = QWidget()
        form = QFormLayout(tab)
        for key, label in [
            (f"{prefix}_nombre",           "Nombre completo:"),
            (f"{prefix}_domicilio_real",   "Domicilio Real:"),
            (f"{prefix}_domicilio_legal",  "Domicilio Legal:"),
            (f"{prefix}_matricula_cipba",  "Mat. CIPBA:"),
            (f"{prefix}_matricula_opds",   "Mat. OPDS/SPA:"),
        ]:
            ed = QLineEdit()
            form.addRow(label, ed)
            self._eds[key] = ed
        return tab

    def _load_data(self):
        for key, ed in self._eds.items():
            ed.setText(getattr(self._cfg, key, ""))

    def _save(self):
        for key, ed in self._eds.items():
            setattr(self._cfg, key, ed.text().strip())
        self._cfg.guardar()
        QMessageBox.information(self, "Guardado", "Configuración guardada correctamente.")
        self.accept()
