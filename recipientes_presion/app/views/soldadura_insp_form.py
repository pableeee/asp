from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout,
    QComboBox, QLineEdit,
    QDialogButtonBox, QGroupBox, QMessageBox,
)

from app.models.modelo import obtener_modelo
from app.models.soldadura_insp import SoldaduraInsp, obtener_soldadura

_TIPO       = ["", "Tipo 1", "Tipo 2", "Tipo 3", "Tipo 4", "N/A"]
_METODO     = ["", "SMAW", "GMAW", "FCAW", "SAW", "GTAW", "N/A"]
_RADIO      = ["", "Completo (RT)", "Parcial (RT)", "Puntual (RT)", "UT", "No"]
_REFUERZO   = ["", "Con refuerzo", "Sin refuerzo", "N/A"]
_OTROS      = ["", "UT", "PT", "MT", "TOFD", "No", "—"]
_ALIVIO_T   = ["", "PWHT", "SR Local", "No", "—"]
_ALIVIO_M   = ["", "Horno", "Resistencias eléctricas", "Local", "N/A"]


def _combo(options: list[str]) -> QComboBox:
    cb = QComboBox()
    cb.setEditable(True)
    cb.addItems(options)
    return cb


def _set_combo(cb: QComboBox, value: str) -> None:
    idx = cb.findText(value)
    if idx >= 0:
        cb.setCurrentIndex(idx)
    else:
        cb.setCurrentText(value)


class SoldaduraInspForm(QDialog):
    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo_id = modelo_id
        modelo = obtener_modelo(modelo_id)
        nombre = modelo.nombre if modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Inspección de Soldaduras — {nombre}")
        self.setMinimumWidth(480)

        self._sol = obtener_soldadura(modelo_id)
        self._setup_ui()
        self._load_data()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        # ---- Soldadura Longitudinal ----
        gb_long = QGroupBox("Soldadura Longitudinal")
        fl = QFormLayout(gb_long)

        self.cb_long_tipo   = _combo(_TIPO)
        self.cb_long_met    = _combo(_METODO)
        self.cb_long_radio  = _combo(_RADIO)
        self.cb_long_ref    = _combo(_REFUERZO)
        self.cb_long_otros  = _combo(_OTROS)

        fl.addRow("Tipo:",            self.cb_long_tipo)
        fl.addRow("Método:",          self.cb_long_met)
        fl.addRow("Radiografiado:",   self.cb_long_radio)
        fl.addRow("Refuerzos:",       self.cb_long_ref)
        fl.addRow("Otros Ensayos:",   self.cb_long_otros)

        layout.addWidget(gb_long)

        # ---- Soldadura Circunferencial ----
        gb_circ = QGroupBox("Soldadura Circunferencial")
        fc = QFormLayout(gb_circ)

        self.cb_circ_tipo   = _combo(_TIPO)
        self.cb_circ_met    = _combo(_METODO)
        self.cb_circ_radio  = _combo(_RADIO)
        self.cb_circ_ref    = _combo(_REFUERZO)
        self.cb_circ_otros  = _combo(_OTROS)

        fc.addRow("Tipo:",            self.cb_circ_tipo)
        fc.addRow("Método:",          self.cb_circ_met)
        fc.addRow("Radiografiado:",   self.cb_circ_radio)
        fc.addRow("Refuerzos:",       self.cb_circ_ref)
        fc.addRow("Otros Ensayos:",   self.cb_circ_otros)

        layout.addWidget(gb_circ)

        # ---- Alivio de Tensiones ----
        gb_al = QGroupBox("Alivio de Tensiones")
        fa = QFormLayout(gb_al)

        self.cb_al_tipo = _combo(_ALIVIO_T)
        self.cb_al_met  = _combo(_ALIVIO_M)

        fa.addRow("Tipo:",   self.cb_al_tipo)
        fa.addRow("Método:", self.cb_al_met)

        layout.addWidget(gb_al)

        # ---- Notas ----
        gb_n = QGroupBox("Notas")
        fn = QFormLayout(gb_n)
        self.ed_notas = QLineEdit()
        fn.addRow("", self.ed_notas)
        layout.addWidget(gb_n)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _load_data(self):
        s = self._sol
        _set_combo(self.cb_long_tipo,  s.long_tipo)
        _set_combo(self.cb_long_met,   s.long_metodo)
        _set_combo(self.cb_long_radio, s.long_radiografiado)
        _set_combo(self.cb_long_ref,   s.long_refuerzos)
        _set_combo(self.cb_long_otros, s.long_otros)

        _set_combo(self.cb_circ_tipo,  s.circ_tipo)
        _set_combo(self.cb_circ_met,   s.circ_metodo)
        _set_combo(self.cb_circ_radio, s.circ_radiografiado)
        _set_combo(self.cb_circ_ref,   s.circ_refuerzos)
        _set_combo(self.cb_circ_otros, s.circ_otros)

        _set_combo(self.cb_al_tipo, s.alivio_tipo)
        _set_combo(self.cb_al_met,  s.alivio_metodo)

        self.ed_notas.setText(s.notas)

    def _save(self):
        s = self._sol
        s.long_tipo          = self.cb_long_tipo.currentText().strip()
        s.long_metodo        = self.cb_long_met.currentText().strip()
        s.long_radiografiado = self.cb_long_radio.currentText().strip()
        s.long_refuerzos     = self.cb_long_ref.currentText().strip()
        s.long_otros         = self.cb_long_otros.currentText().strip()

        s.circ_tipo          = self.cb_circ_tipo.currentText().strip()
        s.circ_metodo        = self.cb_circ_met.currentText().strip()
        s.circ_radiografiado = self.cb_circ_radio.currentText().strip()
        s.circ_refuerzos     = self.cb_circ_ref.currentText().strip()
        s.circ_otros         = self.cb_circ_otros.currentText().strip()

        s.alivio_tipo        = self.cb_al_tipo.currentText().strip()
        s.alivio_metodo      = self.cb_al_met.currentText().strip()
        s.notas              = self.ed_notas.text().strip()

        s.save()
        QMessageBox.information(self, "Guardado", "Datos de soldadura guardados correctamente.")
        self.accept()
