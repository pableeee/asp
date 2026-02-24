from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QSpinBox,
    QDialogButtonBox, QGroupBox, QMessageBox, QPushButton,
)

from app.models.modelo import obtener_modelo
from app.models.valvula_seg import ValvulaSeg, obtener_valvula_seg


class ValvulaSegForm(QDialog):
    def __init__(self, modelo_id: int, parent=None):
        super().__init__(parent)
        self._modelo_id = modelo_id
        modelo = obtener_modelo(modelo_id)
        nombre = modelo.nombre if modelo else f"ID {modelo_id}"
        self.setWindowTitle(f"Válvula de Seguridad — {nombre}")
        self.setMinimumWidth(500)

        self._vsv = obtener_valvula_seg(modelo_id) or ValvulaSeg(modelo_id=modelo_id)
        self._setup_ui()
        self._load_data()

    def _setup_ui(self):
        layout = QVBoxLayout(self)

        # Identification
        gb_id = QGroupBox("Identificación")
        fi = QFormLayout(gb_id)

        self.sp_cant = QSpinBox()
        self.sp_cant.setRange(1, 20)
        fi.addRow("Cantidad:", self.sp_cant)

        # Marca + Modelo with catalog picker button
        marca_row = QHBoxLayout()
        self.ed_marca = QLineEdit()
        marca_row.addWidget(self.ed_marca)
        btn_catalogo = QPushButton("Buscar en catálogo…")
        btn_catalogo.setFixedWidth(160)
        btn_catalogo.clicked.connect(self._buscar_catalogo)
        marca_row.addWidget(btn_catalogo)
        fi.addRow("Marca:", marca_row)

        self.ed_modelo = QLineEdit()
        fi.addRow("Modelo:", self.ed_modelo)

        self.ed_serie = QLineEdit()
        fi.addRow("Nº de Serie:", self.ed_serie)

        self.ed_orificio = QLineEdit()
        fi.addRow("Orificio:", self.ed_orificio)

        self.ed_fluido = QLineEdit()
        fi.addRow("Fluido:", self.ed_fluido)

        layout.addWidget(gb_id)

        # Technical data
        gb_tec = QGroupBox("Datos Técnicos")
        ft = QFormLayout(gb_tec)

        self.sp_p_ap = QDoubleSpinBox()
        self.sp_p_ap.setRange(0.0, 99999.0)
        self.sp_p_ap.setDecimals(2)
        self.sp_p_ap.setSuffix(" bar")
        ft.addRow("Presión de Apertura:", self.sp_p_ap)

        self.sp_p_rep = QDoubleSpinBox()
        self.sp_p_rep.setRange(0.0, 99999.0)
        self.sp_p_rep.setDecimals(2)
        self.sp_p_rep.setSuffix(" bar")
        ft.addRow("Presión de Reposición:", self.sp_p_rep)

        self.sp_cap = QDoubleSpinBox()
        self.sp_cap.setRange(0.0, 999_999.0)
        self.sp_cap.setDecimals(1)
        self.sp_cap.setSuffix(" kg/h")
        ft.addRow("Capacidad de Descarga:", self.sp_cap)

        layout.addWidget(gb_tec)

        # Calibration
        gb_cal = QGroupBox("Calibración")
        fc = QFormLayout(gb_cal)

        self.ed_fecha_cal = QLineEdit()
        self.ed_fecha_cal.setPlaceholderText("AAAA-MM-DD")
        fc.addRow("Fecha Calibración:", self.ed_fecha_cal)

        self.ed_prox_cal = QLineEdit()
        self.ed_prox_cal.setPlaceholderText("AAAA-MM-DD")
        fc.addRow("Próxima Calibración:", self.ed_prox_cal)

        self.ed_nro_cert = QLineEdit()
        fc.addRow("Nº Certificado:", self.ed_nro_cert)

        layout.addWidget(gb_cal)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _load_data(self):
        v = self._vsv
        self.sp_cant.setValue(v.cantidad)
        self.ed_marca.setText(v.marca)
        self.ed_modelo.setText(v.modelo_vsv)
        self.ed_serie.setText(v.nro_serie)
        self.ed_orificio.setText(v.orificio)
        self.ed_fluido.setText(v.fluido)
        self.sp_p_ap.setValue(v.presion_apertura)
        self.sp_p_rep.setValue(v.presion_reposicion)
        self.sp_cap.setValue(v.capacidad_descarga)
        self.ed_fecha_cal.setText(v.fecha_calibracion)
        self.ed_prox_cal.setText(v.prox_calibracion)
        self.ed_nro_cert.setText(v.nro_cert_calib)

    def _buscar_catalogo(self):
        from app.views.vsv_catalogo_form import VsvCatalogoPicker
        picker = VsvCatalogoPicker(parent=self)
        if picker.exec():
            vsv = picker.selected()
            if vsv:
                self.ed_marca.setText(vsv.marca)
                self.ed_modelo.setText(vsv.modelo)

    def _save(self):
        v = self._vsv
        v.cantidad            = self.sp_cant.value()
        v.marca               = self.ed_marca.text().strip()
        v.modelo_vsv          = self.ed_modelo.text().strip()
        v.nro_serie           = self.ed_serie.text().strip()
        v.orificio            = self.ed_orificio.text().strip()
        v.fluido              = self.ed_fluido.text().strip()
        v.presion_apertura    = self.sp_p_ap.value()
        v.presion_reposicion  = self.sp_p_rep.value()
        v.capacidad_descarga  = self.sp_cap.value()
        v.fecha_calibracion   = self.ed_fecha_cal.text().strip()
        v.prox_calibracion    = self.ed_prox_cal.text().strip()
        v.nro_cert_calib      = self.ed_nro_cert.text().strip()
        v.save()
        QMessageBox.information(self, "Guardado", "Válvula de seguridad guardada correctamente.")
        self.accept()
