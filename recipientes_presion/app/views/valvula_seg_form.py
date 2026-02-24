from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QLineEdit, QDoubleSpinBox, QSpinBox, QCheckBox,
    QDialogButtonBox, QGroupBox, QMessageBox, QPushButton,
    QScrollArea, QWidget,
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
        self.setMinimumWidth(520)
        self.setMinimumHeight(600)

        self._vsv = obtener_valvula_seg(modelo_id) or ValvulaSeg(modelo_id=modelo_id)
        self._setup_ui()
        self._load_data()

    def _setup_ui(self):
        outer = QVBoxLayout(self)

        # Scrollable content
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        content = QWidget()
        layout = QVBoxLayout(content)
        scroll.setWidget(content)
        outer.addWidget(scroll)

        # ── Identification ────────────────────────────────────────────────────
        gb_id = QGroupBox("Identificación")
        fi = QFormLayout(gb_id)

        self.sp_cant = QSpinBox()
        self.sp_cant.setRange(1, 20)
        fi.addRow("Cantidad:", self.sp_cant)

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

        # ── Technical data ────────────────────────────────────────────────────
        gb_tec = QGroupBox("Datos Técnicos")
        ft = QFormLayout(gb_tec)

        def _dbl(max_=99999.0, dec=2, suffix=""):
            sb = QDoubleSpinBox()
            sb.setRange(0.0, max_)
            sb.setDecimals(dec)
            if suffix:
                sb.setSuffix(suffix)
            return sb

        self.sp_p_ap  = _dbl(suffix=" bar")
        ft.addRow("Presión de Apertura:", self.sp_p_ap)

        self.sp_p_rep = _dbl(suffix=" bar")
        ft.addRow("Presión de Reposición:", self.sp_p_rep)

        self.sp_cap   = _dbl(max_=999_999.0, dec=1, suffix=" kg/h")
        ft.addRow("Capacidad de Descarga:", self.sp_cap)

        layout.addWidget(gb_tec)

        # ── Calibration basics ────────────────────────────────────────────────
        gb_cal = QGroupBox("Calibración")
        fc = QFormLayout(gb_cal)

        self.ed_nro_acta = QLineEdit()
        fc.addRow("Nº Acta de Calibración:", self.ed_nro_acta)

        self.ed_nro_acta_ver = QLineEdit()
        fc.addRow("Nº Acta de Verificación ref.:", self.ed_nro_acta_ver)

        self.ed_fecha_cal = QLineEdit()
        self.ed_fecha_cal.setPlaceholderText("AAAA-MM-DD")
        fc.addRow("Fecha Calibración:", self.ed_fecha_cal)

        self.ed_prox_cal = QLineEdit()
        self.ed_prox_cal.setPlaceholderText("AAAA-MM-DD")
        fc.addRow("Próxima Calibración:", self.ed_prox_cal)

        self.ed_nro_cert = QLineEdit()
        fc.addRow("Nº Certificado:", self.ed_nro_cert)

        self.sp_p_timbre = _dbl(suffix=" bar")
        fc.addRow("Presión de timbre calibrada:", self.sp_p_timbre)

        self.ed_fluido_cal = QLineEdit()
        fc.addRow("Fluido de prueba:", self.ed_fluido_cal)

        self.ed_norma_cal = QLineEdit()
        self.ed_norma_cal.setPlaceholderText("ej. ASME PTC 25 / IRAM 2695")
        fc.addRow("Norma empleada:", self.ed_norma_cal)

        self.ed_manometro = QLineEdit()
        fc.addRow("Manómetro (ID / patrón):", self.ed_manometro)

        self.ed_rango_mano = QLineEdit()
        fc.addRow("Rango del manómetro:", self.ed_rango_mano)

        self.ed_taller = QLineEdit()
        fc.addRow("Taller / Laboratorio:", self.ed_taller)

        layout.addWidget(gb_cal)

        # ── Repairs / service ─────────────────────────────────────────────────
        gb_rep = QGroupBox("Reparaciones / Servicio")
        fr = QFormLayout(gb_rep)

        self.ck_limpieza       = QCheckBox()
        self.ck_reem_obt       = QCheckBox()
        self.ck_reem_res       = QCheckBox()
        self.ck_mec_asiento    = QCheckBox()
        self.ck_mec_obturador  = QCheckBox()
        fr.addRow("Limpieza:", self.ck_limpieza)
        fr.addRow("Reemplazo del obturador:", self.ck_reem_obt)
        fr.addRow("Reemplazo del resorte:", self.ck_reem_res)
        fr.addRow("Mecanizado del asiento:", self.ck_mec_asiento)
        fr.addRow("Mecanizado del obturador:", self.ck_mec_obturador)

        self.ed_otras_rep = QLineEdit()
        self.ed_otras_rep.setPlaceholderText("Otras reparaciones…")
        fr.addRow("Otras reparaciones:", self.ed_otras_rep)

        layout.addWidget(gb_rep)
        layout.addStretch()

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        outer.addWidget(buttons)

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
        self.ed_nro_acta.setText(v.nro_acta)
        self.ed_nro_acta_ver.setText(v.nro_acta_ver)
        self.sp_p_timbre.setValue(v.presion_timbre)
        self.ed_fluido_cal.setText(v.fluido_cal)
        self.ed_norma_cal.setText(v.norma_cal)
        self.ed_manometro.setText(v.manometro)
        self.ed_rango_mano.setText(v.rango_mano)
        self.ed_taller.setText(v.taller)
        self.ed_otras_rep.setText(v.otras_rep)
        self.ck_limpieza.setChecked(v.limpieza)
        self.ck_reem_obt.setChecked(v.reem_obturador)
        self.ck_reem_res.setChecked(v.reem_resorte)
        self.ck_mec_asiento.setChecked(v.mec_asiento)
        self.ck_mec_obturador.setChecked(v.mec_obturador)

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
        v.cantidad           = self.sp_cant.value()
        v.marca              = self.ed_marca.text().strip()
        v.modelo_vsv         = self.ed_modelo.text().strip()
        v.nro_serie          = self.ed_serie.text().strip()
        v.orificio           = self.ed_orificio.text().strip()
        v.fluido             = self.ed_fluido.text().strip()
        v.presion_apertura   = self.sp_p_ap.value()
        v.presion_reposicion = self.sp_p_rep.value()
        v.capacidad_descarga = self.sp_cap.value()
        v.fecha_calibracion  = self.ed_fecha_cal.text().strip()
        v.prox_calibracion   = self.ed_prox_cal.text().strip()
        v.nro_cert_calib     = self.ed_nro_cert.text().strip()
        v.nro_acta           = self.ed_nro_acta.text().strip()
        v.nro_acta_ver       = self.ed_nro_acta_ver.text().strip()
        v.presion_timbre     = self.sp_p_timbre.value()
        v.fluido_cal         = self.ed_fluido_cal.text().strip()
        v.norma_cal          = self.ed_norma_cal.text().strip()
        v.manometro          = self.ed_manometro.text().strip()
        v.rango_mano         = self.ed_rango_mano.text().strip()
        v.taller             = self.ed_taller.text().strip()
        v.otras_rep          = self.ed_otras_rep.text().strip()
        v.limpieza           = self.ck_limpieza.isChecked()
        v.reem_obturador     = self.ck_reem_obt.isChecked()
        v.reem_resorte       = self.ck_reem_res.isChecked()
        v.mec_asiento        = self.ck_mec_asiento.isChecked()
        v.mec_obturador      = self.ck_mec_obturador.isChecked()
        v.save()
        QMessageBox.information(self, "Guardado", "Válvula de seguridad guardada correctamente.")
        self.accept()
