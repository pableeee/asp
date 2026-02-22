from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout,
    QPushButton, QLineEdit, QTextEdit, QDoubleSpinBox,
    QSpinBox, QComboBox, QDialogButtonBox, QMessageBox,
)

from app.models.modelo import Modelo, obtener_modelo
from app.models.empresa import listar_empresas


class ModeloForm(QDialog):
    def __init__(self, modelo_id: int | None = None, parent=None):
        super().__init__(parent)
        self._modelo = obtener_modelo(modelo_id) if modelo_id else Modelo()
        self.setWindowTitle(
            "Nuevo Modelo de Recipiente" if modelo_id is None
            else "Editar Modelo de Recipiente"
        )
        self.setMinimumWidth(520)
        self._setup_ui()
        self._load_data()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)

        self.ed_nombre = QLineEdit()
        form.addRow("Nombre / Código:*", self.ed_nombre)

        # Client company combo
        self.cb_empresa = QComboBox()
        self._empresas = []          # list of Empresa objects, index 0 = None
        self.cb_empresa.addItem("(Sin empresa)")
        for emp in listar_empresas():
            self._empresas.append(emp)
            self.cb_empresa.addItem(emp.nombre)
        form.addRow("Empresa / Cliente:", self.cb_empresa)

        self.ed_nro_serie = QLineEdit()
        form.addRow("Nº de Serie:", self.ed_nro_serie)

        self.sp_anio_fab = QSpinBox()
        self.sp_anio_fab.setRange(0, 2100)
        self.sp_anio_fab.setSpecialValueText("—")   # 0 → display as "—"
        form.addRow("Año de Fabricación:", self.sp_anio_fab)

        self.ed_nro_inscripcion = QLineEdit()
        form.addRow("Nº de Inscripción:", self.ed_nro_inscripcion)

        self.ed_fluido = QLineEdit()
        form.addRow("Fluido:", self.ed_fluido)

        self.ed_fabricante = QLineEdit()
        form.addRow("Fabricante:", self.ed_fabricante)

        self.sp_presion = QDoubleSpinBox()
        self.sp_presion.setRange(0.0, 9999.0)
        self.sp_presion.setDecimals(2)
        self.sp_presion.setSuffix(" bar")
        form.addRow("Presión Máx. de Diseño:", self.sp_presion)

        self.sp_temp = QSpinBox()
        self.sp_temp.setRange(-200, 900)
        self.sp_temp.setSuffix(" °C")
        form.addRow("Temperatura Máx. de Diseño:", self.sp_temp)

        self.ed_codigo = QLineEdit()
        form.addRow("Código de Diseño:", self.ed_codigo)

        self.sp_capacidad = QDoubleSpinBox()
        self.sp_capacidad.setRange(0.0, 1_000_000.0)
        self.sp_capacidad.setDecimals(1)
        self.sp_capacidad.setSuffix(" L")
        form.addRow("Capacidad Nominal:", self.sp_capacidad)

        self.cb_config = QComboBox()
        self.cb_config.addItems([
            "Cilíndrico horizontal", "Cilíndrico vertical",
            "Esférico", "Otro",
        ])
        form.addRow("Configuración:", self.cb_config)

        self.cb_disp = QComboBox()
        self.cb_disp.addItems(["Horizontal", "Vertical"])
        form.addRow("Disposición:", self.cb_disp)

        self.cb_apoyo = QComboBox()
        self.cb_apoyo.addItems(["Silletas", "Patas", "Faldón", "Argollas", "Otro"])
        form.addRow("Tipo de Apoyo:", self.cb_apoyo)

        self.ed_dim_apoyo = QLineEdit()
        form.addRow("Dimensiones de Apoyo:", self.ed_dim_apoyo)

        self.ed_notas = QTextEdit()
        self.ed_notas.setMaximumHeight(72)
        form.addRow("Notas:", self.ed_notas)

        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _load_data(self):
        m = self._modelo
        self.ed_nombre.setText(m.nombre)

        # Empresa combo
        if m.empresa_id is not None:
            for i, emp in enumerate(self._empresas):
                if emp.id == m.empresa_id:
                    self.cb_empresa.setCurrentIndex(i + 1)  # +1 for "(Sin empresa)"
                    break

        self.ed_nro_serie.setText(m.nro_serie or "")
        self.sp_anio_fab.setValue(m.anio_fabricacion or 0)
        self.ed_nro_inscripcion.setText(m.nro_inscripcion or "")
        self.ed_fluido.setText(m.fluido)
        self.ed_fabricante.setText(m.fabricante)
        self.sp_presion.setValue(m.presion_max)
        self.sp_temp.setValue(m.temp_max)
        self.ed_codigo.setText(m.codigo or "ASME VIII-DIV.1")
        self.sp_capacidad.setValue(m.capacidad_nom)
        self._set_combo(self.cb_config, m.configuracion)
        self._set_combo(self.cb_disp, m.disposicion)
        self._set_combo(self.cb_apoyo, m.tipo_apoyo)
        self.ed_dim_apoyo.setText(m.dim_apoyo)
        self.ed_notas.setPlainText(m.notas)

    @staticmethod
    def _set_combo(cb: QComboBox, text: str):
        idx = cb.findText(text)
        if idx >= 0:
            cb.setCurrentIndex(idx)

    def _save(self):
        nombre = self.ed_nombre.text().strip()
        if not nombre:
            QMessageBox.warning(self, "Error", "El nombre del modelo es obligatorio.")
            return

        # Resolve empresa_id from combo selection
        emp_idx = self.cb_empresa.currentIndex()
        empresa_id = None
        if emp_idx > 0 and emp_idx - 1 < len(self._empresas):
            empresa_id = self._empresas[emp_idx - 1].id

        anio = self.sp_anio_fab.value()

        m = self._modelo
        m.nombre          = nombre
        m.empresa_id      = empresa_id
        m.nro_serie       = self.ed_nro_serie.text().strip()
        m.anio_fabricacion = anio if anio > 0 else None
        m.nro_inscripcion  = self.ed_nro_inscripcion.text().strip()
        m.fluido          = self.ed_fluido.text().strip()
        m.fabricante      = self.ed_fabricante.text().strip()
        m.presion_max     = self.sp_presion.value()
        m.temp_max        = self.sp_temp.value()
        m.codigo          = self.ed_codigo.text().strip() or "ASME VIII-DIV.1"
        m.capacidad_nom   = self.sp_capacidad.value()
        m.configuracion   = self.cb_config.currentText()
        m.disposicion     = self.cb_disp.currentText()
        m.tipo_apoyo      = self.cb_apoyo.currentText()
        m.dim_apoyo       = self.ed_dim_apoyo.text().strip()
        m.notas           = self.ed_notas.toPlainText().strip()
        m.save()
        self.accept()
