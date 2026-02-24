from PySide6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QTableWidget, QTableWidgetItem, QLabel,
    QMessageBox, QHeaderView, QGroupBox, QSplitter,
)
from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QFont

from app.models.modelo import listar_modelos, obtener_modelo
from app.views.modelo_form import ModeloForm
from app.views.envolvente_form import EnvolventeForm
from app.views.cabeza_elipt_form import CabezaEliptForm
from app.views.cabeza_conic_form import CabezaConicForm
from app.views.cabeza_toris_form import CabezaTorisForm
from app.views.cabeza_esfer_form import CabezaEsferForm
from app.views.tapa_form import TapaPlanaForm
from app.views.placa_form import PlacaTubularForm
from app.views.brida_form import BridaForm
from app.views.empresa_list import EmpresaList
from app.views.inspeccion_form import InspeccionForm
from app.views.prueba_h_form import PruebaHForm
from app.views.prueba_n_form import PruebaNForm
from app.views.valvula_seg_form import ValvulaSegForm
from app.views.valvula_sizing_form import ValvulaSizingForm
from app.views.medicion_esp_form import MedicionEspForm
from app.views.medicion_dur_form import MedicionDurForm
from app.views.acta_ver_form import ActaVerForm
from app.views.soldadura_insp_form import SoldaduraInspForm
from app.reports.memoria_calculo import imprimir_memoria_calculo
from app.reports.acta_inspeccion import imprimir_acta_inspeccion
from app.reports.acta_prueba import imprimir_acta_prueba
from app.reports.acta_espesores import imprimir_acta_espesores
from app.reports.acta_dureza import imprimir_acta_dureza
from app.reports.acta_verificacion import imprimir_acta_verificacion
from app.reports.decl_opds import imprimir_decl_opds
from app.reports.decl_ci import imprimir_decl_ci
from app.reports.acta_descarga_vsv import imprimir_acta_descarga_vsv
from app.reports.acta_calib_vsv import imprimir_acta_calib_vsv
from app.views.configuracion_form import ConfiguracionForm
from app.views.fluido_form import FluidoForm
from app.views.vsv_catalogo_form import VsvCatalogoForm
from app.views.bulon_catalogo_form import BulonCatalogoForm
from app.views.junta_catalogo_form import JuntaCatalogoForm


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Auditor — Recipientes a Presión")
        self.setMinimumSize(960, 620)
        self._modelo_id: int | None = None
        self._setup_menu()
        self._setup_ui()
        self._cargar_modelos()

    # ------------------------------------------------------------------
    # Menu
    # ------------------------------------------------------------------
    def _setup_menu(self):
        mb = self.menuBar()

        archivo = mb.addMenu("&Archivo")
        archivo.addAction(self._action("&Empresas / Clientes…", self._abrir_empresas))
        archivo.addSeparator()
        archivo.addAction(self._action("&Salir", self.close))

        aparatos = mb.addMenu("&Aparatos")
        aparatos.addAction(self._action("&Nuevo Modelo", self._nuevo_modelo))
        aparatos.addAction(self._action("&Editar Modelo", self._editar_modelo))
        aparatos.addAction(self._action("E&liminar Modelo", self._eliminar_modelo))
        aparatos.addSeparator()
        aparatos.addAction(self._action("Envol&vente (Cuerpo)", self._abrir_envolvente))
        aparatos.addAction(self._action("Cabeza &Elíptica", self._abrir_cabeza_elipt))
        aparatos.addAction(self._action("Cabeza &Cónica", self._abrir_cabeza_conic))
        aparatos.addAction(self._action("Cabeza &Torisférica", self._abrir_cabeza_toris))
        aparatos.addAction(self._action("Cabeza E&sférica", self._abrir_cabeza_esfer))
        aparatos.addAction(self._action("&Tapa Plana", self._abrir_tapa))
        aparatos.addAction(self._action("&Placa Tubular", self._abrir_placa))
        aparatos.addAction(self._action("&Bridas (App.2)…", self._abrir_bridas))

        inspeccion = mb.addMenu("&Inspección")
        inspeccion.addAction(self._action("&Inspecciones…", self._abrir_inspecciones))
        inspeccion.addAction(self._action("Prueba &Hidrostática…", self._abrir_prueba_h))
        inspeccion.addAction(self._action("Prueba &Neumática…", self._abrir_prueba_n))
        inspeccion.addAction(self._action("&Válvula de Seguridad…", self._abrir_valvula_seg))
        inspeccion.addAction(self._action("Dimensio&namiento Válvula…", self._abrir_vsv_sizing))
        inspeccion.addAction(self._action("Medición de &Espesores…", self._abrir_med_esp))
        inspeccion.addAction(self._action("Medición de &Dureza…", self._abrir_med_dur))
        inspeccion.addSeparator()
        inspeccion.addAction(self._action("Actas de &Verificación…", self._abrir_acta_ver))
        inspeccion.addAction(self._action("Sol&daduras…", self._abrir_soldaduras))

        reportes = mb.addMenu("&Reportes")
        reportes.addAction(self._action("Memoria de &Cálculo (PDF)", self._imprimir_mc))
        reportes.addAction(self._action("Acta de &Inspección (PDF)", self._imprimir_acta_insp))
        reportes.addAction(self._action("Acta Prueba &Hidrostática (PDF)", self._imprimir_acta_ph))
        reportes.addAction(self._action("Acta Prueba &Neumática (PDF)", self._imprimir_acta_pn))
        reportes.addAction(self._action("Acta Medición &Espesores (PDF)", self._imprimir_acta_esp))
        reportes.addAction(self._action("Acta Medición &Dureza (PDF)", self._imprimir_acta_dur))
        reportes.addSeparator()
        reportes.addAction(self._action("Acta de &Verificación (PDF)", self._imprimir_acta_ver))
        reportes.addAction(self._action("Capacidad de Descarga &VSV (PDF)", self._imprimir_descarga_vsv))
        reportes.addAction(self._action("Acta de &Calibración VSV (PDF)", self._imprimir_calib_vsv))
        reportes.addSeparator()
        reportes.addAction(self._action("Declaración Jurada &OPDS (PDF)", self._imprimir_decl_opds))
        reportes.addAction(self._action("Declaración Jurada &CIPBA (PDF)", self._imprimir_decl_ci))

        herramientas = mb.addMenu("&Herramientas")
        herramientas.addAction(self._action("&Configuración…", self._abrir_configuracion))
        herramientas.addAction(self._action("Catálogo de &Fluidos…", self._abrir_fluidos))
        herramientas.addAction(self._action("Catálogo de &Válvulas…", self._abrir_vsv_catalogo))
        herramientas.addAction(self._action("Catálogo de &Bulones…", self._abrir_bulon_catalogo))
        herramientas.addAction(self._action("Catálogo de &Juntas…", self._abrir_junta_catalogo))

    @staticmethod
    def _action(text: str, slot) -> QAction:
        a = QAction(text)
        a.triggered.connect(slot)
        return a

    # ------------------------------------------------------------------
    # UI
    # ------------------------------------------------------------------
    def _setup_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout = QHBoxLayout(central)
        layout.setContentsMargins(6, 6, 6, 6)

        splitter = QSplitter(Qt.Horizontal)

        # ---- Left: model list ----
        left = QWidget()
        lv = QVBoxLayout(left)
        lv.setContentsMargins(0, 0, 0, 0)

        hdr = QLabel("Modelos de Recipientes")
        f = QFont()
        f.setBold(True)
        hdr.setFont(f)
        lv.addWidget(hdr)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(3)
        self.tabla.setHorizontalHeaderLabels(["Nombre", "P máx (bar)", "T máx (°C)"])
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.setAlternatingRowColors(True)
        self.tabla.currentItemChanged.connect(self._on_sel_changed)
        lv.addWidget(self.tabla)

        btn_row = QHBoxLayout()
        for label, slot in [("Nuevo", self._nuevo_modelo),
                             ("Editar", self._editar_modelo),
                             ("Eliminar", self._eliminar_modelo)]:
            b = QPushButton(label)
            b.clicked.connect(slot)
            btn_row.addWidget(b)
        lv.addLayout(btn_row)

        # ---- Right: component & action buttons ----
        right = QWidget()
        rv = QVBoxLayout(right)

        self.lbl_modelo = QLabel("Seleccione un modelo")
        f2 = QFont()
        f2.setPointSize(12)
        f2.setBold(True)
        self.lbl_modelo.setFont(f2)
        rv.addWidget(self.lbl_modelo)

        gb_comp = QGroupBox("Componentes del Recipiente")
        cv = QVBoxLayout(gb_comp)
        for label, slot in [
            ("Envolvente (Cuerpo Cilíndrico)",  self._abrir_envolvente),
            ("Cabeza Elíptica",                  self._abrir_cabeza_elipt),
            ("Cabeza Cónica",                    self._abrir_cabeza_conic),
            ("Cabeza Torisférica",               self._abrir_cabeza_toris),
            ("Cabeza Esférica / Hemisférica",    self._abrir_cabeza_esfer),
            ("Tapa Plana",                       self._abrir_tapa),
            ("Placa Tubular",                    self._abrir_placa),
            ("Bridas (App.2)",                   self._abrir_bridas),
        ]:
            b = QPushButton(label)
            b.clicked.connect(slot)
            cv.addWidget(b)
        rv.addWidget(gb_comp)

        gb_insp = QGroupBox("Inspección y Ensayos")
        iv = QVBoxLayout(gb_insp)
        for label, slot in [
            ("Inspecciones",           self._abrir_inspecciones),
            ("Prueba Hidrostática",    self._abrir_prueba_h),
            ("Prueba Neumática",       self._abrir_prueba_n),
            ("Válvula de Seguridad",       self._abrir_valvula_seg),
            ("Dimensionamiento Válvula",   self._abrir_vsv_sizing),
            ("Medición de Espesores",      self._abrir_med_esp),
            ("Medición de Dureza",     self._abrir_med_dur),
            ("Actas de Verificación",  self._abrir_acta_ver),
            ("Soldaduras",             self._abrir_soldaduras),
        ]:
            b = QPushButton(label)
            b.clicked.connect(slot)
            iv.addWidget(b)
        rv.addWidget(gb_insp)

        gb_rep = QGroupBox("Reportes")
        riv = QVBoxLayout(gb_rep)
        for label, slot in [
            ("Memoria de Cálculo (PDF)",          self._imprimir_mc),
            ("Acta de Inspección (PDF)",          self._imprimir_acta_insp),
            ("Acta Prueba Hidrostática (PDF)",    self._imprimir_acta_ph),
            ("Acta Prueba Neumática (PDF)",       self._imprimir_acta_pn),
            ("Acta Medición Espesores (PDF)",     self._imprimir_acta_esp),
            ("Acta Medición Dureza (PDF)",        self._imprimir_acta_dur),
            ("Acta de Verificación (PDF)",        self._imprimir_acta_ver),
            ("Capacidad de Descarga VSV (PDF)",   self._imprimir_descarga_vsv),
            ("Acta de Calibración VSV (PDF)",     self._imprimir_calib_vsv),
            ("Decl. Jurada OPDS (PDF)",           self._imprimir_decl_opds),
            ("Decl. Jurada CIPBA (PDF)",          self._imprimir_decl_ci),
        ]:
            b = QPushButton(label)
            b.clicked.connect(slot)
            riv.addWidget(b)
        rv.addWidget(gb_rep)

        rv.addStretch()

        splitter.addWidget(left)
        splitter.addWidget(right)
        splitter.setSizes([380, 580])
        layout.addWidget(splitter)

    # ------------------------------------------------------------------
    # Data
    # ------------------------------------------------------------------
    def _cargar_modelos(self):
        self.tabla.setRowCount(0)
        for m in listar_modelos():
            row = self.tabla.rowCount()
            self.tabla.insertRow(row)
            item = QTableWidgetItem(m.nombre)
            item.setData(Qt.UserRole, m.id)
            self.tabla.setItem(row, 0, item)
            self.tabla.setItem(row, 1, QTableWidgetItem(f"{m.presion_max:.2f}"))
            self.tabla.setItem(row, 2, QTableWidgetItem(str(m.temp_max)))

    def _on_sel_changed(self, current, _previous):
        if current is None:
            return
        row = current.row()
        item = self.tabla.item(row, 0)
        if item:
            self._modelo_id = item.data(Qt.UserRole)
            self.lbl_modelo.setText(item.text())

    def _require_modelo(self) -> bool:
        if self._modelo_id is None:
            QMessageBox.warning(self, "Aviso", "Seleccione un modelo primero.")
            return False
        return True

    # ------------------------------------------------------------------
    # Slots — models
    # ------------------------------------------------------------------
    def _nuevo_modelo(self):
        dlg = ModeloForm(parent=self)
        if dlg.exec():
            self._cargar_modelos()

    def _editar_modelo(self):
        if not self._require_modelo():
            return
        dlg = ModeloForm(modelo_id=self._modelo_id, parent=self)
        if dlg.exec():
            self._cargar_modelos()

    def _eliminar_modelo(self):
        if not self._require_modelo():
            return
        modelo = obtener_modelo(self._modelo_id)
        if modelo is None:
            return
        resp = QMessageBox.question(
            self, "Confirmar",
            f"¿Eliminar el modelo '{modelo.nombre}'?\n"
            "Se eliminarán también todos sus componentes.",
            QMessageBox.Yes | QMessageBox.No,
        )
        if resp == QMessageBox.Yes:
            modelo.delete()
            self._modelo_id = None
            self.lbl_modelo.setText("Seleccione un modelo")
            self._cargar_modelos()

    # ------------------------------------------------------------------
    # Slots — components
    # ------------------------------------------------------------------
    def _abrir_envolvente(self):
        if not self._require_modelo():
            return
        EnvolventeForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_cabeza_elipt(self):
        if not self._require_modelo():
            return
        CabezaEliptForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_cabeza_conic(self):
        if not self._require_modelo():
            return
        CabezaConicForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_cabeza_toris(self):
        if not self._require_modelo():
            return
        CabezaTorisForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_cabeza_esfer(self):
        if not self._require_modelo():
            return
        CabezaEsferForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_tapa(self):
        if not self._require_modelo():
            return
        TapaPlanaForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_placa(self):
        if not self._require_modelo():
            return
        PlacaTubularForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_bridas(self):
        if not self._require_modelo():
            return
        BridaForm(modelo_id=self._modelo_id, parent=self).exec()

    # ------------------------------------------------------------------
    # Slots — inspection & testing
    # ------------------------------------------------------------------
    def _abrir_empresas(self):
        EmpresaList(parent=self).exec()

    def _abrir_inspecciones(self):
        if not self._require_modelo():
            return
        InspeccionForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_prueba_h(self):
        if not self._require_modelo():
            return
        PruebaHForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_prueba_n(self):
        if not self._require_modelo():
            return
        PruebaNForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_valvula_seg(self):
        if not self._require_modelo():
            return
        ValvulaSegForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_vsv_sizing(self):
        if not self._require_modelo():
            return
        ValvulaSizingForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_med_esp(self):
        if not self._require_modelo():
            return
        MedicionEspForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_med_dur(self):
        if not self._require_modelo():
            return
        MedicionDurForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_acta_ver(self):
        if not self._require_modelo():
            return
        ActaVerForm(modelo_id=self._modelo_id, parent=self).exec()

    def _abrir_soldaduras(self):
        if not self._require_modelo():
            return
        SoldaduraInspForm(modelo_id=self._modelo_id, parent=self).exec()

    # ------------------------------------------------------------------
    # Slots — reports
    # ------------------------------------------------------------------
    def _imprimir_mc(self):
        if not self._require_modelo():
            return
        imprimir_memoria_calculo(self._modelo_id, parent=self)

    def _imprimir_acta_insp(self):
        if not self._require_modelo():
            return
        imprimir_acta_inspeccion(self._modelo_id, parent=self)

    def _imprimir_acta_ph(self):
        if not self._require_modelo():
            return
        imprimir_acta_prueba(self._modelo_id, tipo="H", parent=self)

    def _imprimir_acta_pn(self):
        if not self._require_modelo():
            return
        imprimir_acta_prueba(self._modelo_id, tipo="N", parent=self)

    def _imprimir_acta_esp(self):
        if not self._require_modelo():
            return
        imprimir_acta_espesores(self._modelo_id, parent=self)

    def _imprimir_acta_dur(self):
        if not self._require_modelo():
            return
        imprimir_acta_dureza(self._modelo_id, parent=self)

    def _imprimir_acta_ver(self):
        if not self._require_modelo():
            return
        imprimir_acta_verificacion(self._modelo_id, parent=self)

    def _imprimir_descarga_vsv(self):
        if not self._require_modelo():
            return
        imprimir_acta_descarga_vsv(self._modelo_id, parent=self)

    def _imprimir_calib_vsv(self):
        if not self._require_modelo():
            return
        imprimir_acta_calib_vsv(self._modelo_id, parent=self)

    def _imprimir_decl_opds(self):
        imprimir_decl_opds(parent=self)

    def _imprimir_decl_ci(self):
        imprimir_decl_ci(parent=self)

    def _abrir_configuracion(self):
        ConfiguracionForm(parent=self).exec()

    def _abrir_fluidos(self):
        FluidoForm(parent=self).exec()

    def _abrir_vsv_catalogo(self):
        VsvCatalogoForm(parent=self).exec()

    def _abrir_bulon_catalogo(self):
        BulonCatalogoForm(parent=self).exec()

    def _abrir_junta_catalogo(self):
        JuntaCatalogoForm(parent=self).exec()
