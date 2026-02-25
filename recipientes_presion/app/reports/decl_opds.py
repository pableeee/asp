"""
Genera la Declaración Jurada OPDS (Organismo Provincial para el Desarrollo
Sostenible — Provincia de Buenos Aires) en PDF.

Estructura del formulario (Resolución OPDS):
  1. Empresa (razón social, domicilio, CUIT, rubro, expediente)
  2. Profesional (nombre, domicilio, matrícula CIPBA/OPDS)
  3. Registro de Aparatos (lista de recipientes con código arancelario e importe)
"""
from __future__ import annotations

from datetime import date

from app.models.empresa import listar_empresas, obtener_empresa
from app.models.modelo import listar_modelos_empresa
from app.models.configuracion import Configuracion

# ---------------------------------------------------------------------------
# Tariff helpers (OPDS Resolution — Province of Buenos Aires)
# ---------------------------------------------------------------------------

SERVICIOS = [
    ("EXT.VIDA UTIL S/F",   "Extensión de Vida Útil — Recip. Sin Fuego"),
    ("EXT.VIDA UTIL C/F",   "Extensión de Vida Útil — Caldera/Recip. Con Fuego"),
    ("HABILITACION",        "Habilitación"),
    ("INSP.PERIOD.",        "Inspección Periódica"),
    ("REVALORIZACION",      "Revalorización Técnica"),
]
_SVC_LABELS = [s[1] for s in SERVICIOS]
_SVC_KEYS   = [s[0] for s in SERVICIOS]


def _codigo_arancel(servicio_key: str, volumen_l: float) -> str:
    s = servicio_key.upper()
    if "EXT.VIDA" in s and "C/F" in s:
        return "1.1"
    if "EXT.VIDA" in s:
        return "1.2"
    if "REVALORIZACION" in s:
        return "1.3"
    if "HABILITACION" in s:
        return "1.4.1" if volumen_l <= 500 else "1.4.2"
    if "INSP" in s:
        return "1.5.1" if volumen_l <= 500 else "1.5.2"
    return "—"


# ---------------------------------------------------------------------------
# HTML generation
# ---------------------------------------------------------------------------

_CSS = """
<style>
  body { font-family: Arial, sans-serif; font-size: 9pt; margin: 0; }
  h1   { text-align: center; font-size: 12pt; margin-bottom: 2px; }
  h2   { font-size: 10pt; border-bottom: 1px solid #000;
         margin-top: 10px; margin-bottom: 4px; }
  p    { margin: 2px 0; }
  table { border-collapse: collapse; width: 100%; margin: 6px 0; }
  th   { background: #003366; color: #fff; padding: 3px 6px;
         text-align: left; font-size: 8pt; }
  td   { padding: 2px 6px; border: 1px solid #999; font-size: 8pt; }
  .lbl { font-weight: bold; width: 35%; }
  .center { text-align: center; }
  .total  { font-weight: bold; background: #e0e8ff; }
</style>
"""


def _generar_html(empresa, prof_key: str, rows: list[dict],
                  cfg: Configuracion) -> str:
    hoy = date.today().strftime("%d/%m/%Y")

    prof_nombre = getattr(cfg, f"{prof_key}_nombre", "")
    prof_dom_real = getattr(cfg, f"{prof_key}_domicilio_real", "")
    prof_dom_legal = getattr(cfg, f"{prof_key}_domicilio_legal", "")
    prof_cipba = getattr(cfg, f"{prof_key}_matricula_cipba", "")
    prof_opds  = getattr(cfg, f"{prof_key}_matricula_opds", "")

    def row(lbl, val):
        return f"<tr><td class='lbl'>{lbl}</td><td>{val}</td></tr>"

    secs = []

    secs.append(f"""
    <h1>PROVINCIA DE BUENOS AIRES — PODER EJECUTIVO</h1>
    <p class='center'><b>FORMULARIO DE DECLARACIÓN JURADA</b></p>
    <p class='center'>Recipientes a Presión — {cfg.firma_nombre or ''}</p>
    <p class='center'><b>Fecha:</b> {hoy}</p>
    """)

    secs.append("<h2>1. EMPRESA</h2><table>")
    secs.append(row("Razón Social", empresa.nombre))
    dom = empresa.direccion or ""
    if empresa.ciudad:
        dom += f", {empresa.ciudad}"
    if empresa.provincia:
        dom += f" — {empresa.provincia}"
    secs.append(row("Domicilio Real", dom))
    secs.append(row("Domicilio Legal", dom))
    secs.append(row("Teléfono", empresa.telefono or "—"))
    secs.append(row("CUIT", empresa.cuit or "—"))
    secs.append(row("Rubro", empresa.rubro or "—"))
    if empresa.expediente:
        secs.append(row("Expediente N°", empresa.expediente))
    secs.append("</table>")

    secs.append("<h2>2. PROFESIONAL</h2><table>")
    secs.append(row("Apellido y Nombres", prof_nombre or "—"))
    secs.append(row("Domicilio Real", prof_dom_real or "—"))
    secs.append(row("Domicilio Legal", prof_dom_legal or "—"))
    secs.append(row("Mat. Profesional CIPBA", prof_cipba or "—"))
    secs.append(row("Mat. OPDS / SPA", prof_opds or "—"))
    secs.append("</table>")

    secs.append("<h2>3. REGISTRO DE APARATOS SOMETIDOS A PRESIÓN</h2>")
    secs.append(
        "<table><tr>"
        "<th>Descripción del Equipo</th>"
        "<th>Vol. (L)</th>"
        "<th>Servicio</th>"
        "<th>Arancelamiento</th>"
        "<th>Importe ($)</th>"
        "</tr>"
    )
    for r in rows:
        secs.append(
            f"<tr>"
            f"<td>{r['nombre']}</td>"
            f"<td class='center'>{r['volumen_l']:.0f}</td>"
            f"<td>{r['servicio']}</td>"
            f"<td class='center'>{r['codigo']}</td>"
            f"<td>&nbsp;</td>"
            f"</tr>"
        )
    secs.append(
        "<tr class='total'>"
        f"<td colspan='4' style='text-align:right'>TOTAL:</td>"
        "<td>&nbsp;</td></tr>"
    )
    secs.append("</table>")

    secs.append(f"""
    <br><br>
    <p>Declaro bajo juramento que los datos consignados en el presente formulario
    son correctos y completos.</p>
    <br><br>
    <table style='border:none'>
      <tr>
        <td style='border:none; width:50%; text-align:center'>
          <hr style='width:80%'>
          <p>{prof_nombre}</p>
          <p>Mat. CIPBA N° {prof_cipba} &nbsp;|&nbsp; Mat. OPDS N° {prof_opds}</p>
        </td>
        <td style='border:none; width:50%; text-align:center'>
          <hr style='width:80%'>
          <p>Sello y Firma del Representante Legal</p>
        </td>
      </tr>
    </table>
    <br>
    <hr>
    <p style='font-size:7pt; color:#888;'>
    Documento generado automáticamente — {cfg.firma_nombre or ''}
    {(' — ' + cfg.firma_domicilio) if cfg.firma_domicilio else ''}
    {(' — Tel.: ' + cfg.firma_telefono) if cfg.firma_telefono else ''}
    </p>
    """)

    body = "\n".join(secs)
    return f"<html><head><meta charset='utf-8'>{_CSS}</head><body>{body}</body></html>"


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def imprimir_decl_opds(parent=None) -> None:
    from PySide6.QtWidgets import (
        QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
        QComboBox, QTableWidget, QTableWidgetItem, QHeaderView,
        QDialogButtonBox, QGroupBox, QLabel, QMessageBox,
        QFileDialog, QAbstractItemView,
    )
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QTextDocument, QPageSize
    from PySide6.QtPrintSupport import QPrinter

    class _DeclOPDSDialog(QDialog):
        def __init__(self, parent=None):
            super().__init__(parent)
            self.setWindowTitle("Declaración Jurada OPDS — Selección de Aparatos")
            self.setMinimumSize(800, 500)
            self._cfg = Configuracion.cargar()
            self._setup_ui()
            self._load_empresas()

        def _setup_ui(self):
            layout = QVBoxLayout(self)

            top = QHBoxLayout()

            gb_emp = QGroupBox("Empresa")
            ef = QFormLayout(gb_emp)
            self.cb_empresa = QComboBox()
            self.cb_empresa.currentIndexChanged.connect(self._on_empresa_changed)
            ef.addRow("Cliente:", self.cb_empresa)
            top.addWidget(gb_emp)

            gb_prof = QGroupBox("Profesional Firmante")
            pf = QFormLayout(gb_prof)
            self.cb_prof = QComboBox()
            pf.addRow("Profesional:", self.cb_prof)
            top.addWidget(gb_prof)

            layout.addLayout(top)

            gb_vessels = QGroupBox("Aparatos a Incluir")
            vl = QVBoxLayout(gb_vessels)
            self.lbl_info = QLabel("Seleccione una empresa para listar los aparatos.")
            vl.addWidget(self.lbl_info)

            self.tabla = QTableWidget()
            self.tabla.setColumnCount(5)
            self.tabla.setHorizontalHeaderLabels(
                ["Incluir", "Descripción", "Vol. (L)", "Servicio", "Código"]
            )
            self.tabla.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
            self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
            self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
            vl.addWidget(self.tabla)
            layout.addWidget(gb_vessels)

            buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            buttons.button(QDialogButtonBox.Ok).setText("Generar PDF")
            buttons.accepted.connect(self.accept)
            buttons.rejected.connect(self.reject)
            layout.addWidget(buttons)

        def _load_empresas(self):
            self.cb_empresa.clear()
            self.cb_empresa.addItem("— Seleccione —", None)
            for e in listar_empresas():
                self.cb_empresa.addItem(e.nombre, e.id)

            self.cb_prof.clear()
            if self._cfg.prof1_nombre:
                self.cb_prof.addItem(self._cfg.prof1_nombre, "prof1")
            if self._cfg.prof2_nombre:
                self.cb_prof.addItem(self._cfg.prof2_nombre, "prof2")
            if self.cb_prof.count() == 0:
                self.cb_prof.addItem("(sin configurar)", None)

        def _on_empresa_changed(self):
            empresa_id = self.cb_empresa.currentData()
            self.tabla.setRowCount(0)
            if empresa_id is None:
                return
            modelos = listar_modelos_empresa(empresa_id)
            self.lbl_info.setText(f"{len(modelos)} aparato(s) encontrado(s).")
            self.tabla.setRowCount(len(modelos))
            for row, m in enumerate(modelos):
                # Checkbox column
                chk = QTableWidgetItem()
                chk.setCheckState(Qt.Checked)
                chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
                self.tabla.setItem(row, 0, chk)

                self.tabla.setItem(row, 1, QTableWidgetItem(m.nombre))
                vol_l = (m.capacidad_nom or 0) * 1000
                self.tabla.setItem(row, 2, QTableWidgetItem(f"{vol_l:.0f}"))
                self.tabla.setItem(row, 3, QTableWidgetItem(""))

                # Service dropdown
                cb = QComboBox()
                for label in _SVC_LABELS:
                    cb.addItem(label)
                cb.setCurrentIndex(3)  # default: Inspección Periódica
                cb.currentIndexChanged.connect(lambda _, r=row: self._update_codigo(r))
                self.tabla.setCellWidget(row, 3, cb)

                self._update_codigo(row)

        def _update_codigo(self, row: int):
            cb = self.tabla.cellWidget(row, 3)
            if cb is None:
                return
            svc_key = _SVC_KEYS[cb.currentIndex()]
            vol_item = self.tabla.item(row, 2)
            vol_l = float(vol_item.text()) if vol_item and vol_item.text() else 0
            self.tabla.setItem(row, 4, QTableWidgetItem(_codigo_arancel(svc_key, vol_l)))

        def selected_rows(self) -> list[dict]:
            result = []
            for row in range(self.tabla.rowCount()):
                chk = self.tabla.item(row, 0)
                if chk and chk.checkState() == Qt.Checked:
                    cb = self.tabla.cellWidget(row, 3)
                    svc_idx = cb.currentIndex() if cb else 3
                    svc_key = _SVC_KEYS[svc_idx]
                    svc_lbl = _SVC_LABELS[svc_idx]
                    vol_item = self.tabla.item(row, 2)
                    vol_l = float(vol_item.text()) if vol_item and vol_item.text() else 0
                    result.append({
                        "nombre": self.tabla.item(row, 1).text(),
                        "volumen_l": vol_l,
                        "servicio": svc_lbl,
                        "codigo": _codigo_arancel(svc_key, vol_l),
                    })
            return result

        def empresa_id(self) -> int | None:
            return self.cb_empresa.currentData()

        def prof_key(self) -> str:
            return self.cb_prof.currentData() or "prof1"

    dlg = _DeclOPDSDialog(parent)
    if dlg.exec() != QDialog.Accepted:
        return

    empresa_id = dlg.empresa_id()
    if empresa_id is None:
        QMessageBox.warning(parent, "Aviso", "Seleccione una empresa.")
        return

    rows = dlg.selected_rows()
    if not rows:
        QMessageBox.warning(parent, "Aviso", "No hay aparatos seleccionados.")
        return

    empresa = obtener_empresa(empresa_id)
    cfg = Configuracion.cargar()
    prof_key = dlg.prof_key()

    path, _ = QFileDialog.getSaveFileName(
        parent,
        "Guardar Declaración Jurada OPDS",
        f"DDJJ_OPDS_{empresa.nombre.replace(' ', '_')}.pdf",
        "PDF (*.pdf)",
    )
    if not path:
        return

    html = _generar_html(empresa, prof_key, rows, cfg)
    doc = QTextDocument()
    doc.setHtml(html)
    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(path)
    printer.setPageSize(QPageSize(QPageSize.A4))
    doc.print_(printer)

    QMessageBox.information(
        parent, "PDF generado",
        f"Declaración Jurada OPDS guardada en:\n{path}",
    )
