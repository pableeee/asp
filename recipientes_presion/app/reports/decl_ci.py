"""
Genera la Declaración Jurada de Honorarios Profesionales para el
Colegio de Ingenieros de la Provincia de Buenos Aires (CIPBA).

Fórmula de honorarios (Tabla f de la Resolución CIPBA):
    Honor = K1 + K2 × (P × V) ^ Exp
    P = presión máxima de diseño (bar)
    V = capacidad nominal (litros)

Coeficiente de agrupamiento (f.12):
    coef = 1.12 / N ^ 0.125   (N = cantidad de aparatos agrupados)
    Monto del contrato = SUMA × coef
"""
from __future__ import annotations

import math
from datetime import date

from app.models.empresa import listar_empresas, obtener_empresa
from app.models.modelo import listar_modelos_empresa
from app.models.configuracion import Configuracion


# ---------------------------------------------------------------------------
# TablaHonor (CIPBA resolution — default values from the original DB)
# ---------------------------------------------------------------------------

TABLA_HONOR = {
    "f.2":  ("HABILITACIÓN S/F",          155.0,  21.0,  1/3),
    "f.3":  ("HABILITACIÓN C/F",           340.0,   7.0,  0.5),
    "f.4":  ("EXT. VIDA ÚTIL S/F",         300.0,  34.0,  1/3),
    "f.5":  ("EXT. VIDA ÚTIL C/F",         780.0,  16.0,  0.5),
    "f.10": ("INSP. PERIÓDICA S/F",        100.0,  12.0,  1/3),
    "f.11": ("INSP. PERIÓDICA C/F",        160.0,   5.0,  0.5),
}

_TASK_LABELS = [f"{k} — {v[0]}" for k, v in TABLA_HONOR.items()]
_TASK_KEYS   = list(TABLA_HONOR.keys())


def _calcular_honor(item_key: str, presion_bar: float, volumen_l: float) -> float:
    """K1 + K2 × (P × V) ^ Exp"""
    if item_key not in TABLA_HONOR:
        return 0.0
    _, K1, K2, Exp = TABLA_HONOR[item_key]
    pv = presion_bar * volumen_l
    return K1 + K2 * (pv ** Exp) if pv > 0 else K1


def _coef_agrupamiento(n: int) -> float:
    """f.12: 1.12 / N ^ 0.125"""
    return 1.12 / (n ** 0.125) if n > 0 else 1.0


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
  .lbl   { font-weight: bold; width: 35%; }
  .right { text-align: right; }
  .total { font-weight: bold; background: #e0e8ff; }
  .center { text-align: center; }
  .formula { font-family: monospace; font-size: 7.5pt; color: #555;
             background: #f5f5f5; padding: 2px 4px; }
</style>
"""


def _generar_html(empresa, prof_key: str, rows: list[dict],
                  cfg: Configuracion) -> str:
    hoy = date.today().strftime("%d/%m/%Y")

    prof_nombre = getattr(cfg, f"{prof_key}_nombre", "")
    prof_cipba  = getattr(cfg, f"{prof_key}_matricula_cipba", "")
    prof_opds   = getattr(cfg, f"{prof_key}_matricula_opds", "")

    def row_info(lbl, val):
        return f"<tr><td class='lbl'>{lbl}</td><td>{val}</td></tr>"

    secs = []

    secs.append(f"""
    <h1>DECLARACIÓN JURADA DE HONORARIOS PROFESIONALES</h1>
    <p class='center'>APARATOS A PRESIÓN — Desglose de tareas para determinación del
    monto del contrato suscripto con <b>{empresa.nombre}</b></p>
    <p class='center'><b>Fecha:</b> {hoy} &nbsp;|&nbsp;
    <b>Profesional:</b> {prof_nombre}</p>
    """)

    secs.append("<table>")
    secs.append(row_info("Empresa / Cliente", empresa.nombre))
    dom = empresa.direccion or ""
    if empresa.ciudad:
        dom += f", {empresa.ciudad}"
    secs.append(row_info("Domicilio", dom or "—"))
    secs.append(row_info("CUIT", empresa.cuit or "—"))
    secs.append("</table>")

    secs.append(
        "<p class='formula'>Fórmula: H.P. = K1 + K2 × (P × V)<sup>Exp</sup> "
        "— Resolución CIPBA Tabla f</p>"
    )

    secs.append(
        "<table>"
        "<tr>"
        "<th>Descripción del Aparato</th>"
        "<th>P (bar)</th>"
        "<th>V (L)</th>"
        "<th>Encuadre / Tarea</th>"
        "<th>Ítem s/Resol.</th>"
        "<th>H.P. Calculado</th>"
        "</tr>"
    )
    suma = 0.0
    for r in rows:
        suma += r["honor"]
        secs.append(
            f"<tr>"
            f"<td>{r['nombre']}</td>"
            f"<td class='center'>{r['presion']:.2f}</td>"
            f"<td class='center'>{r['volumen']:.0f}</td>"
            f"<td>{r['task_lbl']}</td>"
            f"<td class='center'>{r['task_key']}</td>"
            f"<td class='right'>{r['honor']:.2f}</td>"
            f"</tr>"
        )
    n = len(rows)
    coef = _coef_agrupamiento(n)
    monto = suma * coef
    secs.append(
        f"<tr class='total'>"
        f"<td colspan='5' class='right'>SUMA:</td>"
        f"<td class='right'>{suma:.2f}</td></tr>"
    )
    secs.append(
        f"<tr>"
        f"<td colspan='5'>Agrupamiento de {n} aparatos en 1 misma planta — "
        f"Coef. f.12 = 1.12 / {n}<sup>0.125</sup> = {coef:.4f}</td>"
        f"<td class='right'>{coef:.4f}</td></tr>"
    )
    secs.append(
        f"<tr class='total'>"
        f"<td colspan='5' class='right'><b>MONTO DEL CONTRATO:</b></td>"
        f"<td class='right'><b>{monto:.2f}</b></td></tr>"
    )
    secs.append("</table>")

    secs.append(f"""
    <br><br>
    <table style='border:none'>
      <tr>
        <td style='border:none; width:50%; text-align:center'>
          <hr style='width:80%'>
          <p>{prof_nombre}</p>
          <p>Mat. CIPBA N° {prof_cipba} &nbsp;|&nbsp; Mat. SPA N° {prof_opds}</p>
        </td>
        <td style='border:none; width:50%; text-align:center'>
          <p style='margin-top:40px'>COLEGIO DE INGENIEROS</p>
          <p>de la Provincia de Buenos Aires</p>
          <p>Ley 10.416 y modificatoria 10.698</p>
        </td>
      </tr>
    </table>
    <br><hr>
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

def imprimir_decl_ci(parent=None) -> None:
    from PySide6.QtWidgets import (
        QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
        QComboBox, QTableWidget, QTableWidgetItem, QHeaderView,
        QDialogButtonBox, QGroupBox, QLabel, QMessageBox,
        QFileDialog, QAbstractItemView,
    )
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QTextDocument, QPageSize
    from PySide6.QtPrintSupport import QPrinter

    class _DeclCIDialog(QDialog):
        def __init__(self, parent=None):
            super().__init__(parent)
            self.setWindowTitle("Declaración Jurada CIPBA — Selección de Aparatos")
            self.setMinimumSize(860, 520)
            self._cfg = Configuracion.cargar()
            self._setup_ui()
            self._load_empresas()

        def _setup_ui(self):
            layout = QVBoxLayout(self)

            top = QHBoxLayout()

            gb_emp = QGroupBox("Empresa / Cliente")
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
            self.tabla.setColumnCount(6)
            self.tabla.setHorizontalHeaderLabels(
                ["Incluir", "Descripción", "P (bar)", "Vol. (L)", "Tarea", "H.P."]
            )
            self.tabla.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
            self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
            self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
            vl.addWidget(self.tabla)

            self.lbl_total = QLabel("Total: —")
            vl.addWidget(self.lbl_total)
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
                chk = QTableWidgetItem()
                chk.setCheckState(Qt.Checked)
                chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
                self.tabla.setItem(row, 0, chk)
                self.tabla.setItem(row, 1, QTableWidgetItem(m.nombre))
                self.tabla.setItem(row, 2, QTableWidgetItem(f"{m.presion_max:.2f}"))
                vol_l = (m.capacidad_nom or 0) * 1000
                self.tabla.setItem(row, 3, QTableWidgetItem(f"{vol_l:.0f}"))

                cb = QComboBox()
                for lbl in _TASK_LABELS:
                    cb.addItem(lbl)
                cb.setCurrentIndex(4)  # default: INSP. PERIÓDICA S/F
                cb.currentIndexChanged.connect(lambda _, r=row: self._update_honor(r))
                self.tabla.setCellWidget(row, 4, cb)

                self._update_honor(row)
            self._update_total()

        def _update_honor(self, row: int):
            cb = self.tabla.cellWidget(row, 4)
            if cb is None:
                return
            task_key = _TASK_KEYS[cb.currentIndex()]
            p_item = self.tabla.item(row, 2)
            v_item = self.tabla.item(row, 3)
            p = float(p_item.text()) if p_item and p_item.text() else 0
            v = float(v_item.text()) if v_item and v_item.text() else 0
            honor = _calcular_honor(task_key, p, v)
            self.tabla.setItem(row, 5, QTableWidgetItem(f"{honor:.2f}"))
            self._update_total()

        def _update_total(self):
            selected = self.selected_rows()
            if not selected:
                self.lbl_total.setText("Total: —")
                return
            suma = sum(r["honor"] for r in selected)
            n = len(selected)
            coef = _coef_agrupamiento(n)
            monto = suma * coef
            self.lbl_total.setText(
                f"SUMA: {suma:.2f}  |  Coef. agrup. (N={n}): {coef:.4f}  "
                f"|  Monto del Contrato: {monto:.2f}"
            )

        def selected_rows(self) -> list[dict]:
            result = []
            for row in range(self.tabla.rowCount()):
                chk = self.tabla.item(row, 0)
                if chk and chk.checkState() == Qt.Checked:
                    cb = self.tabla.cellWidget(row, 4)
                    task_idx = cb.currentIndex() if cb else 4
                    task_key = _TASK_KEYS[task_idx]
                    _, K1, K2, Exp = TABLA_HONOR[task_key]
                    p_item = self.tabla.item(row, 2)
                    v_item = self.tabla.item(row, 3)
                    h_item = self.tabla.item(row, 5)
                    result.append({
                        "nombre":   self.tabla.item(row, 1).text(),
                        "presion":  float(p_item.text()) if p_item else 0,
                        "volumen":  float(v_item.text()) if v_item else 0,
                        "task_key": task_key,
                        "task_lbl": TABLA_HONOR[task_key][0],
                        "honor":    float(h_item.text()) if h_item else 0,
                    })
            return result

        def empresa_id(self) -> int | None:
            return self.cb_empresa.currentData()

        def prof_key(self) -> str:
            return self.cb_prof.currentData() or "prof1"

    dlg = _DeclCIDialog(parent)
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
        "Guardar Declaración Jurada CIPBA",
        f"DDJJ_CIPBA_{empresa.nombre.replace(' ', '_')}.pdf",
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
        f"Declaración Jurada CIPBA guardada en:\n{path}",
    )
