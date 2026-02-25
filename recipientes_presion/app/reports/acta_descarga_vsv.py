"""
Genera el Acta de Capacidad de Descarga de Válvula de Seguridad en PDF.

Documenta formalmente la válvula instalada en el recipiente, incluyendo:
  - Datos del recipiente y empresa
  - Identificación de la válvula (marca, modelo, orificio, fluido)
  - Presiones de apertura/reposición y capacidad de descarga registrada
  - Datos de calibración
  - Firma del profesional (desde Configuracion)
"""
from __future__ import annotations

import math
from datetime import date

from app.models.modelo import obtener_modelo
from app.models.empresa import obtener_empresa
from app.models.valvula_seg import obtener_valvula_seg
from app.models.configuracion import Configuracion
from app.models.valvula_sizing import API526_ORIFICES


_CSS = """
<style>
  body { font-family: Arial, sans-serif; font-size: 9pt; margin: 0; }
  h1   { text-align: center; color: #003366; font-size: 13pt; margin-bottom: 2px; }
  h2   { color: #003366; font-size: 10pt; border-bottom: 1px solid #003366;
         margin-top: 14px; margin-bottom: 4px; }
  p    { margin: 2px 0; }
  table { border-collapse: collapse; width: 100%; margin-bottom: 8px; }
  th   { background: #003366; color: #fff; padding: 3px 8px; text-align: left;
         font-size: 8pt; }
  td   { padding: 2px 8px; border: 1px solid #ccc; font-size: 8pt; }
  td.lbl { font-weight: bold; background: #f0f4ff; width: 40%; }
  .center  { text-align: center; }
  .right   { text-align: right; }
  .calc    { background: #ffffd0; }
  .result  { background: #d0ffd0; font-weight: bold; }
  .warning { background: #ffe0d0; }
  .firm    { margin-top: 40px; }
  .sig_line { border-top: 1px solid #333; width: 220px; margin-top: 60px;
              display: inline-block; text-align: center; font-size: 8pt; }
</style>
"""


def imprimir_acta_descarga_vsv(modelo_id: int, parent=None) -> None:
    from PySide6.QtGui import QTextDocument, QPageSize
    from PySide6.QtPrintSupport import QPrinter
    from PySide6.QtWidgets import QFileDialog, QMessageBox
    modelo = obtener_modelo(modelo_id)
    if modelo is None:
        QMessageBox.critical(parent, "Error", "Modelo no encontrado.")
        return

    vsv = obtener_valvula_seg(modelo_id)
    if vsv is None or (not vsv.marca and vsv.presion_apertura == 0):
        QMessageBox.warning(
            parent, "Sin datos",
            "No hay válvula de seguridad registrada para este recipiente.\n"
            "Complete los datos desde Inspección → Válvula de Seguridad."
        )
        return

    path, _ = QFileDialog.getSaveFileName(
        parent,
        "Guardar Acta de Capacidad de Descarga",
        f"Descarga_VSV_{modelo.nombre.replace(' ', '_')}.pdf",
        "PDF (*.pdf)",
    )
    if not path:
        return

    cfg = Configuracion.cargar()
    html = _generar_html(modelo, vsv, cfg)

    doc = QTextDocument()
    doc.setHtml(html)
    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(path)
    printer.setPageSize(QPageSize(QPageSize.A4))
    doc.print_(printer)

    QMessageBox.information(
        parent, "PDF generado",
        f"Acta de Capacidad de Descarga guardada en:\n{path}",
    )


# ── Helpers ───────────────────────────────────────────────────────────────────

def _row(lbl: str, val: str, cls: str = "") -> str:
    td_cls = f" class='{cls}'" if cls else ""
    return f"<tr><td class='lbl'>{lbl}</td><td{td_cls}>{val}</td></tr>"


def _orifice_area(letter: str) -> float | None:
    """Return the API 526 effective area (mm²) for the given letter, or None."""
    for ltr, area in API526_ORIFICES:
        if ltr.upper() == letter.upper():
            return area
    return None


def _orifice_diameter(area_mm2: float) -> float:
    """Equivalent diameter from area: d = √(4A/π)."""
    return math.sqrt(4 * area_mm2 / math.pi)


# ── HTML generator ────────────────────────────────────────────────────────────

def _generar_html(modelo, vsv, cfg: Configuracion) -> str:
    hoy = date.today().strftime("%d/%m/%Y")

    # Empresa
    empresa_str = "—"
    empresa_id = getattr(modelo, "empresa_id", None)
    if empresa_id:
        emp = obtener_empresa(empresa_id)
        if emp:
            parts = [emp.nombre]
            if emp.direccion:
                parts.append(emp.direccion)
            if emp.ciudad:
                parts.append(emp.ciudad)
            if emp.provincia:
                parts.append(emp.provincia)
            empresa_str = "<br>".join(parts)

    # Firm header
    firma_lines: list[str] = []
    if cfg.firma_nombre:
        firma_lines.append(f"<b>{cfg.firma_nombre}</b>")
    if cfg.firma_domicilio:
        firma_lines.append(cfg.firma_domicilio)
    if cfg.firma_telefono:
        firma_lines.append(f"Tel.: {cfg.firma_telefono}")
    if cfg.firma_email:
        firma_lines.append(cfg.firma_email)
    firma_header = "<br>".join(firma_lines) if firma_lines else ""

    # Orifice lookup
    orifice_letter = vsv.orificio.strip().upper() if vsv.orificio else ""
    area_mm2 = _orifice_area(orifice_letter) if orifice_letter else None
    diam_mm = _orifice_diameter(area_mm2) if area_mm2 else None

    sections: list[str] = []

    # ── Header ────────────────────────────────────────────────────────────────
    if firma_header:
        sections.append(f"<p class='center'>{firma_header}</p><hr>")

    sections.append(f"""
    <h1>ACTA DE CAPACIDAD DE DESCARGA</h1>
    <p class='center'>Válvula de Seguridad — Recipiente a Presión Sin Fuego</p>
    <p class='center'><b>Fecha de emisión:</b> {hoy}</p>
    """)

    # ── 1. Datos del recipiente ───────────────────────────────────────────────
    p_bar = modelo.presion_max
    p_mpa = p_bar * 0.1

    sections.append("<h2>1. Datos del Recipiente</h2><table>")
    sections.append(_row("Nombre / Código", modelo.nombre))
    sections.append(_row("Empresa / Cliente", empresa_str))
    if getattr(modelo, "nro_serie", None):
        sections.append(_row("Nº de Serie", modelo.nro_serie))
    if getattr(modelo, "nro_inscripcion", None):
        sections.append(_row("Nº de Inscripción RPNF", modelo.nro_inscripcion))
    if getattr(modelo, "anio_fabricacion", None):
        sections.append(_row("Año de Fabricación", str(modelo.anio_fabricacion)))
    sections.append(_row("Fabricante", modelo.fabricante or "—"))
    sections.append(_row("Fluido de servicio", modelo.fluido or "—"))
    sections.append(_row("Presión máxima de diseño (PMAD)",
                         f"{p_bar:.2f} bar  ({p_mpa:.3f} MPa)", "calc"))
    sections.append(_row("Temperatura máxima de diseño",
                         f"{modelo.temp_max} °C", "calc"))
    sections.append(_row("Código de diseño", modelo.codigo or "ASME VIII Div. 1"))
    if modelo.capacidad_nom:
        sections.append(_row("Capacidad nominal", f"{modelo.capacidad_nom:.1f} L"))
    sections.append("</table>")

    # ── 2. Identificación de la válvula ──────────────────────────────────────
    sections.append("<h2>2. Identificación de la Válvula de Seguridad</h2><table>")
    sections.append(_row("Cantidad", str(vsv.cantidad)))
    sections.append(_row("Marca", vsv.marca or "—"))
    sections.append(_row("Modelo", vsv.modelo_vsv or "—"))
    sections.append(_row("Nº de Serie", vsv.nro_serie or "—"))
    sections.append(_row("Fluido de la válvula", vsv.fluido or "—"))
    sections.append("</table>")

    # ── 3. Datos de operación y descarga ─────────────────────────────────────
    sections.append("<h2>3. Datos de Operación y Capacidad de Descarga</h2><table>")

    # Pressures
    p_ap = vsv.presion_apertura
    p_rep = vsv.presion_reposicion
    sections.append(_row("Presión de apertura (set point)",
                         f"{p_ap:.2f} bar g" if p_ap else "—", "calc"))
    sections.append(_row("Presión de reposición",
                         f"{p_rep:.2f} bar g" if p_rep else "—"))

    # Check set ≤ PMAD
    if p_ap and p_ap > p_bar:
        sections.append(_row("⚠ Advertencia",
                             f"Presión de apertura ({p_ap:.2f} bar) supera la PMAD ({p_bar:.2f} bar)",
                             "warning"))

    # Orifice
    sections.append(_row("Orificio", orifice_letter or "—"))
    if area_mm2 is not None:
        sections.append(_row("Área efectiva del orificio (API 526)",
                             f"{area_mm2:.1f} mm²"))
        if diam_mm is not None:
            sections.append(_row("Diámetro equivalente",
                                 f"{diam_mm:.2f} mm"))

    # Discharge capacity
    cap = vsv.capacidad_descarga
    if cap:
        sections.append(_row("Capacidad de descarga registrada",
                             f"{cap:.1f} kg/h", "result"))
    else:
        sections.append(_row("Capacidad de descarga",
                             "No registrada — usar Dimensionamiento Válvula para calcular",
                             "warning"))

    sections.append("</table>")

    # ── 4. Calibración ────────────────────────────────────────────────────────
    has_cal = any([vsv.fecha_calibracion, vsv.prox_calibracion, vsv.nro_cert_calib])
    if has_cal:
        sections.append("<h2>4. Datos de Calibración</h2><table>")
        sections.append(_row("Fecha de calibración", vsv.fecha_calibracion or "—"))
        sections.append(_row("Próxima calibración", vsv.prox_calibracion or "—"))
        sections.append(_row("Nº Certificado de Calibración", vsv.nro_cert_calib or "—"))
        sections.append("</table>")

    # ── 5. Firma ─────────────────────────────────────────────────────────────
    prof_lines: list[str] = []
    if cfg.prof1_nombre:
        prof_lines.append(cfg.prof1_nombre)
        if cfg.prof1_matricula_cipba:
            prof_lines.append(f"Mat. CIPBA Nº {cfg.prof1_matricula_cipba}")
        if cfg.prof1_matricula_opds:
            prof_lines.append(f"Mat. OPDS Nº {cfg.prof1_matricula_opds}")
    prof_str = "<br>".join(prof_lines) if prof_lines else "Profesional habilitado"

    sections.append(f"""
    <div class='firm'>
      <table style='border:none; width:100%;'>
        <tr>
          <td style='border:none; width:50%;'></td>
          <td style='border:none; text-align:center;'>
            <div style='border-top:1px solid #333; padding-top:4px; margin-top:60px;'>
              {prof_str}
            </div>
          </td>
        </tr>
      </table>
    </div>
    """)

    # ── Footer ────────────────────────────────────────────────────────────────
    sections.append("""
    <br><hr>
    <p style='font-size:7pt; color:#888; text-align:center;'>
    Documento generado automáticamente. Sujeto a verificación por profesional habilitado.
    API 520 / API 526 — Sizing, Selection and Installation of Pressure-Relieving Devices.
    ASME Boiler &amp; Pressure Vessel Code Section VIII Div. 1.
    </p>
    """)

    body = "\n".join(sections)
    return f"<html><head><meta charset='utf-8'>{_CSS}</head><body>{body}</body></html>"
