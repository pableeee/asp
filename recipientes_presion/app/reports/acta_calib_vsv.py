"""
Genera el Acta de Calibración de Válvula de Seguridad en PDF.

Documenta el ensayo de calibración realizado sobre la válvula instalada,
incluyendo:
  - Identificación del recipiente y la empresa
  - Identificación de la válvula (marca, modelo, serie, orificio)
  - Datos de calibración (fecha, presión de timbre, fluido, norma, manómetro, taller)
  - Reparaciones y servicio realizados
  - Firma del profesional (desde Configuracion)
"""
from __future__ import annotations

from datetime import date

from app.models.modelo import obtener_modelo
from app.models.empresa import obtener_empresa
from app.models.valvula_seg import obtener_valvula_seg
from app.models.configuracion import Configuracion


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
  td.yes { background: #d0ffd0; font-weight: bold; }
  td.no  { color: #aaa; }
  .center { text-align: center; }
  .calc   { background: #ffffd0; }
</style>
"""


def imprimir_acta_calib_vsv(modelo_id: int, parent=None) -> None:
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
        "Guardar Acta de Calibración",
        f"Calib_VSV_{modelo.nombre.replace(' ', '_')}.pdf",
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
        f"Acta de Calibración guardada en:\n{path}",
    )


# ── Helpers ───────────────────────────────────────────────────────────────────

def _row(lbl: str, val: str, cls: str = "") -> str:
    td_cls = f" class='{cls}'" if cls else ""
    return f"<tr><td class='lbl'>{lbl}</td><td{td_cls}>{val or '—'}</td></tr>"


def _bool_row(lbl: str, val: bool) -> str:
    if val:
        return f"<tr><td class='lbl'>{lbl}</td><td class='yes'>SÍ</td></tr>"
    return f"<tr><td class='lbl'>{lbl}</td><td class='no'>No</td></tr>"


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

    sections: list[str] = []

    # ── Header ────────────────────────────────────────────────────────────────
    if firma_header:
        sections.append(f"<p class='center'>{firma_header}</p><hr>")

    acta_ref = f" — Acta Nº {vsv.nro_acta}" if vsv.nro_acta else ""
    sections.append(f"""
    <h1>ACTA DE CALIBRACIÓN DE VÁLVULA DE SEGURIDAD{acta_ref}</h1>
    <p class='center'>Recipiente a Presión Sin Fuego</p>
    <p class='center'><b>Fecha de emisión:</b> {hoy}</p>
    """)

    # ── 1. Datos del recipiente ───────────────────────────────────────────────
    sections.append("<h2>1. Identificación del Recipiente Protegido</h2><table>")
    sections.append(_row("Nombre / Código", modelo.nombre))
    sections.append(_row("Empresa / Cliente", empresa_str))
    if getattr(modelo, "nro_serie", None):
        sections.append(_row("Nº de Serie", modelo.nro_serie))
    if getattr(modelo, "nro_inscripcion", None):
        sections.append(_row("Nº de Inscripción RPNF", modelo.nro_inscripcion))
    p_bar = modelo.presion_max
    sections.append(_row("Presión máxima de diseño (PMAD)",
                         f"{p_bar:.2f} bar  ({p_bar * 0.1:.3f} MPa)", "calc"))
    sections.append(_row("Fluido de servicio", modelo.fluido or "—"))
    if vsv.nro_acta_ver:
        sections.append(_row("Acta de Verificación de referencia", vsv.nro_acta_ver))
    sections.append("</table>")

    # ── 2. Identificación de la válvula ──────────────────────────────────────
    sections.append("<h2>2. Identificación de la Válvula de Seguridad</h2><table>")
    sections.append(_row("Cantidad", str(vsv.cantidad)))
    sections.append(_row("Marca", vsv.marca))
    sections.append(_row("Modelo", vsv.modelo_vsv))
    sections.append(_row("Nº de Serie", vsv.nro_serie))
    sections.append(_row("Orificio API 526", vsv.orificio))
    sections.append(_row("Fluido de servicio", vsv.fluido))
    sections.append("</table>")

    # ── 3. Datos de calibración ───────────────────────────────────────────────
    sections.append("<h2>3. Datos de Calibración</h2><table>")
    sections.append(_row("Fecha de calibración", vsv.fecha_calibracion))
    sections.append(_row("Próxima calibración", vsv.prox_calibracion))
    sections.append(_row("Nº Certificado de Calibración", vsv.nro_cert_calib))

    if vsv.presion_timbre:
        sections.append(_row("Presión de timbre calibrada",
                             f"{vsv.presion_timbre:.2f} bar g", "calc"))
    else:
        sections.append(_row("Presión de apertura (set point)",
                             f"{vsv.presion_apertura:.2f} bar g" if vsv.presion_apertura else "—",
                             "calc"))

    sections.append(_row("Fluido de prueba", vsv.fluido_cal))
    sections.append(_row("Norma empleada", vsv.norma_cal))
    sections.append(_row("Manómetro utilizado (ID / patrón)", vsv.manometro))
    sections.append(_row("Rango del manómetro", vsv.rango_mano))
    sections.append(_row("Taller / Laboratorio", vsv.taller))
    sections.append("</table>")

    # ── 4. Reparaciones / servicio ────────────────────────────────────────────
    any_repair = any([vsv.limpieza, vsv.reem_obturador, vsv.reem_resorte,
                      vsv.mec_asiento, vsv.mec_obturador, vsv.otras_rep])
    sections.append("<h2>4. Reparaciones y Servicio Realizados</h2><table>")
    if any_repair:
        sections.append(_bool_row("Limpieza", vsv.limpieza))
        sections.append(_bool_row("Reemplazo del obturador", vsv.reem_obturador))
        sections.append(_bool_row("Reemplazo del resorte", vsv.reem_resorte))
        sections.append(_bool_row("Mecanizado del asiento", vsv.mec_asiento))
        sections.append(_bool_row("Mecanizado del obturador", vsv.mec_obturador))
        if vsv.otras_rep:
            sections.append(_row("Otras reparaciones", vsv.otras_rep))
    else:
        sections.append("<tr><td colspan='2'>Sin reparaciones registradas.</td></tr>")
    sections.append("</table>")

    # ── 5. Firma ──────────────────────────────────────────────────────────────
    prof_lines: list[str] = []
    if cfg.prof1_nombre:
        prof_lines.append(cfg.prof1_nombre)
        if cfg.prof1_matricula_cipba:
            prof_lines.append(f"Mat. CIPBA Nº {cfg.prof1_matricula_cipba}")
        if cfg.prof1_matricula_opds:
            prof_lines.append(f"Mat. OPDS Nº {cfg.prof1_matricula_opds}")
    prof_str = "<br>".join(prof_lines) if prof_lines else "Profesional habilitado"

    sections.append(f"""
    <div style='margin-top:40px;'>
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
    ASME PTC 25 — Pressure Relief Devices. API 527 — Seat Tightness of Pressure Relief Valves.
    ASME Boiler &amp; Pressure Vessel Code Section VIII Div. 1.
    </p>
    """)

    body = "\n".join(sections)
    return f"<html><head><meta charset='utf-8'>{_CSS}</head><body>{body}</body></html>"
