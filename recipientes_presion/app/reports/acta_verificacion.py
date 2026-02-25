"""Genera el Acta de Verificación (certificado final de aptitud) en PDF."""
from __future__ import annotations

from datetime import date

from app.models.modelo import obtener_modelo
from app.models.empresa import obtener_empresa
from app.models.acta_ver import listar_actas_ver, ActaVer
from app.models.valvula_seg import obtener_valvula_seg
from app.models.inspeccion import listar_inspecciones
from app.models.prueba_h import listar_pruebas_h
from app.models.prueba_n import listar_pruebas_n
from app.models.medicion_esp import listar_mediciones_esp
from app.models.medicion_dur import listar_mediciones_dur


_CSS = """
<style>
  body { font-family: Arial, sans-serif; font-size: 9pt; margin: 0; }
  h1   { text-align: center; color: #003366; font-size: 14pt; margin-bottom: 2px; }
  h2   { color: #003366; font-size: 10pt; border-bottom: 1px solid #003366;
         margin-top: 14px; margin-bottom: 4px; }
  p    { margin: 3px 0; }
  table { border-collapse: collapse; width: 100%; margin-bottom: 8px; }
  th   { background: #003366; color: #fff; padding: 3px 8px; text-align: left;
         font-size: 8pt; }
  td   { padding: 2px 8px; border: 1px solid #ccc; font-size: 8pt; }
  td.lbl { font-weight: bold; background: #f0f4ff; width: 38%; }
  .apto   { color: #006600; font-weight: bold; font-size: 12pt; }
  .noap   { color: #cc0000; font-weight: bold; font-size: 12pt; }
  .observ { color: #cc6600; font-weight: bold; font-size: 12pt; }
  .aprobado  { color: #006600; }
  .rechazado { color: #cc0000; }
  .obs       { color: #cc6600; }
  .center { text-align: center; }
  .sig_box { border: 1px solid #888; width: 240px; height: 60px; display: inline-block;
             margin-top: 8px; }
</style>
"""


def imprimir_acta_verificacion(modelo_id: int, parent=None) -> None:
    from PySide6.QtGui import QTextDocument, QPageSize
    from PySide6.QtPrintSupport import QPrinter
    from PySide6.QtWidgets import QFileDialog, QMessageBox
    modelo = obtener_modelo(modelo_id)
    if modelo is None:
        QMessageBox.critical(parent, "Error", "Modelo no encontrado.")
        return

    actas = listar_actas_ver(modelo_id)
    if not actas:
        QMessageBox.warning(
            parent, "Sin datos",
            "No hay actas de verificación registradas para este recipiente.\n"
            "Cree una nueva desde Inspección → Actas de Verificación."
        )
        return

    path, _ = QFileDialog.getSaveFileName(
        parent,
        "Guardar Acta de Verificación",
        f"Acta_Ver_{modelo.nombre.replace(' ', '_')}.pdf",
        "PDF (*.pdf)",
    )
    if not path:
        return

    html = _generar_html(modelo, actas)
    doc = QTextDocument()
    doc.setHtml(html)
    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(path)
    printer.setPageSize(QPageSize(QPageSize.A4))
    doc.print_(printer)

    QMessageBox.information(
        parent, "PDF generado",
        f"Acta de Verificación guardada en:\n{path}",
    )


def _resultado_cls(r: str) -> str:
    r = r.lower()
    if "no apto" in r:
        return "noap"
    if "apto" in r:
        return "apto"
    return "observ"


def _row(lbl, val):
    return f"<tr><td class='lbl'>{lbl}</td><td>{val}</td></tr>"


def _generar_html(modelo, actas: list[ActaVer]) -> str:
    hoy = date.today().strftime("%d/%m/%Y")
    # Use the most recent acta for the main certificate
    acta = actas[0]

    empresa_str = "—"
    empresa_ciudad = ""
    empresa_id = getattr(modelo, "empresa_id", None)
    if empresa_id:
        emp = obtener_empresa(empresa_id)
        if emp:
            parts = [emp.nombre]
            if emp.direccion:
                parts.append(emp.direccion)
            if emp.ciudad:
                empresa_ciudad = emp.ciudad
                parts.append(emp.ciudad)
            if emp.provincia:
                parts.append(emp.provincia)
            if emp.cuit:
                parts.append(f"CUIT: {emp.cuit}")
            empresa_str = "<br>".join(parts)

    sections: list[str] = []

    # Title
    cls = _resultado_cls(acta.resultado)
    sections.append(f"""
    <h1>ACTA DE VERIFICACIÓN</h1>
    <p class='center'>Recipiente a Presión Sin Fuego — {modelo.codigo or 'ASME VIII Div.1'}</p>
    <p class='center'><b>Marco:</b> {acta.marco}</p>
    <p class='center'><b>Fecha:</b> {acta.fecha} &nbsp;&nbsp; <b>Nº Acta:</b> {acta.nro_acta or '—'}</p>
    <p class='center'><span class='{cls}'>{acta.resultado}</span></p>
    """)

    # Vessel data
    sections.append("<h2>1. Identificación del Recipiente</h2><table>")
    sections.append(_row("Nombre / Código", modelo.nombre))
    sections.append(_row("Empresa / Propietario", empresa_str))
    if empresa_ciudad:
        sections.append(_row("Ciudad / Localidad", empresa_ciudad))
    if getattr(modelo, "nro_serie", None):
        sections.append(_row("Nº de Serie", modelo.nro_serie))
    if getattr(modelo, "nro_inscripcion", None):
        sections.append(_row("Nº de Inscripción RSPA", modelo.nro_inscripcion))
    if getattr(modelo, "anio_fabricacion", None):
        sections.append(_row("Año de Fabricación", str(modelo.anio_fabricacion)))
    sections.append(_row("Fabricante", modelo.fabricante or "—"))
    sections.append(_row("Fluido de Proceso", modelo.fluido or "—"))
    sections.append(_row("Presión Máxima de Diseño", f"{modelo.presion_max:.2f} bar  ({modelo.presion_max * 0.1:.3f} MPa)"))
    sections.append(_row("Temperatura Máxima de Diseño", f"{modelo.temp_max} °C"))
    sections.append(_row("Configuración", f"{modelo.configuracion or '—'} — {modelo.disposicion or '—'}"))
    if modelo.capacidad_nom:
        sections.append(_row("Capacidad Nominal", f"{modelo.capacidad_nom:.1f} L"))
    sections.append("</table>")

    # Summary of checks performed
    sections.append("<h2>2. Verificaciones Realizadas</h2>")
    sections.append("<table><tr><th>Tipo de Verificación</th><th>Referencia</th><th>Estado</th></tr>")

    def _check_row(label, ref, records):
        if records:
            last = records[0]
            estado = getattr(last, "resultado", "—")
            ec = "aprobado" if "apro" in estado.lower() or "apto" in estado.lower() else \
                 "rechazado" if "rechazo" in estado.lower() or "no apto" in estado.lower() else "obs"
            ref_txt = ref or getattr(last, "nro_acta", "") or getattr(last, "fecha", "—")
        else:
            estado = "Sin registro"
            ec = "obs"
            ref_txt = ref or "—"
        return f"<tr><td>{label}</td><td>{ref_txt}</td><td class='{ec}'>{estado}</td></tr>"

    inspecciones = listar_inspecciones(modelo_id)
    pruebas_h = listar_pruebas_h(modelo_id)
    pruebas_n = listar_pruebas_n(modelo_id)
    med_esp = listar_mediciones_esp(modelo_id)
    med_dur = listar_mediciones_dur(modelo_id)
    vsv = obtener_valvula_seg(modelo_id)

    sections.append(_check_row("Inspección Visual", acta.ref_inspeccion, inspecciones))
    sections.append(_check_row("Prueba Hidrostática", acta.ref_prueba_h, pruebas_h))
    if pruebas_n:
        sections.append(_check_row("Prueba Neumática", acta.ref_prueba_n, pruebas_n))
    sections.append(_check_row("Medición de Espesores", acta.ref_espesores, med_esp))
    if med_dur:
        sections.append(_check_row("Medición de Dureza", acta.ref_dureza, med_dur))

    # Safety valve row
    if vsv and vsv.marca:
        vsv_ref = acta.ref_valvula or vsv.nro_cert_calib or vsv.fecha_calibracion or "—"
        vsv_estado = "Calibrada" if vsv.fecha_calibracion else "Sin datos"
        sections.append(
            f"<tr><td>Válvula de Seguridad</td><td>{vsv_ref}</td><td class='aprobado'>{vsv_estado}</td></tr>"
        )

    sections.append("</table>")

    # References
    if any([acta.ref_inspeccion, acta.ref_prueba_h, acta.ref_prueba_n,
            acta.ref_espesores, acta.ref_dureza, acta.ref_valvula]):
        sections.append("<h2>3. Referencias</h2><table>")
        refs = [
            ("Acta de Inspección",              acta.ref_inspeccion),
            ("Acta Prueba Hidrostática",         acta.ref_prueba_h),
            ("Acta Prueba Neumática",            acta.ref_prueba_n),
            ("Acta Medición de Espesores",       acta.ref_espesores),
            ("Acta Medición de Dureza",          acta.ref_dureza),
            ("Cert. Calibración Válv. Seguridad", acta.ref_valvula),
        ]
        for lbl, ref in refs:
            if ref:
                sections.append(_row(lbl, ref))
        sections.append("</table>")

    # Observations
    if acta.observaciones:
        sections.append("<h2>Observaciones</h2>")
        sections.append(f"<p>{acta.observaciones}</p>")

    # Conclusion & signature
    sections.append("<h2>4. Conclusión y Firma</h2>")
    sections.append(
        f"<p>El suscripto, <b>{acta.inspector or '___________________________'}</b>, "
        f"Nº Matrícula: <b>{acta.nro_matricula or '___________'}</b>, "
        f"certifica que el recipiente a presión identificado precedentemente "
        f"ha sido verificado de acuerdo con el marco normativo <b>{acta.marco}</b> "
        f"y el código <b>{modelo.codigo or 'ASME VIII Div.1'}</b>, "
        f"con resultado: <span class='{cls}'><b>{acta.resultado}</b></span>.</p>"
    )
    sections.append(f"""
    <br>
    <table style='border:none; width:100%;'>
      <tr>
        <td style='border:none; width:50%; vertical-align:bottom;'>
          <p style='margin-top:40px;'>_______________________________</p>
          <p><b>{acta.inspector or 'Firma del Profesional'}</b></p>
          <p>Mat. {acta.nro_matricula or '___________'}</p>
        </td>
        <td style='border:none; width:50%; text-align:right; vertical-align:bottom;'>
          <p>Lugar y fecha:</p>
          <p style='margin-top:30px;'>_______________________________</p>
        </td>
      </tr>
    </table>
    """)

    # If there are older actas, list them briefly
    if len(actas) > 1:
        sections.append("<h2>Historial de Actas Anteriores</h2>")
        sections.append("<table><tr><th>Fecha</th><th>Nº Acta</th><th>Marco</th><th>Resultado</th></tr>")
        for a in actas[1:]:
            c = _resultado_cls(a.resultado)
            sections.append(
                f"<tr><td>{a.fecha}</td><td>{a.nro_acta or '—'}</td>"
                f"<td>{a.marco}</td><td class='{c}'>{a.resultado}</td></tr>"
            )
        sections.append("</table>")

    sections.append("""
    <br><hr>
    <p style='font-size:7pt; color:#888;'>
    Acta de Verificación generada automáticamente. Documento sujeto a validación
    por profesional habilitado. ASME Boiler &amp; Pressure Vessel Code Section VIII Div. 1
    / Reglamento de la SRT.
    </p>
    """)

    body = "\n".join(sections)
    return f"<html><head><meta charset='utf-8'>{_CSS}</head><body>{body}</body></html>"
