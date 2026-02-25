"""
Genera el Acta de Inspección en PDF usando QTextDocument → QPrinter.
"""
from __future__ import annotations

from datetime import date

from app.models.modelo import obtener_modelo
from app.models.empresa import obtener_empresa
from app.models.inspeccion import listar_inspecciones


_CSS = """
<style>
  body { font-family: Arial, sans-serif; font-size: 9pt; margin: 0; }
  h1   { text-align: center; color: #003366; font-size: 13pt; margin-bottom: 2px; }
  h2   { color: #003366; font-size: 10pt; border-bottom: 1px solid #003366;
         margin-top: 12px; margin-bottom: 4px; }
  p    { margin: 2px 0; }
  table { border-collapse: collapse; width: 100%; margin-bottom: 6px; }
  th   { background: #003366; color: #fff; padding: 3px 6px; text-align: left;
         font-size: 8pt; }
  td   { padding: 2px 6px; border: 1px solid #ccc; font-size: 8pt; }
  .res  { background: #d0ffd0; font-weight: bold; }
  .calc { background: #ffffd0; }
  .head { font-weight: bold; }
  .center { text-align: center; }
  .aprobado   { color: #006600; font-weight: bold; }
  .rechazado  { color: #cc0000; font-weight: bold; }
  .observ     { color: #cc6600; font-weight: bold; }
</style>
"""


def imprimir_acta_inspeccion(modelo_id: int, parent=None) -> None:
    from PySide6.QtGui import QTextDocument, QPageSize
    from PySide6.QtPrintSupport import QPrinter
    from PySide6.QtWidgets import QFileDialog, QMessageBox
    modelo = obtener_modelo(modelo_id)
    if modelo is None:
        QMessageBox.critical(parent, "Error", "Modelo no encontrado.")
        return

    inspecciones = listar_inspecciones(modelo_id)
    if not inspecciones:
        QMessageBox.warning(
            parent, "Sin datos",
            "No hay inspecciones registradas para este recipiente."
        )
        return

    path, _ = QFileDialog.getSaveFileName(
        parent,
        "Guardar Acta de Inspección",
        f"Acta_Insp_{modelo.nombre.replace(' ', '_')}.pdf",
        "PDF (*.pdf)",
    )
    if not path:
        return

    html = _generar_html(modelo, inspecciones)

    doc = QTextDocument()
    doc.setHtml(html)

    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(path)
    printer.setPageSize(QPageSize(QPageSize.A4))

    doc.print_(printer)

    QMessageBox.information(
        parent, "PDF generado",
        f"Acta de Inspección guardada en:\n{path}",
    )


def _row(label: str, value: str, cls: str = "") -> str:
    td = f' class="{cls}"' if cls else ""
    return f"<tr><td class='head'>{label}</td><td{td}>{value}</td></tr>"


def _resultado_cls(resultado: str) -> str:
    r = resultado.lower()
    if "aprobado" in r:
        return "aprobado"
    if "rechazado" in r:
        return "rechazado"
    return "observ"


def _generar_html(modelo, inspecciones) -> str:
    hoy = date.today().strftime("%d/%m/%Y")
    p_bar = modelo.presion_max
    p_mpa = p_bar * 0.1

    sections: list[str] = []

    # Header
    sections.append(f"""
    <h1>ACTA DE INSPECCIÓN</h1>
    <p class='center'>Recipiente a Presión — ASME VIII Div. 1</p>
    <p class='center'><b>Fecha de emisión:</b> {hoy}</p>
    """)

    # Company header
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
            empresa_str = " — ".join(parts)

    # Vessel data
    sections.append("<h2>1. Datos del Recipiente</h2>")
    sections.append("<table>")
    sections.append(_row("Nombre / Código", modelo.nombre))
    sections.append(_row("Empresa / Cliente", empresa_str))
    if getattr(modelo, "nro_serie", None):
        sections.append(_row("Nº de Serie", modelo.nro_serie))
    if getattr(modelo, "nro_inscripcion", None):
        sections.append(_row("Nº de Inscripción", modelo.nro_inscripcion))
    if getattr(modelo, "anio_fabricacion", None):
        sections.append(_row("Año de Fabricación", str(modelo.anio_fabricacion)))
    sections.append(_row("Fluido", modelo.fluido or "—"))
    sections.append(_row("Fabricante", modelo.fabricante or "—"))
    sections.append(_row("Presión Máxima de Diseño", f"{p_bar:.2f} bar  ({p_mpa:.3f} MPa)", "calc"))
    sections.append(_row("Temperatura Máxima de Diseño", f"{modelo.temp_max} °C", "calc"))
    sections.append(_row("Código de Diseño", modelo.codigo or "—"))
    if modelo.capacidad_nom:
        sections.append(_row("Capacidad Nominal", f"{modelo.capacidad_nom:.1f} L"))
    sections.append("</table>")

    # Inspection records
    sections.append("<h2>2. Registros de Inspección</h2>")
    sections.append("""
    <table>
      <tr>
        <th>Fecha</th><th>Tipo</th><th>Inspector</th>
        <th>Resultado</th><th>Vencimiento</th><th>Nº Acta</th>
      </tr>
    """)
    for ins in inspecciones:
        cls = _resultado_cls(ins.resultado)
        sections.append(
            f"<tr>"
            f"<td>{ins.fecha}</td>"
            f"<td>{ins.tipo}</td>"
            f"<td>{ins.inspector or '—'}</td>"
            f"<td class='{cls}'>{ins.resultado}</td>"
            f"<td>{ins.fecha_vencimiento or '—'}</td>"
            f"<td>{ins.nro_acta or '—'}</td>"
            f"</tr>"
        )
        if ins.observaciones:
            sections.append(
                f"<tr><td colspan='6' style='color:#555; font-style:italic;'>"
                f"Obs.: {ins.observaciones}</td></tr>"
            )
    sections.append("</table>")

    # Last inspection summary
    ultima = inspecciones[0]  # ordered by fecha DESC
    cls = _resultado_cls(ultima.resultado)
    sections.append("<h2>3. Conclusión</h2>")
    sections.append(
        f"<p>Última inspección realizada el <b>{ultima.fecha}</b> "
        f"(tipo: <b>{ultima.tipo}</b>): "
        f"<span class='{cls}'>{ultima.resultado}</span>.</p>"
    )
    if ultima.fecha_vencimiento:
        sections.append(
            f"<p>Próxima inspección antes del: <b>{ultima.fecha_vencimiento}</b></p>"
        )

    # Footer
    sections.append("""
    <br><hr>
    <p style='font-size:7pt; color:#888;'>
    Acta de Inspección generada automáticamente. Documento sujeto a verificación
    por profesional habilitado. ASME Boiler &amp; Pressure Vessel Code Section VIII Div. 1.
    </p>
    """)

    body = "\n".join(sections)
    return f"<html><head><meta charset='utf-8'>{_CSS}</head><body>{body}</body></html>"
