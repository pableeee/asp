"""
Genera el Acta de Prueba Hidrostática o Neumática en PDF.
Usar tipo='H' para hidrostática, tipo='N' para neumática.
"""
from __future__ import annotations

from datetime import date

from app.models.modelo import obtener_modelo
from app.models.empresa import obtener_empresa
from app.models.prueba_h import listar_pruebas_h
from app.models.prueba_n import listar_pruebas_n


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
  .aprobado  { color: #006600; font-weight: bold; }
  .rechazado { color: #cc0000; font-weight: bold; }
  .observ    { color: #cc6600; font-weight: bold; }
</style>
"""


def imprimir_acta_prueba(modelo_id: int, tipo: str = "H", parent=None) -> None:
    """
    tipo='H' → hydrostatic; tipo='N' → pneumatic.
    """
    from PySide6.QtGui import QTextDocument, QPageSize
    from PySide6.QtPrintSupport import QPrinter
    from PySide6.QtWidgets import QFileDialog, QMessageBox
    modelo = obtener_modelo(modelo_id)
    if modelo is None:
        QMessageBox.critical(parent, "Error", "Modelo no encontrado.")
        return

    tipo = tipo.upper()
    if tipo == "H":
        pruebas = listar_pruebas_h(modelo_id)
        tipo_nombre = "Hidrostática"
        tipo_short = "Hidr"
    else:
        pruebas = listar_pruebas_n(modelo_id)
        tipo_nombre = "Neumática"
        tipo_short = "Neum"

    if not pruebas:
        QMessageBox.warning(
            parent, "Sin datos",
            f"No hay pruebas {tipo_nombre.lower()}s registradas para este recipiente."
        )
        return

    path, _ = QFileDialog.getSaveFileName(
        parent,
        f"Guardar Acta de Prueba {tipo_nombre}",
        f"Acta_Prueba_{tipo_short}_{modelo.nombre.replace(' ', '_')}.pdf",
        "PDF (*.pdf)",
    )
    if not path:
        return

    html = _generar_html(modelo, pruebas, tipo, tipo_nombre)

    doc = QTextDocument()
    doc.setHtml(html)

    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(path)
    printer.setPageSize(QPageSize(QPageSize.A4))

    doc.print_(printer)

    QMessageBox.information(
        parent, "PDF generado",
        f"Acta de Prueba {tipo_nombre} guardada en:\n{path}",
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


def _generar_html(modelo, pruebas, tipo: str, tipo_nombre: str) -> str:
    hoy = date.today().strftime("%d/%m/%Y")
    p_bar = modelo.presion_max

    sections: list[str] = []

    # Header
    sections.append(f"""
    <h1>ACTA DE PRUEBA {tipo_nombre.upper()}</h1>
    <p class='center'>Recipiente a Presión — ASME VIII Div. 1</p>
    <p class='center'><b>Fecha de emisión:</b> {hoy}</p>
    """)

    # Company
    empresa_str = "—"
    empresa_id = getattr(modelo, "empresa_id", None)
    if empresa_id:
        emp = obtener_empresa(empresa_id)
        if emp:
            parts = [emp.nombre]
            if emp.ciudad:
                parts.append(emp.ciudad)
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
    sections.append(_row("Fluido de Proceso", modelo.fluido or "—"))
    sections.append(_row("Fabricante", modelo.fabricante or "—"))
    sections.append(_row("Presión Máxima de Diseño", f"{p_bar:.2f} bar", "calc"))
    sections.append(_row("Código de Diseño", modelo.codigo or "—"))
    sections.append("</table>")

    # Test records
    sections.append(f"<h2>2. Registros de Prueba {tipo_nombre}</h2>")
    if tipo == "H":
        sections.append("""
        <table>
          <tr>
            <th>Fecha</th><th>P Prueba (bar)</th><th>Duración (min)</th>
            <th>Fluido</th><th>T fluido (°C)</th><th>Resultado</th>
          </tr>
        """)
        for ph in pruebas:
            cls = _resultado_cls(ph.resultado)
            sections.append(
                f"<tr>"
                f"<td>{ph.fecha}</td>"
                f"<td style='text-align:right'>{ph.presion_prueba:.2f}</td>"
                f"<td style='text-align:right'>{ph.duracion}</td>"
                f"<td>{ph.fluido or '—'}</td>"
                f"<td style='text-align:right'>{ph.temp_fluido:.1f}</td>"
                f"<td class='{cls}'>{ph.resultado}</td>"
                f"</tr>"
            )
            if ph.observaciones:
                sections.append(
                    f"<tr><td colspan='6' style='color:#555; font-style:italic;'>"
                    f"Obs.: {ph.observaciones}</td></tr>"
                )
    else:
        sections.append("""
        <table>
          <tr>
            <th>Fecha</th><th>P Prueba (bar)</th><th>Duración (min)</th><th>Resultado</th>
          </tr>
        """)
        for pn in pruebas:
            cls = _resultado_cls(pn.resultado)
            sections.append(
                f"<tr>"
                f"<td>{pn.fecha}</td>"
                f"<td style='text-align:right'>{pn.presion_prueba:.2f}</td>"
                f"<td style='text-align:right'>{pn.duracion}</td>"
                f"<td class='{cls}'>{pn.resultado}</td>"
                f"</tr>"
            )
            if pn.observaciones:
                sections.append(
                    f"<tr><td colspan='4' style='color:#555; font-style:italic;'>"
                    f"Obs.: {pn.observaciones}</td></tr>"
                )
    sections.append("</table>")

    # ASME note
    p_prueba_asme = round(1.3 * p_bar, 2)
    sections.append("<h2>3. Referencia Normativa</h2>")
    if tipo == "H":
        sections.append(
            f"<p>Presión de prueba hidrostática mínima según ASME UG-99: "
            f"<b>1.3 × P_diseño = 1.3 × {p_bar:.2f} = {p_prueba_asme:.2f} bar</b></p>"
        )
    else:
        sections.append(
            f"<p>Presión de prueba neumática mínima según ASME UG-100: "
            f"<b>1.1 × P_diseño = {round(1.1 * p_bar, 2):.2f} bar</b> "
            f"(nota: valor de referencia; se registra la presión real aplicada).</p>"
        )

    # Footer
    sections.append("""
    <br><hr>
    <p style='font-size:7pt; color:#888;'>
    Acta de Prueba generada automáticamente. Documento sujeto a verificación
    por profesional habilitado. ASME Boiler &amp; Pressure Vessel Code Section VIII Div. 1.
    </p>
    """)

    body = "\n".join(sections)
    return f"<html><head><meta charset='utf-8'>{_CSS}</head><body>{body}</body></html>"
