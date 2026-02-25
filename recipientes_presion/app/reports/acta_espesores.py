"""Genera el Acta de Medición de Espesores en PDF."""
from __future__ import annotations

from datetime import date

from app.models.modelo import obtener_modelo
from app.models.empresa import obtener_empresa
from app.models.medicion_esp import listar_mediciones_esp, MedicionEsp, _E_COLS, _C_COLS
from app.models.placa import obtener_placa


_CSS = """
<style>
  body { font-family: Arial, sans-serif; font-size: 9pt; margin: 0; }
  h1   { text-align: center; color: #003366; font-size: 13pt; margin-bottom: 2px; }
  h2   { color: #003366; font-size: 10pt; border-bottom: 1px solid #003366;
         margin-top: 12px; margin-bottom: 4px; }
  p    { margin: 2px 0; }
  table { border-collapse: collapse; width: 100%; margin-bottom: 8px; }
  th   { background: #003366; color: #fff; padding: 3px 6px; text-align: center;
         font-size: 8pt; }
  td   { padding: 2px 5px; border: 1px solid #ccc; font-size: 8pt; text-align: center; }
  td.lbl { text-align: left; font-weight: bold; background: #f0f4ff; }
  .stat { background: #ffffd0; font-weight: bold; }
  .min  { background: #ffe0e0; font-weight: bold; }
  .aprobado  { color: #006600; font-weight: bold; }
  .rechazado { color: #cc0000; font-weight: bold; }
  .observ    { color: #cc6600; font-weight: bold; }
  .center { text-align: center; }
  .head { font-weight: bold; }
</style>
"""


def imprimir_acta_espesores(modelo_id: int, parent=None) -> None:
    from PySide6.QtGui import QTextDocument, QPageSize
    from PySide6.QtPrintSupport import QPrinter
    from PySide6.QtWidgets import QFileDialog, QMessageBox
    modelo = obtener_modelo(modelo_id)
    if modelo is None:
        QMessageBox.critical(parent, "Error", "Modelo no encontrado.")
        return

    mediciones = listar_mediciones_esp(modelo_id)
    if not mediciones:
        QMessageBox.warning(
            parent, "Sin datos",
            "No hay mediciones de espesor registradas para este recipiente."
        )
        return

    path, _ = QFileDialog.getSaveFileName(
        parent,
        "Guardar Acta de Medición de Espesores",
        f"Acta_Esp_{modelo.nombre.replace(' ', '_')}.pdf",
        "PDF (*.pdf)",
    )
    if not path:
        return

    html = _generar_html(modelo, mediciones, modelo_id=modelo_id)
    doc = QTextDocument()
    doc.setHtml(html)
    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(path)
    printer.setPageSize(QPageSize(QPageSize.A4))
    doc.print_(printer)

    QMessageBox.information(
        parent, "PDF generado",
        f"Acta de Medición de Espesores guardada en:\n{path}",
    )


def _resultado_cls(r: str) -> str:
    r = r.lower()
    if "aprobado" in r:
        return "aprobado"
    if "rechazado" in r:
        return "rechazado"
    return "observ"


def _fmt(v: float | None) -> str:
    return f"{v:.2f}" if v is not None else "—"


def _reading_table(med: MedicionEsp, label: str, cols: list[str], n_zones: int, n_points: int) -> str:
    """Render one measurement grid as an HTML table."""
    rows: list[str] = []
    # Header row with point numbers
    header_cells = "".join(f"<th>P{p+1}</th>" for p in range(n_points))
    rows.append(f"<tr><th>{label}</th>{header_cells}<th>Mín</th><th>Prom</th></tr>")

    for z in range(n_zones):
        zone_cols = cols[z * n_points: (z + 1) * n_points]
        vals = [getattr(med, c) for c in zone_cols]
        numeric = [v for v in vals if v is not None]
        mn = min(numeric) if numeric else None
        av = sum(numeric) / len(numeric) if numeric else None

        cells = ""
        for v in vals:
            if v is None:
                cells += "<td>—</td>"
            elif mn is not None and v == mn:
                cells += f"<td class='min'>{v:.2f}</td>"
            else:
                cells += f"<td>{v:.2f}</td>"

        rows.append(
            f"<tr>"
            f"<td class='lbl'>Zona {z+1}</td>"
            f"{cells}"
            f"<td class='stat'>{_fmt(mn)}</td>"
            f"<td class='stat'>{_fmt(av)}</td>"
            f"</tr>"
        )
    return "<table>" + "".join(rows) + "</table>"


def _generar_html(modelo, mediciones: list[MedicionEsp], modelo_id: int = None) -> str:
    hoy = date.today().strftime("%d/%m/%Y")
    sections: list[str] = []

    sections.append(f"""
    <h1>ACTA DE MEDICIÓN DE ESPESORES</h1>
    <p class='center'>Recipiente a Presión — Medición Ultrasónica de Espesores</p>
    <p class='center'><b>Fecha de emisión:</b> {hoy}</p>
    """)

    # Vessel data
    empresa_str = "—"
    empresa_id = getattr(modelo, "empresa_id", None)
    if empresa_id:
        emp = obtener_empresa(empresa_id)
        if emp:
            parts = [emp.nombre]
            if emp.ciudad:
                parts.append(emp.ciudad)
            empresa_str = " — ".join(parts)

    sections.append("<h2>1. Datos del Recipiente</h2><table>")
    def row(lbl, val):
        return f"<tr><td class='lbl' style='text-align:left'>{lbl}</td><td style='text-align:left'>{val}</td></tr>"
    sections.append(row("Nombre / Código", modelo.nombre))
    sections.append(row("Empresa / Cliente", empresa_str))
    if getattr(modelo, "nro_serie", None):
        sections.append(row("Nº de Serie", modelo.nro_serie))
    if getattr(modelo, "nro_inscripcion", None):
        sections.append(row("Nº de Inscripción", modelo.nro_inscripcion))
    sections.append(row("Presión de Diseño", f"{modelo.presion_max:.2f} bar"))
    sections.append(row("Código de Diseño", modelo.codigo or "—"))
    if modelo_id is not None:
        placa = obtener_placa(modelo_id)
        if placa and placa.d:
            sections.append(row(
                "Placa Tubular — Esp. Calc. / Nom.",
                f"{placa.espesor_calc:.3f} mm / {placa.espesor_nom:.2f} mm"
            ))
    sections.append("</table>")

    # Each measurement session
    sections.append("<h2>2. Registros de Medición</h2>")

    for i, med in enumerate(mediciones, 1):
        cls = _resultado_cls(med.resultado)
        sections.append(f"<h3>Sesión {i} — {med.fecha}</h3>")

        sections.append("<table>")
        sections.append(row("Inspector", med.inspector or "—"))
        sections.append(row("Equipo / Instrumento", med.equipo_med or "—"))
        sections.append(row("Nº Acta", med.nro_acta or "—"))
        sections.append(f"<tr><td class='lbl' style='text-align:left'>Resultado</td>"
                        f"<td class='{cls}' style='text-align:left'>{med.resultado}</td></tr>")
        if med.observaciones:
            sections.append(row("Observaciones", med.observaciones))
        sections.append("</table>")

        # Shell grid
        e_vals = [getattr(med, c) for c in _E_COLS if getattr(med, c) is not None]
        if e_vals:
            sections.append(_reading_table(med, "E (env)", _E_COLS, 4, 4))

        # Head grid
        c_vals = [getattr(med, c) for c in _C_COLS if getattr(med, c) is not None]
        if c_vals:
            sections.append(_reading_table(med, "C (cab)", _C_COLS, 2, 6))

    # Summary
    ultima = mediciones[0]
    cls = _resultado_cls(ultima.resultado)
    sections.append("<h2>3. Conclusión</h2>")
    sections.append(
        f"<p>Última medición realizada el <b>{ultima.fecha}</b> "
        f"por <b>{ultima.inspector or '—'}</b>: "
        f"<span class='{cls}'>{ultima.resultado}</span>.</p>"
    )
    min_env = ultima.min_env()
    min_cab = ultima.min_cab()
    if min_env is not None:
        sections.append(f"<p>Espesor mínimo medido en envolvente: <b>{min_env:.2f} mm</b></p>")
    if min_cab is not None:
        sections.append(f"<p>Espesor mínimo medido en cabezas: <b>{min_cab:.2f} mm</b></p>")

    sections.append("""
    <br><hr>
    <p style='font-size:7pt; color:#888;'>
    Acta de Medición de Espesores generada automáticamente. Documento sujeto a verificación
    por profesional habilitado. ASME Boiler &amp; Pressure Vessel Code Section VIII Div. 1.
    </p>
    """)

    body = "\n".join(sections)
    return f"<html><head><meta charset='utf-8'>{_CSS}</head><body>{body}</body></html>"
