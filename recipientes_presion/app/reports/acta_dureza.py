"""Genera el Acta de Medición de Dureza en PDF."""
from __future__ import annotations

from datetime import date

from app.models.modelo import obtener_modelo
from app.models.empresa import obtener_empresa
from app.models.medicion_dur import listar_mediciones_dur, MedicionDur, _E_COLS, _C_COLS


_CSS = """
<style>
  body { font-family: Arial, sans-serif; font-size: 9pt; margin: 0; }
  h1   { text-align: center; color: #003366; font-size: 13pt; margin-bottom: 2px; }
  h2   { color: #003366; font-size: 10pt; border-bottom: 1px solid #003366;
         margin-top: 12px; margin-bottom: 4px; }
  h3   { font-size: 9pt; margin: 6px 0 2px; }
  p    { margin: 2px 0; }
  table { border-collapse: collapse; width: 100%; margin-bottom: 8px; }
  th   { background: #003366; color: #fff; padding: 3px 6px; text-align: center;
         font-size: 8pt; }
  td   { padding: 2px 5px; border: 1px solid #ccc; font-size: 8pt; text-align: center; }
  td.lbl { text-align: left; font-weight: bold; background: #f0f4ff; }
  .stat { background: #ffffd0; font-weight: bold; }
  .max  { background: #ffe8d0; font-weight: bold; }
  .aprobado  { color: #006600; font-weight: bold; }
  .rechazado { color: #cc0000; font-weight: bold; }
  .observ    { color: #cc6600; font-weight: bold; }
  .center { text-align: center; }
</style>
"""


def imprimir_acta_dureza(modelo_id: int, parent=None) -> None:
    from PySide6.QtGui import QTextDocument, QPageSize
    from PySide6.QtPrintSupport import QPrinter
    from PySide6.QtWidgets import QFileDialog, QMessageBox
    modelo = obtener_modelo(modelo_id)
    if modelo is None:
        QMessageBox.critical(parent, "Error", "Modelo no encontrado.")
        return

    mediciones = listar_mediciones_dur(modelo_id)
    if not mediciones:
        QMessageBox.warning(
            parent, "Sin datos",
            "No hay mediciones de dureza registradas para este recipiente."
        )
        return

    path, _ = QFileDialog.getSaveFileName(
        parent,
        "Guardar Acta de Medición de Dureza",
        f"Acta_Dur_{modelo.nombre.replace(' ', '_')}.pdf",
        "PDF (*.pdf)",
    )
    if not path:
        return

    html = _generar_html(modelo, mediciones)
    doc = QTextDocument()
    doc.setHtml(html)
    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(path)
    printer.setPageSize(QPageSize(QPageSize.A4))
    doc.print_(printer)

    QMessageBox.information(
        parent, "PDF generado",
        f"Acta de Medición de Dureza guardada en:\n{path}",
    )


def _resultado_cls(r: str) -> str:
    r = r.lower()
    if "aprobado" in r:
        return "aprobado"
    if "rechazado" in r:
        return "rechazado"
    return "observ"


def _fmt(v: float | None) -> str:
    return f"{v:.1f}" if v is not None else "—"


def _reading_table(med: MedicionDur, label: str, cols: list[str], n_zones: int, n_points: int, escala: str) -> str:
    rows: list[str] = []
    header_cells = "".join(f"<th>P{p+1}</th>" for p in range(n_points))
    rows.append(f"<tr><th>{label} [{escala}]</th>{header_cells}<th>Prom</th><th>Máx</th></tr>")
    for z in range(n_zones):
        zone_cols = cols[z * n_points: (z + 1) * n_points]
        vals = [getattr(med, c) for c in zone_cols]
        numeric = [v for v in vals if v is not None]
        mx = max(numeric) if numeric else None
        av = sum(numeric) / len(numeric) if numeric else None
        cells = ""
        for v in vals:
            if v is None:
                cells += "<td>—</td>"
            elif mx is not None and v == mx:
                cells += f"<td class='max'>{v:.1f}</td>"
            else:
                cells += f"<td>{v:.1f}</td>"
        rows.append(
            f"<tr><td class='lbl'>{label} Z{z+1}</td>{cells}"
            f"<td class='stat'>{_fmt(av)}</td>"
            f"<td class='stat'>{_fmt(mx)}</td></tr>"
        )
    return "<table>" + "".join(rows) + "</table>"


def _row(lbl, val):
    return f"<tr><td class='lbl' style='text-align:left'>{lbl}</td><td style='text-align:left'>{val}</td></tr>"


def _generar_html(modelo, mediciones: list[MedicionDur]) -> str:
    hoy = date.today().strftime("%d/%m/%Y")
    sections: list[str] = []

    sections.append(f"""
    <h1>ACTA DE MEDICIÓN DE DUREZA</h1>
    <p class='center'>Recipiente a Presión — Medición de Dureza</p>
    <p class='center'><b>Fecha de emisión:</b> {hoy}</p>
    """)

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
    sections.append(_row("Nombre / Código", modelo.nombre))
    sections.append(_row("Empresa / Cliente", empresa_str))
    if getattr(modelo, "nro_serie", None):
        sections.append(_row("Nº de Serie", modelo.nro_serie))
    if getattr(modelo, "nro_inscripcion", None):
        sections.append(_row("Nº de Inscripción", modelo.nro_inscripcion))
    sections.append(_row("Presión de Diseño", f"{modelo.presion_max:.2f} bar"))
    sections.append("</table>")

    sections.append("<h2>2. Registros de Medición</h2>")

    for i, med in enumerate(mediciones, 1):
        cls = _resultado_cls(med.resultado)
        escala = med.escala.split()[0] if med.escala else "HB"
        sections.append(f"<h3>Sesión {i} — {med.fecha}</h3>")
        sections.append("<table>")
        sections.append(_row("Inspector", med.inspector or "—"))
        sections.append(_row("Equipo / Instrumento", med.equipo_med or "—"))
        sections.append(_row("Escala de dureza", med.escala or "—"))
        sections.append(_row("Nº Acta", med.nro_acta or "—"))
        sections.append(
            f"<tr><td class='lbl' style='text-align:left'>Resultado</td>"
            f"<td class='{cls}' style='text-align:left'>{med.resultado}</td></tr>"
        )
        if med.observaciones:
            sections.append(_row("Observaciones", med.observaciones))
        sections.append("</table>")

        e_vals = [getattr(med, c) for c in _E_COLS if getattr(med, c) is not None]
        if e_vals:
            sections.append(_reading_table(med, "E", _E_COLS, 2, 4, escala))

        c_vals = [getattr(med, c) for c in _C_COLS if getattr(med, c) is not None]
        if c_vals:
            sections.append(_reading_table(med, "C", _C_COLS, 2, 4, escala))

    ultima = mediciones[0]
    cls = _resultado_cls(ultima.resultado)
    sections.append("<h2>3. Conclusión</h2>")
    sections.append(
        f"<p>Última medición realizada el <b>{ultima.fecha}</b> "
        f"(escala: <b>{ultima.escala}</b>): "
        f"<span class='{cls}'>{ultima.resultado}</span>.</p>"
    )
    avg_e = ultima.avg_env()
    avg_c = ultima.avg_cab()
    if avg_e is not None:
        sections.append(f"<p>Dureza promedio en envolvente: <b>{avg_e:.1f} {ultima.escala.split()[0]}</b></p>")
    if avg_c is not None:
        sections.append(f"<p>Dureza promedio en cabezas: <b>{avg_c:.1f} {ultima.escala.split()[0]}</b></p>")

    sections.append("""
    <br><hr>
    <p style='font-size:7pt; color:#888;'>
    Acta de Medición de Dureza generada automáticamente. Documento sujeto a verificación
    por profesional habilitado.
    </p>
    """)

    body = "\n".join(sections)
    return f"<html><head><meta charset='utf-8'>{_CSS}</head><body>{body}</body></html>"
