"""
Genera la Memoria de Cálculo en PDF usando QTextDocument → QPrinter.
No requiere dependencias externas; sólo PySide6.
"""
from __future__ import annotations

import math
from datetime import date

from app.models.modelo import obtener_modelo
from app.models.envolvente import obtener_envolvente
from app.models.cabeza_elipt import obtener_cabeza_elipt
from app.models.cabeza_conic import obtener_cabeza_conic, CabezaConic
from app.models.cabeza_toris import obtener_cabeza_toris, CabezaToris
from app.models.cabeza_esfer import obtener_cabeza_esfer
from app.models.tapa import obtener_tapa, C_FACTORS
from app.models.placa import obtener_placa, C_PLACA, TIPO_DESC
from app.models.material import tension_admisible
from app.models.soldadura_insp import obtener_soldadura
from app.models.brida import listar_bridas


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def imprimir_memoria_calculo(modelo_id: int, parent=None) -> None:
    from PySide6.QtGui import QTextDocument, QPageSize
    from PySide6.QtPrintSupport import QPrinter
    from PySide6.QtWidgets import QFileDialog, QMessageBox
    modelo = obtener_modelo(modelo_id)
    if modelo is None:
        QMessageBox.critical(parent, "Error", "Modelo no encontrado.")
        return

    path, _ = QFileDialog.getSaveFileName(
        parent,
        "Guardar Memoria de Cálculo",
        f"MC_{modelo.nombre.replace(' ', '_')}.pdf",
        "PDF (*.pdf)",
    )
    if not path:
        return

    html = _generar_html(modelo, modelo_id)

    doc = QTextDocument()
    doc.setHtml(html)

    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(path)
    printer.setPageSize(QPageSize(QPageSize.A4))

    doc.print_(printer)

    QMessageBox.information(
        parent,
        "PDF generado",
        f"Memoria de Cálculo guardada en:\n{path}",
    )


# ---------------------------------------------------------------------------
# HTML generation
# ---------------------------------------------------------------------------

_CSS = """
<style>
  body { font-family: Arial, sans-serif; font-size: 9pt; margin: 0; }
  h1   { text-align: center; color: #003366; font-size: 13pt; margin-bottom: 2px; }
  h2   { color: #003366; font-size: 10pt; border-bottom: 1px solid #003366;
         margin-top: 12px; margin-bottom: 4px; }
  h3   { color: #336699; font-size: 9pt; margin: 6px 0 2px 0; }
  p    { margin: 2px 0; }
  table { border-collapse: collapse; width: 100%; margin-bottom: 6px; }
  th   { background: #003366; color: #fff; padding: 3px 6px; text-align: left;
         font-size: 8pt; }
  td   { padding: 2px 6px; border: 1px solid #ccc; font-size: 8pt; }
  .res  { background: #d0ffd0; font-weight: bold; }
  .calc { background: #ffffd0; }
  .head { font-weight: bold; }
  .formula { font-family: 'Courier New', monospace; font-size: 8pt;
             color: #555; padding: 3px 6px; background: #f5f5f5;
             border-left: 3px solid #003366; margin: 4px 0; }
  .warn { color: #cc0000; font-weight: bold; }
  .center { text-align: center; }
</style>
"""


def _row(label: str, value: str, cls: str = "") -> str:
    td = f' class="{cls}"' if cls else ""
    return f"<tr><td class='head'>{label}</td><td{td}>{value}</td></tr>"


def _generar_html(modelo, modelo_id: int) -> str:
    hoy = date.today().strftime("%d/%m/%Y")
    p_bar = modelo.presion_max
    p_mpa = p_bar * 0.1
    T = modelo.temp_max

    sections: list[str] = []

    # ---- Header ----
    sections.append(f"""
    <h1>MEMORIA DE CÁLCULO</h1>
    <p class='center'>Recipiente a Presión — ASME VIII Div. 1</p>
    <p class='center'><b>Fecha:</b> {hoy}</p>
    """)

    # ---- General data ----
    sections.append("<h2>1. Datos Generales del Recipiente</h2>")
    sections.append("<table>")
    sections.append(_row("Nombre / Código", modelo.nombre))
    sections.append(_row("Fluido", modelo.fluido or "—"))
    sections.append(_row("Fabricante", modelo.fabricante or "—"))
    if getattr(modelo, "nro_serie", None):
        sections.append(_row("Nº de Serie", modelo.nro_serie))
    if getattr(modelo, "nro_inscripcion", None):
        sections.append(_row("Nº de Inscripción", modelo.nro_inscripcion))
    if getattr(modelo, "anio_fabricacion", None):
        sections.append(_row("Año de Fabricación", str(modelo.anio_fabricacion)))
    sections.append(_row("Presión Máxima de Diseño", f"{p_bar:.2f} bar  ({p_mpa:.3f} MPa)", "calc"))
    sections.append(_row("Temperatura Máxima de Diseño", f"{T} °C", "calc"))
    sections.append(_row("Código de Diseño", modelo.codigo))
    sections.append(_row("Capacidad Nominal", f"{modelo.capacidad_nom:.1f} L" if modelo.capacidad_nom else "—"))
    sections.append(_row("Configuración", modelo.configuracion or "—"))
    sections.append(_row("Disposición", modelo.disposicion or "—"))
    sections.append(_row("Tipo de Apoyo", modelo.tipo_apoyo or "—"))
    if modelo.notas:
        sections.append(_row("Notas", modelo.notas))
    sections.append("</table>")

    sec_num = 2

    # ---- Envolvente ----
    env = obtener_envolvente(modelo_id)
    if env and env.diametro:
        S = tension_admisible(env.material, T)
        S_str = f"{S:.2f} MPa" if S else "N/D"
        t_calc_str = f"{env.espesor_calc:.3f}" if env.espesor_calc else "—"
        sections.append(f"<h2>{sec_num}. Envolvente Cilíndrica</h2>")
        sec_num += 1
        sections.append(
            "<p class='formula'>Fórmula: t = P · R / (S · η − 0.6 · P) "
            "— ASME VIII-1 UG-27(c)(1)</p>"
        )
        sections.append("<table>")
        sections.append(_row("Material", env.material))
        sections.append(_row("Tensión Admisible S", S_str, "calc"))
        sections.append(_row("Diámetro Interior D", f"{env.diametro:.1f} mm"))
        sections.append(_row("Radio Interior R", f"{env.diametro/2:.1f} mm"))
        sections.append(_row("Longitud L", f"{env.longitud:.1f} mm"))
        sections.append(_row("Eficiencia de Junta η", f"{env.eficiencia:.2f}"))
        sections.append(_row("Tipo de Soldadura", env.tipo_soldadura or "—"))
        sections.append(_row("Método de Soldadura", env.metodo_soldadura or "—"))
        sections.append(_row("Espesor Mínimo Calculado", f"{t_calc_str} mm", "res"))
        sections.append(_row("Espesor Nominal Adoptado", f"{env.espesor_nom:.2f} mm", "res"))
        if env.desarrollo:
            sections.append(_row("Superficie Lateral", f"{env.desarrollo:.4f} m²", "calc"))
        if env.capacidad:
            sections.append(_row("Capacidad Interior", f"{env.capacidad:.5f} m³", "calc"))
        if env.peso:
            sections.append(_row("Peso Aproximado", f"{env.peso:.1f} kg", "calc"))
        sections.append("</table>")

    # ---- Cabeza Elíptica ----
    celipt = obtener_cabeza_elipt(modelo_id)
    if celipt and celipt.diametro:
        S = tension_admisible(celipt.material, T)
        S_str = f"{S:.2f} MPa" if S else "N/D"
        K = celipt.factor_K(celipt.diametro, celipt.diametro / 4.0)
        sections.append(f"<h2>{sec_num}. Cabeza Elíptica 2:1</h2>")
        sec_num += 1
        sections.append(
            "<p class='formula'>Fórmula: t = P · D · K / (2 · S · η − 0.2 · P) "
            "— ASME VIII-1 UG-32(d)</p>"
        )
        sections.append("<table>")
        sections.append(_row("Cantidad", str(celipt.cantidad)))
        sections.append(_row("Material", celipt.material))
        sections.append(_row("Tensión Admisible S", S_str, "calc"))
        sections.append(_row("Diámetro Interior D", f"{celipt.diametro:.1f} mm"))
        sections.append(_row("Altura de Pollera", f"{celipt.pollera:.1f} mm"))
        sections.append(_row("Factor K", f"{K:.4f}", "calc"))
        sections.append(_row("Eficiencia η", f"{celipt.eficiencia:.2f}"))
        sections.append(_row("Espesor Mínimo Calculado", f"{celipt.espesor_calc:.3f} mm", "res"))
        sections.append(_row("Espesor Nominal Adoptado", f"{celipt.espesor_nom:.2f} mm", "res"))
        if celipt.desarrollo:
            sections.append(_row("Superficie por cabeza", f"{celipt.desarrollo:.4f} m²", "calc"))
        if celipt.capacidad:
            sections.append(_row("Capacidad por cabeza", f"{celipt.capacidad:.5f} m³", "calc"))
        if celipt.peso:
            sections.append(_row("Peso total", f"{celipt.peso:.1f} kg", "calc"))
        sections.append("</table>")

    # ---- Cabeza Cónica ----
    cconic = obtener_cabeza_conic(modelo_id)
    if cconic and cconic.diam_mayor:
        S = tension_admisible(cconic.material, T)
        S_str = f"{S:.2f} MPa" if S else "N/D"
        alpha = CabezaConic.angulo_semiapice(
            cconic.diam_mayor, cconic.diam_menor, cconic.altura
        ) if cconic.altura > 0 else 0.0
        warn = " <span class='warn'>⚠ α &gt; 30°, revisar UG-32(g)</span>" if alpha > 30 else ""
        sections.append(f"<h2>{sec_num}. Cabeza Cónica</h2>")
        sec_num += 1
        sections.append(
            "<p class='formula'>Fórmula: t = P · D / (2 · cos α · (S · η − 0.6 · P)) "
            "— ASME VIII-1 UG-32(f)</p>"
        )
        sections.append("<table>")
        sections.append(_row("Cantidad", str(cconic.cantidad)))
        sections.append(_row("Material", cconic.material))
        sections.append(_row("Tensión Admisible S", S_str, "calc"))
        sections.append(_row("Diámetro Mayor D", f"{cconic.diam_mayor:.1f} mm"))
        sections.append(_row("Diámetro Menor d", f"{cconic.diam_menor:.1f} mm"))
        sections.append(_row("Altura H", f"{cconic.altura:.1f} mm"))
        sections.append(_row("Semi-ángulo α", f"{alpha:.2f}°{warn}", "calc"))
        sections.append(_row("Eficiencia η", f"{cconic.eficiencia:.2f}"))
        sections.append(_row("Espesor Mínimo Calculado", f"{cconic.espesor_calc:.3f} mm", "res"))
        sections.append(_row("Espesor Nominal Adoptado", f"{cconic.espesor_nom:.2f} mm", "res"))
        if cconic.desarrollo:
            sections.append(_row("Superficie lateral", f"{cconic.desarrollo:.4f} m²", "calc"))
        if cconic.capacidad:
            sections.append(_row("Capacidad", f"{cconic.capacidad:.5f} m³", "calc"))
        if cconic.peso:
            sections.append(_row("Peso total", f"{cconic.peso:.1f} kg", "calc"))
        sections.append("</table>")

    # ---- Cabeza Torisférica ----
    ctoris = obtener_cabeza_toris(modelo_id)
    if ctoris and ctoris.diametro:
        S = tension_admisible(ctoris.material, T)
        S_str = f"{S:.2f} MPa" if S else "N/D"
        L = ctoris.radio_corona or ctoris.diametro
        r = ctoris.radio_torico or (0.06 * ctoris.diametro)
        M = CabezaToris.factor_M(L, r)
        lr = L / r if r > 0 else 0.0
        lr_warn = " <span class='warn'>⚠ L/r &gt; 16.67 (límite UG-32(i))</span>" if lr > 16.67 else ""
        sections.append(f"<h2>{sec_num}. Cabeza Torisférica</h2>")
        sec_num += 1
        sections.append(
            "<p class='formula'>Fórmula: t = P · L · M / (2 · S · η − 0.2 · P) ; "
            "M = (3 + √(L/r)) / 4  — ASME VIII-1 UG-32(i)</p>"
        )
        sections.append("<table>")
        sections.append(_row("Cantidad", str(ctoris.cantidad)))
        sections.append(_row("Material", ctoris.material))
        sections.append(_row("Tensión Admisible S", S_str, "calc"))
        sections.append(_row("Diámetro Interior D", f"{ctoris.diametro:.1f} mm"))
        sections.append(_row("Radio de Corona L", f"{L:.1f} mm"))
        sections.append(_row("Radio Tórico r", f"{r:.1f} mm"))
        sections.append(_row("Relación L/r", f"{lr:.3f}{lr_warn}", "calc"))
        sections.append(_row("Factor M", f"{M:.4f}", "calc"))
        sections.append(_row("Eficiencia η", f"{ctoris.eficiencia:.2f}"))
        sections.append(_row("Espesor Mínimo Calculado", f"{ctoris.espesor_calc:.3f} mm", "res"))
        sections.append(_row("Espesor Nominal Adoptado", f"{ctoris.espesor_nom:.2f} mm", "res"))
        if ctoris.desarrollo:
            sections.append(_row("Superficie por cabeza", f"{ctoris.desarrollo:.4f} m²", "calc"))
        if ctoris.capacidad:
            sections.append(_row("Capacidad por cabeza", f"{ctoris.capacidad:.5f} m³", "calc"))
        if ctoris.peso:
            sections.append(_row("Peso total", f"{ctoris.peso:.1f} kg", "calc"))
        sections.append("</table>")

    # ---- Cabeza Esférica ----
    cesfer = obtener_cabeza_esfer(modelo_id)
    if cesfer and cesfer.radio:
        S = tension_admisible(cesfer.material, T)
        S_str = f"{S:.2f} MPa" if S else "N/D"
        sections.append(f"<h2>{sec_num}. Cabeza Esférica / Hemisférica</h2>")
        sec_num += 1
        sections.append(
            "<p class='formula'>Fórmula: t = P · L / (2 · S · η − 0.2 · P) "
            "— ASME VIII-1 UG-32(e)</p>"
        )
        sections.append("<table>")
        sections.append(_row("Cantidad", str(cesfer.cantidad)))
        sections.append(_row("Material", cesfer.material))
        sections.append(_row("Tensión Admisible S", S_str, "calc"))
        sections.append(_row("Radio Interior L", f"{cesfer.radio:.1f} mm"))
        sections.append(_row("Eficiencia η", f"{cesfer.eficiencia:.2f}"))
        sections.append(_row("Espesor Mínimo Calculado", f"{cesfer.espesor_calc:.3f} mm", "res"))
        sections.append(_row("Espesor Nominal Adoptado", f"{cesfer.espesor_nom:.2f} mm", "res"))
        if cesfer.desarrollo:
            sections.append(_row("Superficie por cabeza", f"{cesfer.desarrollo:.4f} m²", "calc"))
        if cesfer.capacidad:
            sections.append(_row("Capacidad por cabeza", f"{cesfer.capacidad:.5f} m³", "calc"))
        if cesfer.peso:
            sections.append(_row("Peso total", f"{cesfer.peso:.1f} kg", "calc"))
        sections.append("</table>")

    # ---- Tapa Plana ----
    tapa = obtener_tapa(modelo_id)
    if tapa and tapa.diametro:
        S = tension_admisible(tapa.material, T)
        S_str = f"{S:.2f} MPa" if S else "N/D"
        C = tapa.factor_C(tapa.tipo_union)
        sections.append(f"<h2>{sec_num}. Tapa Plana</h2>")
        sec_num += 1
        sections.append(
            "<p class='formula'>Fórmula: t = d · √(C · P / (S · η)) "
            "— ASME VIII-1 UG-34(c)</p>"
        )
        sections.append("<table>")
        sections.append(_row("Cantidad", str(tapa.cantidad)))
        sections.append(_row("Material", tapa.material))
        sections.append(_row("Tensión Admisible S", S_str, "calc"))
        sections.append(_row("Diámetro d", f"{tapa.diametro:.1f} mm"))
        sections.append(_row("Tipo de Unión", tapa.tipo_union))
        sections.append(_row("Factor C", f"{C:.2f}", "calc"))
        sections.append(_row("Eficiencia η", f"{tapa.eficiencia:.2f}"))
        sections.append(_row("Espesor Mínimo Calculado", f"{tapa.espesor_calc:.3f} mm", "res"))
        sections.append(_row("Espesor Nominal Adoptado", f"{tapa.espesor_nom:.2f} mm", "res"))
        if tapa.peso:
            sections.append(_row("Peso total", f"{tapa.peso:.1f} kg", "calc"))
        sections.append("</table>")

    # ---- Placa Tubular ----
    placa = obtener_placa(modelo_id)
    if placa and placa.d:
        S = tension_admisible(placa.material, T)
        S_str = f"{S:.2f} MPa" if S else "N/D"
        tipo_desc = TIPO_DESC.get(placa.tipo_placa, placa.tipo_placa)
        sections.append(f"<h2>{sec_num}. Placa Tubular</h2>")
        sec_num += 1
        sections.append(
            "<p class='formula'>Fórmula: t = d · k · √(C · P / (S · e)) ; "
            f"C = {C_PLACA:.2f} (fijo)  — ASME VIII-1 UG-34</p>"
        )
        sections.append("<table>")
        sections.append(_row("Cantidad", str(placa.cantidad)))
        sections.append(_row("Configuración", tipo_desc))
        sections.append(_row("Material", placa.material))
        sections.append(_row("Tensión Admisible S", S_str, "calc"))
        sections.append(_row("Diámetro Total D0", f"{placa.D0:.1f} mm"))
        sections.append(_row("Diámetro Efectivo d", f"{placa.d:.1f} mm"))
        sections.append(_row("Factor C", f"{C_PLACA:.2f}", "calc"))
        sections.append(_row("Coef. de Refuerzo k", f"{placa.factor_k:.3f}", "calc"))
        sections.append(_row("Eficiencia de Junta e", f"{placa.eficiencia:.2f}"))
        sections.append(_row("Espesor Mínimo Calculado", f"{placa.espesor_calc:.3f} mm", "res"))
        sections.append(_row("Espesor Nominal Adoptado", f"{placa.espesor_nom:.2f} mm", "res"))
        if placa.espesor_env:
            sections.append(_row("Espesor Medido / Existente", f"{placa.espesor_env:.2f} mm"))
        if placa.desarrollo:
            sections.append(_row("Área de Placa", f"{placa.desarrollo:.4f} m²", "calc"))
        if placa.peso:
            sections.append(_row("Peso total", f"{placa.peso:.1f} kg", "calc"))
        sections.append("</table>")

    # ---- Soldaduras ----
    sol = obtener_soldadura(modelo_id)
    _sol_fields = [
        sol.long_tipo, sol.long_metodo, sol.long_radiografiado,
        sol.long_refuerzos, sol.long_otros,
        sol.circ_tipo, sol.circ_metodo, sol.circ_radiografiado,
        sol.circ_refuerzos, sol.circ_otros,
        sol.alivio_tipo, sol.alivio_metodo,
    ]
    if any(_sol_fields):
        sections.append(f"<h2>{sec_num}. Soldaduras</h2>")
        sec_num += 1
        sections.append("<table>")
        sections.append(
            "<tr>"
            "<th style='width:30%'>Campo</th>"
            "<th style='width:35%'>Sold. Longitudinal</th>"
            "<th style='width:35%'>Sold. Circunferencial</th>"
            "</tr>"
        )
        rows_weld = [
            ("Tipo",          sol.long_tipo,          sol.circ_tipo),
            ("Método",        sol.long_metodo,        sol.circ_metodo),
            ("Radiografiado", sol.long_radiografiado, sol.circ_radiografiado),
            ("Refuerzos",     sol.long_refuerzos,     sol.circ_refuerzos),
            ("Otros Ensayos", sol.long_otros,         sol.circ_otros),
        ]
        for label, lv, cv in rows_weld:
            sections.append(
                f"<tr><td class='head'>{label}</td>"
                f"<td>{lv or '—'}</td>"
                f"<td>{cv or '—'}</td></tr>"
            )
        sections.append("</table>")
        if sol.alivio_tipo or sol.alivio_metodo:
            sections.append("<table>")
            sections.append(_row("Alivio de Tensiones — Tipo", sol.alivio_tipo or "—"))
            sections.append(_row("Alivio de Tensiones — Método", sol.alivio_metodo or "—"))
            sections.append("</table>")
        if sol.notas:
            sections.append(f"<p><b>Notas:</b> {sol.notas}</p>")

    # ---- Bridas (ASME VIII App. 2) ----
    bridas = listar_bridas(modelo_id)
    if bridas:
        sections.append(f"<h2>{sec_num}. Bridas — ASME VIII Apéndice 2</h2>")
        sec_num += 1
        for br in bridas:
            Sf = br.Sfd or 1.0
            am = max(br.Am1, br.Am2)
            ad = br.Nb * br.Abu if br.Nb and br.Abu else 0.0

            def _stress_cls(val, lim):
                return "res" if val < lim else "warn"

            sections.append(
                f"<h3>Brida Nº {br.nro}"
                + (f" — {br.tipo_brida}" if br.tipo_brida else "")
                + (f" — {br.funcion}" if br.funcion else "")
                + "</h3>"
            )
            sections.append("<p class='formula'>"
                "Cálculo según ASME VIII División 1, Apéndice 2 Obligatorio"
                "</p>")
            sections.append("<table>")
            sections.append(_row("Sketch / LOI", f"{br.sketch} / {br.loi}"))
            sections.append(_row("Presión de diseño P", f"{br.P:.3f} MPa"))
            sections.append(_row("Temperatura", f"{br.temp} °C"))
            sections.append(_row("Dimensiones A / B / C / G (mm)",
                                 f"{br.A:.1f} / {br.B:.1f} / {br.C:.1f} / {br.G:.1f}"))
            sections.append(_row("go / g1 / h (mm)",
                                 f"{br.go:.2f} / {br.g1:.2f} / {br.h:.2f}"))
            sections.append(_row("Material brida", br.mater_brida or "—"))
            sections.append(_row("Tensión admisible diseño Sfd", f"{br.Sfd:.1f} MPa", "calc"))
            sections.append(_row("Material bulón", br.mater_bulon or "—"))
            sections.append(_row("Sba / Sbd (MPa)", f"{br.Sba:.1f} / {br.Sbd:.1f}", "calc"))
            sections.append(_row("Junta — material", br.mater_junta or "—"))
            sections.append(_row("Factor m / yo", f"{br.m:.2f} / {br.yo:.1f} MPa"))
            sections.append(_row("Nb bulones × Abu",
                                 f"{br.Nb} × {br.Abu:.2f} mm²"))
            sections.append("</table>")

            sections.append("<table>")
            sections.append(_row("K = A/B", f"{br.A/br.B:.4f}" if br.B else "—", "calc"))
            sections.append(_row("T  (factor dim.)", f"{br.T_factor:.4f}", "calc"))
            sections.append(_row("Y  (factor dim.)", f"{br.Y_factor:.4f}", "calc"))
            sections.append(_row("Z  (factor dim.)", f"{br.Z_factor:.4f}", "calc"))
            sections.append(_row("U  (factor dim.)", f"{br.U_factor:.4f}", "calc"))
            sections.append(_row("Wm1 — carga mín. operación", f"{br.Wm1:,.0f} N", "calc"))
            sections.append(_row("Wm2 — carga mín. asiento junta", f"{br.Wm2:,.0f} N", "calc"))
            sections.append(_row("Am1 = Wm1/Sbd", f"{br.Am1:.2f} mm²", "calc"))
            sections.append(_row("Am2 = Wm2/Sba", f"{br.Am2:.2f} mm²", "calc"))
            sections.append(_row("Am requerida", f"{am:.2f} mm²", "calc"))
            sections.append(_row("Ad disponible (Nb × Abu)", f"{ad:.2f} mm²", "calc"))
            sections.append(_row("Mo1 — momento operación", f"{br.Mo1:,.0f} N·mm", "calc"))
            sections.append(_row("Mo2 — momento asiento", f"{br.Mo2:,.0f} N·mm", "calc"))
            sections.append(_row("Mo — controlante", f"{br.mo:,.0f} N·mm", "calc"))
            if br.loi != "LOOSE":
                sections.append(_row("ho = √(B·go)", f"{br.ho:.4f} mm", "calc"))
                sections.append(_row("f", f"{br.f_factor:.4f}", "calc"))
                sections.append(_row("e = FL/ho", f"{br.e_factor:.6f}", "calc"))
                sections.append(_row("d", f"{br.d_factor:.4f}", "calc"))
                sections.append(_row("L", f"{br.L_factor:.4f}", "calc"))
                sections.append(_row("SH — tensión cuello hub",
                                     f"{br.SH:.2f} MPa  (lím 1.5·Sf = {1.5*Sf:.1f} MPa)",
                                     _stress_cls(br.SH, 1.5*Sf)))
                sections.append(_row("SR — tensión radial",
                                     f"{br.SR:.2f} MPa  (lím Sf = {Sf:.1f} MPa)",
                                     _stress_cls(br.SR, Sf)))
            sections.append(_row("ST — tensión tangencial",
                                 f"{br.ST:.2f} MPa  (lím Sf = {Sf:.1f} MPa)",
                                 _stress_cls(br.ST, Sf)))
            sections.append(_row("tc — espesor calculado",
                                 f"<b>{br.tc:.3f} mm</b>", "res"))
            sections.append(_row("cf — corrosión", f"{br.cf:.2f} mm"))
            sections.append(_row("tc + cf — mínimo real",
                                 f"{br.tc + br.cf:.3f} mm", "res"))
            sections.append(_row("tnom — espesor adoptado",
                                 f"{br.tnom:.2f} mm", "res"))
            sections.append("</table>")

    # ---- Footer ----
    sections.append("""
    <br><hr>
    <p style='font-size:7pt; color:#888;'>
    Memoria de Cálculo generada automáticamente — ASME Boiler &amp; Pressure Vessel Code
    Section VIII Division 1. Los resultados deben ser verificados por un ingeniero habilitado.
    </p>
    """)

    body = "\n".join(sections)
    return f"<html><head><meta charset='utf-8'>{_CSS}</head><body>{body}</body></html>"
