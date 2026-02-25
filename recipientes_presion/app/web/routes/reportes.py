"""Flask routes for PDF report downloads (weasyprint)."""
from flask import Blueprint, Response, redirect, url_for, flash, request, render_template, g
from app.models.modelo import obtener_modelo

bp = Blueprint("reportes", __name__)


@bp.context_processor
def _ctx():
    return dict(sidebar_modelos=g.get("sidebar_modelos", []))


def _pdf_response(html: str, filename: str) -> Response:
    import weasyprint
    pdf = weasyprint.HTML(string=html).write_pdf()
    return Response(
        pdf, mimetype="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


def _safe_name(s: str) -> str:
    return s.replace(" ", "_").replace("/", "-")


# ── Per-vessel reports ─────────────────────────────────────────────────────────

@bp.route("/modelos/<int:modelo_id>/reportes/memoria")
def memoria(modelo_id):
    from app.reports.memoria_calculo import _generar_html
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
        return redirect(url_for("modelos.index"))
    html = _generar_html(m, modelo_id)
    return _pdf_response(html, f"MC_{_safe_name(m.nombre)}.pdf")


@bp.route("/modelos/<int:modelo_id>/reportes/inspeccion")
def inspeccion(modelo_id):
    from app.reports.acta_inspeccion import _generar_html
    from app.models.inspeccion import listar_inspecciones
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
        return redirect(url_for("modelos.index"))
    items = listar_inspecciones(modelo_id)
    if not items:
        flash("No hay inspecciones registradas.", "warning")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    html = _generar_html(m, items)
    return _pdf_response(html, f"Insp_{_safe_name(m.nombre)}.pdf")


@bp.route("/modelos/<int:modelo_id>/reportes/prueba-h")
def prueba_h(modelo_id):
    from app.reports.acta_prueba import _generar_html
    from app.models.prueba_h import listar_pruebas_h
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
        return redirect(url_for("modelos.index"))
    items = listar_pruebas_h(modelo_id)
    if not items:
        flash("No hay pruebas hidrostáticas registradas.", "warning")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    html = _generar_html(m, items, "H", "Hidrostática")
    return _pdf_response(html, f"PH_{_safe_name(m.nombre)}.pdf")


@bp.route("/modelos/<int:modelo_id>/reportes/prueba-n")
def prueba_n(modelo_id):
    from app.reports.acta_prueba import _generar_html
    from app.models.prueba_n import listar_pruebas_n
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
        return redirect(url_for("modelos.index"))
    items = listar_pruebas_n(modelo_id)
    if not items:
        flash("No hay pruebas neumáticas registradas.", "warning")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    html = _generar_html(m, items, "N", "Neumática")
    return _pdf_response(html, f"PN_{_safe_name(m.nombre)}.pdf")


@bp.route("/modelos/<int:modelo_id>/reportes/espesores")
def espesores(modelo_id):
    from app.reports.acta_espesores import _generar_html
    from app.models.medicion_esp import listar_mediciones_esp
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
        return redirect(url_for("modelos.index"))
    items = listar_mediciones_esp(modelo_id)
    if not items:
        flash("No hay mediciones de espesores registradas.", "warning")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    html = _generar_html(m, items, modelo_id)
    return _pdf_response(html, f"Esp_{_safe_name(m.nombre)}.pdf")


@bp.route("/modelos/<int:modelo_id>/reportes/dureza")
def dureza(modelo_id):
    from app.reports.acta_dureza import _generar_html
    from app.models.medicion_dur import listar_mediciones_dur
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
        return redirect(url_for("modelos.index"))
    items = listar_mediciones_dur(modelo_id)
    if not items:
        flash("No hay mediciones de dureza registradas.", "warning")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    html = _generar_html(m, items)
    return _pdf_response(html, f"Dur_{_safe_name(m.nombre)}.pdf")


@bp.route("/modelos/<int:modelo_id>/reportes/verificacion")
def verificacion(modelo_id):
    from app.reports.acta_verificacion import _generar_html
    from app.models.acta_ver import listar_actas_ver
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
        return redirect(url_for("modelos.index"))
    items = listar_actas_ver(modelo_id)
    if not items:
        flash("No hay actas de verificación registradas.", "warning")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    html = _generar_html(m, items)
    return _pdf_response(html, f"Ver_{_safe_name(m.nombre)}.pdf")


@bp.route("/modelos/<int:modelo_id>/reportes/calib-vsv")
def calib_vsv(modelo_id):
    from app.reports.acta_calib_vsv import _generar_html
    from app.models.valvula_seg import obtener_valvula_seg
    from app.models.configuracion import Configuracion
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
        return redirect(url_for("modelos.index"))
    vsv = obtener_valvula_seg(modelo_id)
    if not vsv or (not vsv.marca and vsv.presion_apertura == 0):
        flash("No hay válvula de seguridad registrada.", "warning")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    cfg = Configuracion.cargar()
    html = _generar_html(m, vsv, cfg)
    return _pdf_response(html, f"CalibVSV_{_safe_name(m.nombre)}.pdf")


@bp.route("/modelos/<int:modelo_id>/reportes/descarga-vsv")
def descarga_vsv(modelo_id):
    from app.reports.acta_descarga_vsv import _generar_html
    from app.models.valvula_seg import obtener_valvula_seg
    from app.models.configuracion import Configuracion
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
        return redirect(url_for("modelos.index"))
    vsv = obtener_valvula_seg(modelo_id)
    if not vsv or (not vsv.marca and vsv.presion_apertura == 0):
        flash("No hay válvula de seguridad registrada.", "warning")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    cfg = Configuracion.cargar()
    html = _generar_html(m, vsv, cfg)
    return _pdf_response(html, f"DescargaVSV_{_safe_name(m.nombre)}.pdf")


# ── Company-level declarations ─────────────────────────────────────────────────

@bp.route("/reportes/declaraciones", methods=["GET"])
def declaraciones():
    from app.models.empresa import listar_empresas
    from app.reports.decl_opds import SERVICIOS
    from app.reports.decl_ci import TABLA_HONOR
    empresas = listar_empresas()
    from app.models.configuracion import Configuracion
    cfg = Configuracion.cargar()
    profesionales = []
    if cfg.prof1_nombre:
        profesionales.append(("prof1", cfg.prof1_nombre))
    if cfg.prof2_nombre:
        profesionales.append(("prof2", cfg.prof2_nombre))
    return render_template("herramientas/declaraciones.html",
                           empresas=empresas,
                           profesionales=profesionales,
                           servicios_opds=SERVICIOS,
                           tareas_ci=[(k, v[0]) for k, v in TABLA_HONOR.items()],
                           current_modelo_id=None)


@bp.route("/reportes/declaraciones/opds", methods=["POST"])
def decl_opds():
    from app.reports.decl_opds import _generar_html, _codigo_arancel, SERVICIOS, _SVC_KEYS, _SVC_LABELS
    from app.models.empresa import obtener_empresa
    from app.models.modelo import listar_modelos_empresa
    from app.models.configuracion import Configuracion
    empresa_id = int(request.form.get("empresa_id") or 0)
    prof_key   = request.form.get("prof_key", "prof1")
    svc_key    = request.form.get("servicio", "HABILITACION")
    svc_lbl    = dict(SERVICIOS).get(svc_key, svc_key)
    empresa = obtener_empresa(empresa_id) if empresa_id else None
    if not empresa:
        flash("Seleccione una empresa.", "danger")
        return redirect(url_for("reportes.declaraciones"))
    modelos = listar_modelos_empresa(empresa_id)
    if not modelos:
        flash("No hay recipientes para esta empresa.", "warning")
        return redirect(url_for("reportes.declaraciones"))
    rows = []
    for m in modelos:
        vol_l = (m.capacidad_nom or 0) * 1000
        rows.append({
            "nombre":    m.nombre,
            "volumen_l": vol_l,
            "servicio":  svc_lbl,
            "codigo":    _codigo_arancel(svc_key, vol_l),
        })
    cfg = Configuracion.cargar()
    html = _generar_html(empresa, prof_key, rows, cfg)
    return _pdf_response(html, f"OPDS_{_safe_name(empresa.nombre)}.pdf")


@bp.route("/reportes/declaraciones/cipba", methods=["POST"])
def decl_ci():
    from app.reports.decl_ci import _generar_html, _calcular_honor, TABLA_HONOR, _TASK_KEYS
    from app.models.empresa import obtener_empresa
    from app.models.modelo import listar_modelos_empresa
    from app.models.configuracion import Configuracion
    empresa_id = int(request.form.get("empresa_id") or 0)
    prof_key   = request.form.get("prof_key", "prof1")
    task_key   = request.form.get("tarea", _TASK_KEYS[4])
    empresa = obtener_empresa(empresa_id) if empresa_id else None
    if not empresa:
        flash("Seleccione una empresa.", "danger")
        return redirect(url_for("reportes.declaraciones"))
    modelos = listar_modelos_empresa(empresa_id)
    if not modelos:
        flash("No hay recipientes para esta empresa.", "warning")
        return redirect(url_for("reportes.declaraciones"))
    rows = []
    for m in modelos:
        vol_l = (m.capacidad_nom or 0) * 1000
        honor = _calcular_honor(task_key, m.presion_max, vol_l)
        rows.append({
            "nombre":   m.nombre,
            "presion":  m.presion_max,
            "volumen":  vol_l,
            "task_key": task_key,
            "task_lbl": TABLA_HONOR[task_key][0],
            "honor":    honor,
        })
    cfg = Configuracion.cargar()
    html = _generar_html(empresa, prof_key, rows, cfg)
    return _pdf_response(html, f"CIPBA_{_safe_name(empresa.nombre)}.pdf")
