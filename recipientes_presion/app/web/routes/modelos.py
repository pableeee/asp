from flask import Blueprint, render_template, request, redirect, url_for, flash, g
from app.models.modelo import Modelo, listar_modelos, obtener_modelo
from app.models.empresa import listar_empresas, obtener_empresa

bp = Blueprint("modelos", __name__)


@bp.before_app_request
def _load_sidebar():
    from app.web.routes._sidebar import build_sidebar_grupos
    g.sidebar_grupos = build_sidebar_grupos()


@bp.context_processor
def _ctx():
    return dict(sidebar_grupos=g.get("sidebar_grupos", []), current_modelo_id=None)


@bp.route("/")
def index():
    modelos = listar_modelos()
    empresas = {e.id: e for e in listar_empresas()}
    return render_template("modelos/list.html", modelos=modelos, empresas=empresas)


@bp.route("/modelos/nuevo", methods=["GET", "POST"])
def nuevo():
    empresas = listar_empresas()
    if request.method == "POST":
        nombre = request.form.get("nombre", "").strip()
        if not nombre:
            flash("El nombre es obligatorio.", "danger")
            return render_template("modelos/form.html", modelo=Modelo(), empresas=empresas)
        m = Modelo()
        _fill(m, request.form)
        m.save()
        flash(f"Recipiente «{m.nombre}» creado.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=m.id))
    return render_template("modelos/form.html", modelo=Modelo(), empresas=empresas)


@bp.route("/modelos/<int:modelo_id>/editar", methods=["GET", "POST"])
def editar(modelo_id):
    m = obtener_modelo(modelo_id)
    if not m:
        flash("No encontrado.", "danger"); return redirect(url_for("modelos.index"))
    empresas = listar_empresas()
    if request.method == "POST":
        nombre = request.form.get("nombre", "").strip()
        if not nombre:
            flash("El nombre es obligatorio.", "danger")
            return render_template("modelos/form.html", modelo=m, empresas=empresas, current_modelo_id=modelo_id)
        _fill(m, request.form)
        m.save()
        flash("Recipiente actualizado.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("modelos/form.html", modelo=m, empresas=empresas, current_modelo_id=modelo_id)


@bp.route("/modelos/<int:modelo_id>/eliminar", methods=["POST"])
def eliminar(modelo_id):
    m = obtener_modelo(modelo_id)
    if m:
        m.delete(); flash(f"Recipiente «{m.nombre}» eliminado.", "success")
    return redirect(url_for("modelos.index"))


@bp.route("/modelos/<int:modelo_id>")
def dashboard(modelo_id):
    from app.models.envolvente import obtener_envolvente
    from app.models.cabeza_elipt import obtener_cabeza_elipt
    from app.models.cabeza_conic import obtener_cabeza_conic
    from app.models.cabeza_toris import obtener_cabeza_toris
    from app.models.cabeza_esfer import obtener_cabeza_esfer
    from app.models.tapa import obtener_tapa
    from app.models.placa import obtener_placa
    from app.models.brida import listar_bridas
    from app.models.soldadura_insp import obtener_soldadura
    from app.models.valvula_seg import obtener_valvula_seg
    from app.models.inspeccion import listar_inspecciones
    from app.models.prueba_h import listar_pruebas_h
    from app.models.prueba_n import listar_pruebas_n
    from app.models.medicion_esp import listar_mediciones_esp
    from app.models.medicion_dur import listar_mediciones_dur
    from app.models.acta_ver import listar_actas_ver

    m = obtener_modelo(modelo_id)
    if not m:
        flash("No encontrado.", "danger"); return redirect(url_for("modelos.index"))
    return render_template("modelos/dashboard.html",
        modelo=m, current_modelo_id=modelo_id,
        empresa=obtener_empresa(m.empresa_id) if m.empresa_id else None,
        env=obtener_envolvente(modelo_id),
        cab_elipt=obtener_cabeza_elipt(modelo_id),
        cab_conic=obtener_cabeza_conic(modelo_id),
        cab_toris=obtener_cabeza_toris(modelo_id),
        cab_esfer=obtener_cabeza_esfer(modelo_id),
        tapa=obtener_tapa(modelo_id),
        placa=obtener_placa(modelo_id),
        bridas=listar_bridas(modelo_id),
        soldadura=obtener_soldadura(modelo_id),
        valvula=obtener_valvula_seg(modelo_id),
        inspecciones=listar_inspecciones(modelo_id),
        pruebas_h=listar_pruebas_h(modelo_id),
        pruebas_n=listar_pruebas_n(modelo_id),
        med_esp=listar_mediciones_esp(modelo_id),
        med_dur=listar_mediciones_dur(modelo_id),
        actas_ver=listar_actas_ver(modelo_id),
    )


def _fill(m, form):
    m.nombre          = form.get("nombre", "").strip()
    m.empresa_id      = int(form["empresa_id"]) if form.get("empresa_id") else None
    m.nro_serie       = form.get("nro_serie", "").strip()
    m.nro_inscripcion = form.get("nro_inscripcion", "").strip()
    m.fabricante      = form.get("fabricante", "").strip()
    m.fluido          = form.get("fluido", "").strip()
    anio = form.get("anio_fabricacion", "").strip()
    m.anio_fabricacion = int(anio) if anio.isdigit() else None
    m.presion_max     = float(form.get("presion_max") or 0)
    m.temp_max        = int(form.get("temp_max") or 0)
    m.codigo          = form.get("codigo", "ASME VIII-DIV.1").strip() or "ASME VIII-DIV.1"
    m.capacidad_nom   = float(form.get("capacidad_nom") or 0)
    m.configuracion   = form.get("configuracion", "").strip()
    m.disposicion     = form.get("disposicion", "").strip()
    m.tipo_apoyo      = form.get("tipo_apoyo", "").strip()
    m.dim_apoyo       = form.get("dim_apoyo", "").strip()
    m.notas           = form.get("notas", "").strip()
