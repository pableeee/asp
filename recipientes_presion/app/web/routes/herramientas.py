"""Flask routes for Herramientas: config, material catalog, VSV catalog."""
from flask import Blueprint, render_template, request, redirect, url_for, flash, g

bp = Blueprint("herramientas", __name__, url_prefix="/herramientas")


@bp.context_processor
def _ctx():
    return dict(sidebar_modelos=g.get("sidebar_modelos", []))


# ── Configuración ──────────────────────────────────────────────────────────────

@bp.route("/config", methods=["GET", "POST"])
def config():
    from app.models.configuracion import Configuracion
    cfg = Configuracion.cargar()
    if request.method == "POST":
        for f in ["firma_nombre","firma_domicilio","firma_telefono","firma_email",
                  "prof1_nombre","prof1_domicilio_real","prof1_domicilio_legal",
                  "prof1_matricula_cipba","prof1_matricula_opds",
                  "prof2_nombre","prof2_domicilio_real","prof2_domicilio_legal",
                  "prof2_matricula_cipba","prof2_matricula_opds"]:
            setattr(cfg, f, request.form.get(f, "").strip())
        cfg.guardar()
        flash("Configuración guardada.", "success")
        return redirect(url_for("herramientas.config"))
    return render_template("herramientas/config.html", cfg=cfg, current_modelo_id=None)


# ── Materiales ─────────────────────────────────────────────────────────────────

@bp.route("/materiales")
def materiales():
    from app.models.material import listar_materiales
    mats = listar_materiales()
    return render_template("herramientas/materiales.html", mats=mats, current_modelo_id=None)


# ── VSV Catálogo ───────────────────────────────────────────────────────────────

@bp.route("/vsv-catalogo")
def vsv_catalogo():
    from app.models.vsv_catalogo import listar_vsv_catalogo
    items = listar_vsv_catalogo()
    return render_template("herramientas/vsv_catalogo.html", items=items, current_modelo_id=None)


@bp.route("/vsv-catalogo/nueva", methods=["GET", "POST"])
@bp.route("/vsv-catalogo/<int:item_id>/editar", methods=["GET", "POST"])
def vsv_catalogo_form(item_id=None):
    from app.models.vsv_catalogo import VsvCatalogo, obtener_vsv_catalogo
    obj = obtener_vsv_catalogo(item_id) if item_id else VsvCatalogo()
    if request.method == "POST":
        obj.marca         = request.form.get("marca", "").strip()
        obj.modelo        = request.form.get("modelo", "").strip()
        obj.tipo          = request.form.get("tipo", "").strip()
        obj.rango_presion = request.form.get("rango_presion", "").strip()
        obj.rango_temp    = request.form.get("rango_temp", "").strip()
        obj.material_cpo  = request.form.get("material_cpo", "").strip()
        obj.material_int  = request.form.get("material_int", "").strip()
        obj.material_res  = request.form.get("material_res", "").strip()
        obj.save()
        flash("Válvula guardada.", "success")
        return redirect(url_for("herramientas.vsv_catalogo"))
    return render_template("herramientas/vsv_catalogo_form.html", obj=obj, current_modelo_id=None)


@bp.route("/vsv-catalogo/<int:item_id>/eliminar", methods=["POST"])
def vsv_catalogo_del(item_id):
    from app.models.vsv_catalogo import obtener_vsv_catalogo
    obj = obtener_vsv_catalogo(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("herramientas.vsv_catalogo"))


# ── VSV Orificios ──────────────────────────────────────────────────────────────

@bp.route("/vsv-orificos")
def vsv_orificos():
    from app.models.vsv_catalogo import listar_vsv_orificos
    items = listar_vsv_orificos()
    return render_template("herramientas/vsv_orificos.html", items=items, current_modelo_id=None)


@bp.route("/vsv-orificos/nuevo", methods=["GET", "POST"])
@bp.route("/vsv-orificos/<int:item_id>/editar", methods=["GET", "POST"])
def vsv_orificos_form(item_id=None):
    from app.models.vsv_catalogo import VsvOrificio, obtener_vsv_orificio
    obj = obtener_vsv_orificio(item_id) if item_id else VsvOrificio()
    if request.method == "POST":
        obj.marca    = request.form.get("marca", "").strip()
        obj.orificio = request.form.get("orificio", "").strip()
        d = request.form.get("diametro", "").strip()
        k = request.form.get("kd", "").strip()
        obj.diametro = float(d) if d else None
        obj.kd       = float(k) if k else None
        obj.save()
        flash("Orificio guardado.", "success")
        return redirect(url_for("herramientas.vsv_orificos"))
    return render_template("herramientas/vsv_orificos_form.html", obj=obj, current_modelo_id=None)


@bp.route("/vsv-orificos/<int:item_id>/eliminar", methods=["POST"])
def vsv_orificos_del(item_id):
    from app.models.vsv_catalogo import obtener_vsv_orificio
    obj = obtener_vsv_orificio(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("herramientas.vsv_orificos"))
