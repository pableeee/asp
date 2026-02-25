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


# ── Bulones ────────────────────────────────────────────────────────────────────

@bp.route("/bulones")
def bulones():
    from app.models.bulon_catalogo import listar_bulones
    items = listar_bulones()
    return render_template("herramientas/bulones.html", items=items, current_modelo_id=None)


@bp.route("/bulones/nuevo", methods=["GET", "POST"])
@bp.route("/bulones/<int:item_id>/editar", methods=["GET", "POST"])
def bulones_form(item_id=None):
    from app.models.bulon_catalogo import BulonCatalogo, obtener_bulon
    obj = obtener_bulon(item_id) if item_id else BulonCatalogo()
    if request.method == "POST":
        obj.norma        = request.form.get("norma", "").strip()
        obj.denominacion = request.form.get("denominacion", "").strip()
        obj.dia_nom      = float(request.form.get("dia_nom") or 0)
        obj.dia_core     = float(request.form.get("dia_core") or 0)
        obj.hilos_pulg   = float(request.form.get("hilos_pulg") or 0)
        obj.root_area    = float(request.form.get("root_area") or 0)
        obj.save()
        flash("Bulón guardado.", "success")
        return redirect(url_for("herramientas.bulones"))
    return render_template("herramientas/bulones_form.html", obj=obj, current_modelo_id=None)


@bp.route("/bulones/<int:item_id>/eliminar", methods=["POST"])
def bulones_del(item_id):
    from app.models.bulon_catalogo import obtener_bulon
    obj = obtener_bulon(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("herramientas.bulones"))


# ── Juntas ─────────────────────────────────────────────────────────────────────

@bp.route("/juntas")
def juntas():
    from app.models.junta_catalogo import listar_juntas
    items = listar_juntas()
    return render_template("herramientas/juntas.html", items=items, current_modelo_id=None)


@bp.route("/juntas/nueva", methods=["GET", "POST"])
@bp.route("/juntas/<int:item_id>/editar", methods=["GET", "POST"])
def juntas_form(item_id=None):
    from app.models.junta_catalogo import JuntaCatalogo, obtener_junta
    obj = obtener_junta(item_id) if item_id else JuntaCatalogo()
    if request.method == "POST":
        obj.tipo     = request.form.get("tipo", "").strip()
        obj.esp_jta  = float(request.form.get("esp_jta") or 0)
        obj.factor_m = float(request.form.get("factor_m") or 0)
        obj.yo       = float(request.form.get("yo") or 0)
        obj.columna  = request.form.get("columna", "I").strip()
        obj.save()
        flash("Junta guardada.", "success")
        return redirect(url_for("herramientas.juntas"))
    return render_template("herramientas/juntas_form.html", obj=obj, current_modelo_id=None)


@bp.route("/juntas/<int:item_id>/eliminar", methods=["POST"])
def juntas_del(item_id):
    from app.models.junta_catalogo import obtener_junta
    obj = obtener_junta(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("herramientas.juntas"))


# ── Fluidos ────────────────────────────────────────────────────────────────────

@bp.route("/fluidos")
def fluidos():
    from app.models.fluido import listar_fluidos
    items = listar_fluidos()
    return render_template("herramientas/fluidos.html", items=items, current_modelo_id=None)


@bp.route("/fluidos/nuevo", methods=["GET", "POST"])
@bp.route("/fluidos/<int:item_id>/editar", methods=["GET", "POST"])
def fluidos_form(item_id=None):
    from app.models.fluido import Fluido, obtener_fluido
    obj = obtener_fluido(item_id) if item_id else Fluido()
    if request.method == "POST":
        obj.nombre      = request.form.get("nombre", "").strip()
        M = request.form.get("M", "").strip()
        k = request.form.get("k", "").strip()
        Z = request.form.get("Z", "").strip()
        sgg = request.form.get("sgg", "").strip()
        sgl = request.form.get("sgl", "").strip()
        pi  = request.form.get("punto_inf", "").strip()
        pe  = request.form.get("punto_ebul", "").strip()
        den = request.form.get("densidad", "").strip()
        obj.M         = float(M)   if M   else None
        obj.k         = float(k)   if k   else None
        obj.Z         = float(Z)   if Z   else 1.0
        obj.sgg       = float(sgg) if sgg else None
        obj.sgl       = float(sgl) if sgl else None
        obj.punto_inf  = float(pi) if pi  else None
        obj.punto_ebul = float(pe) if pe  else None
        obj.densidad   = float(den) if den else None
        obj.save()
        flash("Fluido guardado.", "success")
        return redirect(url_for("herramientas.fluidos"))
    return render_template("herramientas/fluidos_form.html", obj=obj, current_modelo_id=None)


@bp.route("/fluidos/<int:item_id>/eliminar", methods=["POST"])
def fluidos_del(item_id):
    from app.models.fluido import obtener_fluido
    obj = obtener_fluido(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("herramientas.fluidos"))
