from flask import Blueprint, render_template, request, redirect, url_for, flash, g
from app.models.modelo import obtener_modelo

bp = Blueprint("inspeccion", __name__, url_prefix="/modelos/<int:modelo_id>")


@bp.context_processor
def _ctx():
    return dict(sidebar_modelos=g.get("sidebar_modelos", []))


def _m(modelo_id):
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
    return m


# ── Inspecciones ──────────────────────────────────────────────────────────────
@bp.route("/inspecciones")
def lista_inspecciones(modelo_id):
    from app.models.inspeccion import listar_inspecciones
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    return render_template("inspeccion/list.html", modelo=m,
                           items=listar_inspecciones(modelo_id),
                           tipo="inspeccion", current_modelo_id=modelo_id)


@bp.route("/inspecciones/nueva", methods=["GET", "POST"])
@bp.route("/inspecciones/<int:item_id>/editar", methods=["GET", "POST"])
def form_inspeccion(modelo_id, item_id=None):
    from app.models.inspeccion import Inspeccion, obtener_inspeccion
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_inspeccion(item_id) if item_id else Inspeccion(modelo_id=modelo_id)
    if request.method == "POST":
        if not request.form.get("fecha", "").strip():
            flash("La fecha es obligatoria.", "danger")
        else:
            obj.fecha             = request.form.get("fecha", "").strip()
            obj.tipo              = request.form.get("tipo", "").strip()
            obj.inspector         = request.form.get("inspector", "").strip()
            obj.resultado         = request.form.get("resultado", "").strip()
            obj.observaciones     = request.form.get("observaciones", "").strip()
            obj.fecha_vencimiento = request.form.get("fecha_vencimiento", "").strip()
            obj.nro_acta          = request.form.get("nro_acta", "").strip()
            obj.save()
            flash("Inspección guardada.", "success")
            return redirect(url_for("inspeccion.lista_inspecciones", modelo_id=modelo_id))
    return render_template("inspeccion/form_inspeccion.html", modelo=m, obj=obj,
                           current_modelo_id=modelo_id)


@bp.route("/inspecciones/<int:item_id>/eliminar", methods=["POST"])
def del_inspeccion(modelo_id, item_id):
    from app.models.inspeccion import obtener_inspeccion
    obj = obtener_inspeccion(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("inspeccion.lista_inspecciones", modelo_id=modelo_id))


# ── Pruebas hidrostáticas ─────────────────────────────────────────────────────
@bp.route("/pruebas-h")
def lista_pruebas_h(modelo_id):
    from app.models.prueba_h import listar_pruebas_h
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    return render_template("inspeccion/list.html", modelo=m,
                           items=listar_pruebas_h(modelo_id),
                           tipo="prueba_h", current_modelo_id=modelo_id)


@bp.route("/pruebas-h/nueva", methods=["GET", "POST"])
@bp.route("/pruebas-h/<int:item_id>/editar", methods=["GET", "POST"])
def form_prueba_h(modelo_id, item_id=None):
    from app.models.prueba_h import PruebaH, obtener_prueba_h
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_prueba_h(item_id) if item_id else PruebaH(modelo_id=modelo_id)
    if request.method == "POST":
        if not request.form.get("fecha", "").strip():
            flash("La fecha es obligatoria.", "danger")
        else:
            obj.fecha          = request.form.get("fecha", "").strip()
            obj.presion_prueba = float(request.form.get("presion_prueba") or 0)
            obj.duracion       = int(request.form.get("duracion") or 0)
            obj.temp_fluido    = float(request.form.get("temp_fluido") or 0)
            obj.fluido         = request.form.get("fluido", "").strip()
            obj.resultado      = request.form.get("resultado", "").strip()
            obj.observaciones  = request.form.get("observaciones", "").strip()
            obj.save()
            flash("Prueba hidrostática guardada.", "success")
            return redirect(url_for("inspeccion.lista_pruebas_h", modelo_id=modelo_id))
    return render_template("inspeccion/form_prueba_h.html", modelo=m, obj=obj,
                           current_modelo_id=modelo_id)


@bp.route("/pruebas-h/<int:item_id>/eliminar", methods=["POST"])
def del_prueba_h(modelo_id, item_id):
    from app.models.prueba_h import obtener_prueba_h
    obj = obtener_prueba_h(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("inspeccion.lista_pruebas_h", modelo_id=modelo_id))


# ── Pruebas neumáticas ────────────────────────────────────────────────────────
@bp.route("/pruebas-n")
def lista_pruebas_n(modelo_id):
    from app.models.prueba_n import listar_pruebas_n
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    return render_template("inspeccion/list.html", modelo=m,
                           items=listar_pruebas_n(modelo_id),
                           tipo="prueba_n", current_modelo_id=modelo_id)


@bp.route("/pruebas-n/nueva", methods=["GET", "POST"])
@bp.route("/pruebas-n/<int:item_id>/editar", methods=["GET", "POST"])
def form_prueba_n(modelo_id, item_id=None):
    from app.models.prueba_n import PruebaN, obtener_prueba_n
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_prueba_n(item_id) if item_id else PruebaN(modelo_id=modelo_id)
    if request.method == "POST":
        if not request.form.get("fecha", "").strip():
            flash("La fecha es obligatoria.", "danger")
        else:
            obj.fecha          = request.form.get("fecha", "").strip()
            obj.presion_prueba = float(request.form.get("presion_prueba") or 0)
            obj.duracion       = int(request.form.get("duracion") or 0)
            obj.resultado      = request.form.get("resultado", "").strip()
            obj.observaciones  = request.form.get("observaciones", "").strip()
            obj.save()
            flash("Prueba neumática guardada.", "success")
            return redirect(url_for("inspeccion.lista_pruebas_n", modelo_id=modelo_id))
    return render_template("inspeccion/form_prueba_n.html", modelo=m, obj=obj,
                           current_modelo_id=modelo_id)


@bp.route("/pruebas-n/<int:item_id>/eliminar", methods=["POST"])
def del_prueba_n(modelo_id, item_id):
    from app.models.prueba_n import obtener_prueba_n
    obj = obtener_prueba_n(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("inspeccion.lista_pruebas_n", modelo_id=modelo_id))


# ── Medición espesores ────────────────────────────────────────────────────────
@bp.route("/med-espesores")
def lista_med_esp(modelo_id):
    from app.models.medicion_esp import listar_mediciones_esp
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    return render_template("inspeccion/list.html", modelo=m,
                           items=listar_mediciones_esp(modelo_id),
                           tipo="med_esp", current_modelo_id=modelo_id)


@bp.route("/med-espesores/nueva", methods=["GET", "POST"])
@bp.route("/med-espesores/<int:item_id>/editar", methods=["GET", "POST"])
def form_med_esp(modelo_id, item_id=None):
    from app.models.medicion_esp import MedicionEsp, obtener_medicion_esp
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_medicion_esp(item_id) if item_id else MedicionEsp(modelo_id=modelo_id)
    if request.method == "POST":
        if not request.form.get("fecha", "").strip():
            flash("La fecha es obligatoria.", "danger")
        else:
            obj.fecha       = request.form.get("fecha", "").strip()
            obj.inspector   = request.form.get("inspector", "").strip()
            obj.equipo_med  = request.form.get("equipo_med", "").strip()
            obj.nro_acta    = request.form.get("nro_acta", "").strip()
            obj.resultado   = request.form.get("resultado", "").strip()
            obj.observaciones = request.form.get("observaciones", "").strip()
            for i in range(1,5):
                for j in range(1,5):
                    setattr(obj, f"e{i}{j}", float(request.form.get(f"e{i}{j}") or 0))
            for i in range(1,3):
                for j in range(1,7):
                    setattr(obj, f"c{i}{j}", float(request.form.get(f"c{i}{j}") or 0))
            obj.save()
            flash("Medición de espesores guardada.", "success")
            return redirect(url_for("inspeccion.lista_med_esp", modelo_id=modelo_id))
    return render_template("inspeccion/form_med_esp.html", modelo=m, obj=obj,
                           current_modelo_id=modelo_id)


@bp.route("/med-espesores/<int:item_id>/eliminar", methods=["POST"])
def del_med_esp(modelo_id, item_id):
    from app.models.medicion_esp import obtener_medicion_esp
    obj = obtener_medicion_esp(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("inspeccion.lista_med_esp", modelo_id=modelo_id))


# ── Medición dureza ───────────────────────────────────────────────────────────
@bp.route("/med-dureza")
def lista_med_dur(modelo_id):
    from app.models.medicion_dur import listar_mediciones_dur
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    return render_template("inspeccion/list.html", modelo=m,
                           items=listar_mediciones_dur(modelo_id),
                           tipo="med_dur", current_modelo_id=modelo_id)


@bp.route("/med-dureza/nueva", methods=["GET", "POST"])
@bp.route("/med-dureza/<int:item_id>/editar", methods=["GET", "POST"])
def form_med_dur(modelo_id, item_id=None):
    from app.models.medicion_dur import MedicionDur, obtener_medicion_dur
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_medicion_dur(item_id) if item_id else MedicionDur(modelo_id=modelo_id)
    if request.method == "POST":
        if not request.form.get("fecha", "").strip():
            flash("La fecha es obligatoria.", "danger")
        else:
            obj.fecha       = request.form.get("fecha", "").strip()
            obj.inspector   = request.form.get("inspector", "").strip()
            obj.equipo_med  = request.form.get("equipo_med", "").strip()
            obj.escala      = request.form.get("escala", "").strip()
            obj.nro_acta    = request.form.get("nro_acta", "").strip()
            obj.resultado   = request.form.get("resultado", "").strip()
            obj.observaciones = request.form.get("observaciones", "").strip()
            for i in range(1,3):
                for j in range(1,5):
                    setattr(obj, f"e{i}{j}", float(request.form.get(f"e{i}{j}") or 0))
                    setattr(obj, f"c{i}{j}", float(request.form.get(f"c{i}{j}") or 0))
            obj.save()
            flash("Medición de dureza guardada.", "success")
            return redirect(url_for("inspeccion.lista_med_dur", modelo_id=modelo_id))
    return render_template("inspeccion/form_med_dur.html", modelo=m, obj=obj,
                           current_modelo_id=modelo_id)


@bp.route("/med-dureza/<int:item_id>/eliminar", methods=["POST"])
def del_med_dur(modelo_id, item_id):
    from app.models.medicion_dur import obtener_medicion_dur
    obj = obtener_medicion_dur(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("inspeccion.lista_med_dur", modelo_id=modelo_id))


# ── Actas de verificación ─────────────────────────────────────────────────────
@bp.route("/actas-ver")
def lista_actas_ver(modelo_id):
    from app.models.acta_ver import listar_actas_ver
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    return render_template("inspeccion/list.html", modelo=m,
                           items=listar_actas_ver(modelo_id),
                           tipo="acta_ver", current_modelo_id=modelo_id)


@bp.route("/actas-ver/nueva", methods=["GET", "POST"])
@bp.route("/actas-ver/<int:item_id>/editar", methods=["GET", "POST"])
def form_acta_ver(modelo_id, item_id=None):
    from app.models.acta_ver import ActaVer, obtener_acta_ver
    m = _m(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_acta_ver(item_id) if item_id else ActaVer(modelo_id=modelo_id)
    if request.method == "POST":
        if not request.form.get("fecha", "").strip():
            flash("La fecha es obligatoria.", "danger")
        else:
            for f in ["fecha","nro_acta","inspector","nro_matricula","marco","resultado",
                      "observaciones","ref_inspeccion","ref_prueba_h","ref_prueba_n",
                      "ref_espesores","ref_dureza","ref_valvula"]:
                setattr(obj, f, request.form.get(f, "").strip())
            obj.save()
            flash("Acta de verificación guardada.", "success")
            return redirect(url_for("inspeccion.lista_actas_ver", modelo_id=modelo_id))
    return render_template("inspeccion/form_acta_ver.html", modelo=m, obj=obj,
                           current_modelo_id=modelo_id)


@bp.route("/actas-ver/<int:item_id>/eliminar", methods=["POST"])
def del_acta_ver(modelo_id, item_id):
    from app.models.acta_ver import obtener_acta_ver
    obj = obtener_acta_ver(item_id)
    if obj: obj.delete(); flash("Eliminado.", "success")
    return redirect(url_for("inspeccion.lista_actas_ver", modelo_id=modelo_id))
