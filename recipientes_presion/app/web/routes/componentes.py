from flask import Blueprint, render_template, request, redirect, url_for, flash, g, jsonify
from app.models.modelo import obtener_modelo
from app.models.material import listar_materiales, tension_admisible

bp = Blueprint("componentes", __name__, url_prefix="/modelos/<int:modelo_id>")


@bp.context_processor
def _ctx():
    return dict(sidebar_grupos=g.get("sidebar_grupos", []))


def _modelo_or_404(modelo_id):
    m = obtener_modelo(modelo_id)
    if not m:
        flash("Recipiente no encontrado.", "danger")
    return m


# ── Envolvente ────────────────────────────────────────────────────────────────
@bp.route("/envolvente", methods=["GET", "POST"])
def envolvente(modelo_id):
    from app.models.envolvente import Envolvente, obtener_envolvente
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_envolvente(modelo_id) or Envolvente(modelo_id=modelo_id)
    mats = listar_materiales()
    if request.method == "POST":
        obj.diametro         = float(request.form.get("diametro") or 0)
        obj.longitud         = float(request.form.get("longitud") or 0)
        obj.material         = request.form.get("material", "")
        obj.eficiencia       = float(request.form.get("eficiencia") or 1.0)
        obj.tipo_soldadura   = request.form.get("tipo_soldadura", "")
        obj.metodo_soldadura = request.form.get("metodo_soldadura", "")
        obj.radio_soldadura  = request.form.get("radio_soldadura", "")
        obj.espesor_nom      = float(request.form.get("espesor_nom") or 0)
        # recalculate
        P = m.presion_max * 0.1
        S = tension_admisible(obj.material, m.temp_max) or 0
        if P > 0 and obj.diametro > 0 and S > 0:
            obj.espesor_calc = Envolvente.calcular_espesor(P, obj.diametro, S, obj.eficiencia)
        t = obj.espesor_nom if obj.espesor_nom > 0 else obj.espesor_calc
        if obj.diametro > 0 and obj.longitud > 0:
            obj.desarrollo  = Envolvente.calcular_desarrollo(obj.diametro, obj.longitud, t)
            obj.capacidad   = Envolvente.calcular_capacidad(obj.diametro, obj.longitud)
            obj.peso        = Envolvente.calcular_peso(obj.diametro, obj.longitud, t)
        obj.save()
        flash("Envolvente guardada.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("componentes/envolvente.html", modelo=m, obj=obj,
                           materiales=mats, current_modelo_id=modelo_id)


# ── API: recalculate envolvente ───────────────────────────────────────────────
@bp.route("/api/calc_env", methods=["POST"])
def api_calc_env(modelo_id):
    from app.models.envolvente import Envolvente
    m = obtener_modelo(modelo_id)
    if not m: return jsonify({}), 404
    P    = m.presion_max * 0.1
    D    = float(request.json.get("diametro") or 0)
    L    = float(request.json.get("longitud") or 0)
    mat  = request.json.get("material", "")
    eta  = float(request.json.get("eficiencia") or 1.0)
    tnom = float(request.json.get("espesor_nom") or 0)
    S = tension_admisible(mat, m.temp_max)
    if not S or D <= 0:
        return jsonify({"S": None, "espesor_calc": None})
    tc = Envolvente.calcular_espesor(P, D, S, eta)
    t  = tnom if tnom > 0 else tc
    res = {"S": round(S, 2), "espesor_calc": round(tc, 3)}
    if L > 0:
        res["desarrollo"] = round(Envolvente.calcular_desarrollo(D, L, t), 4)
        res["capacidad"]  = round(Envolvente.calcular_capacidad(D, L), 5)
        res["peso"]       = round(Envolvente.calcular_peso(D, L, t), 1)
    return jsonify(res)


# ── API: recalculate cabeza elíptica ─────────────────────────────────────────
@bp.route("/api/calc_elipt", methods=["POST"])
def api_calc_elipt(modelo_id):
    from app.models.cabeza_elipt import CabezaElipt
    m = obtener_modelo(modelo_id)
    if not m: return jsonify({}), 404
    P       = m.presion_max * 0.1
    D       = float(request.json.get("diametro") or 0)
    pollera = float(request.json.get("pollera") or 0)
    mat     = request.json.get("material", "")
    eta     = float(request.json.get("eficiencia") or 1.0)
    tnom    = float(request.json.get("espesor_nom") or 0)
    S = tension_admisible(mat, m.temp_max)
    if not S or D <= 0:
        return jsonify({"S": None, "espesor_calc": None})
    tc = CabezaElipt.calcular_espesor(P, D, S, eta)
    t  = tnom if tnom > 0 else tc
    return jsonify({
        "S":           round(S, 2),
        "espesor_calc": round(tc, 3),
        "desarrollo":  round(CabezaElipt.calcular_desarrollo(D, pollera, t), 4),
        "capacidad":   round(CabezaElipt.calcular_capacidad(D), 5),
        "peso":        round(CabezaElipt.calcular_peso(D, pollera, t), 1),
    })


# ── API: recalculate cabeza cónica ───────────────────────────────────────────
@bp.route("/api/calc_conic", methods=["POST"])
def api_calc_conic(modelo_id):
    from app.models.cabeza_conic import CabezaConic
    m = obtener_modelo(modelo_id)
    if not m: return jsonify({}), 404
    P          = m.presion_max * 0.1
    diam_mayor = float(request.json.get("diam_mayor") or 0)
    diam_menor = float(request.json.get("diam_menor") or 0)
    altura     = float(request.json.get("altura") or 0)
    mat        = request.json.get("material", "")
    eta        = float(request.json.get("eficiencia") or 1.0)
    tnom       = float(request.json.get("espesor_nom") or 0)
    S = tension_admisible(mat, m.temp_max)
    if not S or diam_mayor <= 0:
        return jsonify({"S": None, "espesor_calc": None})
    tc = CabezaConic.calcular_espesor(P, diam_mayor, diam_menor, altura, S, eta)
    t  = tnom if tnom > 0 else tc
    res = {"S": round(S, 2), "espesor_calc": round(tc, 3)}
    if diam_mayor > 0 and altura > 0:
        res["desarrollo"] = round(CabezaConic.calcular_desarrollo(diam_mayor, diam_menor, altura, t), 4)
        res["capacidad"]  = round(CabezaConic.calcular_capacidad(diam_mayor, diam_menor, altura), 5)
        res["peso"]       = round(CabezaConic.calcular_peso(diam_mayor, diam_menor, altura, t), 1)
    return jsonify(res)


# ── API: recalculate cabeza torisférica ──────────────────────────────────────
@bp.route("/api/calc_toris", methods=["POST"])
def api_calc_toris(modelo_id):
    from app.models.cabeza_toris import CabezaToris
    m = obtener_modelo(modelo_id)
    if not m: return jsonify({}), 404
    P            = m.presion_max * 0.1
    D            = float(request.json.get("diametro") or 0)
    radio_corona = float(request.json.get("radio_corona") or 0)
    radio_torico = float(request.json.get("radio_torico") or 0)
    pollera      = float(request.json.get("pollera") or 0)
    mat          = request.json.get("material", "")
    eta          = float(request.json.get("eficiencia") or 1.0)
    tnom         = float(request.json.get("espesor_nom") or 0)
    S = tension_admisible(mat, m.temp_max)
    if not S or D <= 0:
        return jsonify({"S": None, "espesor_calc": None})
    tc = CabezaToris.calcular_espesor(P, D, radio_corona, radio_torico, S, eta)
    t  = tnom if tnom > 0 else tc
    res = {"S": round(S, 2), "espesor_calc": round(tc, 3)}
    if D > 0:
        res["desarrollo"] = round(CabezaToris.calcular_desarrollo(D, radio_corona, radio_torico, pollera, t), 4)
        res["capacidad"]  = round(CabezaToris.calcular_capacidad(D, radio_corona, radio_torico, pollera), 5)
        res["peso"]       = round(CabezaToris.calcular_peso(D, radio_corona, radio_torico, pollera, t), 1)
    return jsonify(res)


# ── API: recalculate cabeza esférica ─────────────────────────────────────────
@bp.route("/api/calc_esfer", methods=["POST"])
def api_calc_esfer(modelo_id):
    from app.models.cabeza_esfer import CabezaEsfer
    m = obtener_modelo(modelo_id)
    if not m: return jsonify({}), 404
    P    = m.presion_max * 0.1
    R    = float(request.json.get("radio") or 0)
    mat  = request.json.get("material", "")
    eta  = float(request.json.get("eficiencia") or 1.0)
    tnom = float(request.json.get("espesor_nom") or 0)
    S = tension_admisible(mat, m.temp_max)
    if not S or R <= 0:
        return jsonify({"S": None, "espesor_calc": None})
    tc = CabezaEsfer.calcular_espesor(P, R * 2, S, eta)
    t  = tnom if tnom > 0 else tc
    return jsonify({
        "S":            round(S, 2),
        "espesor_calc": round(tc, 3),
        "desarrollo":   round(CabezaEsfer.calcular_desarrollo(R, t), 4),
        "capacidad":    round(CabezaEsfer.calcular_capacidad(R), 5),
        "peso":         round(CabezaEsfer.calcular_peso(R, t), 1),
    })


# ── API: recalculate tapa plana ──────────────────────────────────────────────
@bp.route("/api/calc_tapa", methods=["POST"])
def api_calc_tapa(modelo_id):
    from app.models.tapa import TapaPlana
    m = obtener_modelo(modelo_id)
    if not m: return jsonify({}), 404
    P    = m.presion_max * 0.1
    D    = float(request.json.get("diametro") or 0)
    mat  = request.json.get("material", "")
    eta  = float(request.json.get("eficiencia") or 1.0)
    tnom = float(request.json.get("espesor_nom") or 0)
    S = tension_admisible(mat, m.temp_max)
    if not S or D <= 0:
        return jsonify({"S": None, "espesor_calc": None})
    tc = TapaPlana.calcular_espesor(P, D, S, eta)
    t  = tnom if tnom > 0 else tc
    return jsonify({
        "S":            round(S, 2),
        "espesor_calc": round(tc, 3),
        "peso":         round(TapaPlana.calcular_peso(D, t), 1),
    })


# ── API: recalculate placa tubular ───────────────────────────────────────────
@bp.route("/api/calc_placa", methods=["POST"])
def api_calc_placa(modelo_id):
    from app.models.placa import PlacaTubular
    m = obtener_modelo(modelo_id)
    if not m: return jsonify({}), 404
    P        = m.presion_max * 0.1
    D0       = float(request.json.get("D0") or 0)
    d        = float(request.json.get("d") or 0)
    factor_k = float(request.json.get("factor_k") or 1.0)
    mat      = request.json.get("material", "")
    eta      = float(request.json.get("eficiencia") or 1.0)
    tnom     = float(request.json.get("espesor_nom") or 0)
    S = tension_admisible(mat, m.temp_max)
    if not S or D0 <= 0:
        return jsonify({"S": None, "espesor_calc": None})
    tc = PlacaTubular.calcular_espesor(P, D0, d, S, eta, factor_k)
    t  = tnom if tnom > 0 else tc
    return jsonify({
        "S":            round(S, 2),
        "espesor_calc": round(tc, 3),
        "desarrollo":   round(PlacaTubular.calcular_desarrollo(D0, t), 4),
        "peso":         round(PlacaTubular.calcular_peso(D0, t), 1),
    })


# ── Cabeza elíptica ───────────────────────────────────────────────────────────
@bp.route("/cabeza-elipt", methods=["GET", "POST"])
def cabeza_elipt(modelo_id):
    from app.models.cabeza_elipt import CabezaElipt, obtener_cabeza_elipt
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_cabeza_elipt(modelo_id) or CabezaElipt(modelo_id=modelo_id)
    if request.method == "POST":
        obj.cantidad    = int(request.form.get("cantidad") or 1)
        obj.diametro    = float(request.form.get("diametro") or 0)
        obj.pollera     = float(request.form.get("pollera") or 0)
        obj.eficiencia  = float(request.form.get("eficiencia") or 1.0)
        obj.material    = request.form.get("material", "")
        obj.espesor_nom = float(request.form.get("espesor_nom") or 0)
        P = m.presion_max * 0.1
        S = tension_admisible(obj.material, m.temp_max) or 0
        if P > 0 and obj.diametro > 0 and S > 0:
            obj.espesor_calc = CabezaElipt.calcular_espesor(P, obj.diametro, S, obj.eficiencia)
        t = obj.espesor_nom if obj.espesor_nom > 0 else obj.espesor_calc
        if obj.diametro > 0:
            obj.desarrollo = CabezaElipt.calcular_desarrollo(obj.diametro, obj.pollera, t)
            obj.capacidad  = CabezaElipt.calcular_capacidad(obj.diametro)
            obj.peso       = CabezaElipt.calcular_peso(obj.diametro, obj.pollera, t)
        obj.save()
        flash("Cabeza elíptica guardada.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("componentes/cabeza_elipt.html", modelo=m, obj=obj,
                           materiales=listar_materiales(), current_modelo_id=modelo_id)


# ── Cabeza cónica ─────────────────────────────────────────────────────────────
@bp.route("/cabeza-conic", methods=["GET", "POST"])
def cabeza_conic(modelo_id):
    from app.models.cabeza_conic import CabezaConic, obtener_cabeza_conic
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_cabeza_conic(modelo_id) or CabezaConic(modelo_id=modelo_id)
    if request.method == "POST":
        obj.cantidad    = int(request.form.get("cantidad") or 1)
        obj.diam_mayor  = float(request.form.get("diam_mayor") or 0)
        obj.diam_menor  = float(request.form.get("diam_menor") or 0)
        obj.altura      = float(request.form.get("altura") or 0)
        obj.eficiencia  = float(request.form.get("eficiencia") or 1.0)
        obj.material    = request.form.get("material", "")
        obj.espesor_nom = float(request.form.get("espesor_nom") or 0)
        P = m.presion_max * 0.1
        S = tension_admisible(obj.material, m.temp_max) or 0
        if P > 0 and obj.diam_mayor > 0 and S > 0:
            obj.espesor_calc = CabezaConic.calcular_espesor(P, obj.diam_mayor, obj.diam_menor, obj.altura, S, obj.eficiencia)
        t = obj.espesor_nom if obj.espesor_nom > 0 else obj.espesor_calc
        if obj.diam_mayor > 0 and obj.altura > 0:
            obj.desarrollo = CabezaConic.calcular_desarrollo(obj.diam_mayor, obj.diam_menor, obj.altura, t)
            obj.capacidad  = CabezaConic.calcular_capacidad(obj.diam_mayor, obj.diam_menor, obj.altura)
            obj.peso       = CabezaConic.calcular_peso(obj.diam_mayor, obj.diam_menor, obj.altura, t)
        obj.save()
        flash("Cabeza cónica guardada.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("componentes/cabeza_conic.html", modelo=m, obj=obj,
                           materiales=listar_materiales(), current_modelo_id=modelo_id)


# ── Cabeza torisférica ────────────────────────────────────────────────────────
@bp.route("/cabeza-toris", methods=["GET", "POST"])
def cabeza_toris(modelo_id):
    from app.models.cabeza_toris import CabezaToris, obtener_cabeza_toris
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_cabeza_toris(modelo_id) or CabezaToris(modelo_id=modelo_id)
    if request.method == "POST":
        obj.cantidad      = int(request.form.get("cantidad") or 1)
        obj.diametro      = float(request.form.get("diametro") or 0)
        obj.radio_corona  = float(request.form.get("radio_corona") or 0)
        obj.radio_torico  = float(request.form.get("radio_torico") or 0)
        obj.pollera       = float(request.form.get("pollera") or 0)
        obj.eficiencia    = float(request.form.get("eficiencia") or 1.0)
        obj.material      = request.form.get("material", "")
        obj.espesor_nom   = float(request.form.get("espesor_nom") or 0)
        P = m.presion_max * 0.1
        S = tension_admisible(obj.material, m.temp_max) or 0
        if P > 0 and obj.diametro > 0 and S > 0:
            obj.espesor_calc = CabezaToris.calcular_espesor(P, obj.diametro, obj.radio_corona, obj.radio_torico, S, obj.eficiencia)
        t = obj.espesor_nom if obj.espesor_nom > 0 else obj.espesor_calc
        if obj.diametro > 0:
            obj.desarrollo = CabezaToris.calcular_desarrollo(obj.diametro, obj.radio_corona, obj.radio_torico, obj.pollera, t)
            obj.capacidad  = CabezaToris.calcular_capacidad(obj.diametro, obj.radio_corona, obj.radio_torico, obj.pollera)
            obj.peso       = CabezaToris.calcular_peso(obj.diametro, obj.radio_corona, obj.radio_torico, obj.pollera, t)
        obj.save()
        flash("Cabeza torisférica guardada.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("componentes/cabeza_toris.html", modelo=m, obj=obj,
                           materiales=listar_materiales(), current_modelo_id=modelo_id)


# ── Cabeza esférica ───────────────────────────────────────────────────────────
@bp.route("/cabeza-esfer", methods=["GET", "POST"])
def cabeza_esfer(modelo_id):
    from app.models.cabeza_esfer import CabezaEsfer, obtener_cabeza_esfer
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_cabeza_esfer(modelo_id) or CabezaEsfer(modelo_id=modelo_id)
    if request.method == "POST":
        obj.cantidad    = int(request.form.get("cantidad") or 1)
        obj.radio       = float(request.form.get("radio") or 0)
        obj.eficiencia  = float(request.form.get("eficiencia") or 1.0)
        obj.material    = request.form.get("material", "")
        obj.espesor_nom = float(request.form.get("espesor_nom") or 0)
        P = m.presion_max * 0.1
        S = tension_admisible(obj.material, m.temp_max) or 0
        if P > 0 and obj.radio > 0 and S > 0:
            obj.espesor_calc = CabezaEsfer.calcular_espesor(P, obj.radio * 2, S, obj.eficiencia)
        t = obj.espesor_nom if obj.espesor_nom > 0 else obj.espesor_calc
        if obj.radio > 0:
            obj.desarrollo = CabezaEsfer.calcular_desarrollo(obj.radio, t)
            obj.capacidad  = CabezaEsfer.calcular_capacidad(obj.radio)
            obj.peso       = CabezaEsfer.calcular_peso(obj.radio, t)
        obj.save()
        flash("Cabeza esférica guardada.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("componentes/cabeza_esfer.html", modelo=m, obj=obj,
                           materiales=listar_materiales(), current_modelo_id=modelo_id)


# ── Tapa plana ────────────────────────────────────────────────────────────────
@bp.route("/tapa", methods=["GET", "POST"])
def tapa(modelo_id):
    from app.models.tapa import TapaPlana, obtener_tapa
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_tapa(modelo_id) or TapaPlana(modelo_id=modelo_id)
    if request.method == "POST":
        obj.cantidad    = int(request.form.get("cantidad") or 1)
        obj.diametro    = float(request.form.get("diametro") or 0)
        obj.tipo_union  = request.form.get("tipo_union", "")
        obj.eficiencia  = float(request.form.get("eficiencia") or 1.0)
        obj.material    = request.form.get("material", "")
        obj.espesor_nom = float(request.form.get("espesor_nom") or 0)
        P = m.presion_max * 0.1
        S = tension_admisible(obj.material, m.temp_max) or 0
        if P > 0 and obj.diametro > 0 and S > 0:
            obj.espesor_calc = TapaPlana.calcular_espesor(P, obj.diametro, S, obj.eficiencia)
        t = obj.espesor_nom if obj.espesor_nom > 0 else obj.espesor_calc
        if obj.diametro > 0:
            obj.peso = TapaPlana.calcular_peso(obj.diametro, t)
        obj.save()
        flash("Tapa plana guardada.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("componentes/tapa.html", modelo=m, obj=obj,
                           materiales=listar_materiales(), current_modelo_id=modelo_id)


# ── Placa tubular ─────────────────────────────────────────────────────────────
@bp.route("/placa", methods=["GET", "POST"])
def placa(modelo_id):
    from app.models.placa import PlacaTubular, obtener_placa
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_placa(modelo_id) or PlacaTubular(modelo_id=modelo_id)
    if request.method == "POST":
        obj.cantidad    = int(request.form.get("cantidad") or 1)
        obj.D0          = float(request.form.get("D0") or 0)
        obj.d           = float(request.form.get("d") or 0)
        obj.tipo_placa  = request.form.get("tipo_placa", "")
        obj.factor_k    = float(request.form.get("factor_k") or 1.0)
        obj.eficiencia  = float(request.form.get("eficiencia") or 1.0)
        obj.material    = request.form.get("material", "")
        obj.espesor_nom = float(request.form.get("espesor_nom") or 0)
        obj.espesor_env = float(request.form.get("espesor_env") or 0)
        P = m.presion_max * 0.1
        S = tension_admisible(obj.material, m.temp_max) or 0
        if P > 0 and obj.D0 > 0 and S > 0:
            obj.espesor_calc = PlacaTubular.calcular_espesor(P, obj.D0, obj.d, S, obj.eficiencia, obj.factor_k)
        t = obj.espesor_nom if obj.espesor_nom > 0 else obj.espesor_calc
        if obj.D0 > 0:
            obj.desarrollo = PlacaTubular.calcular_desarrollo(obj.D0, t)
            obj.peso       = PlacaTubular.calcular_peso(obj.D0, t)
        obj.save()
        flash("Placa tubular guardada.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("componentes/placa.html", modelo=m, obj=obj,
                           materiales=listar_materiales(), current_modelo_id=modelo_id)


# ── Bridas ────────────────────────────────────────────────────────────────────
@bp.route("/bridas")
def bridas(modelo_id):
    from app.models.brida import listar_bridas
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    return render_template("componentes/brida_list.html", modelo=m,
                           bridas=listar_bridas(modelo_id), current_modelo_id=modelo_id)


@bp.route("/bridas/nueva", methods=["GET", "POST"])
@bp.route("/bridas/<int:brida_id>/editar", methods=["GET", "POST"])
def brida_form(modelo_id, brida_id=None):
    from app.models.brida import Brida, obtener_brida, listar_bridas, calcular_brida, ALL_SKETCHES, sketch_to_loi
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    if brida_id:
        br = obtener_brida(brida_id)
    else:
        nro = max((b.nro for b in listar_bridas(modelo_id)), default=0) + 1
        br = Brida(modelo_id=modelo_id, nro=nro)
    if request.method == "POST":
        action = request.form.get("action", "save")
        _fill_brida(br, request.form)
        if action == "calcular":
            try:
                calcular_brida(br)
                flash("Cálculo realizado correctamente.", "success")
            except Exception as e:
                flash(f"Error en cálculo: {e}", "danger")
        else:
            br.save()
            flash("Brida guardada.", "success")
            return redirect(url_for("componentes.bridas", modelo_id=modelo_id))
    return render_template("componentes/brida_form.html", modelo=m, br=br,
                           sketches=ALL_SKETCHES,
                           materiales=listar_materiales(), current_modelo_id=modelo_id)


@bp.route("/bridas/<int:brida_id>/eliminar", methods=["POST"])
def brida_eliminar(modelo_id, brida_id):
    from app.models.brida import obtener_brida
    br = obtener_brida(brida_id)
    if br: br.delete(); flash("Brida eliminada.", "success")
    return redirect(url_for("componentes.bridas", modelo_id=modelo_id))


# ── Soldadura ─────────────────────────────────────────────────────────────────
@bp.route("/soldadura", methods=["GET", "POST"])
def soldadura(modelo_id):
    from app.models.soldadura_insp import SoldaduraInsp, obtener_soldadura
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_soldadura(modelo_id) or SoldaduraInsp(modelo_id=modelo_id)
    if request.method == "POST":
        for f in ["long_tipo","long_metodo","long_radiografiado","long_refuerzos","long_otros",
                  "circ_tipo","circ_metodo","circ_radiografiado","circ_refuerzos","circ_otros",
                  "alivio_tipo","alivio_metodo","notas"]:
            setattr(obj, f, request.form.get(f, "").strip())
        obj.save()
        flash("Soldaduras guardadas.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("componentes/soldadura.html", modelo=m, obj=obj,
                           current_modelo_id=modelo_id)


# ── Válvula de seguridad ──────────────────────────────────────────────────────
@bp.route("/valvula", methods=["GET", "POST"])
def valvula(modelo_id):
    from app.models.valvula_seg import ValvulaSeg, obtener_valvula_seg
    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    obj = obtener_valvula_seg(modelo_id) or ValvulaSeg(modelo_id=modelo_id)
    if request.method == "POST":
        obj.cantidad          = int(request.form.get("cantidad") or 1)
        obj.marca             = request.form.get("marca", "").strip()
        obj.modelo_vsv        = request.form.get("modelo_vsv", "").strip()
        obj.nro_serie         = request.form.get("nro_serie", "").strip()
        obj.orificio          = request.form.get("orificio", "").strip()
        obj.fluido            = request.form.get("fluido", "").strip()
        obj.presion_apertura  = float(request.form.get("presion_apertura") or 0)
        obj.presion_reposicion= float(request.form.get("presion_reposicion") or 0)
        obj.capacidad_descarga= float(request.form.get("capacidad_descarga") or 0)
        obj.fecha_calibracion = request.form.get("fecha_calibracion", "").strip()
        obj.prox_calibracion  = request.form.get("prox_calibracion", "").strip()
        obj.nro_cert_calib    = request.form.get("nro_cert_calib", "").strip()
        obj.nro_acta          = request.form.get("nro_acta", "").strip()
        obj.nro_acta_ver      = request.form.get("nro_acta_ver", "").strip()
        obj.presion_timbre    = float(request.form.get("presion_timbre") or 0)
        obj.fluido_cal        = request.form.get("fluido_cal", "").strip()
        obj.norma_cal         = request.form.get("norma_cal", "").strip()
        obj.manometro         = request.form.get("manometro", "").strip()
        obj.rango_mano        = request.form.get("rango_mano", "").strip()
        obj.taller            = request.form.get("taller", "").strip()
        obj.otras_rep         = request.form.get("otras_rep", "").strip()
        obj.limpieza          = "limpieza" in request.form
        obj.reem_obturador    = "reem_obturador" in request.form
        obj.reem_resorte      = "reem_resorte" in request.form
        obj.mec_asiento       = "mec_asiento" in request.form
        obj.mec_obturador     = "mec_obturador" in request.form
        obj.save()
        flash("Válvula de seguridad guardada.", "success")
        return redirect(url_for("modelos.dashboard", modelo_id=modelo_id))
    return render_template("componentes/valvula.html", modelo=m, obj=obj,
                           current_modelo_id=modelo_id)


# ── PSV Sizing ────────────────────────────────────────────────────────────────
@bp.route("/sizing", methods=["GET", "POST"])
def sizing(modelo_id):
    import json
    from app.models.valvula_seg import obtener_valvula_seg
    from app.models.fluido import listar_fluidos
    from app.models.valvula_sizing import size_gas, size_steam, size_liquid, API526_ORIFICES

    m = _modelo_or_404(modelo_id)
    if not m: return redirect(url_for("modelos.index"))
    vsv     = obtener_valvula_seg(modelo_id)
    fluidos = listar_fluidos()

    # Pre-fill defaults from vessel / existing valve record
    p_set_default = (vsv.presion_apertura if vsv and vsv.presion_apertura > 0
                     else m.presion_max)
    form_vals = {
        "servicio": "gas",
        "p_set": p_set_default, "accum": 10.0, "p_back": 0.0, "kd": 0.975,
        "fluido_id": "", "M": 28.97, "k": 1.40, "Z": 1.0,
        "T_gas": 50.0, "W_gas": 0.0,
        "T_steam": 180.0, "W_steam": 0.0,
        "G": 1.0, "Kw": 1.0, "Kv": 1.0, "Q": 0.0,
    }

    result = None
    error  = None

    if request.method == "POST":
        def _f(name, default=0.0): return float(request.form.get(name) or default)
        servicio = request.form.get("servicio", "gas")
        form_vals.update({
            "servicio": servicio,
            "p_set":    _f("p_set"), "accum": _f("accum", 10.0),
            "p_back":   _f("p_back"), "kd":   _f("kd", 0.975),
            "fluido_id": request.form.get("fluido_id", ""),
            "M": _f("M", 28.97), "k": _f("k", 1.40), "Z": _f("Z", 1.0),
            "T_gas": _f("T_gas", 50.0), "W_gas": _f("W_gas"),
            "T_steam": _f("T_steam", 180.0), "W_steam": _f("W_steam"),
            "G": _f("G", 1.0), "Kw": _f("Kw", 1.0), "Kv": _f("Kv", 1.0),
            "Q": _f("Q"),
        })
        try:
            Pset  = form_vals["p_set"]
            accum = form_vals["accum"] / 100.0
            Pback = form_vals["p_back"]
            Kd    = form_vals["kd"]
            if Pset <= 0:
                raise ValueError("Ingrese una presión de ajuste > 0.")
            if servicio == "gas":
                if form_vals["W_gas"] <= 0:
                    raise ValueError("Ingrese el caudal másico requerido (W).")
                result = size_gas(
                    W_kg_h=form_vals["W_gas"], k=form_vals["k"], M=form_vals["M"],
                    T_C=form_vals["T_gas"], Z=form_vals["Z"], Kd=Kd,
                    P_set_bar=Pset, P_back_bar=Pback, accum_pct=accum,
                )
                result["service"]      = "gas"
                result["capacity_str"] = f"{result['W_orifice']:.1f} kg/h"
                result["capacity_val"] = result["W_orifice"]
            elif servicio == "steam":
                if form_vals["W_steam"] <= 0:
                    raise ValueError("Ingrese el caudal másico requerido (W).")
                result = size_steam(
                    W_kg_h=form_vals["W_steam"], Kd=Kd,
                    P_set_bar=Pset, T_C=form_vals["T_steam"], accum_pct=accum,
                )
                result["service"]      = "steam"
                result["capacity_str"] = f"{result['W_orifice']:.1f} kg/h"
                result["capacity_val"] = result["W_orifice"]
            else:
                if form_vals["Q"] <= 0:
                    raise ValueError("Ingrese el caudal volumétrico requerido (Q).")
                result = size_liquid(
                    Q_lmin=form_vals["Q"], G=form_vals["G"], Kd=Kd,
                    P_set_bar=Pset, P_back_bar=Pback, accum_pct=accum,
                    Kw=form_vals["Kw"], Kv=form_vals["Kv"],
                )
                result["service"]      = "liquid"
                result["capacity_str"] = f"{result['Q_orifice']:.2f} L/min"
                result["capacity_val"] = result["Q_orifice"]
        except Exception as exc:
            error = str(exc)

    fluidos_json = json.dumps([
        {"id": f.id, "nombre": f.nombre,
         "M": f.M, "k": f.k, "Z": f.Z if f.Z else 1.0}
        for f in fluidos
    ])
    return render_template(
        "componentes/sizing.html",
        modelo=m, vsv=vsv, fluidos=fluidos,
        fluidos_json=fluidos_json, form_vals=form_vals,
        result=result, error=error,
        api526=API526_ORIFICES, current_modelo_id=modelo_id,
    )


@bp.route("/sizing/aplicar", methods=["POST"])
def sizing_aplicar(modelo_id):
    from app.models.valvula_seg import obtener_valvula_seg
    vsv = obtener_valvula_seg(modelo_id)
    if vsv:
        vsv.orificio          = request.form.get("orificio", "").strip()
        vsv.capacidad_descarga = round(float(request.form.get("capacidad") or 0), 2)
        vsv.save()
        flash(f"Orificio {vsv.orificio} y capacidad {vsv.capacidad_descarga:.1f} "
              "guardados en el registro de válvula.", "success")
    else:
        flash("No hay registro de válvula. Créelo primero desde Válvula de Seguridad.", "warning")
    return redirect(url_for("componentes.sizing", modelo_id=modelo_id))


def _fill_brida(br, form):
    from app.models.brida import sketch_to_loi
    br.nro           = int(form.get("nro") or 1)
    br.tipo_brida    = form.get("tipo_brida", "").strip()
    br.sketch        = form.get("sketch", "").strip()
    br.loi           = sketch_to_loi(br.sketch)
    br.funcion       = form.get("funcion", "").strip()
    br.plano         = form.get("plano", "").strip()
    br.revision      = form.get("revision", "").strip()
    br.fecha         = form.get("fecha", "").strip()
    br.P             = float(form.get("P") or 0)
    br.temp          = int(form.get("temp") or 0)
    br.cf            = float(form.get("cf") or 0)
    for f in ["A","B","C","G","go","g1","h"]:
        setattr(br, f, float(form.get(f) or 0))
    br.mater_brida   = form.get("mater_brida", "").strip()
    br.Sfa           = float(form.get("Sfa") or 0)
    br.Sfd           = float(form.get("Sfd") or 0)
    br.mater_cuello  = form.get("mater_cuello", "").strip()
    br.Sna           = float(form.get("Sna") or 0)
    br.Snd           = float(form.get("Snd") or 0)
    br.mater_bulon   = form.get("mater_bulon", "").strip()
    br.Sba           = float(form.get("Sba") or 0)
    br.Sbd           = float(form.get("Sbd") or 0)
    br.mater_junta   = form.get("mater_junta", "").strip()
    br.clase_junta   = form.get("clase_junta", "").strip()
    br.facing_sketch = form.get("facing_sketch", "").strip()
    br.m             = float(form.get("m") or 0)
    br.yo            = float(form.get("yo") or 0)
    br.columna       = form.get("columna", "").strip()
    br.N             = float(form.get("N") or 0)
    br.Wo            = float(form.get("Wo") or 0)
    br.Tn            = float(form.get("Tn") or 0)
    br.bo            = float(form.get("bo") or 0)
    br.b1            = float(form.get("b1") or 0)
    br.norma_bulon   = form.get("norma_bulon", "").strip()
    br.medida        = form.get("medida", "").strip()
    br.Abu           = float(form.get("Abu") or 0)
    br.Nb            = int(form.get("Nb") or 0)
    br.tnom          = float(form.get("tnom") or 0)
