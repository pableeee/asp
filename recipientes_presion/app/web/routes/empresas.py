from flask import Blueprint, render_template, request, redirect, url_for, flash, g
from app.models.empresa import Empresa, listar_empresas, obtener_empresa
from app.models.modelo import listar_modelos

bp = Blueprint("empresas", __name__)


@bp.context_processor
def _ctx():
    return dict(sidebar_modelos=g.get("sidebar_modelos", []), current_modelo_id=None)


@bp.route("/empresas/")
def lista():
    return render_template("empresas/list.html", empresas=listar_empresas())


@bp.route("/empresas/nueva", methods=["GET", "POST"])
def nueva():
    if request.method == "POST":
        nombre = request.form.get("nombre", "").strip()
        if not nombre:
            flash("El nombre es obligatorio.", "danger")
            return render_template("empresas/form.html", empresa=Empresa())
        e = Empresa(); _fill(e, request.form); e.save()
        flash(f"Empresa «{e.nombre}» creada.", "success")
        return redirect(url_for("empresas.lista"))
    return render_template("empresas/form.html", empresa=Empresa())


@bp.route("/empresas/<int:empresa_id>/editar", methods=["GET", "POST"])
def editar(empresa_id):
    e = obtener_empresa(empresa_id)
    if not e:
        flash("No encontrada.", "danger"); return redirect(url_for("empresas.lista"))
    if request.method == "POST":
        if not request.form.get("nombre", "").strip():
            flash("El nombre es obligatorio.", "danger")
            return render_template("empresas/form.html", empresa=e)
        _fill(e, request.form); e.save()
        flash("Empresa actualizada.", "success")
        return redirect(url_for("empresas.lista"))
    return render_template("empresas/form.html", empresa=e)


@bp.route("/empresas/<int:empresa_id>/eliminar", methods=["POST"])
def eliminar(empresa_id):
    e = obtener_empresa(empresa_id)
    if e:
        e.delete(); flash(f"Empresa «{e.nombre}» eliminada.", "success")
    return redirect(url_for("empresas.lista"))


def _fill(e, form):
    e.nombre     = form.get("nombre", "").strip()
    e.direccion  = form.get("direccion", "").strip()
    e.ciudad     = form.get("ciudad", "").strip()
    e.provincia  = form.get("provincia", "").strip()
    e.cuit       = form.get("cuit", "").strip()
    e.contacto   = form.get("contacto", "").strip()
    e.telefono   = form.get("telefono", "").strip()
    e.email      = form.get("email", "").strip()
    e.expediente = form.get("expediente", "").strip()
    e.rubro      = form.get("rubro", "").strip()
