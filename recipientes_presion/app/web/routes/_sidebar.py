from app.models.modelo import listar_modelos
from app.models.empresa import listar_empresas


def build_sidebar_grupos():
    """Return vessels grouped by empresa, sorted by empresa name."""
    modelos = listar_modelos()
    empresa_names = {e.id: e.nombre for e in listar_empresas()}

    grupos: dict = {}
    for m in modelos:
        eid = m.empresa_id
        if eid not in grupos:
            grupos[eid] = {
                "empresa_id":     eid,
                "empresa_nombre": empresa_names.get(eid, "Sin empresa") if eid else "Sin empresa",
                "modelos":        [],
            }
        grupos[eid]["modelos"].append(m)

    return sorted(grupos.values(), key=lambda g: g["empresa_nombre"])
