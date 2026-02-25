from app.models.modelo import listar_modelos


def sidebar_context(current_modelo_id=None):
    return dict(sidebar_modelos=listar_modelos(), current_modelo_id=current_modelo_id)
