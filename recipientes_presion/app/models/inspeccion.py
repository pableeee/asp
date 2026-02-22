from dataclasses import dataclass
from typing import Optional, List
from app.database import get_connection

TIPOS = ["Periódica", "Inicial", "Post-reparación", "Extraordinaria"]
RESULTADOS = ["Aprobado", "Rechazado", "Con observaciones"]


@dataclass
class Inspeccion:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    fecha: str = ""
    tipo: str = "Periódica"
    inspector: str = ""
    resultado: str = "Aprobado"
    observaciones: str = ""
    fecha_vencimiento: str = ""
    nro_acta: str = ""

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO inspecciones
                   (modelo_id, fecha, tipo, inspector, resultado,
                    observaciones, fecha_vencimiento, nro_acta)
                   VALUES (?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.fecha, self.tipo, self.inspector,
                 self.resultado, self.observaciones,
                 self.fecha_vencimiento, self.nro_acta),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE inspecciones SET fecha=?, tipo=?, inspector=?, resultado=?,
                   observaciones=?, fecha_vencimiento=?, nro_acta=? WHERE id=?""",
                (self.fecha, self.tipo, self.inspector, self.resultado,
                 self.observaciones, self.fecha_vencimiento, self.nro_acta, self.id),
            )
        conn.commit()
        conn.close()

    def delete(self):
        if self.id is not None:
            conn = get_connection()
            conn.execute("DELETE FROM inspecciones WHERE id=?", (self.id,))
            conn.commit()
            conn.close()


def listar_inspecciones(modelo_id: int) -> List[Inspeccion]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM inspecciones WHERE modelo_id=? ORDER BY fecha DESC",
        (modelo_id,),
    )
    rows = cur.fetchall()
    conn.close()
    return [_row_to(r) for r in rows]


def obtener_inspeccion(inspeccion_id: int) -> Optional[Inspeccion]:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM inspecciones WHERE id=?", (inspeccion_id,))
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else None


def _row_to(row) -> Inspeccion:
    return Inspeccion(
        id=row["id"],
        modelo_id=row["modelo_id"],
        fecha=row["fecha"] or "",
        tipo=row["tipo"] or "Periódica",
        inspector=row["inspector"] or "",
        resultado=row["resultado"] or "Aprobado",
        observaciones=row["observaciones"] or "",
        fecha_vencimiento=row["fecha_vencimiento"] or "",
        nro_acta=row["nro_acta"] or "",
    )
