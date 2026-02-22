from dataclasses import dataclass
from typing import Optional, List
from app.database import get_connection

RESULTADOS = ["Aprobado", "Rechazado", "Con observaciones"]


@dataclass
class PruebaN:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    fecha: str = ""
    presion_prueba: float = 0.0   # bar (1.3 × P_diseño recommended)
    duracion: int = 30            # minutes
    resultado: str = "Aprobado"
    observaciones: str = ""

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO pruebas_n
                   (modelo_id, fecha, presion_prueba, duracion, resultado, observaciones)
                   VALUES (?,?,?,?,?,?)""",
                (self.modelo_id, self.fecha, self.presion_prueba, self.duracion,
                 self.resultado, self.observaciones),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE pruebas_n SET fecha=?, presion_prueba=?, duracion=?,
                   resultado=?, observaciones=? WHERE id=?""",
                (self.fecha, self.presion_prueba, self.duracion,
                 self.resultado, self.observaciones, self.id),
            )
        conn.commit()
        conn.close()

    def delete(self):
        if self.id is not None:
            conn = get_connection()
            conn.execute("DELETE FROM pruebas_n WHERE id=?", (self.id,))
            conn.commit()
            conn.close()


def listar_pruebas_n(modelo_id: int) -> List[PruebaN]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM pruebas_n WHERE modelo_id=? ORDER BY fecha DESC",
        (modelo_id,),
    )
    rows = cur.fetchall()
    conn.close()
    return [_row_to(r) for r in rows]


def obtener_prueba_n(prueba_id: int) -> Optional[PruebaN]:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM pruebas_n WHERE id=?", (prueba_id,))
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else None


def _row_to(row) -> PruebaN:
    return PruebaN(
        id=row["id"],
        modelo_id=row["modelo_id"],
        fecha=row["fecha"] or "",
        presion_prueba=row["presion_prueba"] or 0.0,
        duracion=row["duracion"] or 30,
        resultado=row["resultado"] or "Aprobado",
        observaciones=row["observaciones"] or "",
    )
