from dataclasses import dataclass
from typing import Optional, List
from app.database import get_connection

RESULTADOS = ["Aprobado", "Rechazado", "Con observaciones"]


@dataclass
class PruebaH:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    fecha: str = ""
    presion_prueba: float = 0.0   # bar (1.3 × P_diseño recommended)
    duracion: int = 30            # minutes
    temp_fluido: float = 20.0     # °C
    fluido: str = "Agua"
    resultado: str = "Aprobado"
    observaciones: str = ""

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO pruebas_h
                   (modelo_id, fecha, presion_prueba, duracion,
                    temp_fluido, fluido, resultado, observaciones)
                   VALUES (?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.fecha, self.presion_prueba, self.duracion,
                 self.temp_fluido, self.fluido, self.resultado, self.observaciones),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE pruebas_h SET fecha=?, presion_prueba=?, duracion=?,
                   temp_fluido=?, fluido=?, resultado=?, observaciones=? WHERE id=?""",
                (self.fecha, self.presion_prueba, self.duracion,
                 self.temp_fluido, self.fluido, self.resultado,
                 self.observaciones, self.id),
            )
        conn.commit()
        conn.close()

    def delete(self):
        if self.id is not None:
            conn = get_connection()
            conn.execute("DELETE FROM pruebas_h WHERE id=?", (self.id,))
            conn.commit()
            conn.close()


def listar_pruebas_h(modelo_id: int) -> List[PruebaH]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM pruebas_h WHERE modelo_id=? ORDER BY fecha DESC",
        (modelo_id,),
    )
    rows = cur.fetchall()
    conn.close()
    return [_row_to(r) for r in rows]


def obtener_prueba_h(prueba_id: int) -> Optional[PruebaH]:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM pruebas_h WHERE id=?", (prueba_id,))
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else None


def _row_to(row) -> PruebaH:
    return PruebaH(
        id=row["id"],
        modelo_id=row["modelo_id"],
        fecha=row["fecha"] or "",
        presion_prueba=row["presion_prueba"] or 0.0,
        duracion=row["duracion"] or 30,
        temp_fluido=row["temp_fluido"] or 20.0,
        fluido=row["fluido"] or "Agua",
        resultado=row["resultado"] or "Aprobado",
        observaciones=row["observaciones"] or "",
    )
