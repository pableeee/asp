from __future__ import annotations

from dataclasses import dataclass
from typing import Optional, List
from app.database import get_connection

MARCOS = [
    "Habilitación",
    "Inspección Periódica",
    "Extensión de Vida Útil",
    "Post-reparación",
    "Extraordinaria",
]
RESULTADOS = ["Apto para operar", "No apto para operar", "Apto con observaciones"]


@dataclass
class ActaVer:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    fecha: str = ""
    nro_acta: str = ""
    inspector: str = ""
    nro_matricula: str = ""
    marco: str = "Inspección Periódica"
    resultado: str = "Apto para operar"
    observaciones: str = ""
    # References to other records (free-text acta numbers)
    ref_inspeccion: str = ""
    ref_prueba_h: str = ""
    ref_prueba_n: str = ""
    ref_espesores: str = ""
    ref_dureza: str = ""
    ref_valvula: str = ""

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO actas_verificacion
                   (modelo_id, fecha, nro_acta, inspector, nro_matricula, marco,
                    resultado, observaciones,
                    ref_inspeccion, ref_prueba_h, ref_prueba_n,
                    ref_espesores, ref_dureza, ref_valvula)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.fecha, self.nro_acta, self.inspector,
                 self.nro_matricula, self.marco, self.resultado, self.observaciones,
                 self.ref_inspeccion, self.ref_prueba_h, self.ref_prueba_n,
                 self.ref_espesores, self.ref_dureza, self.ref_valvula),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE actas_verificacion SET
                   fecha=?, nro_acta=?, inspector=?, nro_matricula=?, marco=?,
                   resultado=?, observaciones=?,
                   ref_inspeccion=?, ref_prueba_h=?, ref_prueba_n=?,
                   ref_espesores=?, ref_dureza=?, ref_valvula=?
                   WHERE id=?""",
                (self.fecha, self.nro_acta, self.inspector, self.nro_matricula,
                 self.marco, self.resultado, self.observaciones,
                 self.ref_inspeccion, self.ref_prueba_h, self.ref_prueba_n,
                 self.ref_espesores, self.ref_dureza, self.ref_valvula, self.id),
            )
        conn.commit()
        conn.close()

    def delete(self):
        if self.id is not None:
            conn = get_connection()
            conn.execute("DELETE FROM actas_verificacion WHERE id=?", (self.id,))
            conn.commit()
            conn.close()


def listar_actas_ver(modelo_id: int) -> List[ActaVer]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM actas_verificacion WHERE modelo_id=? ORDER BY fecha DESC",
        (modelo_id,),
    )
    rows = cur.fetchall()
    conn.close()
    return [_row_to(r) for r in rows]


def obtener_acta_ver(avid: int) -> Optional[ActaVer]:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM actas_verificacion WHERE id=?", (avid,))
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else None


def _row_to(row) -> ActaVer:
    return ActaVer(
        id=row["id"],
        modelo_id=row["modelo_id"],
        fecha=row["fecha"] or "",
        nro_acta=row["nro_acta"] or "",
        inspector=row["inspector"] or "",
        nro_matricula=row["nro_matricula"] or "",
        marco=row["marco"] or "Inspección Periódica",
        resultado=row["resultado"] or "Apto para operar",
        observaciones=row["observaciones"] or "",
        ref_inspeccion=row["ref_inspeccion"] or "",
        ref_prueba_h=row["ref_prueba_h"] or "",
        ref_prueba_n=row["ref_prueba_n"] or "",
        ref_espesores=row["ref_espesores"] or "",
        ref_dureza=row["ref_dureza"] or "",
        ref_valvula=row["ref_valvula"] or "",
    )
