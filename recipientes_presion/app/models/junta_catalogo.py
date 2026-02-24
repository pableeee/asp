from __future__ import annotations
from dataclasses import dataclass
from typing import Optional

from app.database import get_connection


@dataclass
class JuntaCatalogo:
    id: Optional[int] = None
    tipo: str = ""
    esp_jta: float = 0.0    # mm  (0 = no aplica, e.g. ring joint)
    factor_m: float = 0.0   # factor m (ASME Table 2-5.1)
    yo: float = 0.0          # tensión mínima de asiento (MPa)
    columna: str = ""        # "I" o "II" (ASME Table 2-5.1)

    def save(self) -> None:
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                "INSERT INTO juntas_catalogo (tipo, esp_jta, factor_m, yo, columna) "
                "VALUES (?,?,?,?,?)",
                (self.tipo, self.esp_jta, self.factor_m, self.yo, self.columna),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                "UPDATE juntas_catalogo SET tipo=?, esp_jta=?, factor_m=?, "
                "yo=?, columna=? WHERE id=?",
                (self.tipo, self.esp_jta, self.factor_m, self.yo,
                 self.columna, self.id),
            )
        conn.commit()
        conn.close()

    def delete(self) -> None:
        if self.id is None:
            return
        conn = get_connection()
        conn.execute("DELETE FROM juntas_catalogo WHERE id=?", (self.id,))
        conn.commit()
        conn.close()


def _row_to_junta(r) -> JuntaCatalogo:
    return JuntaCatalogo(
        id=r["id"],
        tipo=r["tipo"] or "",
        esp_jta=r["esp_jta"] or 0.0,
        factor_m=r["factor_m"] or 0.0,
        yo=r["yo"] or 0.0,
        columna=r["columna"] or "",
    )


def listar_juntas() -> list[JuntaCatalogo]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT * FROM juntas_catalogo ORDER BY tipo, esp_jta"
    ).fetchall()
    conn.close()
    return [_row_to_junta(r) for r in rows]


def listar_tipos_junta() -> list[str]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT DISTINCT tipo FROM juntas_catalogo ORDER BY tipo"
    ).fetchall()
    conn.close()
    return [r[0] for r in rows]


def listar_juntas_por_tipo(tipo: str) -> list[JuntaCatalogo]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT * FROM juntas_catalogo WHERE tipo=? ORDER BY esp_jta",
        (tipo,),
    ).fetchall()
    conn.close()
    return [_row_to_junta(r) for r in rows]


def obtener_junta(junta_id: int) -> Optional[JuntaCatalogo]:
    conn = get_connection()
    row = conn.execute(
        "SELECT * FROM juntas_catalogo WHERE id=?", (junta_id,)
    ).fetchone()
    conn.close()
    return _row_to_junta(row) if row else None
