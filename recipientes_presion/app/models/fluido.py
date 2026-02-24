from __future__ import annotations
from dataclasses import dataclass, field
from typing import Optional

from app.database import get_connection


@dataclass
class Fluido:
    id: Optional[int] = None
    nombre: str = ""
    M: Optional[float] = None          # Peso molecular kg/kmol
    k: Optional[float] = None          # Relación Cp/Cv
    Z: float = 1.0                     # Factor de compresibilidad
    sgg: Optional[float] = None        # Gravedad específica gas (vs aire)
    sgl: Optional[float] = None        # Gravedad específica líquido (vs agua)
    punto_inf: Optional[float] = None  # Punto de inflamación °C
    punto_ebul: Optional[float] = None # Punto de ebullición °C
    densidad: Optional[float] = None   # Densidad kg/m³ (cond. normales)

    def save(self) -> None:
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                "INSERT INTO fluidos (nombre, M, k, Z, sgg, sgl, punto_inf, punto_ebul, densidad) "
                "VALUES (?,?,?,?,?,?,?,?,?)",
                (self.nombre, self.M, self.k, self.Z, self.sgg, self.sgl,
                 self.punto_inf, self.punto_ebul, self.densidad),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                "UPDATE fluidos SET nombre=?, M=?, k=?, Z=?, sgg=?, sgl=?, "
                "punto_inf=?, punto_ebul=?, densidad=? WHERE id=?",
                (self.nombre, self.M, self.k, self.Z, self.sgg, self.sgl,
                 self.punto_inf, self.punto_ebul, self.densidad, self.id),
            )
        conn.commit()
        conn.close()

    def delete(self) -> None:
        if self.id is None:
            return
        conn = get_connection()
        conn.execute("DELETE FROM fluidos WHERE id=?", (self.id,))
        conn.commit()
        conn.close()


def listar_fluidos() -> list[Fluido]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT id, nombre, M, k, Z, sgg, sgl, punto_inf, punto_ebul, densidad "
        "FROM fluidos ORDER BY nombre"
    ).fetchall()
    conn.close()
    return [Fluido(id=r["id"], nombre=r["nombre"], M=r["M"], k=r["k"],
                   Z=r["Z"] if r["Z"] is not None else 1.0,
                   sgg=r["sgg"], sgl=r["sgl"],
                   punto_inf=r["punto_inf"], punto_ebul=r["punto_ebul"],
                   densidad=r["densidad"]) for r in rows]


def obtener_fluido(fluido_id: int) -> Optional[Fluido]:
    conn = get_connection()
    row = conn.execute(
        "SELECT id, nombre, M, k, Z, sgg, sgl, punto_inf, punto_ebul, densidad "
        "FROM fluidos WHERE id=?", (fluido_id,)
    ).fetchone()
    conn.close()
    if row is None:
        return None
    return Fluido(id=row["id"], nombre=row["nombre"], M=row["M"], k=row["k"],
                  Z=row["Z"] if row["Z"] is not None else 1.0,
                  sgg=row["sgg"], sgl=row["sgl"],
                  punto_inf=row["punto_inf"], punto_ebul=row["punto_ebul"],
                  densidad=row["densidad"])
