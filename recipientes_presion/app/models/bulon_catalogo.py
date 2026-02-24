from __future__ import annotations
from dataclasses import dataclass
from typing import Optional

from app.database import get_connection


@dataclass
class BulonCatalogo:
    id: Optional[int] = None
    norma: str = ""
    denominacion: str = ""
    dia_nom: float = 0.0    # mm
    dia_core: float = 0.0   # mm  (diámetro de núcleo / raíz)
    hilos_pulg: float = 0.0 # threads/inch para UNC; paso en mm para métrica
    root_area: float = 0.0  # mm²  (área de la sección de rosca / tensile stress area)

    def save(self) -> None:
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                "INSERT INTO bulones_catalogo "
                "(norma, denominacion, dia_nom, dia_core, hilos_pulg, root_area) "
                "VALUES (?,?,?,?,?,?)",
                (self.norma, self.denominacion, self.dia_nom,
                 self.dia_core, self.hilos_pulg, self.root_area),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                "UPDATE bulones_catalogo SET norma=?, denominacion=?, dia_nom=?, "
                "dia_core=?, hilos_pulg=?, root_area=? WHERE id=?",
                (self.norma, self.denominacion, self.dia_nom,
                 self.dia_core, self.hilos_pulg, self.root_area, self.id),
            )
        conn.commit()
        conn.close()

    def delete(self) -> None:
        if self.id is None:
            return
        conn = get_connection()
        conn.execute("DELETE FROM bulones_catalogo WHERE id=?", (self.id,))
        conn.commit()
        conn.close()


def _row_to_bulon(r) -> BulonCatalogo:
    return BulonCatalogo(
        id=r["id"],
        norma=r["norma"] or "",
        denominacion=r["denominacion"] or "",
        dia_nom=r["dia_nom"] or 0.0,
        dia_core=r["dia_core"] or 0.0,
        hilos_pulg=r["hilos_pulg"] or 0.0,
        root_area=r["root_area"] or 0.0,
    )


def listar_bulones() -> list[BulonCatalogo]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT * FROM bulones_catalogo ORDER BY norma, dia_nom"
    ).fetchall()
    conn.close()
    return [_row_to_bulon(r) for r in rows]


def listar_normas() -> list[str]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT DISTINCT norma FROM bulones_catalogo ORDER BY norma"
    ).fetchall()
    conn.close()
    return [r[0] for r in rows]


def listar_bulones_por_norma(norma: str) -> list[BulonCatalogo]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT * FROM bulones_catalogo WHERE norma=? ORDER BY dia_nom",
        (norma,),
    ).fetchall()
    conn.close()
    return [_row_to_bulon(r) for r in rows]


def obtener_bulon(bulon_id: int) -> Optional[BulonCatalogo]:
    conn = get_connection()
    row = conn.execute(
        "SELECT * FROM bulones_catalogo WHERE id=?", (bulon_id,)
    ).fetchone()
    conn.close()
    return _row_to_bulon(row) if row else None
