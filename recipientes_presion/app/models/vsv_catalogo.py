from __future__ import annotations
from dataclasses import dataclass, field
from typing import Optional

from app.database import get_connection


# ---------------------------------------------------------------------------
# vsv_catalogo — valve model catalog
# ---------------------------------------------------------------------------

@dataclass
class VsvCatalogo:
    id: Optional[int] = None
    marca: str = ""
    modelo: str = ""
    tipo: str = ""
    rango_presion: str = ""
    rango_temp: str = ""
    material_cpo: str = ""
    material_int: str = ""
    material_res: str = ""

    def save(self) -> None:
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                "INSERT INTO vsv_catalogo "
                "(marca, modelo, tipo, rango_presion, rango_temp, "
                " material_cpo, material_int, material_res) "
                "VALUES (?,?,?,?,?,?,?,?)",
                (self.marca, self.modelo, self.tipo,
                 self.rango_presion, self.rango_temp,
                 self.material_cpo, self.material_int, self.material_res),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                "UPDATE vsv_catalogo SET marca=?, modelo=?, tipo=?, "
                "rango_presion=?, rango_temp=?, material_cpo=?, "
                "material_int=?, material_res=? WHERE id=?",
                (self.marca, self.modelo, self.tipo,
                 self.rango_presion, self.rango_temp,
                 self.material_cpo, self.material_int, self.material_res,
                 self.id),
            )
        conn.commit()
        conn.close()

    def delete(self) -> None:
        if self.id is None:
            return
        conn = get_connection()
        conn.execute("DELETE FROM vsv_catalogo WHERE id=?", (self.id,))
        conn.commit()
        conn.close()


def _row_to_vsv(r) -> VsvCatalogo:
    return VsvCatalogo(
        id=r["id"], marca=r["marca"] or "", modelo=r["modelo"] or "",
        tipo=r["tipo"] or "", rango_presion=r["rango_presion"] or "",
        rango_temp=r["rango_temp"] or "", material_cpo=r["material_cpo"] or "",
        material_int=r["material_int"] or "", material_res=r["material_res"] or "",
    )


def listar_vsv_catalogo() -> list[VsvCatalogo]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT * FROM vsv_catalogo ORDER BY marca, modelo, tipo"
    ).fetchall()
    conn.close()
    return [_row_to_vsv(r) for r in rows]


def obtener_vsv_catalogo(vsv_id: int) -> Optional[VsvCatalogo]:
    conn = get_connection()
    row = conn.execute(
        "SELECT * FROM vsv_catalogo WHERE id=?", (vsv_id,)
    ).fetchone()
    conn.close()
    return _row_to_vsv(row) if row else None


# ---------------------------------------------------------------------------
# vsv_orificos — orifice sizing data per brand
# ---------------------------------------------------------------------------

@dataclass
class VsvOrificio:
    id: Optional[int] = None
    marca: str = ""
    orificio: str = ""
    diametro: Optional[float] = None   # mm
    kd: Optional[float] = None

    def save(self) -> None:
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                "INSERT INTO vsv_orificos (marca, orificio, diametro, kd) "
                "VALUES (?,?,?,?)",
                (self.marca, self.orificio, self.diametro, self.kd),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                "UPDATE vsv_orificos SET marca=?, orificio=?, diametro=?, kd=? "
                "WHERE id=?",
                (self.marca, self.orificio, self.diametro, self.kd, self.id),
            )
        conn.commit()
        conn.close()

    def delete(self) -> None:
        if self.id is None:
            return
        conn = get_connection()
        conn.execute("DELETE FROM vsv_orificos WHERE id=?", (self.id,))
        conn.commit()
        conn.close()


def listar_vsv_orificos() -> list[VsvOrificio]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT * FROM vsv_orificos ORDER BY marca, orificio"
    ).fetchall()
    conn.close()
    return [VsvOrificio(id=r["id"], marca=r["marca"] or "",
                        orificio=r["orificio"] or "",
                        diametro=r["diametro"], kd=r["kd"]) for r in rows]


def obtener_vsv_orificio(orificio_id: int) -> Optional[VsvOrificio]:
    conn = get_connection()
    row = conn.execute(
        "SELECT * FROM vsv_orificos WHERE id=?", (orificio_id,)
    ).fetchone()
    conn.close()
    if row is None:
        return None
    return VsvOrificio(id=row["id"], marca=row["marca"] or "",
                       orificio=row["orificio"] or "",
                       diametro=row["diametro"], kd=row["kd"])
