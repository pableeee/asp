from __future__ import annotations

from dataclasses import dataclass, field
from typing import Optional, List
from app.database import get_connection

# Shell grid:  4 zones × 4 angular points  → E11..E44
# Head grid :  2 zones × 6 radial points   → C11..C26
_E_COLS = [f"e{z}{p}" for z in range(1, 5) for p in range(1, 5)]   # 16 cols
_C_COLS = [f"c{z}{p}" for z in range(1, 3) for p in range(1, 7)]   # 12 cols
ALL_READING_COLS = _E_COLS + _C_COLS  # 28 total

RESULTADOS = ["Aprobado", "Con observaciones", "Rechazado"]


def _none_float(v) -> Optional[float]:
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


@dataclass
class MedicionEsp:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    fecha: str = ""
    inspector: str = ""
    equipo_med: str = ""
    nro_acta: str = ""
    resultado: str = "Aprobado"
    observaciones: str = ""
    # Shell readings  e11..e44
    e11: Optional[float] = None
    e12: Optional[float] = None
    e13: Optional[float] = None
    e14: Optional[float] = None
    e21: Optional[float] = None
    e22: Optional[float] = None
    e23: Optional[float] = None
    e24: Optional[float] = None
    e31: Optional[float] = None
    e32: Optional[float] = None
    e33: Optional[float] = None
    e34: Optional[float] = None
    e41: Optional[float] = None
    e42: Optional[float] = None
    e43: Optional[float] = None
    e44: Optional[float] = None
    # Head readings  c11..c26
    c11: Optional[float] = None
    c12: Optional[float] = None
    c13: Optional[float] = None
    c14: Optional[float] = None
    c15: Optional[float] = None
    c16: Optional[float] = None
    c21: Optional[float] = None
    c22: Optional[float] = None
    c23: Optional[float] = None
    c24: Optional[float] = None
    c25: Optional[float] = None
    c26: Optional[float] = None

    # ------------------------------------------------------------------
    def _e_vals(self) -> List[float]:
        return [v for c in _E_COLS if (v := getattr(self, c)) is not None]

    def _c_vals(self) -> List[float]:
        return [v for c in _C_COLS if (v := getattr(self, c)) is not None]

    def min_env(self) -> Optional[float]:
        vals = self._e_vals()
        return min(vals) if vals else None

    def avg_env(self) -> Optional[float]:
        vals = self._e_vals()
        return sum(vals) / len(vals) if vals else None

    def min_cab(self) -> Optional[float]:
        vals = self._c_vals()
        return min(vals) if vals else None

    def avg_cab(self) -> Optional[float]:
        vals = self._c_vals()
        return sum(vals) / len(vals) if vals else None

    # ------------------------------------------------------------------
    def save(self):
        cols = ALL_READING_COLS
        vals = [getattr(self, c) for c in cols]
        conn = get_connection()
        if self.id is None:
            placeholders = ",".join("?" * (8 + len(cols)))
            col_names = "modelo_id,fecha,inspector,equipo_med,nro_acta,resultado,observaciones," + ",".join(cols)
            conn.execute(
                f"INSERT INTO med_espesores ({col_names}) VALUES ({placeholders})",
                [self.modelo_id, self.fecha, self.inspector, self.equipo_med,
                 self.nro_acta, self.resultado, self.observaciones] + vals,
            )
            cur = conn.execute("SELECT last_insert_rowid()")
            self.id = cur.fetchone()[0]
        else:
            sets = "fecha=?,inspector=?,equipo_med=?,nro_acta=?,resultado=?,observaciones=?," + \
                   ",".join(f"{c}=?" for c in cols)
            conn.execute(
                f"UPDATE med_espesores SET {sets} WHERE id=?",
                [self.fecha, self.inspector, self.equipo_med,
                 self.nro_acta, self.resultado, self.observaciones] + vals + [self.id],
            )
        conn.commit()
        conn.close()

    def delete(self):
        if self.id is not None:
            conn = get_connection()
            conn.execute("DELETE FROM med_espesores WHERE id=?", (self.id,))
            conn.commit()
            conn.close()


def listar_mediciones_esp(modelo_id: int) -> List[MedicionEsp]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM med_espesores WHERE modelo_id=? ORDER BY fecha DESC",
        (modelo_id,),
    )
    rows = cur.fetchall()
    conn.close()
    return [_row_to(r) for r in rows]


def obtener_medicion_esp(mid: int) -> Optional[MedicionEsp]:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM med_espesores WHERE id=?", (mid,))
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else None


def _row_to(row) -> MedicionEsp:
    keys = row.keys()
    m = MedicionEsp(
        id=row["id"],
        modelo_id=row["modelo_id"],
        fecha=row["fecha"] or "",
        inspector=row["inspector"] or "",
        equipo_med=row["equipo_med"] or "",
        nro_acta=row["nro_acta"] or "",
        resultado=row["resultado"] or "Aprobado",
        observaciones=row["observaciones"] or "",
    )
    for c in ALL_READING_COLS:
        if c in keys:
            setattr(m, c, _none_float(row[c]))
    return m
