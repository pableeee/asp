import math
from dataclasses import dataclass
from typing import Optional
from app.database import get_connection

# C factors from ASME VIII-1 Table UG-34, keyed by attachment type letter
C_FACTORS: dict = {
    "a": 0.13,   # Cover plate with full-face gasket
    "b": 0.17,   # Cover plate with raised-face gasket
    "c": 0.20,   # Cover plate bolted through integral flange
    "d": 0.25,   # Bolted cover with ring gasket
    "e": 0.30,   # Full-penetration butt weld (integral)
    "f": 0.33,   # Fillet-welded plate (socket or fillet)
    "g": 0.25,   # Threaded plate cover
    "h": 0.40,   # Integral flat cover
    "s": 0.50,   # Simply supported plate (conservative)
}

C_DESCRIPTIONS: dict = {
    "a": "a — Tapa con empaque de cara completa",
    "b": "b — Tapa con empaque de cara levantada",
    "c": "c — Tapa bridada empernada (flange integral)",
    "d": "d — Tapa empernada con empaque anular",
    "e": "e — Tapa soldada a tope, penetración completa",
    "f": "f — Tapa soldada en ángulo (filete)",
    "g": "g — Tapa roscada",
    "h": "h — Tapa plana integral",
    "s": "s — Tapa simplemente apoyada (conservador)",
}


@dataclass
class TapaPlana:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    cantidad: int = 1
    diametro: float = 0.0       # mm
    tipo_union: str = "e"       # letter a–s, determines C factor
    eficiencia: float = 1.0
    material: str = ""
    espesor_calc: float = 0.0   # mm
    espesor_nom: float = 0.0    # mm
    peso: float = 0.0           # kg (total for cantidad plates)

    @staticmethod
    def factor_C(tipo_union: str) -> float:
        return C_FACTORS.get(tipo_union, 0.33)

    @staticmethod
    def calcular_espesor(P: float, d: float, S: float, eta: float,
                         tipo_union: str) -> float:
        """ASME VIII-1 UG-34(c): t = d * sqrt(C*P / (S*eta))
        P: design pressure (MPa)
        d: inside diameter of the flat plate (mm)
        S: allowable stress (MPa)
        eta: efficiency (use 1.0 unless a ligament is present)
        """
        C = TapaPlana.factor_C(tipo_union)
        val = (C * P) / (S * eta)
        if val < 0:
            return 0.0
        return d * math.sqrt(val)

    @staticmethod
    def calcular_peso(d: float, t: float, cantidad: int,
                      densidad: float = 7850.0) -> float:
        """Total weight for `cantidad` flat plates (kg)."""
        vol_uno = math.pi / 4.0 * (d / 1000.0) ** 2 * (t / 1000.0)
        return vol_uno * densidad * cantidad

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO tapas_planas
                   (modelo_id, cantidad, diametro, tipo_union, eficiencia, material,
                    espesor_calc, espesor_nom, peso)
                   VALUES (?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.cantidad, self.diametro, self.tipo_union,
                 self.eficiencia, self.material, self.espesor_calc,
                 self.espesor_nom, self.peso),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE tapas_planas SET cantidad=?, diametro=?, tipo_union=?,
                   eficiencia=?, material=?, espesor_calc=?, espesor_nom=?, peso=?
                   WHERE id=?""",
                (self.cantidad, self.diametro, self.tipo_union, self.eficiencia,
                 self.material, self.espesor_calc, self.espesor_nom, self.peso,
                 self.id),
            )
        conn.commit()
        conn.close()


def obtener_tapa(modelo_id: int) -> Optional[TapaPlana]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM tapas_planas WHERE modelo_id = ?", (modelo_id,)
    )
    row = cur.fetchone()
    conn.close()
    return _row_to_tapa(row) if row else None


def _row_to_tapa(row) -> TapaPlana:
    return TapaPlana(
        id=row["id"],
        modelo_id=row["modelo_id"],
        cantidad=row["cantidad"] or 1,
        diametro=row["diametro"] or 0.0,
        tipo_union=row["tipo_union"] or "e",
        eficiencia=row["eficiencia"] or 1.0,
        material=row["material"] or "",
        espesor_calc=row["espesor_calc"] or 0.0,
        espesor_nom=row["espesor_nom"] or 0.0,
        peso=row["peso"] or 0.0,
    )
