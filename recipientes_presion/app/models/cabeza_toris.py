import math
from dataclasses import dataclass
from typing import Optional
from app.database import get_connection


@dataclass
class CabezaToris:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    cantidad: int = 2
    diametro: float = 0.0       # mm inner diameter D
    radio_corona: float = 0.0   # mm L — crown radius (typ. = D)
    radio_torico: float = 0.0   # mm r — knuckle radius (typ. = 0.06*D)
    pollera: float = 38.0       # mm skirt height
    eficiencia: float = 1.0
    material: str = ""
    espesor_calc: float = 0.0   # mm
    espesor_nom: float = 0.0    # mm
    desarrollo: float = 0.0     # m²
    capacidad: float = 0.0      # m³ (per head)
    peso: float = 0.0           # kg (total for cantidad heads)

    @staticmethod
    def factor_M(L: float, r: float) -> float:
        """M = (3 + sqrt(L/r)) / 4  — ASME VIII-1 UG-32(i)"""
        if r <= 0:
            return 1.0
        return (3.0 + math.sqrt(L / r)) / 4.0

    @staticmethod
    def calcular_espesor(P: float, L: float, r: float, S: float, eta: float) -> float:
        """ASME VIII-1 UG-32(i): t = P*L*M / (2*S*eta - 0.2*P)
        P: design pressure (MPa)
        L: crown radius (mm)
        r: knuckle radius (mm)
        S: allowable stress (MPa)
        eta: joint efficiency
        """
        M = CabezaToris.factor_M(L, r)
        denom = 2.0 * S * eta - 0.2 * P
        if denom <= 0:
            return 0.0
        return (P * L * M) / denom

    @staticmethod
    def calcular_desarrollo(D: float, t: float) -> float:
        """Approximate outer surface area of one torispherical head (m²)."""
        D_ext = D + 2.0 * t
        return 0.98 * math.pi * (D_ext / 2000.0) ** 2

    @staticmethod
    def calcular_capacidad(D: float) -> float:
        """Approximate inner volume of one torispherical head (m³)."""
        return 0.0847 * (D / 1000.0) ** 3

    @staticmethod
    def calcular_peso(D: float, t: float, pollera: float,
                      cantidad: int, densidad: float = 7850.0) -> float:
        """Total weight for `cantidad` heads (kg)."""
        D_ext = D + 2.0 * t
        area_cab = 0.98 * math.pi * (D_ext / 2000.0) ** 2
        area_poll = math.pi * (D_ext / 1000.0) * (pollera / 1000.0)
        vol_una = (area_cab + area_poll) * (t / 1000.0)
        return vol_una * densidad * cantidad

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO cabezas_toris
                   (modelo_id, cantidad, diametro, radio_corona, radio_torico, pollera,
                    eficiencia, material, espesor_calc, espesor_nom,
                    desarrollo, capacidad, peso)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.cantidad, self.diametro, self.radio_corona,
                 self.radio_torico, self.pollera, self.eficiencia, self.material,
                 self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE cabezas_toris SET cantidad=?, diametro=?, radio_corona=?,
                   radio_torico=?, pollera=?, eficiencia=?, material=?,
                   espesor_calc=?, espesor_nom=?, desarrollo=?, capacidad=?, peso=?
                   WHERE id=?""",
                (self.cantidad, self.diametro, self.radio_corona, self.radio_torico,
                 self.pollera, self.eficiencia, self.material,
                 self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso, self.id),
            )
        conn.commit()
        conn.close()


def obtener_cabeza_toris(modelo_id: int) -> Optional["CabezaToris"]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM cabezas_toris WHERE modelo_id = ?", (modelo_id,)
    )
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else None


def _row_to(row) -> CabezaToris:
    return CabezaToris(
        id=row["id"],
        modelo_id=row["modelo_id"],
        cantidad=row["cantidad"] or 2,
        diametro=row["diametro"] or 0.0,
        radio_corona=row["radio_corona"] or 0.0,
        radio_torico=row["radio_torico"] or 0.0,
        pollera=row["pollera"] or 38.0,
        eficiencia=row["eficiencia"] or 1.0,
        material=row["material"] or "",
        espesor_calc=row["espesor_calc"] or 0.0,
        espesor_nom=row["espesor_nom"] or 0.0,
        desarrollo=row["desarrollo"] or 0.0,
        capacidad=row["capacidad"] or 0.0,
        peso=row["peso"] or 0.0,
    )
