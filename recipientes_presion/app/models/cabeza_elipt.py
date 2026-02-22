import math
from dataclasses import dataclass
from typing import Optional
from app.database import get_connection


@dataclass
class CabezaElipt:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    cantidad: int = 2
    diametro: float = 0.0       # mm, inner diameter
    pollera: float = 38.0       # mm, skirt height
    eficiencia: float = 1.0
    material: str = ""
    espesor_calc: float = 0.0   # mm
    espesor_nom: float = 0.0    # mm
    desarrollo: float = 0.0     # m²
    capacidad: float = 0.0      # m³ (per head)
    peso: float = 0.0           # kg (total for cantidad heads)

    @staticmethod
    def factor_K(d: float, h: float) -> float:
        """K = (2 + (d/2h)²) / 6
        For a standard 2:1 elliptic head h = d/4, which gives K = 1.0.
        """
        if h <= 0:
            return 1.0
        return (2.0 + (d / (2.0 * h)) ** 2) / 6.0

    @staticmethod
    def calcular_espesor(P: float, D: float, S: float, eta: float,
                         h: Optional[float] = None) -> float:
        """ASME VIII-1 UG-32(d): t = P*D*K / (2*S*eta - 0.2*P)
        P: design pressure (MPa)
        D: inner diameter (mm)
        S: allowable stress (MPa)
        eta: joint efficiency
        h: head depth (mm); defaults to D/4 (2:1 standard)
        """
        if h is None or h <= 0:
            h = D / 4.0
        K = CabezaElipt.factor_K(D, h)
        denom = 2.0 * S * eta - 0.2 * P
        if denom <= 0:
            return 0.0
        return (P * D * K) / denom

    @staticmethod
    def calcular_desarrollo(D: float, t: float) -> float:
        """Approximate outer surface area of one 2:1 elliptic head (m²)."""
        D_ext = D + 2.0 * t
        return 1.084 * math.pi * (D_ext / 2000.0) ** 2

    @staticmethod
    def calcular_capacidad(D: float) -> float:
        """Volume of one 2:1 elliptic head (inner, m³)."""
        return (math.pi / 24.0) * (D / 1000.0) ** 3

    @staticmethod
    def calcular_peso(D: float, t: float, pollera: float,
                      cantidad: int, densidad: float = 7850.0) -> float:
        """Total weight for `cantidad` heads (kg)."""
        D_ext = D + 2.0 * t
        area_cabeza = 1.084 * math.pi * (D_ext / 2000.0) ** 2
        area_pollera = math.pi * (D_ext / 1000.0) * (pollera / 1000.0)
        vol_una = (area_cabeza + area_pollera) * (t / 1000.0)
        return vol_una * densidad * cantidad

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO cabezas_elipt
                   (modelo_id, cantidad, diametro, pollera, eficiencia, material,
                    espesor_calc, espesor_nom, desarrollo, capacidad, peso)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.cantidad, self.diametro, self.pollera,
                 self.eficiencia, self.material, self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE cabezas_elipt SET cantidad=?, diametro=?, pollera=?,
                   eficiencia=?, material=?, espesor_calc=?, espesor_nom=?,
                   desarrollo=?, capacidad=?, peso=? WHERE id=?""",
                (self.cantidad, self.diametro, self.pollera, self.eficiencia,
                 self.material, self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso, self.id),
            )
        conn.commit()
        conn.close()


def obtener_cabeza_elipt(modelo_id: int) -> Optional[CabezaElipt]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM cabezas_elipt WHERE modelo_id = ?", (modelo_id,)
    )
    row = cur.fetchone()
    conn.close()
    return _row_to_cabeza(row) if row else None


def _row_to_cabeza(row) -> CabezaElipt:
    return CabezaElipt(
        id=row["id"],
        modelo_id=row["modelo_id"],
        cantidad=row["cantidad"] or 2,
        diametro=row["diametro"] or 0.0,
        pollera=row["pollera"] or 38.0,
        eficiencia=row["eficiencia"] or 1.0,
        material=row["material"] or "",
        espesor_calc=row["espesor_calc"] or 0.0,
        espesor_nom=row["espesor_nom"] or 0.0,
        desarrollo=row["desarrollo"] or 0.0,
        capacidad=row["capacidad"] or 0.0,
        peso=row["peso"] or 0.0,
    )
