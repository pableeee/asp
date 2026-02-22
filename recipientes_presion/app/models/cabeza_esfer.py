import math
from dataclasses import dataclass
from typing import Optional
from app.database import get_connection


@dataclass
class CabezaEsfer:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    cantidad: int = 1
    radio: float = 0.0          # mm inner radius L
    eficiencia: float = 1.0
    material: str = ""
    espesor_calc: float = 0.0   # mm
    espesor_nom: float = 0.0    # mm
    desarrollo: float = 0.0     # m²
    capacidad: float = 0.0      # m³ (per head)
    peso: float = 0.0           # kg (total for cantidad heads)

    @staticmethod
    def calcular_espesor(P: float, L: float, S: float, eta: float) -> float:
        """ASME VIII-1 UG-32(e): t = P*L / (2*S*eta - 0.2*P)
        P: design pressure (MPa)
        L: inner radius (mm)
        S: allowable stress (MPa)
        eta: joint efficiency
        """
        denom = 2.0 * S * eta - 0.2 * P
        if denom <= 0:
            return 0.0
        return (P * L) / denom

    @staticmethod
    def calcular_desarrollo(R: float, t: float) -> float:
        """Surface area of one hemispherical head (m²)."""
        R_ext = R + t
        return 2.0 * math.pi * (R_ext / 1000.0) ** 2

    @staticmethod
    def calcular_capacidad(R: float) -> float:
        """Inner volume of one hemispherical head (m³)."""
        return (2.0 / 3.0) * math.pi * (R / 1000.0) ** 3

    @staticmethod
    def calcular_peso(R: float, t: float, cantidad: int,
                      densidad: float = 7850.0) -> float:
        """Total weight for `cantidad` hemispherical heads (kg)."""
        R_ext = R + t
        area = 2.0 * math.pi * (R_ext / 1000.0) ** 2
        vol_una = area * (t / 1000.0)
        return vol_una * densidad * cantidad

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO cabezas_esfer
                   (modelo_id, cantidad, radio, eficiencia, material,
                    espesor_calc, espesor_nom, desarrollo, capacidad, peso)
                   VALUES (?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.cantidad, self.radio, self.eficiencia,
                 self.material, self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE cabezas_esfer SET cantidad=?, radio=?, eficiencia=?,
                   material=?, espesor_calc=?, espesor_nom=?,
                   desarrollo=?, capacidad=?, peso=? WHERE id=?""",
                (self.cantidad, self.radio, self.eficiencia, self.material,
                 self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso, self.id),
            )
        conn.commit()
        conn.close()


def obtener_cabeza_esfer(modelo_id: int) -> Optional["CabezaEsfer"]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM cabezas_esfer WHERE modelo_id = ?", (modelo_id,)
    )
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else None


def _row_to(row) -> CabezaEsfer:
    return CabezaEsfer(
        id=row["id"],
        modelo_id=row["modelo_id"],
        cantidad=row["cantidad"] or 1,
        radio=row["radio"] or 0.0,
        eficiencia=row["eficiencia"] or 1.0,
        material=row["material"] or "",
        espesor_calc=row["espesor_calc"] or 0.0,
        espesor_nom=row["espesor_nom"] or 0.0,
        desarrollo=row["desarrollo"] or 0.0,
        capacidad=row["capacidad"] or 0.0,
        peso=row["peso"] or 0.0,
    )
