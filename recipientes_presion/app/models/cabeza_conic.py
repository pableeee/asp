import math
from dataclasses import dataclass
from typing import Optional
from app.database import get_connection


@dataclass
class CabezaConic:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    cantidad: int = 1
    diam_mayor: float = 0.0     # mm, larger inner diameter
    diam_menor: float = 0.0     # mm, smaller inner diameter (0 = full cone)
    altura: float = 0.0         # mm
    eficiencia: float = 1.0
    material: str = ""
    espesor_calc: float = 0.0   # mm
    espesor_nom: float = 0.0    # mm
    desarrollo: float = 0.0     # m²
    capacidad: float = 0.0      # m³ (per head)
    peso: float = 0.0           # kg (total for cantidad heads)

    @staticmethod
    def angulo_semiapice(diam_mayor: float, diam_menor: float, altura: float) -> float:
        """Half-apex angle in degrees from geometry."""
        if altura <= 0:
            return 0.0
        return math.degrees(math.atan((diam_mayor - diam_menor) / (2.0 * altura)))

    @staticmethod
    def calcular_espesor(P: float, D: float, S: float, eta: float,
                         alpha_deg: float) -> float:
        """ASME VIII-1 UG-32(f): t = P*D / (2*cos(α)*(S*eta - 0.6*P))
        P: design pressure (MPa)
        D: inner diameter at large end (mm)
        S: allowable stress (MPa)
        eta: joint efficiency
        alpha_deg: half-apex angle (degrees) — must be <= 30° for this formula
        """
        alpha = math.radians(alpha_deg)
        denom = 2.0 * math.cos(alpha) * (S * eta - 0.6 * P)
        if denom <= 0:
            return 0.0
        return (P * D) / denom

    @staticmethod
    def calcular_desarrollo(D1: float, D2: float, H: float, t: float) -> float:
        """Lateral outer surface area of truncated cone (m²)."""
        D1e = D1 + 2.0 * t
        D2e = D2 + 2.0 * t
        slant = math.sqrt(H ** 2 + ((D1e - D2e) / 2.0) ** 2)
        return math.pi * (D1e + D2e) / 2000.0 * (slant / 1000.0)

    @staticmethod
    def calcular_capacidad(D1: float, D2: float, H: float) -> float:
        """Inner volume of truncated cone (m³)."""
        r1 = D1 / 2000.0
        r2 = D2 / 2000.0
        h = H / 1000.0
        return (math.pi * h / 3.0) * (r1 ** 2 + r1 * r2 + r2 ** 2)

    @staticmethod
    def calcular_peso(D1: float, D2: float, H: float, t: float,
                      cantidad: int, densidad: float = 7850.0) -> float:
        """Total weight for `cantidad` conical heads (kg)."""
        D1e = D1 + 2.0 * t
        D2e = D2 + 2.0 * t
        slant = math.sqrt(H ** 2 + ((D1e - D2e) / 2.0) ** 2)
        area_lat = math.pi * (D1e + D2e) / 2000.0 * (slant / 1000.0)
        return area_lat * (t / 1000.0) * densidad * cantidad

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO cabezas_conic
                   (modelo_id, cantidad, diam_mayor, diam_menor, altura, eficiencia,
                    material, espesor_calc, espesor_nom, desarrollo, capacidad, peso)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.cantidad, self.diam_mayor, self.diam_menor,
                 self.altura, self.eficiencia, self.material,
                 self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE cabezas_conic SET cantidad=?, diam_mayor=?, diam_menor=?,
                   altura=?, eficiencia=?, material=?, espesor_calc=?, espesor_nom=?,
                   desarrollo=?, capacidad=?, peso=? WHERE id=?""",
                (self.cantidad, self.diam_mayor, self.diam_menor, self.altura,
                 self.eficiencia, self.material, self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso, self.id),
            )
        conn.commit()
        conn.close()


def obtener_cabeza_conic(modelo_id: int) -> Optional[CabezaConic]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM cabezas_conic WHERE modelo_id = ?", (modelo_id,)
    )
    row = cur.fetchone()
    conn.close()
    return _row_to_cabeza(row) if row else None


def _row_to_cabeza(row) -> CabezaConic:
    return CabezaConic(
        id=row["id"],
        modelo_id=row["modelo_id"],
        cantidad=row["cantidad"] or 1,
        diam_mayor=row["diam_mayor"] or 0.0,
        diam_menor=row["diam_menor"] or 0.0,
        altura=row["altura"] or 0.0,
        eficiencia=row["eficiencia"] or 1.0,
        material=row["material"] or "",
        espesor_calc=row["espesor_calc"] or 0.0,
        espesor_nom=row["espesor_nom"] or 0.0,
        desarrollo=row["desarrollo"] or 0.0,
        capacidad=row["capacidad"] or 0.0,
        peso=row["peso"] or 0.0,
    )
