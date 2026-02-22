import math
from dataclasses import dataclass
from typing import Optional
from app.database import get_connection


@dataclass
class Envolvente:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    diametro: float = 0.0       # mm, inner diameter
    longitud: float = 0.0       # mm
    tipo_soldadura: str = ""
    metodo_soldadura: str = ""
    radio_soldadura: str = ""
    eficiencia: float = 1.0
    material: str = ""
    espesor_calc: float = 0.0   # mm
    espesor_nom: float = 0.0    # mm
    desarrollo: float = 0.0     # m²
    capacidad: float = 0.0      # m³
    peso: float = 0.0           # kg

    @staticmethod
    def calcular_espesor(P: float, D: float, S: float, eta: float) -> float:
        """ASME VIII-1 UG-27(c)(1): t = P*R / (S*eta - 0.6*P)
        P: design pressure (MPa)
        D: inner diameter (mm)
        S: allowable stress (MPa)
        eta: joint efficiency
        Returns: minimum required thickness (mm)
        """
        R = D / 2.0
        denom = S * eta - 0.6 * P
        if denom <= 0:
            return 0.0
        return (P * R) / denom

    @staticmethod
    def calcular_desarrollo(D: float, L: float, t: float) -> float:
        """Outer lateral surface area in m²."""
        D_ext = D + 2.0 * t
        return math.pi * (D_ext / 1000.0) * (L / 1000.0)

    @staticmethod
    def calcular_capacidad(D: float, L: float) -> float:
        """Inner volume in m³."""
        return math.pi * (D / 2000.0) ** 2 * (L / 1000.0)

    @staticmethod
    def calcular_peso(D: float, L: float, t: float, densidad: float = 7850.0) -> float:
        """Weight in kg. densidad in kg/m³ (7850 for carbon steel)."""
        D_ext = D + 2.0 * t
        area_anular = math.pi / 4.0 * ((D_ext / 1000.0) ** 2 - (D / 1000.0) ** 2)
        return area_anular * (L / 1000.0) * densidad

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO envolventes
                   (modelo_id, diametro, longitud, tipo_soldadura, metodo_soldadura,
                    radio_soldadura, eficiencia, material, espesor_calc, espesor_nom,
                    desarrollo, capacidad, peso)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.diametro, self.longitud, self.tipo_soldadura,
                 self.metodo_soldadura, self.radio_soldadura, self.eficiencia,
                 self.material, self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE envolventes SET diametro=?, longitud=?, tipo_soldadura=?,
                   metodo_soldadura=?, radio_soldadura=?, eficiencia=?, material=?,
                   espesor_calc=?, espesor_nom=?, desarrollo=?, capacidad=?, peso=?
                   WHERE id=?""",
                (self.diametro, self.longitud, self.tipo_soldadura,
                 self.metodo_soldadura, self.radio_soldadura, self.eficiencia,
                 self.material, self.espesor_calc, self.espesor_nom,
                 self.desarrollo, self.capacidad, self.peso, self.id),
            )
        conn.commit()
        conn.close()


def obtener_envolvente(modelo_id: int) -> Optional[Envolvente]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM envolventes WHERE modelo_id = ?", (modelo_id,)
    )
    row = cur.fetchone()
    conn.close()
    return _row_to_envolvente(row) if row else None


def _row_to_envolvente(row) -> Envolvente:
    return Envolvente(
        id=row["id"],
        modelo_id=row["modelo_id"],
        diametro=row["diametro"] or 0.0,
        longitud=row["longitud"] or 0.0,
        tipo_soldadura=row["tipo_soldadura"] or "",
        metodo_soldadura=row["metodo_soldadura"] or "",
        radio_soldadura=row["radio_soldadura"] or "",
        eficiencia=row["eficiencia"] or 1.0,
        material=row["material"] or "",
        espesor_calc=row["espesor_calc"] or 0.0,
        espesor_nom=row["espesor_nom"] or 0.0,
        desarrollo=row["desarrollo"] or 0.0,
        capacidad=row["capacidad"] or 0.0,
        peso=row["peso"] or 0.0,
    )
