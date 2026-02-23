import math
from dataclasses import dataclass
from typing import Optional

from app.database import get_connection

# Fixed C factor for tubular plates per ASME VIII-1 simplified approach
C_PLACA = 0.33

TIPOS_PLACA = [
    ("a", "Tipo a — Placa tubular integral, ambos extremos del cuerpo"),
    ("b", "Tipo b — Placa tubular integral / extremo flotante empaquetado"),
    ("c", "Tipo c — Placa tubular empaquetada, ambos extremos"),
    ("d", "Tipo d — Placa tubular empaquetada / extremo flotante"),
    ("e", "Tipo e — Haz de tubos en U (U-tube)"),
    ("f", "Tipo f — Placa tubular fija con cuerpo de dilatación"),
    ("g", "Tipo g — Tapa circular plana, remachada"),
    ("h", "Tipo h — Tapa circular plana, soldada en filete"),
    ("k", "Tipo k — Tapa circular plana, soldada penetración total"),
    ("m", "Tipo m — Tapa circular plana con flange integral"),
]

TIPO_KEYS = [t[0] for t in TIPOS_PLACA]
TIPO_DESC = {t[0]: t[1] for t in TIPOS_PLACA}


@dataclass
class PlacaTubular:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    cantidad: int = 1
    D0: float = 0.0          # Outer/total diameter (mm)
    d: float = 0.0           # Effective/tube-bundle diameter (mm)
    tipo_placa: str = "a"    # Configuration key
    factor_k: float = 1.0    # Reinforcement coefficient
    eficiencia: float = 1.0  # Joint efficiency
    material: str = ""
    espesor_calc: float = 0.0   # mm — calculated minimum
    espesor_nom: float = 0.0    # mm — adopted nominal
    espesor_env: float = 0.0    # mm — measured/existing
    desarrollo: float = 0.0     # m²
    peso: float = 0.0           # kg

    @staticmethod
    def calcular_espesor(P: float, d: float, k: float,
                         S: float, eta: float) -> float:
        """t = d × k × sqrt(C × P / (S × eta))

        P:   design pressure (MPa)
        d:   effective diameter (mm)
        k:   reinforcement coefficient
        S:   allowable stress (MPa)
        eta: joint efficiency
        """
        denom = S * eta
        if denom <= 0 or d <= 0:
            return 0.0
        val = C_PLACA * P / denom
        if val < 0:
            return 0.0
        return d * k * math.sqrt(val)

    @staticmethod
    def calcular_desarrollo(D0: float) -> float:
        """Plate area = π × D0² / 4  (m²)"""
        return math.pi * (D0 / 1000.0) ** 2 / 4.0

    @staticmethod
    def calcular_peso(D0: float, t_nom: float, cantidad: int,
                      densidad: float = 7850.0) -> float:
        """Total weight for `cantidad` plates (kg)."""
        vol_uno = math.pi / 4.0 * (D0 / 1000.0) ** 2 * (t_nom / 1000.0)
        return vol_uno * densidad * cantidad

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO placas_tubulares
                   (modelo_id, cantidad, D0, d, tipo_placa, factor_k,
                    eficiencia, material, espesor_calc, espesor_nom,
                    espesor_env, desarrollo, peso)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.cantidad, self.D0, self.d,
                 self.tipo_placa, self.factor_k, self.eficiencia,
                 self.material, self.espesor_calc, self.espesor_nom,
                 self.espesor_env, self.desarrollo, self.peso),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE placas_tubulares SET
                   cantidad=?, D0=?, d=?, tipo_placa=?, factor_k=?,
                   eficiencia=?, material=?, espesor_calc=?, espesor_nom=?,
                   espesor_env=?, desarrollo=?, peso=?
                   WHERE id=?""",
                (self.cantidad, self.D0, self.d, self.tipo_placa,
                 self.factor_k, self.eficiencia, self.material,
                 self.espesor_calc, self.espesor_nom, self.espesor_env,
                 self.desarrollo, self.peso, self.id),
            )
        conn.commit()
        conn.close()


def obtener_placa(modelo_id: int) -> Optional[PlacaTubular]:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM placas_tubulares WHERE modelo_id = ?", (modelo_id,)
    )
    row = cur.fetchone()
    conn.close()
    return _row_to_placa(row) if row else None


def _row_to_placa(row) -> PlacaTubular:
    return PlacaTubular(
        id=row["id"],
        modelo_id=row["modelo_id"],
        cantidad=row["cantidad"] or 1,
        D0=row["D0"] or 0.0,
        d=row["d"] or 0.0,
        tipo_placa=row["tipo_placa"] or "a",
        factor_k=row["factor_k"] or 1.0,
        eficiencia=row["eficiencia"] or 1.0,
        material=row["material"] or "",
        espesor_calc=row["espesor_calc"] or 0.0,
        espesor_nom=row["espesor_nom"] or 0.0,
        espesor_env=row["espesor_env"] or 0.0,
        desarrollo=row["desarrollo"] or 0.0,
        peso=row["peso"] or 0.0,
    )
