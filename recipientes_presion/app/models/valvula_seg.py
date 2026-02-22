from dataclasses import dataclass
from typing import Optional
from app.database import get_connection


@dataclass
class ValvulaSeg:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    cantidad: int = 1
    marca: str = ""
    modelo_vsv: str = ""
    nro_serie: str = ""
    presion_apertura: float = 0.0     # bar
    presion_reposicion: float = 0.0   # bar
    capacidad_descarga: float = 0.0   # kg/h
    orificio: str = ""
    fluido: str = ""
    fecha_calibracion: str = ""
    prox_calibracion: str = ""
    nro_cert_calib: str = ""

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO valvulas_seg
                   (modelo_id, cantidad, marca, modelo_vsv, nro_serie,
                    presion_apertura, presion_reposicion, capacidad_descarga,
                    orificio, fluido, fecha_calibracion, prox_calibracion, nro_cert_calib)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.cantidad, self.marca, self.modelo_vsv,
                 self.nro_serie, self.presion_apertura, self.presion_reposicion,
                 self.capacidad_descarga, self.orificio, self.fluido,
                 self.fecha_calibracion, self.prox_calibracion, self.nro_cert_calib),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE valvulas_seg SET cantidad=?, marca=?, modelo_vsv=?,
                   nro_serie=?, presion_apertura=?, presion_reposicion=?,
                   capacidad_descarga=?, orificio=?, fluido=?,
                   fecha_calibracion=?, prox_calibracion=?, nro_cert_calib=?
                   WHERE id=?""",
                (self.cantidad, self.marca, self.modelo_vsv, self.nro_serie,
                 self.presion_apertura, self.presion_reposicion, self.capacidad_descarga,
                 self.orificio, self.fluido, self.fecha_calibracion,
                 self.prox_calibracion, self.nro_cert_calib, self.id),
            )
        conn.commit()
        conn.close()


def obtener_valvula_seg(modelo_id: int) -> Optional[ValvulaSeg]:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM valvulas_seg WHERE modelo_id=?", (modelo_id,))
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else None


def _row_to(row) -> ValvulaSeg:
    return ValvulaSeg(
        id=row["id"],
        modelo_id=row["modelo_id"],
        cantidad=row["cantidad"] or 1,
        marca=row["marca"] or "",
        modelo_vsv=row["modelo_vsv"] or "",
        nro_serie=row["nro_serie"] or "",
        presion_apertura=row["presion_apertura"] or 0.0,
        presion_reposicion=row["presion_reposicion"] or 0.0,
        capacidad_descarga=row["capacidad_descarga"] or 0.0,
        orificio=row["orificio"] or "",
        fluido=row["fluido"] or "",
        fecha_calibracion=row["fecha_calibracion"] or "",
        prox_calibracion=row["prox_calibracion"] or "",
        nro_cert_calib=row["nro_cert_calib"] or "",
    )
