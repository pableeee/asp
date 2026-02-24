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
    presion_apertura: float = 0.0     # bar  (set point operación)
    presion_reposicion: float = 0.0   # bar
    capacidad_descarga: float = 0.0   # kg/h
    orificio: str = ""
    fluido: str = ""
    fecha_calibracion: str = ""
    prox_calibracion: str = ""
    nro_cert_calib: str = ""
    # ── Calibration detail (Acta de Calibración) ──────────────────────────────
    nro_acta: str = ""          # Nº Acta de calibración
    nro_acta_ver: str = ""      # Nº Acta de verificación de referencia
    presion_timbre: float = 0.0 # bar — presión de timbre (set point calibrado)
    fluido_cal: str = ""        # fluido de prueba usado en calibración
    norma_cal: str = ""         # norma empleada (ej. ASME PTC 25)
    manometro: str = ""         # manómetro utilizado (ID / número de patrón)
    rango_mano: str = ""        # rango del manómetro
    taller: str = ""            # taller / laboratorio de calibración
    otras_rep: str = ""         # otras reparaciones (texto libre)
    limpieza: bool = False
    reem_obturador: bool = False
    reem_resorte: bool = False
    mec_asiento: bool = False
    mec_obturador: bool = False

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO valvulas_seg
                   (modelo_id, cantidad, marca, modelo_vsv, nro_serie,
                    presion_apertura, presion_reposicion, capacidad_descarga,
                    orificio, fluido, fecha_calibracion, prox_calibracion,
                    nro_cert_calib, nro_acta, nro_acta_ver, presion_timbre,
                    fluido_cal, norma_cal, manometro, rango_mano, taller,
                    otras_rep, limpieza, reem_obturador, reem_resorte,
                    mec_asiento, mec_obturador)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id, self.cantidad, self.marca, self.modelo_vsv,
                 self.nro_serie, self.presion_apertura, self.presion_reposicion,
                 self.capacidad_descarga, self.orificio, self.fluido,
                 self.fecha_calibracion, self.prox_calibracion, self.nro_cert_calib,
                 self.nro_acta, self.nro_acta_ver, self.presion_timbre,
                 self.fluido_cal, self.norma_cal, self.manometro, self.rango_mano,
                 self.taller, self.otras_rep,
                 int(self.limpieza), int(self.reem_obturador), int(self.reem_resorte),
                 int(self.mec_asiento), int(self.mec_obturador)),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE valvulas_seg SET cantidad=?, marca=?, modelo_vsv=?,
                   nro_serie=?, presion_apertura=?, presion_reposicion=?,
                   capacidad_descarga=?, orificio=?, fluido=?,
                   fecha_calibracion=?, prox_calibracion=?, nro_cert_calib=?,
                   nro_acta=?, nro_acta_ver=?, presion_timbre=?,
                   fluido_cal=?, norma_cal=?, manometro=?, rango_mano=?,
                   taller=?, otras_rep=?, limpieza=?, reem_obturador=?,
                   reem_resorte=?, mec_asiento=?, mec_obturador=?
                   WHERE id=?""",
                (self.cantidad, self.marca, self.modelo_vsv, self.nro_serie,
                 self.presion_apertura, self.presion_reposicion, self.capacidad_descarga,
                 self.orificio, self.fluido, self.fecha_calibracion,
                 self.prox_calibracion, self.nro_cert_calib,
                 self.nro_acta, self.nro_acta_ver, self.presion_timbre,
                 self.fluido_cal, self.norma_cal, self.manometro, self.rango_mano,
                 self.taller, self.otras_rep,
                 int(self.limpieza), int(self.reem_obturador), int(self.reem_resorte),
                 int(self.mec_asiento), int(self.mec_obturador), self.id),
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
        nro_acta=row["nro_acta"] or "",
        nro_acta_ver=row["nro_acta_ver"] or "",
        presion_timbre=row["presion_timbre"] or 0.0,
        fluido_cal=row["fluido_cal"] or "",
        norma_cal=row["norma_cal"] or "",
        manometro=row["manometro"] or "",
        rango_mano=row["rango_mano"] or "",
        taller=row["taller"] or "",
        otras_rep=row["otras_rep"] or "",
        limpieza=bool(row["limpieza"]),
        reem_obturador=bool(row["reem_obturador"]),
        reem_resorte=bool(row["reem_resorte"]),
        mec_asiento=bool(row["mec_asiento"]),
        mec_obturador=bool(row["mec_obturador"]),
    )
