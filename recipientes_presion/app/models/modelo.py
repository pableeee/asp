from dataclasses import dataclass, field
from typing import Optional
from app.database import get_connection


@dataclass
class Modelo:
    id: Optional[int] = None
    nombre: str = ""
    fluido: str = ""
    fabricante: str = ""
    presion_max: float = 0.0        # bar
    temp_max: int = 0               # °C
    codigo: str = "ASME VIII-DIV.1"
    capacidad_nom: float = 0.0      # litros
    configuracion: str = ""
    disposicion: str = ""
    tipo_apoyo: str = ""
    dim_apoyo: str = ""
    notas: str = ""
    # Instance / identification fields (Phase 2)
    empresa_id: Optional[int] = None
    nro_serie: str = ""
    anio_fabricacion: Optional[int] = None
    nro_inscripcion: str = ""

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO modelos
                   (nombre, fluido, fabricante, presion_max, temp_max, codigo,
                    capacidad_nom, configuracion, disposicion, tipo_apoyo, dim_apoyo, notas,
                    empresa_id, nro_serie, anio_fabricacion, nro_inscripcion)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (self.nombre, self.fluido, self.fabricante, self.presion_max,
                 self.temp_max, self.codigo, self.capacidad_nom, self.configuracion,
                 self.disposicion, self.tipo_apoyo, self.dim_apoyo, self.notas,
                 self.empresa_id, self.nro_serie, self.anio_fabricacion, self.nro_inscripcion),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE modelos SET nombre=?, fluido=?, fabricante=?, presion_max=?,
                   temp_max=?, codigo=?, capacidad_nom=?, configuracion=?, disposicion=?,
                   tipo_apoyo=?, dim_apoyo=?, notas=?,
                   empresa_id=?, nro_serie=?, anio_fabricacion=?, nro_inscripcion=?
                   WHERE id=?""",
                (self.nombre, self.fluido, self.fabricante, self.presion_max,
                 self.temp_max, self.codigo, self.capacidad_nom, self.configuracion,
                 self.disposicion, self.tipo_apoyo, self.dim_apoyo, self.notas,
                 self.empresa_id, self.nro_serie, self.anio_fabricacion, self.nro_inscripcion,
                 self.id),
            )
        conn.commit()
        conn.close()

    def delete(self):
        if self.id is None:
            return
        conn = get_connection()
        conn.execute("DELETE FROM modelos WHERE id = ?", (self.id,))
        conn.commit()
        conn.close()


def listar_modelos() -> list:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM modelos ORDER BY nombre")
    rows = cur.fetchall()
    conn.close()
    return [_row_to_modelo(r) for r in rows]


def listar_modelos_empresa(empresa_id: int) -> list:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM modelos WHERE empresa_id = ? ORDER BY nombre",
        (empresa_id,),
    )
    rows = cur.fetchall()
    conn.close()
    return [_row_to_modelo(r) for r in rows]


def obtener_modelo(modelo_id: int) -> Optional[Modelo]:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM modelos WHERE id = ?", (modelo_id,))
    row = cur.fetchone()
    conn.close()
    return _row_to_modelo(row) if row else None


def _row_to_modelo(row) -> Modelo:
    keys = row.keys()
    return Modelo(
        id=row["id"],
        nombre=row["nombre"] or "",
        fluido=row["fluido"] or "",
        fabricante=row["fabricante"] or "",
        presion_max=row["presion_max"] or 0.0,
        temp_max=row["temp_max"] or 0,
        codigo=row["codigo"] or "ASME VIII-DIV.1",
        capacidad_nom=row["capacidad_nom"] or 0.0,
        configuracion=row["configuracion"] or "",
        disposicion=row["disposicion"] or "",
        tipo_apoyo=row["tipo_apoyo"] or "",
        dim_apoyo=row["dim_apoyo"] or "",
        notas=row["notas"] or "",
        empresa_id=row["empresa_id"] if "empresa_id" in keys else None,
        nro_serie=row["nro_serie"] if "nro_serie" in keys else "",
        anio_fabricacion=row["anio_fabricacion"] if "anio_fabricacion" in keys else None,
        nro_inscripcion=row["nro_inscripcion"] if "nro_inscripcion" in keys else "",
    )
