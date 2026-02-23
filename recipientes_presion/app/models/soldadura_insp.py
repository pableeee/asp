from dataclasses import dataclass
from typing import Optional
from app.database import get_connection


@dataclass
class SoldaduraInsp:
    id: Optional[int] = None
    modelo_id: Optional[int] = None
    long_tipo: str = ""
    long_metodo: str = ""
    long_radiografiado: str = ""
    long_refuerzos: str = ""
    long_otros: str = ""
    circ_tipo: str = ""
    circ_metodo: str = ""
    circ_radiografiado: str = ""
    circ_refuerzos: str = ""
    circ_otros: str = ""
    alivio_tipo: str = ""
    alivio_metodo: str = ""
    notas: str = ""

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO soldaduras_insp
                   (modelo_id,
                    long_tipo, long_metodo, long_radiografiado, long_refuerzos, long_otros,
                    circ_tipo, circ_metodo, circ_radiografiado, circ_refuerzos, circ_otros,
                    alivio_tipo, alivio_metodo, notas)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (self.modelo_id,
                 self.long_tipo, self.long_metodo, self.long_radiografiado,
                 self.long_refuerzos, self.long_otros,
                 self.circ_tipo, self.circ_metodo, self.circ_radiografiado,
                 self.circ_refuerzos, self.circ_otros,
                 self.alivio_tipo, self.alivio_metodo, self.notas),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE soldaduras_insp SET
                   long_tipo=?, long_metodo=?, long_radiografiado=?, long_refuerzos=?, long_otros=?,
                   circ_tipo=?, circ_metodo=?, circ_radiografiado=?, circ_refuerzos=?, circ_otros=?,
                   alivio_tipo=?, alivio_metodo=?, notas=?
                   WHERE id=?""",
                (self.long_tipo, self.long_metodo, self.long_radiografiado,
                 self.long_refuerzos, self.long_otros,
                 self.circ_tipo, self.circ_metodo, self.circ_radiografiado,
                 self.circ_refuerzos, self.circ_otros,
                 self.alivio_tipo, self.alivio_metodo, self.notas,
                 self.id),
            )
        conn.commit()
        conn.close()

    def delete(self):
        if self.id is None:
            return
        conn = get_connection()
        conn.execute("DELETE FROM soldaduras_insp WHERE id=?", (self.id,))
        conn.commit()
        conn.close()


def obtener_soldadura(modelo_id: int) -> SoldaduraInsp:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM soldaduras_insp WHERE modelo_id=?", (modelo_id,))
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else SoldaduraInsp(modelo_id=modelo_id)


def _row_to(row) -> SoldaduraInsp:
    return SoldaduraInsp(
        id=row["id"],
        modelo_id=row["modelo_id"],
        long_tipo=row["long_tipo"] or "",
        long_metodo=row["long_metodo"] or "",
        long_radiografiado=row["long_radiografiado"] or "",
        long_refuerzos=row["long_refuerzos"] or "",
        long_otros=row["long_otros"] or "",
        circ_tipo=row["circ_tipo"] or "",
        circ_metodo=row["circ_metodo"] or "",
        circ_radiografiado=row["circ_radiografiado"] or "",
        circ_refuerzos=row["circ_refuerzos"] or "",
        circ_otros=row["circ_otros"] or "",
        alivio_tipo=row["alivio_tipo"] or "",
        alivio_metodo=row["alivio_metodo"] or "",
        notas=row["notas"] or "",
    )
