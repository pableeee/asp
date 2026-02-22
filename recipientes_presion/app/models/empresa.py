from dataclasses import dataclass
from typing import Optional, List
from app.database import get_connection


@dataclass
class Empresa:
    id: Optional[int] = None
    nombre: str = ""
    direccion: str = ""
    ciudad: str = ""
    provincia: str = ""
    cuit: str = ""
    contacto: str = ""
    telefono: str = ""
    email: str = ""

    def save(self):
        conn = get_connection()
        if self.id is None:
            cur = conn.execute(
                """INSERT INTO empresas
                   (nombre, direccion, ciudad, provincia, cuit, contacto, telefono, email)
                   VALUES (?,?,?,?,?,?,?,?)""",
                (self.nombre, self.direccion, self.ciudad, self.provincia,
                 self.cuit, self.contacto, self.telefono, self.email),
            )
            self.id = cur.lastrowid
        else:
            conn.execute(
                """UPDATE empresas SET nombre=?, direccion=?, ciudad=?, provincia=?,
                   cuit=?, contacto=?, telefono=?, email=? WHERE id=?""",
                (self.nombre, self.direccion, self.ciudad, self.provincia,
                 self.cuit, self.contacto, self.telefono, self.email, self.id),
            )
        conn.commit()
        conn.close()

    def delete(self):
        if self.id is not None:
            conn = get_connection()
            conn.execute("DELETE FROM empresas WHERE id=?", (self.id,))
            conn.commit()
            conn.close()


def listar_empresas() -> List[Empresa]:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM empresas ORDER BY nombre")
    rows = cur.fetchall()
    conn.close()
    return [_row_to(r) for r in rows]


def obtener_empresa(empresa_id: int) -> Optional[Empresa]:
    conn = get_connection()
    cur = conn.execute("SELECT * FROM empresas WHERE id=?", (empresa_id,))
    row = cur.fetchone()
    conn.close()
    return _row_to(row) if row else None


def _row_to(row) -> Empresa:
    return Empresa(
        id=row["id"],
        nombre=row["nombre"] or "",
        direccion=row["direccion"] or "",
        ciudad=row["ciudad"] or "",
        provincia=row["provincia"] or "",
        cuit=row["cuit"] or "",
        contacto=row["contacto"] or "",
        telefono=row["telefono"] or "",
        email=row["email"] or "",
    )
