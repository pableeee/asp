from dataclasses import dataclass, fields
from app.database import get_connection


@dataclass
class Configuracion:
    # Firma / engineering firm
    firma_nombre: str = ""
    firma_domicilio: str = ""
    firma_telefono: str = ""
    firma_email: str = ""

    # Profesional 1
    prof1_nombre: str = ""
    prof1_domicilio_real: str = ""
    prof1_domicilio_legal: str = ""
    prof1_matricula_cipba: str = ""
    prof1_matricula_opds: str = ""

    # Profesional 2
    prof2_nombre: str = ""
    prof2_domicilio_real: str = ""
    prof2_domicilio_legal: str = ""
    prof2_matricula_cipba: str = ""
    prof2_matricula_opds: str = ""

    @classmethod
    def cargar(cls) -> "Configuracion":
        c = cls()
        conn = get_connection()
        for row in conn.execute("SELECT clave, valor FROM configuracion"):
            if hasattr(c, row["clave"]):
                setattr(c, row["clave"], row["valor"] or "")
        conn.close()
        return c

    def guardar(self):
        conn = get_connection()
        for f in fields(self):
            conn.execute(
                "INSERT OR REPLACE INTO configuracion (clave, valor) VALUES (?,?)",
                (f.name, getattr(self, f.name)),
            )
        conn.commit()
        conn.close()
