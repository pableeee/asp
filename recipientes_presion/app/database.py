import sqlite3
from pathlib import Path

DATA_DIR = Path(__file__).parent.parent / "data"
DB_PATH = DATA_DIR / "recipientes.db"

SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS empresas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre TEXT NOT NULL,
    direccion TEXT, ciudad TEXT, provincia TEXT,
    cuit TEXT, contacto TEXT, telefono TEXT, email TEXT
);

CREATE TABLE IF NOT EXISTS modelos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre TEXT NOT NULL,
    fluido TEXT,
    fabricante TEXT,
    presion_max REAL,
    temp_max INTEGER,
    codigo TEXT DEFAULT 'ASME VIII-DIV.1',
    capacidad_nom REAL,
    configuracion TEXT,
    disposicion TEXT,
    tipo_apoyo TEXT,
    dim_apoyo TEXT,
    notas TEXT,
    creado_en TEXT DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS envolventes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    diametro REAL,
    longitud REAL,
    tipo_soldadura TEXT,
    metodo_soldadura TEXT,
    radio_soldadura TEXT,
    eficiencia REAL,
    material TEXT,
    espesor_calc REAL,
    espesor_nom REAL,
    desarrollo REAL,
    capacidad REAL,
    peso REAL
);

CREATE TABLE IF NOT EXISTS cabezas_elipt (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    cantidad INTEGER DEFAULT 1,
    diametro REAL,
    pollera REAL,
    eficiencia REAL,
    material TEXT,
    espesor_calc REAL,
    espesor_nom REAL,
    desarrollo REAL,
    capacidad REAL,
    peso REAL
);

CREATE TABLE IF NOT EXISTS cabezas_conic (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    cantidad INTEGER DEFAULT 1,
    diam_mayor REAL,
    diam_menor REAL,
    altura REAL,
    eficiencia REAL,
    material TEXT,
    espesor_calc REAL,
    espesor_nom REAL,
    desarrollo REAL,
    capacidad REAL,
    peso REAL
);

CREATE TABLE IF NOT EXISTS cabezas_toris (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    cantidad INTEGER DEFAULT 1,
    diametro REAL,
    radio_corona REAL,
    radio_torico REAL,
    pollera REAL,
    eficiencia REAL,
    material TEXT,
    espesor_calc REAL,
    espesor_nom REAL,
    desarrollo REAL,
    capacidad REAL,
    peso REAL
);

CREATE TABLE IF NOT EXISTS cabezas_esfer (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    cantidad INTEGER DEFAULT 1,
    radio REAL,
    eficiencia REAL,
    material TEXT,
    espesor_calc REAL,
    espesor_nom REAL,
    desarrollo REAL,
    capacidad REAL,
    peso REAL
);

CREATE TABLE IF NOT EXISTS tapas_planas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    cantidad INTEGER DEFAULT 1,
    diametro REAL,
    tipo_union TEXT,
    eficiencia REAL,
    material TEXT,
    espesor_calc REAL,
    espesor_nom REAL,
    peso REAL
);

CREATE TABLE IF NOT EXISTS placas_tubulares (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    cantidad INTEGER DEFAULT 1,
    D0 REAL,
    d REAL,
    tipo_placa TEXT,
    factor_k REAL DEFAULT 1.0,
    eficiencia REAL DEFAULT 1.0,
    material TEXT,
    espesor_calc REAL,
    espesor_nom REAL,
    espesor_env REAL,
    desarrollo REAL,
    peso REAL
);

CREATE TABLE IF NOT EXISTS inspecciones (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    fecha TEXT NOT NULL,
    tipo TEXT,
    inspector TEXT,
    resultado TEXT,
    observaciones TEXT,
    fecha_vencimiento TEXT,
    nro_acta TEXT,
    creado_en TEXT DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS pruebas_h (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    fecha TEXT NOT NULL,
    presion_prueba REAL,
    duracion INTEGER,
    temp_fluido REAL,
    fluido TEXT,
    resultado TEXT,
    observaciones TEXT
);

CREATE TABLE IF NOT EXISTS pruebas_n (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    fecha TEXT NOT NULL,
    presion_prueba REAL,
    duracion INTEGER,
    resultado TEXT,
    observaciones TEXT
);

CREATE TABLE IF NOT EXISTS valvulas_seg (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    cantidad INTEGER DEFAULT 1,
    marca TEXT,
    modelo_vsv TEXT,
    nro_serie TEXT,
    presion_apertura REAL,
    presion_reposicion REAL,
    capacidad_descarga REAL,
    orificio TEXT,
    fluido TEXT,
    fecha_calibracion TEXT,
    prox_calibracion TEXT,
    nro_cert_calib TEXT
);

CREATE TABLE IF NOT EXISTS med_espesores (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    fecha TEXT NOT NULL,
    inspector TEXT,
    equipo_med TEXT,
    nro_acta TEXT,
    resultado TEXT,
    observaciones TEXT,
    e11 REAL, e12 REAL, e13 REAL, e14 REAL,
    e21 REAL, e22 REAL, e23 REAL, e24 REAL,
    e31 REAL, e32 REAL, e33 REAL, e34 REAL,
    e41 REAL, e42 REAL, e43 REAL, e44 REAL,
    c11 REAL, c12 REAL, c13 REAL, c14 REAL, c15 REAL, c16 REAL,
    c21 REAL, c22 REAL, c23 REAL, c24 REAL, c25 REAL, c26 REAL
);

CREATE TABLE IF NOT EXISTS med_durezas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    fecha TEXT NOT NULL,
    inspector TEXT,
    equipo_med TEXT,
    escala TEXT,
    nro_acta TEXT,
    resultado TEXT,
    observaciones TEXT,
    e11 REAL, e12 REAL, e13 REAL, e14 REAL,
    e21 REAL, e22 REAL, e23 REAL, e24 REAL,
    c11 REAL, c12 REAL, c13 REAL, c14 REAL,
    c21 REAL, c22 REAL, c23 REAL, c24 REAL
);

CREATE TABLE IF NOT EXISTS actas_verificacion (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    fecha TEXT NOT NULL,
    nro_acta TEXT,
    inspector TEXT,
    nro_matricula TEXT,
    marco TEXT,
    resultado TEXT,
    observaciones TEXT,
    ref_inspeccion TEXT,
    ref_prueba_h TEXT,
    ref_prueba_n TEXT,
    ref_espesores TEXT,
    ref_dureza TEXT,
    ref_valvula TEXT
);

CREATE TABLE IF NOT EXISTS soldaduras_insp (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    long_tipo TEXT, long_metodo TEXT, long_radiografiado TEXT,
    long_refuerzos TEXT, long_otros TEXT,
    circ_tipo TEXT, circ_metodo TEXT, circ_radiografiado TEXT,
    circ_refuerzos TEXT, circ_otros TEXT,
    alivio_tipo TEXT, alivio_metodo TEXT,
    notas TEXT
);

CREATE TABLE IF NOT EXISTS configuracion (
    clave TEXT PRIMARY KEY,
    valor TEXT
);

CREATE TABLE IF NOT EXISTS vsv_catalogo (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    marca TEXT NOT NULL,
    modelo TEXT NOT NULL,
    tipo TEXT,
    rango_presion TEXT,
    rango_temp TEXT,
    material_cpo TEXT,
    material_int TEXT,
    material_res TEXT
);

CREATE TABLE IF NOT EXISTS vsv_orificos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    marca TEXT NOT NULL,
    orificio TEXT NOT NULL,
    diametro REAL,
    kd REAL
);

CREATE TABLE IF NOT EXISTS materiales_astm (
    designacion TEXT PRIMARY KEY,
    aplicacion TEXT,
    t100 REAL, t150 REAL, t200 REAL, t250 REAL, t300 REAL,
    t350 REAL, t400 REAL, t450 REAL, t500 REAL, t550 REAL,
    t600 REAL, t650 REAL, t700 REAL, t750 REAL, t800 REAL,
    t850 REAL, t900 REAL
);
"""

# Allowable stress values in MPa, per temperature column (100°C..900°C)
# Source: ASME Section II Part D (representative values)
ASTM_SEED = [
    ("SA-36",     "Chapa estructural y recipientes de presión",
     137, 130, 121, 113, 107,  98,  84, None, None, None, None, None, None, None, None, None, None),
    ("SA-285-C",  "Chapa para recipientes de presión — baja y media resistencia",
      96,  96,  96,  92,  88,  80, None, None, None, None, None, None, None, None, None, None, None),
    ("SA-516-60", "Chapa para recipientes — servicio temperatura moderada",
     117, 117, 117, 110, 103,  91,  76,  59, None, None, None, None, None, None, None, None, None),
    ("SA-516-70", "Chapa para recipientes — servicio temperatura moderada",
     138, 138, 138, 135, 128, 118, 100,  82,  65, None, None, None, None, None, None, None, None),
    ("SA-53-B",   "Tubería de acero soldada y sin costura",
     103, 103, 100,  93,  86,  76, None, None, None, None, None, None, None, None, None, None, None),
    ("SA-106-B",  "Tubería sin costura para servicio alta temperatura",
     117, 117, 117, 110, 103,  96,  82,  62,  46, None, None, None, None, None, None, None, None),
    ("SA-106-C",  "Tubería sin costura para servicio alta temperatura",
     138, 138, 138, 131, 124, 116, 100,  78,  58, None, None, None, None, None, None, None, None),
    ("SA-240-304","Chapa acero inoxidable austenítico",
     138, 131, 124, 118, 114, 110, 107, 103, 101,  99,  97,  96,  94,  91,  86,  79, None),
    ("SA-240-316","Chapa acero inoxidable austenítico con Mo",
     138, 131, 124, 120, 117, 115, 113, 111, 109, 108, 106, 104, 101,  96,  88,  74, None),
]


def get_connection() -> sqlite3.Connection:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute("PRAGMA foreign_keys = ON")
    conn.row_factory = sqlite3.Row
    return conn


def _add_column(conn: sqlite3.Connection, table: str, column: str, col_type: str) -> None:
    """Idempotent ALTER TABLE ADD COLUMN — silently ignores duplicate column errors."""
    try:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {col_type}")
    except Exception:
        pass


def init_db():
    conn = get_connection()
    # Create tables one by one so FK pragma stays active
    for stmt in SCHEMA_SQL.split(";\n\n"):
        stmt = stmt.strip()
        if stmt:
            conn.execute(stmt)

    # Idempotent migrations: extend modelos with vessel-instance fields
    _add_column(conn, "modelos", "empresa_id",        "INTEGER")
    _add_column(conn, "modelos", "nro_serie",          "TEXT")
    _add_column(conn, "modelos", "anio_fabricacion",   "INTEGER")
    _add_column(conn, "modelos", "nro_inscripcion",    "TEXT")

    # Extend empresas with OPDS/CI declaration fields
    _add_column(conn, "empresas", "expediente", "TEXT")
    _add_column(conn, "empresas", "rubro",      "TEXT")

    cur = conn.execute("SELECT COUNT(*) FROM materiales_astm")
    if cur.fetchone()[0] == 0:
        conn.executemany(
            "INSERT INTO materiales_astm VALUES "
            "(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            ASTM_SEED,
        )
    conn.commit()
    conn.close()
