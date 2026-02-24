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

CREATE TABLE IF NOT EXISTS fluidos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre TEXT NOT NULL UNIQUE,
    M REAL,
    k REAL,
    Z REAL DEFAULT 1.0,
    sgg REAL,
    sgl REAL,
    punto_inf REAL,
    punto_ebul REAL,
    densidad REAL
);

CREATE TABLE IF NOT EXISTS bulones_catalogo (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    norma TEXT NOT NULL,
    denominacion TEXT NOT NULL,
    dia_nom REAL,
    dia_core REAL,
    hilos_pulg REAL,
    root_area REAL
);

CREATE TABLE IF NOT EXISTS juntas_catalogo (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    tipo TEXT NOT NULL,
    esp_jta REAL DEFAULT 0,
    factor_m REAL,
    yo REAL,
    columna TEXT
);

CREATE TABLE IF NOT EXISTS bridas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    modelo_id INTEGER REFERENCES modelos(id) ON DELETE CASCADE,
    nro INTEGER DEFAULT 1,
    tipo_brida TEXT,
    sketch TEXT,
    loi TEXT,
    funcion TEXT,
    plano TEXT,
    revision TEXT,
    fecha TEXT,
    P REAL,
    temp INTEGER,
    A REAL,
    B REAL,
    C REAL,
    G REAL,
    go REAL,
    g1 REAL,
    h REAL,
    cf REAL,
    mater_brida TEXT,
    Sfa REAL,
    Sfd REAL,
    mater_cuello TEXT,
    Sna REAL,
    Snd REAL,
    mater_bulon TEXT,
    Sba REAL,
    Sbd REAL,
    mater_junta TEXT,
    clase_junta TEXT,
    facing_sketch TEXT,
    m REAL,
    yo REAL,
    columna TEXT,
    N REAL,
    Wo REAL,
    Tn REAL,
    bo REAL,
    b1 REAL,
    Wm1 REAL,
    Wm2 REAL,
    W REAL,
    Am1 REAL,
    Am2 REAL,
    norma_bulon TEXT,
    medida TEXT,
    Abu REAL,
    Nb INTEGER,
    HDo REAL,
    HGo REAL,
    HTo REAL,
    hD REAL,
    hG REAL,
    hT REAL,
    Mo1 REAL,
    Mo2 REAL,
    mo REAL,
    ho REAL,
    f_factor REAL,
    e_factor REAL,
    FL REAL,
    VL REAL,
    d_factor REAL,
    T_factor REAL,
    Y_factor REAL,
    Z_factor REAL,
    U_factor REAL,
    L_factor REAL,
    tnom REAL,
    tc REAL,
    SH REAL,
    SR REAL,
    ST REAL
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


# Fluid properties: (nombre, M kg/kmol, k Cp/Cv, Z, SGG vs aire, SGL vs agua,
#                    punto_inf °C, punto_ebul °C, densidad kg/m³)
FLUIDOS_SEED = [
    ("Aire",               28.97, 1.40, 1.000, 1.000, None,  None,  -194.0, 1.293),
    ("Nitrógeno (N₂)",     28.01, 1.40, 1.000, 0.967, None,  None,  -196.0, 1.251),
    ("Oxígeno (O₂)",       32.00, 1.40, 1.000, 1.105, None,  None,  -183.0, 1.429),
    ("CO₂",                44.01, 1.28, 0.994, 1.519, None,  None,   -78.5, 1.977),
    ("Metano (CH₄)",       16.04, 1.32, 1.000, 0.554, None,  None,  -161.0, 0.717),
    ("Etano (C₂H₆)",       30.07, 1.22, 1.000, 1.038, None,  None,   -89.0, 1.356),
    ("Propano (C₃H₈)",     44.10, 1.13, 1.000, 1.522, 0.510, -104.0, -42.0, 2.009),
    ("Butano (C₄H₁₀)",     58.12, 1.10, 1.000, 2.007, 0.580,  -60.0,  -0.5, 2.703),
    ("GLP (típico)",       51.00, 1.11, 1.000, 1.760, 0.540,  -74.0, -20.0, 2.310),
    ("Gas natural (típico)",17.00,1.31, 0.970, 0.587, None,  None,  -162.0, 0.770),
    ("Hidrógeno (H₂)",      2.02, 1.41, 1.000, 0.070, None,  None,  -253.0, 0.090),
    ("Amoniaco (NH₃)",     17.03, 1.31, 1.000, 0.587, 0.682, None,   -33.4, 0.771),
    ("Cloro (Cl₂)",        70.91, 1.36, 1.000, 2.448, 1.560, None,   -34.0, 3.214),
    ("Etileno (C₂H₄)",     28.05, 1.24, 1.000, 0.968, None,  None,  -104.0, 1.263),
    ("Acetileno (C₂H₂)",   26.04, 1.23, 1.000, 0.898, None,  None,   -84.0, 1.175),
    ("Helio (He)",          4.00, 1.67, 1.000, 0.138, None,  None,  -269.0, 0.178),
    ("Argón (Ar)",         39.95, 1.67, 1.000, 1.379, None,  None,  -186.0, 1.784),
    ("Dióxido de azufre (SO₂)", 64.07, 1.29, 1.000, 2.211, 1.460, None, -10.0, 2.927),
    ("Sulfuro de hidrógeno (H₂S)", 34.08, 1.34, 1.000, 1.176, 0.780, None, -60.0, 1.539),
    ("Monóxido de carbono (CO)", 28.01, 1.40, 1.000, 0.967, None, None, -191.0, 1.250),
    ("Vapor de agua",      18.02, 1.33, 1.000, 0.622, None,  None,   100.0, 0.804),
]


# Bolt catalog seed data
# (norma, denominacion, dia_nom mm, dia_core mm, hilos_pulg*, root_area mm²)
# *metric: pitch in mm; UNC: threads per inch
BULONES_SEED = [
    # ── Métrica ISO 898 / DIN 976 ─────────────────────────────────────────────
    ("Métrica ISO",  "M8",        8.0,   6.647, 1.25,   36.6),
    ("Métrica ISO",  "M10",      10.0,   8.376, 1.50,   58.0),
    ("Métrica ISO",  "M12",      12.0,  10.106, 1.75,   84.3),
    ("Métrica ISO",  "M14",      14.0,  11.835, 2.00,  115.0),
    ("Métrica ISO",  "M16",      16.0,  13.835, 2.00,  157.0),
    ("Métrica ISO",  "M18",      18.0,  15.294, 2.50,  192.0),
    ("Métrica ISO",  "M20",      20.0,  17.294, 2.50,  245.0),
    ("Métrica ISO",  "M22",      22.0,  19.294, 2.50,  303.0),
    ("Métrica ISO",  "M24",      24.0,  20.752, 3.00,  353.0),
    ("Métrica ISO",  "M27",      27.0,  23.752, 3.00,  459.0),
    ("Métrica ISO",  "M30",      30.0,  26.211, 3.50,  561.0),
    ("Métrica ISO",  "M33",      33.0,  29.211, 3.50,  694.0),
    ("Métrica ISO",  "M36",      36.0,  31.670, 4.00,  817.0),
    ("Métrica ISO",  "M39",      39.0,  34.670, 4.00,  976.0),
    ("Métrica ISO",  "M42",      42.0,  37.129, 4.50, 1121.0),
    ("Métrica ISO",  "M45",      45.0,  40.129, 4.50, 1306.0),
    ("Métrica ISO",  "M48",      48.0,  42.587, 5.00, 1473.0),
    ("Métrica ISO",  "M52",      52.0,  46.587, 5.00, 1758.0),
    ("Métrica ISO",  "M56",      56.0,  50.046, 5.50, 2030.0),
    ("Métrica ISO",  "M60",      60.0,  54.046, 5.50, 2362.0),
    ("Métrica ISO",  "M64",      64.0,  57.505, 6.00, 2676.0),
    # ── ASTM A193 B7 — UNC (threads/inch) ────────────────────────────────────
    ("ASTM A193 B7", '1/2"-13',  12.70, 10.287, 13.0,  125.4),
    ("ASTM A193 B7", '5/8"-11',  15.875,13.003, 11.0,  198.1),
    ("ASTM A193 B7", '3/4"-10',  19.05, 15.913, 10.0,  284.1),
    ("ASTM A193 B7", '7/8"-9',   22.225,18.722,  9.0,  394.7),
    ("ASTM A193 B7", '1"-8',     25.40, 21.334,  8.0,  506.7),
    ("ASTM A193 B7", '1 1/8"-7', 28.575,24.046,  7.0,  643.2),
    ("ASTM A193 B7", '1 1/4"-7', 31.75, 27.221,  7.0,  820.0),
    ("ASTM A193 B7", '1 3/8"-6', 34.925,29.744,  6.0,  987.1),
    ("ASTM A193 B7", '1 1/2"-6', 38.10, 32.919,  6.0, 1194.0),
    ("ASTM A193 B7", '1 3/4"-5', 44.45, 38.150,  5.0, 1652.0),
    ("ASTM A193 B7", '2"-4.5',   50.80, 44.196,  4.5, 2190.0),
    ("ASTM A193 B7", '2 1/4"-4.5',57.15,50.546,  4.5, 2838.0),
    ("ASTM A193 B7", '2 1/2"-4', 63.50, 55.748,  4.0, 3393.0),
    ("ASTM A193 B7", '2 3/4"-4', 69.85, 62.098,  4.0, 4219.0),
    ("ASTM A193 B7", '3"-4',     76.20, 68.448,  4.0, 5164.0),
    ("ASTM A193 B7", '3 1/2"-4', 88.90, 81.148,  4.0, 7340.0),
    ("ASTM A193 B7", '4"-4',    101.60, 93.848,  4.0, 9837.0),
]

# Gasket catalog seed data — ASME VIII-1 Table 2-5.1
# (tipo, esp_jta mm, factor_m, yo MPa, columna)
# esp_jta=0 means thickness not applicable (ring joints, spiral wound)
JUNTAS_SEED = [
    # ── No metálicas ─────────────────────────────────────────────────────────
    ("Caucho duro (dur > 75)",                  3.0,  6.50, 202.0, "I"),
    ("Caucho blando (dur < 75)",                3.0,  1.00,   2.1, "II"),
    ("Hoja vegetal",                            3.0,  1.75,   7.6, "II"),
    ("Cartón asfaltado",                        3.0,  2.00,  11.0, "II"),
    ("Fibra comprimida no metálica",            3.0,  2.00,  11.0, "II"),
    ("Fibra comprimida no metálica",            6.0,  2.00,  11.0, "II"),
    ("Lámina de PTFE",                          3.0,  2.00,  11.0, "II"),
    ("Lámina de PTFE",                          6.0,  2.00,  11.0, "II"),
    # ── Espiro-metálica ───────────────────────────────────────────────────────
    ("Espiro-metálica, relleno PTFE",           5.0,  2.50,  20.7, "II"),
    ("Espiro-metálica, relleno fibra",          5.0,  3.00,  69.0, "II"),
    ("Espiro-metálica, relleno acero inox",     5.0,  3.00,  69.0, "II"),
    # ── Metálica corrugada ────────────────────────────────────────────────────
    ("Corrugada metálica, aluminio suave",      2.0,  2.75,  25.5, "II"),
    ("Corrugada metálica, cobre/latón suave",   2.0,  3.00,  31.0, "II"),
    ("Corrugada metálica, hierro/acero suave",  2.0,  3.25,  38.0, "II"),
    ("Corrugada metálica, Monel / 4-6% Cr",    2.0,  3.50,  44.8, "II"),
    ("Corrugada metálica, acero inoxidable",    2.0,  3.75,  52.4, "II"),
    # ── Metálica plana ────────────────────────────────────────────────────────
    ("Plana metálica, aluminio suave",          3.0,  4.00,  61.2, "I"),
    ("Plana metálica, cobre/latón suave",       3.0,  4.75,  89.5, "I"),
    ("Plana metálica, hierro/acero suave",      3.0,  5.50, 124.0, "I"),
    ("Plana metálica, Monel / 4-6% Cr",        3.0,  6.00, 150.0, "I"),
    ("Plana metálica, acero inoxidable",        3.0,  6.50, 179.0, "I"),
    # ── Ring joint ───────────────────────────────────────────────────────────
    ("Ring joint, hierro/acero suave",          0.0,  5.50, 124.0, "I"),
    ("Ring joint, Monel / 4-6% Cr",            0.0,  6.00, 150.0, "I"),
    ("Ring joint, acero inoxidable",            0.0,  6.50, 179.0, "I"),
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

    # Extend valvulas_seg with calibration detail fields
    _add_column(conn, "valvulas_seg", "nro_acta",        "TEXT")
    _add_column(conn, "valvulas_seg", "nro_acta_ver",    "TEXT")
    _add_column(conn, "valvulas_seg", "presion_timbre",  "REAL")
    _add_column(conn, "valvulas_seg", "fluido_cal",      "TEXT")
    _add_column(conn, "valvulas_seg", "norma_cal",       "TEXT")
    _add_column(conn, "valvulas_seg", "manometro",       "TEXT")
    _add_column(conn, "valvulas_seg", "rango_mano",      "TEXT")
    _add_column(conn, "valvulas_seg", "taller",          "TEXT")
    _add_column(conn, "valvulas_seg", "otras_rep",       "TEXT")
    _add_column(conn, "valvulas_seg", "limpieza",        "INTEGER DEFAULT 0")
    _add_column(conn, "valvulas_seg", "reem_obturador",  "INTEGER DEFAULT 0")
    _add_column(conn, "valvulas_seg", "reem_resorte",    "INTEGER DEFAULT 0")
    _add_column(conn, "valvulas_seg", "mec_asiento",     "INTEGER DEFAULT 0")
    _add_column(conn, "valvulas_seg", "mec_obturador",   "INTEGER DEFAULT 0")

    cur = conn.execute("SELECT COUNT(*) FROM materiales_astm")
    if cur.fetchone()[0] == 0:
        conn.executemany(
            "INSERT INTO materiales_astm VALUES "
            "(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            ASTM_SEED,
        )

    cur = conn.execute("SELECT COUNT(*) FROM bulones_catalogo")
    if cur.fetchone()[0] == 0:
        conn.executemany(
            "INSERT INTO bulones_catalogo "
            "(norma, denominacion, dia_nom, dia_core, hilos_pulg, root_area) "
            "VALUES (?,?,?,?,?,?)",
            BULONES_SEED,
        )

    cur = conn.execute("SELECT COUNT(*) FROM juntas_catalogo")
    if cur.fetchone()[0] == 0:
        conn.executemany(
            "INSERT INTO juntas_catalogo (tipo, esp_jta, factor_m, yo, columna) "
            "VALUES (?,?,?,?,?)",
            JUNTAS_SEED,
        )

    cur = conn.execute("SELECT COUNT(*) FROM fluidos")
    if cur.fetchone()[0] == 0:
        conn.executemany(
            "INSERT INTO fluidos (nombre, M, k, Z, sgg, sgl, punto_inf, punto_ebul, densidad) "
            "VALUES (?,?,?,?,?,?,?,?,?)",
            FLUIDOS_SEED,
        )

    conn.commit()
    conn.close()
