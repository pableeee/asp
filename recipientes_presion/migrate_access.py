"""
migrate_access.py
-----------------
Migrates data from AuditorRecip_SF.mdb (Access/VB6 original) into the
SQLite database used by the Python rewrite.

Requires mdbtools binaries extracted to /tmp (done in setup below).
Run from the recipientes_presion/ directory:
    python3 migrate_access.py

The migration creates ONE modelos row per physical vessel (Aparatos record),
copies design data from the matching Modelos row, and links all components
and inspection records accordingly.
"""
from __future__ import annotations

import csv
import io
import os
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Optional

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
HERE = Path(__file__).parent
MDB_PATH = HERE.parent / "AuditorRecip_SF.mdb"
MDB_EXPORT = Path("/tmp/mdbtools_extracted/usr/bin/mdb-export")
LIB_PATH = "/tmp/libmdb3_extracted/usr/lib/x86_64-linux-gnu"

if not MDB_PATH.exists():
    sys.exit(f"ERROR: MDB not found at {MDB_PATH}")
if not MDB_EXPORT.exists():
    sys.exit("ERROR: mdb-export not found. Run the extraction steps first.")

ENV = {**os.environ, "LD_LIBRARY_PATH": f"{LIB_PATH}:{os.environ.get('LD_LIBRARY_PATH', '')}"}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def export_table(table: str) -> list[dict]:
    """Export an Access table to a list of dicts using mdb-export."""
    result = subprocess.run(
        [str(MDB_EXPORT), "-H", str(MDB_PATH), table],
        capture_output=True, text=True, env=ENV,
    )
    if result.returncode != 0:
        print(f"  WARNING: failed to export {table}: {result.stderr.strip()}")
        return []
    # mdb-export emits a header row then data; re-read with header
    full = result.stdout
    result2 = subprocess.run(
        [str(MDB_EXPORT), str(MDB_PATH), table],
        capture_output=True, text=True, env=ENV,
    )
    reader = csv.DictReader(io.StringIO(result2.stdout))
    return list(reader)


def _f(val: str | None, default: float = 0.0) -> float:
    """Parse float, return default on empty/None."""
    if val is None or val.strip() == "":
        return default
    try:
        return float(val.strip())
    except ValueError:
        return default


def _i(val: str | None, default: int = 0) -> int:
    """Parse int."""
    if val is None or val.strip() == "":
        return default
    try:
        return int(float(val.strip()))
    except ValueError:
        return default


def _s(val: str | None, default: str = "") -> str:
    """Strip whitespace."""
    if val is None:
        return default
    return val.strip()


def _date(val: str | None) -> str:
    """Convert Access date string 'MM/DD/YY HH:MM:SS' → 'YYYY-MM-DD'."""
    if not val or val.strip() == "":
        return ""
    v = val.strip()
    for fmt in ("%m/%d/%y %H:%M:%S", "%m/%d/%Y %H:%M:%S", "%m/%d/%y", "%m/%d/%Y"):
        try:
            return datetime.strptime(v, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return v  # return as-is if we can't parse


def _duracion_min(val: str | None) -> int:
    """Parse duration strings like '30 MIN', '30 MIN.', '1 HORA' → integer minutes."""
    if not val:
        return 30
    v = val.strip().upper()
    m = re.search(r"(\d+(?:\.\d+)?)\s*(MIN|HR|HORA|H)", v)
    if m:
        n = float(m.group(1))
        unit = m.group(2)
        if unit in ("HR", "HORA", "H"):
            return int(n * 60)
        return int(n)
    # Try plain number
    try:
        return int(float(v))
    except ValueError:
        return 30


# C-factor reverse lookup: value → tipo_union letter
_C_REVERSE = {
    0.13: "a", 0.17: "b", 0.20: "c", 0.25: "d",
    0.30: "e", 0.33: "f", 0.25: "g", 0.40: "h", 0.50: "s",
}

def _c_to_tipo(val: str | None) -> str:
    if not val:
        return "e"
    try:
        c = round(float(val), 2)
        # Find closest match
        best = "e"
        best_diff = 999
        for cv, letter in _C_REVERSE.items():
            if abs(cv - c) < best_diff:
                best_diff = abs(cv - c)
                best = letter
        return best
    except ValueError:
        return "e"


# ---------------------------------------------------------------------------
# Main migration
# ---------------------------------------------------------------------------

def run():
    from app.database import init_db, get_connection

    print("Initialising SQLite schema …")
    init_db()
    conn = get_connection()

    # Warn if there's already data
    n_existing = conn.execute("SELECT COUNT(*) FROM modelos").fetchone()[0]
    if n_existing > 0:
        resp = input(
            f"\n⚠  SQLite already contains {n_existing} model(s). "
            "Continuing will ADD more rows (no duplicates check). Continue? [y/N] "
        ).strip().lower()
        if resp != "y":
            print("Aborted.")
            conn.close()
            return

    # ------------------------------------------------------------------
    # 1. Empresas
    # ------------------------------------------------------------------
    print("\n[1/8] Importing Empresas …")
    rows = export_table("Empresas")
    empresa_map: dict[str, int] = {}   # Access ID → SQLite id
    emp_name_map: dict[str, int] = {}  # name → SQLite id (for component lookup)
    for r in rows:
        nombre = _s(r.get("Empresa"))
        if not nombre:
            continue
        calle  = _s(r.get("Calle"))
        numero = _s(r.get("Numero"))
        direccion = f"{calle} {numero}".strip() if numero else calle
        cur = conn.execute(
            """INSERT INTO empresas (nombre, direccion, ciudad, provincia, cuit, telefono, email)
               VALUES (?,?,?,?,?,?,?)""",
            (
                nombre,
                direccion,
                _s(r.get("Localidad")),
                _s(r.get("Provincia")),
                _s(r.get("CUIT")),
                _s(r.get("Telefono")),
                _s(r.get("E_Mail")),
            ),
        )
        sqlite_id = cur.lastrowid
        empresa_map[_s(r.get("ID"))] = sqlite_id
        emp_name_map[nombre] = sqlite_id
    conn.commit()
    print(f"   → {len(empresa_map)} empresas imported.")

    # ------------------------------------------------------------------
    # 2. Build Modelos design dict  (keyed by (Usuario, Modelo))
    # ------------------------------------------------------------------
    print("\n[2/8] Reading Modelos design data …")
    modelos_design: dict[tuple, dict] = {}
    for r in export_table("Modelos"):
        key = (_s(r.get("Usuario")), _s(r.get("Modelo")))
        modelos_design[key] = r
    print(f"   → {len(modelos_design)} design templates found.")

    # ------------------------------------------------------------------
    # 3. Aparatos → one modelos row per physical vessel
    # ------------------------------------------------------------------
    print("\n[3/8] Importing Aparatos → modelos …")
    aparatos = export_table("Aparatos")
    # key: (Usuario, Modelo, IDInterno) → SQLite modelo_id
    aparato_modelo_map: dict[tuple, int] = {}
    # key: (Usuario, Modelo) → first SQLite modelo_id  (for components)
    design_to_first_modelo: dict[tuple, int] = {}

    for r in aparatos:
        usuario = _s(r.get("Usuario"))
        modelo  = _s(r.get("Modelo"))
        key     = (usuario, modelo)
        d       = modelos_design.get(key, {})

        empresa_id = emp_name_map.get(usuario)

        # Config mapping
        config_raw = _s(d.get("Config"))
        config_map = {"12": "Cilíndrico horizontal", "11": "Cilíndrico vertical",
                      "HORIZONTAL": "Cilíndrico horizontal", "VERTICAL": "Cilíndrico vertical",
                      "ESFÉRICO": "Esférico", "ESFERICO": "Esférico"}
        configuracion = config_map.get(config_raw.upper(), config_raw or "Cilíndrico horizontal")

        anio_str = _s(r.get("AñoFab"))
        anio = int(anio_str) if anio_str.isdigit() else None

        cur = conn.execute(
            """INSERT INTO modelos
               (nombre, fluido, fabricante, presion_max, temp_max, codigo,
                capacidad_nom, configuracion, disposicion, tipo_apoyo, dim_apoyo, notas,
                empresa_id, nro_serie, anio_fabricacion, nro_inscripcion)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                modelo,
                _s(d.get("Fluido")),
                _s(d.get("Fabricante")),
                _f(d.get("PresionMaxAdm")),    # already in bar
                _i(d.get("TempMaxAdm")),
                _s(d.get("Codigo")) or "ASME VIII-DIV.1",
                _f(d.get("CapacNom")),          # m³ in Access → store as-is (shown as L in UI)
                configuracion,
                _s(d.get("Dispos")),
                _s(d.get("TipoAp")),
                _s(d.get("DimAp")),
                "",
                empresa_id,
                _s(r.get("NoSerie")),
                anio,
                _s(r.get("IDInterno")),         # store IDInterno as nro_inscripcion
            ),
        )
        mid = cur.lastrowid
        id_interno = _s(r.get("IDInterno"))
        aparato_modelo_map[(usuario, modelo, id_interno)] = mid
        if key not in design_to_first_modelo:
            design_to_first_modelo[key] = mid

    conn.commit()
    print(f"   → {len(aparato_modelo_map)} modelos rows imported.")

    # ------------------------------------------------------------------
    # 4. Components — use design_to_first_modelo mapping
    #    (components belong to the design, assigned to the first vessel)
    # ------------------------------------------------------------------

    def get_mid(r: dict) -> Optional[int]:
        key = (_s(r.get("Usuario")), _s(r.get("Modelo")))
        return design_to_first_modelo.get(key)

    # ---- Envolvente ----
    print("\n[4/8] Importing Envolvente …")
    n = 0
    for r in export_table("Envolvente"):
        mid = get_mid(r)
        if mid is None:
            continue
        conn.execute(
            """INSERT INTO envolventes
               (modelo_id, diametro, longitud, tipo_soldadura, metodo_soldadura,
                radio_soldadura, eficiencia, material, espesor_calc, espesor_nom,
                desarrollo, capacidad, peso)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                mid,
                _f(r.get("DiamEnvol")),
                _f(r.get("LongEnvol")),
                _s(r.get("TipSev")),
                _s(r.get("MetSev")),
                _s(r.get("RadSev")),
                _f(r.get("EficJtaEnv"), 1.0),
                _s(r.get("AceroEnv")),
                _f(r.get("EspCalEnv")),
                _f(r.get("EspNomEnv")),
                _f(r.get("DesarEnv")),
                _f(r.get("VolumEnv")),
                _f(r.get("PesoEnv")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} envolventes.")

    # ---- Eliptico ----
    print("    Importing Eliptico …")
    n = 0
    for r in export_table("Eliptico"):
        mid = get_mid(r)
        if mid is None:
            continue
        conn.execute(
            """INSERT INTO cabezas_elipt
               (modelo_id, cantidad, diametro, pollera, eficiencia, material,
                espesor_calc, espesor_nom, desarrollo, capacidad, peso)
               VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
            (
                mid,
                _i(r.get("Cantidad"), 2),
                _f(r.get("Diametro")),
                _f(r.get("Pollera"), 38.0),
                _f(r.get("EficJtaElp"), 1.0),
                _s(r.get("AceroElp")),
                _f(r.get("EspCalElp")),
                _f(r.get("EspNomElp")),
                _f(r.get("Desarrollo")),
                _f(r.get("Capacidad")),
                _f(r.get("Peso")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} cabezas elípticas.")

    # ---- Conos ----
    print("    Importing Conos …")
    n = 0
    for r in export_table("Conos"):
        mid = get_mid(r)
        if mid is None:
            continue
        conn.execute(
            """INSERT INTO cabezas_conic
               (modelo_id, cantidad, diam_mayor, diam_menor, altura,
                eficiencia, material, espesor_calc, espesor_nom,
                desarrollo, capacidad, peso)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                mid,
                _i(r.get("Cantidad"), 1),
                _f(r.get("DiaMay")),
                _f(r.get("DiaMen")),
                _f(r.get("Altura")),
                _f(r.get("EficJtaCon"), 1.0),
                _s(r.get("AceroCon")),
                _f(r.get("EspCalCon")),
                _f(r.get("EspNomCon")),
                _f(r.get("Desarrollo")),
                _f(r.get("Capacidad")),
                _f(r.get("Peso")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} cabezas cónicas.")

    # ---- Torisferico ----
    print("    Importing Torisferico …")
    n = 0
    for r in export_table("Torisferico"):
        mid = get_mid(r)
        if mid is None:
            continue
        diam = _f(r.get("Diametro"))
        conn.execute(
            """INSERT INTO cabezas_toris
               (modelo_id, cantidad, diametro, radio_corona, radio_torico, pollera,
                eficiencia, material, espesor_calc, espesor_nom,
                desarrollo, capacidad, peso)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                mid,
                _i(r.get("Cantidad"), 2),
                diam,
                _f(r.get("RadMay")) or diam,          # crown radius L
                _f(r.get("RadMen")) or (0.06 * diam),  # knuckle radius r
                _f(r.get("Pollera"), 38.0),
                _f(r.get("EficJtaTor"), 1.0),
                _s(r.get("AceroTor")),
                _f(r.get("EspCalTor")),
                _f(r.get("EspNomTor")),
                _f(r.get("Desarrollo")),
                _f(r.get("Capacidad")),
                _f(r.get("Peso")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} cabezas torisféricas.")

    # ---- Esferico ----
    print("    Importing Esferico …")
    n = 0
    for r in export_table("Esferico"):
        mid = get_mid(r)
        if mid is None:
            continue
        diam = _f(r.get("Diametro"))
        conn.execute(
            """INSERT INTO cabezas_esfer
               (modelo_id, cantidad, radio, eficiencia, material,
                espesor_calc, espesor_nom, desarrollo, capacidad, peso)
               VALUES (?,?,?,?,?,?,?,?,?,?)""",
            (
                mid,
                _i(r.get("Cantidad"), 1),
                diam / 2.0,          # Access stores outer diameter → inner radius approx
                _f(r.get("EficJtaEsf"), 1.0),
                _s(r.get("Acero")),
                _f(r.get("EspCalEsf")),
                _f(r.get("EspNomEsf")),
                _f(r.get("DesarEsf")),
                _f(r.get("VolumEsf")),
                _f(r.get("PesoEsf")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} cabezas esféricas.")

    # ---- Tapas ----
    print("    Importing Tapas …")
    n = 0
    for r in export_table("Tapas"):
        mid = get_mid(r)
        if mid is None:
            continue
        conn.execute(
            """INSERT INTO tapas_planas
               (modelo_id, cantidad, diametro, tipo_union, eficiencia, material,
                espesor_calc, espesor_nom, peso)
               VALUES (?,?,?,?,?,?,?,?,?)""",
            (
                mid,
                _i(r.get("Cantidad"), 1),
                _f(r.get("d")) or _f(r.get("D0")),
                _c_to_tipo(r.get("C")),
                _f(r.get("EficJtaTap"), 1.0),
                _s(r.get("AceroTap")),
                _f(r.get("EspCalTap")),
                _f(r.get("EspNomTap")),
                _f(r.get("PesoTap")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} tapas planas.")

    # ---- Placas ----
    print("    Importing Placas …")
    # ListIdx (0-18) → our 10-type key list; clamp out-of-range to "a"
    _PLACA_TIPO_MAP = ["a","b","c","d","e","f","g","h","k","m"]
    n = 0
    for r in export_table("Placas"):
        mid = get_mid(r)
        if mid is None:
            continue
        list_idx = _i(r.get("ListIdx"), 0)
        tipo = _PLACA_TIPO_MAP[list_idx] if 0 <= list_idx < len(_PLACA_TIPO_MAP) else "a"
        conn.execute(
            """INSERT INTO placas_tubulares
               (modelo_id, cantidad, D0, d, tipo_placa, factor_k,
                eficiencia, material, espesor_calc, espesor_nom,
                espesor_env, desarrollo, peso)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                mid,
                _i(r.get("Cantidad"), 1),
                _f(r.get("D0")),
                _f(r.get("d")),
                tipo,
                _f(r.get("K"), 1.0),
                _f(r.get("EficJtaPla"), 1.0),
                _s(r.get("AceroPla")),
                _f(r.get("EspCalPla")),
                _f(r.get("EspNomPla")),
                _f(r.get("EspEnv")),
                _f(r.get("Desarrollo")),
                _f(r.get("Peso")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} placas tubulares.")

    # ------------------------------------------------------------------
    # 5. Inspecciones
    # ------------------------------------------------------------------
    print("\n[5/8] Importing Inspec → inspecciones …")
    n = 0
    for r in export_table("Inspec"):
        usuario  = _s(r.get("Usuario"))
        modelo   = _s(r.get("Modelo"))
        id_int   = _s(r.get("IDInterno"))
        mid = (aparato_modelo_map.get((usuario, modelo, id_int))
               or design_to_first_modelo.get((usuario, modelo)))
        if mid is None:
            continue
        fecha = _date(r.get("Fecha"))
        obs_parts = []
        for fld in ("Refuerz", "OtrosEns", "TipoInsInt", "InstInsInt",
                    "TipoInsExt", "InstInsExt", "Cuerpo", "Observ"):
            v = _s(r.get(fld))
            if v and v not in (" N/A", " NINGUNO", " NINGUNA", "NINGUNO", "NINGUNA"):
                obs_parts.append(f"{fld}: {v}")
        observaciones = " | ".join(obs_parts)
        conn.execute(
            """INSERT INTO inspecciones
               (modelo_id, fecha, tipo, inspector, resultado, observaciones, nro_acta)
               VALUES (?,?,?,?,?,?,?)""",
            (
                mid,
                fecha or "1900-01-01",
                "Inicial",
                "",
                "Aprobado",
                observaciones,
                _s(r.get("NroActa")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} inspecciones.")

    # ------------------------------------------------------------------
    # 6. PruebaH
    # ------------------------------------------------------------------
    print("\n[6/8] Importing PruebaH → pruebas_h …")
    n = 0
    for r in export_table("PruebaH"):
        usuario = _s(r.get("Usuario"))
        modelo  = _s(r.get("Modelo"))
        id_int  = _s(r.get("IDInterno"))
        mid = (aparato_modelo_map.get((usuario, modelo, id_int))
               or design_to_first_modelo.get((usuario, modelo)))
        if mid is None:
            continue
        prox = _date(r.get("ProxPH"))
        obs = f"Nº Acta: {_s(r.get('NroActa'))}"
        if prox:
            obs += f" | Próx. PH: {prox}"
        conn.execute(
            """INSERT INTO pruebas_h
               (modelo_id, fecha, presion_prueba, duracion, temp_fluido, fluido, resultado, observaciones)
               VALUES (?,?,?,?,?,?,?,?)""",
            (
                mid,
                _date(r.get("Fecha")) or "1900-01-01",
                _f(r.get("Presion")),
                _duracion_min(r.get("Duracion")),
                _f(r.get("Tempagua"), 20.0),
                _s(r.get("Fluido")) or "Agua",
                "Aprobado",
                obs,
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} pruebas hidrostáticas.")

    # ------------------------------------------------------------------
    # 7. PruebaN
    # ------------------------------------------------------------------
    print("\n[7/8] Importing PruebaN → pruebas_n …")
    n = 0
    for r in export_table("PruebaN"):
        usuario = _s(r.get("Usuario"))
        modelo  = _s(r.get("Modelo"))
        id_int  = _s(r.get("IDInterno"))
        mid = (aparato_modelo_map.get((usuario, modelo, id_int))
               or design_to_first_modelo.get((usuario, modelo)))
        if mid is None:
            continue
        prox = _date(r.get("ProxPN"))
        obs = f"Nº Acta: {_s(r.get('NroActa'))}"
        if prox:
            obs += f" | Próx. PN: {prox}"
        conn.execute(
            """INSERT INTO pruebas_n
               (modelo_id, fecha, presion_prueba, duracion, resultado, observaciones)
               VALUES (?,?,?,?,?,?)""",
            (
                mid,
                _date(r.get("Fecha")) or "1900-01-01",
                _f(r.get("Presion")),
                _duracion_min(r.get("Duracion")),
                "Aprobado",
                obs,
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} pruebas neumáticas.")

    # ------------------------------------------------------------------
    # 8. ValSeg
    # ------------------------------------------------------------------
    print("\n[8/9] Importing ValSeg → valvulas_seg …")
    n = 0
    # ValSeg links by (Usuario=ModApa, Modelo=IDInterno) — confusingly named
    # Columns: NroActa,NroAcVer,Fecha,Usuario,ModApa,IDApa,Tag,...
    for r in export_table("ValSeg"):
        usuario = _s(r.get("Usuario"))
        mod_apa = _s(r.get("ModApa"))
        id_apa  = _s(r.get("IDApa"))
        # Try direct aparato lookup first, then design-level fallback
        mid = (aparato_modelo_map.get((usuario, mod_apa, id_apa))
               or design_to_first_modelo.get((usuario, mod_apa)))
        if mid is None:
            continue
        conn.execute(
            """INSERT INTO valvulas_seg
               (modelo_id, cantidad, marca, modelo_vsv, nro_serie,
                presion_apertura, presion_reposicion, capacidad_descarga,
                orificio, fluido, fecha_calibracion, prox_calibracion, nro_cert_calib)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                mid,
                1,
                _s(r.get("Marca")),
                _s(r.get("Modelo")),
                _s(r.get("Tag")),
                _f(r.get("P")),            # set pressure
                _f(r.get("Pc")),           # blowdown/reseat pressure
                _f(r.get("W")),            # discharge capacity kg/h
                _s(r.get("Orificio")) or _s(r.get("DiaOrf")),
                _s(r.get("Fluido")) or _s(r.get("FluidCal")),
                _date(r.get("Fecha")),
                _date(r.get("ProxCal")),
                _s(r.get("NroAcVer")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} válvulas de seguridad.")

    # ------------------------------------------------------------------
    # 9. ActasVer
    # ------------------------------------------------------------------
    print("\n[9/10] Importing ActasVer → actas_verificacion …")
    n = 0
    for r in export_table("ActasVer"):
        usuario = _s(r.get("Usuario"))
        modelo  = _s(r.get("Modelo"))
        id_int  = _s(r.get("IDInterno"))
        mid = (aparato_modelo_map.get((usuario, modelo, id_int))
               or design_to_first_modelo.get((usuario, modelo)))
        if mid is None:
            continue

        # Pack secondary references into observaciones
        obs_parts = []
        if _s(r.get("FechaPH")):
            obs_parts.append(f"Fecha PH: {_date(r.get('FechaPH'))}")
        if _s(r.get("ProxPH")):
            obs_parts.append(f"Próx. PH: {_date(r.get('ProxPH'))}")
        if _s(r.get("CanVS")):
            obs_parts.append(f"Cant. VSeg: {_s(r.get('CanVS'))}")
        if _s(r.get("ActaRD")):
            obs_parts.append(f"Acta RD: {_s(r.get('ActaRD'))}")
        if _s(r.get("ActaUS")):
            obs_parts.append(f"Acta US: {_s(r.get('ActaUS'))}")

        conn.execute(
            """INSERT INTO actas_verificacion
               (modelo_id, fecha, nro_acta, marco, resultado,
                observaciones, ref_inspeccion, ref_prueba_h,
                ref_prueba_n, ref_espesores, ref_valvula)
               VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
            (
                mid,
                _date(r.get("Fecha")) or "1900-01-01",
                _s(r.get("ActaNro")),
                _s(r.get("Encuadre")),
                "Aprobado",
                " | ".join(obs_parts),
                _s(r.get("ActaIE")),
                _s(r.get("ActaPH")),
                _s(r.get("ActaPN")),
                _s(r.get("ActaME")),
                _s(r.get("ActaVS")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} actas de verificación.")

    # ------------------------------------------------------------------
    # 10. Valve catalog — ValSegMod + ValSegNor
    # ------------------------------------------------------------------
    print("\n[10/10] Importing valve catalog (ValSegMod + ValSegNor) …")
    n = 0
    for r in export_table("ValSegMod"):
        conn.execute(
            """INSERT INTO vsv_catalogo
               (marca, modelo, tipo, rango_presion, rango_temp,
                material_cpo, material_int, material_res)
               VALUES (?,?,?,?,?,?,?,?)""",
            (
                _s(r.get("Marca")),
                _s(r.get("Modelo")),
                _s(r.get("Tipo")),
                _s(r.get("RanPre")),
                _s(r.get("RanTmp")),
                _s(r.get("MatCpo")),
                _s(r.get("MatInt")),
                _s(r.get("MatRes")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} modelos de válvula.")

    n = 0
    for r in export_table("ValSegNor"):
        conn.execute(
            """INSERT INTO vsv_orificos (marca, orificio, diametro, kd)
               VALUES (?,?,?,?)""",
            (
                _s(r.get("Norma")),
                _s(r.get("Orificio")),
                _f(r.get("DiaOrf")),
                _f(r.get("Kd")),
            ),
        )
        n += 1
    conn.commit()
    print(f"   → {n} orificios de válvula.")

    # ------------------------------------------------------------------
    # Summary
    # ------------------------------------------------------------------
    conn.close()
    print("\n" + "=" * 50)
    print("Migration complete.")

    from app.database import get_connection as gc
    c = gc()
    for tbl in ("empresas", "modelos", "envolventes", "cabezas_elipt",
                "cabezas_conic", "cabezas_toris", "cabezas_esfer",
                "tapas_planas", "placas_tubulares", "inspecciones",
                "pruebas_h", "pruebas_n", "valvulas_seg",
                "actas_verificacion", "vsv_catalogo", "vsv_orificos"):
        cnt = c.execute(f"SELECT COUNT(*) FROM {tbl}").fetchone()[0]
        print(f"  {tbl:<22} {cnt:>6} rows")
    c.close()


if __name__ == "__main__":
    run()
