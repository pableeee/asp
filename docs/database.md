# Database Reference

The application uses SQLite. The database file is created automatically at `recipientes_presion/data/recipientes.db` on first run.

Schema is defined in `app/database.py`. Tables are created with `CREATE TABLE IF NOT EXISTS`. Columns added after the initial release are applied via the idempotent `_add_column()` helper in `init_db()`.

---

## Core tables

### `modelos` — Vessel records

| Column | Type | Notes |
|--------|------|-------|
| `id` | INTEGER PRIMARY KEY | |
| `nombre` | TEXT | Vessel name / tag |
| `nro_serie` | TEXT | Serial number *(migration column)* |
| `anio_fabricacion` | INTEGER | Year of manufacture *(migration column)* |
| `nro_inscripcion` | TEXT | OPDS registration number *(migration column)* |
| `empresa_id` | INTEGER | FK → empresas *(migration column)* |
| `fluido` | TEXT | Working fluid |
| `fabricante` | TEXT | Manufacturer |
| `presion_max` | REAL | PMAD (bar) |
| `temp_max` | REAL | Max design temperature (°C) |
| `codigo` | TEXT | Design code (e.g., ASME VIII Div. 1) |
| `capacidad_nom` | REAL | Nominal capacity (litres) |
| `configuracion` | TEXT | Configuration (Horizontal, Vertical, etc.) |
| `disposicion` | TEXT | Arrangement |
| `tipo_apoyo` | TEXT | Support type |
| `dim_apoyo` | TEXT | Support dimensions |
| `notas` | TEXT | Free text notes |

### `empresas` — Companies

| Column | Type | Notes |
|--------|------|-------|
| `id` | INTEGER PRIMARY KEY | |
| `nombre` | TEXT | Company name |
| `direccion` | TEXT | |
| `ciudad` | TEXT | |
| `provincia` | TEXT | |
| `cuit` | TEXT | Tax ID |
| `contacto` | TEXT | |
| `telefono` | TEXT | |
| `email` | TEXT | |
| `expediente` | TEXT | OPDS expediente number *(migration column)* |
| `rubro` | TEXT | Industry / category *(migration column)* |

---

## Component tables

All component tables have `modelo_id INTEGER` referencing `modelos(id)`.

### `envolventes`

Columns: `id`, `modelo_id`, `diametro`, `longitud`, `tipo_soldadura`, `metodo_soldadura`, `radio_soldadura`, `eficiencia`, `material`, `espesor_calc`, `espesor_nom`, `desarrollo`, `capacidad`, `peso`

### `cabezas_elipt`

Columns: `id`, `modelo_id`, `cantidad`, `diametro`, `pollera`, `eficiencia`, `material`, `espesor_calc`, `espesor_nom`, `desarrollo`, `capacidad`, `peso`

### `cabezas_conic`

Columns: `id`, `modelo_id`, `cantidad`, `diam_mayor`, `diam_menor`, `altura`, `eficiencia`, `material`, `espesor_calc`, `espesor_nom`, `desarrollo`, `capacidad`, `peso`

### `cabezas_toris`

Columns: `id`, `modelo_id`, `cantidad`, `diametro`, `radio_corona`, `radio_torico`, `pollera`, `eficiencia`, `material`, `espesor_calc`, `espesor_nom`, `desarrollo`, `capacidad`, `peso`

### `cabezas_esfer`

Columns: `id`, `modelo_id`, `cantidad`, `radio`, `eficiencia`, `material`, `espesor_calc`, `espesor_nom`, `desarrollo`, `capacidad`, `peso`

### `tapas_planas`

Columns: `id`, `modelo_id`, `cantidad`, `diametro`, `tipo_union`, `eficiencia`, `material`, `espesor_calc`, `espesor_nom`, `peso`

### `placas_tubulares`

Columns: `id`, `modelo_id`, `cantidad`, `D0`, `d`, `tipo_placa`, `factor_k`, `eficiencia`, `material`, `espesor_calc`, `espesor_nom`, `espesor_env`, `desarrollo`, `peso`

### `bridas`

~65 columns per flange. Key groups:
- Identity: `id`, `modelo_id`, `nombre`, `tipo`, `sketch`
- Geometry: `A`, `B`, `C`, `G`, `go`, `g1`, `h`, `cf`
- Materials: `Sf`, `Sn`, `Sbd`, `Sba`
- Bolts: `nbulon`, `Ab`, `diametro_bulon`
- Gasket: `N`, `m`, `yo`, `columna`, `b`, `bo`
- Loads: `Wm1`, `Wm2`, `Am1`, `Am2`, `W`
- Moments: `Mo1`, `Mo2`, `mo`
- Factors: `f`, `e`, `d`, `L`, `FL`, `VL`, `T`, `Y`, `Z`, `U`
- Results: `tc`, `SH`, `SR`, `ST`

### `soldaduras_insp`

Columns: `id`, `modelo_id`, `long_tipo`, `long_metodo`, `long_radiografiado`, `long_refuerzos`, `long_otros`, `circ_tipo`, `circ_metodo`, `circ_radiografiado`, `circ_refuerzos`, `circ_otros`, `alivio_tipo`, `alivio_metodo`, `notas`

---

## Inspection / test tables

### `inspecciones`

Columns: `id`, `modelo_id`, `fecha`, `tipo`, `inspector`, `resultado`, `observaciones`, `fecha_vencimiento`, `nro_acta`

### `pruebas_h`

Columns: `id`, `modelo_id`, `fecha`, `presion_prueba`, `duracion`, `temp_fluido`, `fluido`, `resultado`, `observaciones`

### `pruebas_n`

Columns: `id`, `modelo_id`, `fecha`, `presion_prueba`, `duracion`, `resultado`, `observaciones`

### `valvulas_seg`

Base columns: `id`, `modelo_id`, `cantidad`, `marca`, `modelo_vsv`, `nro_serie`, `orificio`, `fluido`, `presion_apertura`, `presion_reposicion`, `capacidad_descarga`, `fecha_calibracion`, `prox_calibracion`, `nro_cert_calib`

Calibration detail columns *(migration columns)*: `nro_acta`, `nro_acta_ver`, `presion_timbre`, `fluido_cal`, `norma_cal`, `manometro`, `rango_mano`, `taller`, `otras_rep`

Repair flag columns *(migration columns)*: `limpieza` INTEGER, `reem_obturador` INTEGER, `reem_resorte` INTEGER, `mec_asiento` INTEGER, `mec_obturador` INTEGER

### `med_espesores`

Columns: `id`, `modelo_id`, `fecha`, `inspector`, `equipo_med`, `nro_acta`, `resultado`, `observaciones`, `e11`–`e44` (16 REAL columns), `c11`–`c26` (12 REAL columns)

### `med_durezas`

Columns: `id`, `modelo_id`, `fecha`, `inspector`, `equipo_med`, `escala`, `nro_acta`, `resultado`, `observaciones`, `e11`–`e24` (8 REAL columns), `c11`–`c24` (8 REAL columns)

### `actas_verificacion`

Columns: `id`, `modelo_id`, `fecha`, `nro_acta`, `inspector`, `nro_matricula`, `marco`, `resultado`, `observaciones`, `ref_inspeccion`, `ref_prueba_h`, `ref_prueba_n`, `ref_espesores`, `ref_dureza`, `ref_valvula`

---

## Catalog / reference tables (no per-vessel FK)

### `materiales_astm`

Pre-seeded, not editable via UI (read-only reference).

Columns: `id`, `designacion` TEXT, `100`–`900` REAL (18 temperature columns at 50°C intervals)

17 ASTM designations pre-seeded: SA-36, SA-105, SA-106-B, SA-106-C, SA-179, SA-192, SA-193-B7, SA-204-A/B/C, SA-209-T1, SA-210-A1/C, SA-213-T11, SA-214, SA-240-304/316, SA-285-C, SA-299, SA-302-B, SA-516-55/60/65/70, SA-537-1/2.

### `fluidos`

Editable via Herramientas → Catálogo de Fluidos.

Columns: `id`, `nombre`, `M` REAL, `k` REAL, `Z` REAL, `sgg` REAL, `sgl` REAL, `punto_inf` REAL, `punto_ebul` REAL, `densidad` REAL

21 industrial fluids pre-seeded.

### `vsv_catalogo`

Editable via Herramientas → Catálogo de Válvulas.

Columns: `id`, `marca`, `modelo`, `tipo`, `rango_presion`, `rango_temp`, `material_cpo`, `material_int`, `material_res`

33 valve models pre-seeded.

### `vsv_orificos`

Editable via Herramientas → Catálogo de Válvulas → Orificios.

Columns: `id`, `marca`, `orificio`, `diametro` REAL, `kd` REAL

70 orifice entries pre-seeded.

### `bulones_catalogo`

Editable via Herramientas → Catálogo de Bulones.

Columns: `id`, `norma`, `denominacion`, `dia_nom` REAL, `dia_core` REAL, `hilos_pulg` REAL, `root_area` REAL

38 bolts pre-seeded: 21 metric ISO 898-1 (M6–M52) + 17 ASTM A193 B7 UNC (1/4"–2").

### `juntas_catalogo`

Editable via Herramientas → Catálogo de Juntas.

Columns: `id`, `tipo`, `esp_jta` REAL, `factor_m` REAL, `yo` REAL, `columna` TEXT

23 gasket types pre-seeded from ASME VIII Table 2-5.1.

### `configuracion`

Key-value store. Columns: `clave` TEXT PRIMARY KEY, `valor` TEXT

Used by `Configuracion.cargar()` and `Configuracion.guardar()`. Keys mirror the field names of the `Configuracion` dataclass.

---

## Migration strategy

`_add_column(conn, table, col, type)` is the idempotent migration primitive:

```python
def _add_column(conn, table, col, type_):
    try:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {col} {type_}")
    except OperationalError:
        pass  # already exists
```

All new columns added after the initial release are applied via `_add_column` calls in `init_db()`. This means `init_db()` can be run safely against any database version — old, new, or freshly created.

**No destructive migrations are performed.** Column renames and table drops are never done automatically.
