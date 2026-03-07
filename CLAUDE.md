# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

This repository contains three things:

1. **`AuditorRecip_SF` (VB6 original)** — the legacy Visual Basic 6 application in the root directory (`.vbp`, `.frm`, `.cls` files).
2. **`recipientes_presion/` (Python desktop rewrite)** — a Python/PySide6 desktop application. Feature-complete.
3. **`recipientes_presion/app/web/` (Flask web UI)** — a Flask web interface over the same SQLite database and models. Feature-complete and at full parity with the desktop app.

The application audits unfired pressure vessels ("Recipientes a Presión Sin Fuego") in Argentina, producing ASME VIII design calculations, inspection records, test records, and PDF reports.

---

## Python Rewrite — `recipientes_presion/`

### Running

```bash
cd recipientes_presion
python3 main.py
```

No build step. Requires Python 3.10+ and PySide6 (`pip install PySide6`).

### Architecture

```
recipientes_presion/
  main.py                  # Desktop entry point: init_db() then MainWindow
  web_app.py               # Web entry point: Flask dev server on :5000
  app/
    database.py            # SQLite schema, get_connection(), init_db()
    models/                # Dataclasses + SQL (no ORM) — shared by desktop + web
    views/                 # QDialog / QMainWindow forms (desktop only)
    reports/               # HTML→PDF report generators (shared by desktop + web)
    web/                   # Flask web UI
      __init__.py          # create_app() — registers all blueprints
      routes/              # Flask blueprints (modelos, empresas, componentes,
      │                    #   inspeccion, reportes, herramientas)
      templates/           # Jinja2 templates (base.html + per-blueprint dirs)
      static/              # CSS / JS assets
  data/
    recipientes.db         # SQLite database (committed — contains migrated data)
```

**Pattern — models:** Each model is a `@dataclass` with `save()` / `delete()` methods that issue direct SQL via `get_connection()`. Multi-record entities have `listar_*(modelo_id)` and `obtener_*(id)` functions. Single-record entities (one per vessel) use `obtener_*(modelo_id)` which returns a new blank instance if none exists.

**Pattern — views:** Each form is a `QDialog` subclass. Multi-record forms (inspections, tests, measurements) use a master-list `QTableWidget` + Agregar/Editar/Eliminar buttons with a sub-dialog for editing a single record. Component forms (shell, heads) are single-record edit dialogs.

**Pattern — reports:** Each report is a module with one public function `imprimir_*(modelo_id, parent)` that builds an HTML string, renders it via `QTextDocument`, and prints to PDF via `QPrinter`. A `QFileDialog` prompts for the save path.

**DB migrations:** New columns are added via `_add_column(conn, table, col, type)` in `init_db()` — idempotent (silently ignores duplicate-column errors).

### Models implemented

| Model | File | Description |
|---|---|---|
| `Modelo` | `modelo.py` | Vessel record (design pressure, temp, fluid, empresa, nro_serie, etc.) |
| `Empresa` | `empresa.py` | Client company (nombre, dirección, ciudad, provincia, CUIT, teléfono, rubro, expediente OPDS) |
| `Configuracion` | `configuracion.py` | Key-value settings — firm name/address/phone/email, two professionals (name, domicilios, CIPBA/OPDS matricula) |
| `Envolvente` | `envolvente.py` | Cylindrical shell — ASME UG-27 |
| `CabezaElipt` | `cabeza_elipt.py` | 2:1 Elliptic head — ASME UG-32(d) |
| `CabezaConic` | `cabeza_conic.py` | Conical head — ASME UG-32(g) |
| `CabezaToris` | `cabeza_toris.py` | Torispherical head — ASME UG-32(i) |
| `CabezaEsfer` | `cabeza_esfer.py` | Spherical/hemispheric head — ASME UG-32(e) |
| `TapaPlana` | `tapa.py` | Flat plate — ASME UG-34 |
| `PlacaTubular` | `placa.py` | Tubular plate / tubesheet — `t = d·k·√(C·P/(S·e))`, C=0.33 fixed |
| `Inspeccion` | `inspeccion.py` | Inspection record (multi) |
| `PruebaH` | `prueba_h.py` | Hydrostatic test (multi) |
| `PruebaN` | `prueba_n.py` | Pneumatic test (multi) |
| `ValvulaSeg` | `valvula_seg.py` | Safety valve record (single per vessel) — identification, operating pressures, discharge capacity, calibration detail (date, timbre pressure, test fluid, standard, manometer + range, workshop), 5 repair flags (limpieza, reem_obturador, reem_resorte, mec_asiento, mec_obturador) |
| `MedicionEsp` | `medicion_esp.py` | Ultrasonic thickness measurements (multi) — 4×4 shell + 2×6 head grid |
| `MedicionDur` | `medicion_dur.py` | Hardness measurements (multi) — 2×4 shell + 2×4 head grid |
| `ActaVer` | `acta_ver.py` | Verification certificate (multi) |
| `SoldaduraInsp` | `soldadura_insp.py` | Weld inspection record (single per vessel) — longitudinal & circumferential weld + stress relief |
| `valvula_sizing` | `valvula_sizing.py` | PSV sizing calculations (no DB) — API 520 gas/steam/liquid |
| `Fluido` | `fluido.py` | Fluid catalog entry (no per-vessel FK) — M, k, Z, SGG, SGL, T_ebul, T_inf, densidad |
| `VsvCatalogo` | `vsv_catalogo.py` | Valve model catalog entry (no per-vessel FK) — marca, modelo, tipo, rango_presion, rango_temp, material_cpo/int/res |
| `VsvOrificio` | `vsv_catalogo.py` | Orifice sizing data per brand (no per-vessel FK) — marca, orificio, diametro, kd |
| `Brida` | `brida.py` | Flange calculation per vessel (multi) — ASME VIII App. 2, all inputs + computed results stored |

### Reference / catalog tables (no per-vessel FK)

| Table | Description |
|---|---|
| `materiales_astm` | Allowable stress vs temperature (MPa) — seeded from `ASTM_SEED` in `database.py` |
| `fluidos` | Fluid properties catalog — 21 pre-seeded industrial fluids (M, k, Z, SGG, SGL, T_ebul, T_inf, densidad); editable via Herramientas → Catálogo de Fluidos |
| `vsv_catalogo` | Valve model catalog — marca/modelo/tipo + service range + materials; populated by migration (33 rows); editable via Herramientas → Catálogo de Válvulas |
| `vsv_orificos` | Orifice sizing data — marca, orifice letter, diameter (mm), Kd; populated by migration (70 rows); editable via Herramientas → Catálogo de Válvulas → tab Orificios |
| `bulones_catalogo` | Bolt catalog — norma, denominacion, dia_nom, dia_core, hilos_pulg, root_area (mm²); 38 pre-seeded rows (21 metric ISO 898 + 17 ASTM A193 B7 UNC); editable via Herramientas → Catálogo de Bulones |
| `juntas_catalogo` | Gasket catalog — tipo, esp_jta (mm), factor_m, yo (MPa), columna (I/II); 23 pre-seeded rows from ASME VIII Table 2-5.1; editable via Herramientas → Catálogo de Juntas |

### Reports implemented

| Report | Function |
|---|---|
| Memoria de Cálculo | `memoria_calculo.imprimir_memoria_calculo` |
| Acta de Inspección | `acta_inspeccion.imprimir_acta_inspeccion` |
| Acta Prueba Hidrostática/Neumática | `acta_prueba.imprimir_acta_prueba(tipo='H'/'N')` |
| Acta Medición de Espesores | `acta_espesores.imprimir_acta_espesores` |
| Acta Medición de Dureza | `acta_dureza.imprimir_acta_dureza` |
| Acta de Verificación | `acta_verificacion.imprimir_acta_verificacion` |
| Declaración Jurada OPDS | `decl_opds.imprimir_decl_opds` |
| Declaración Jurada CIPBA | `decl_ci.imprimir_decl_ci` |
| Acta de Capacidad de Descarga VSV | `acta_descarga_vsv.imprimir_acta_descarga_vsv` |
| Acta de Calibración VSV | `acta_calib_vsv.imprimir_acta_calib_vsv` |

> **Placa Tubular in reports:** `memoria_calculo` includes a full Placa Tubular section (formula, all fields) when one exists. `acta_espesores` shows `espesor_calc / espesor_nom` as a reference row in the vessel data block.

> **Acta Descarga VSV:** `acta_descarga_vsv` shows vessel data, valve identification (marca/modelo/nro_serie/orificio/fluido), operating pressures (apertura/reposición) with ⚠ if set pressure exceeds PMAD, API 526 orifice area + equivalent diameter lookup, stored discharge capacity (kg/h), calibration data (omitted when blank), and professional signature from `Configuracion`.

> **Soldaduras in reports:** `memoria_calculo` includes a conditional Soldaduras section (only when at least one field is non-empty) showing a 3-column table (campo / longitudinal / circunferencial) plus stress-relief rows and optional notas.

> **Acta Calibración VSV:** `acta_calib_vsv` shows vessel ID + PMAD, valve identification, full calibration data (date, timbre pressure, test fluid, standard, manometer + range, workshop/lab), repair table with SÍ/No rows for each of the 5 repair types plus free-text other repairs, and professional signature. Nº Acta de Calibración appears in the report title.

> **Bridas in reports:** `memoria_calculo` includes a conditional Bridas section (only when at least one flange exists) showing all input geometry, material stresses, bolt loads, moments, hub factors, and per-stress check (SH ≤ 1.5·Sf, SR/ST ≤ Sf) for each flange, plus tc, cf, tc+cf, and tnom.

> **Legal declarations:** Both OPDS and CIPBA declarations select vessels by company (not by individual vessel). `decl_opds` assigns per-vessel OPDS tariff codes (1.2 / 1.4.1 / 1.4.2 / 1.5.1 / 1.5.2) based on service type and volume. `decl_ci` computes CIPBA honorarios using `TablaHonor` `K1 + K2·(P×V)^Exp` per task (f.2–f.11) with grouping coefficient `1.12 / N^0.125`. Both use professional/firm data from `Configuracion`.

### Flange Calculations (brida.py)

All SI units (mm, MPa, N, N·mm). Three flange types: LOOSE, INTEGRAL, OPTIONAL.

- **Sketch → LOI mapping:** sketches 1/1a/2/2a/3/3a/4/4a/Rev-Loos → LOOSE; 5/6/6a/6b/7/Rev-Int → INTEGRAL; 8/8a/9/9a/10/10a/11 → OPTIONAL
- **Dimensionless factors:** T(K), Y(K), Z(K), U(K) — logarithmic functions of K=A/B
- **C36 polynomial:** `_c36_poly()` — 37 C-coefficients + 6 E-coefficients for F (FL) and V (VL) factors (INTEGRAL/OPTIONAL)
- **f, e, d, L factors:** derived from C36; special case go=g1 for INTEGRAL gives f=1, FL=0.90892, VL=0.550103
- **Bolt loads:** `calc_Wm1()`, `calc_Wm2()`, Am1=Wm1/Sbd, Am2=Wm2/Sba
- **Moments:** `calc_Mo1()` (operating, lever arms from LOI/tipo), `calc_Mo2()` (gasket seating); mo = max(Mo1, Mo2)
- **Thickness:** LOOSE: `tc = √(Y·mo/(Sf·B))`; INTEGRAL/OPTIONAL: iterate tc by 0.001 mm until SH < 1.5·Sf, SR < Sf, ST < Sf
- **Stresses:** SH = f·mo/(L·g1²·B); SR = (1.33·tc·e+1)·mo/(L·tc²·B); ST = |Y·mo/(tc²·B) − Z·SR|
- **Effective gasket width:** b = bo if bo ≤ 6.3 mm, else b = 2.53·√bo (ASME App.2 Fig. 2-4)
- `calcular_brida(br)` writes all results back to the `Brida` dataclass in-place

### PSV Sizing (valvula_sizing.py)

All SI units. Three service types:
- **Gas/vapour:** `size_gas()` — API 520 critical-flow formula, `C_SI = 0.03948 × √[k·(2/(k+1))^((k+1)/(k−1))]`, `A = W/(C_SI·Kd·Kb·P₁)·√(T·Z/M)`
- **Steam:** `size_steam()` — Napier approximation, `A = 190.7·W/(Kd·Ksh·P₁_kPa)`, Ksh computed automatically from temperature
- **Liquid:** `size_liquid()` — `A = 11.78·Q/(Kd·Kw·Kv·√(ΔP/G))`

`next_api526(area_mm2)` returns the next standard API 526 orifice (D through T).

The gas tab in `valvula_sizing_form.py` loads fluids from the `fluidos` table; selecting a fluid auto-populates M, k, and Z. "Otro — manual" at the bottom leaves all three editable. Pre-fill tries to match the vessel's fluid name in the combo via `select_fluid_by_name()`.

### Data migration

`migrate_access.py` migrates from the original Access `.mdb` to SQLite using extracted `mdbtools` binaries (no sudo required). Run with:

```bash
cd recipientes_presion
echo "y" | python3 migrate_access.py
```

mdbtools binaries must be extracted to `/tmp/mdbtools_extracted/` (and `libmdb3` to `/tmp/libmdb3_extracted/`). Install via:

```bash
apt-get download mdbtools libmdb3
dpkg -x mdbtools_*.deb /tmp/mdbtools_extracted
dpkg -x libmdb3_*.deb /tmp/libmdb3_extracted
```

The script maps Access composite text keys `(Usuario, Modelo)` / `(Usuario, Modelo, IDInterno)` to SQLite integer FKs. Migration steps:

| Step | Access table(s) | SQLite table(s) |
|---|---|---|
| 1 | `Empresas` | `empresas` |
| 2–3 | `Modelos` + `Aparatos` | `modelos` |
| 4 | `Envolvente`, `Eliptico`, `Conos`, `Torisferico`, `Esferico`, `Tapas`, `Placas` | component tables |
| 5 | `Inspec` | `inspecciones` |
| 6 | `PruebaH` | `pruebas_h` |
| 7 | `PruebaN` | `pruebas_n` |
| 8 | `ValSeg` | `valvulas_seg` |
| 9 | `ActasVer` | `actas_verificacion` |
| 10 | `ValSegMod`, `ValSegNor` | `vsv_catalogo`, `vsv_orificos` |

**Access tables intentionally not migrated:** `Bridas`/`Bridas1` (flange calcs — superseded by new `bridas` table), `BulonesMET`/`BulonesUNC`/`MatBulon`/`Juntas` (fastener/gasket data — out of scope), `Calderas` (boilers — out of scope), `Honorarios`/`TablaHonor`/`Aranceles` (billing — out of scope), `RadSol` (weld RT records — 2 rows, superseded by `SoldaduraInsp`), `*Imp`/`PrintActas` (VB6 print-staging tables — replaced by PDF reports), `ASTM`/`IRAM` (replaced by `materiales_astm`), `Fluidos` (replaced by new `fluidos` table seeded from standard references). `ValSegMod`/`ValSegNor` were migrated to `vsv_catalogo`/`vsv_orificos` and are now editable via `VsvCatalogoForm`.

### Git history

| Commit | Description |
|---|---|
| `fcc80f8` | Phase 1 (ASME calculations) + Phase 2 (inspection workflow) |
| `8fdf07a` | Data migration from Access DB |
| `0896fd6` | Phase 3 — thickness/hardness measurements, verification certificate, PSV sizing |
| `506b2ee` | Phase 4 — tubular plate (`PlacaTubular`) calculation |
| `f57385a` | Add `Placas` to migration script |
| `7224b78` | Migrate `ActasVer` → `actas_verificacion` (277 records) |
| `e6573de` | Migrate valve catalog (`ValSegMod` + `ValSegNor`) |
| `32d3ad2` | Add placa tubular to Memoria de Cálculo and Acta de Espesores reports |
| `41ab925` | Phase 4 — legal declarations (OPDS + CIPBA), settings dialog, empresa rubro/expediente |
| `1da26c7` | Add weld inspection records (`SoldaduraInsp`) — model, DB table, form, main window, Memoria de Cálculo section |
| `bbcb64b` | Add fluid catalog (`fluidos` table, `Fluido` model, `FluidoForm` editor, PSV sizing integration) |
| `f829e10` | Add valve catalog UI (`VsvCatalogo`/`VsvOrificio` models, `VsvCatalogoForm` tabbed editor, `VsvCatalogoPicker` with filter, "Buscar en catálogo" button in valve record form) |
| `4bb28cd` | Add valve discharge capacity report (`acta_descarga_vsv`) — vessel + valve data, API 526 orifice lookup, discharge capacity, calibration, professional signature |
| `d89e840` | Add flange calculations — ASME VIII App. 2 (`Brida` model, `bridas` table, `BridaForm` with 6-tab edit dialog, Bridas section in Memoria de Cálculo) |
| `e7fddb9` | Update CLAUDE.md: add Brida model, flange calc engine section, git history |
| `c795842` | Add bolt and gasket catalogs (`bulones_catalogo` + `juntas_catalogo`) — seed data, models, editor/picker forms, "Buscar en catálogo" buttons in BridaForm, Herramientas menu items |
| `551f11a` | Add VSV calibration certificate — 14 new fields on `valvulas_seg`, extended form (calibration detail + repair checkboxes), `acta_calib_vsv` PDF report, main window menu item |
| `ea1e171` | Update CLAUDE.md: add calibration report, mark rewrite feature-complete |

---

---

## Flask Web UI — `recipientes_presion/app/web/`

### Running

```bash
cd recipientes_presion
python3 web_app.py
# Open http://localhost:5000
```

Requires: `pip install Flask weasyprint`. Uses the same `data/recipientes.db` as the desktop app.

### Architecture

Six Flask blueprints, all registered in `app/web/__init__.py`:

| Blueprint | Prefix | Responsibility |
|---|---|---|
| `modelos` | `/modelos` | Vessel list, vessel form, vessel dashboard |
| `empresas` | `/empresas` | Company CRUD |
| `componentes` | `/modelos/<id>` | All component forms + PSV sizing + live calc API |
| `inspeccion` | `/modelos/<id>/inspeccion` | Inspections, tests, measurements, verification |
| `reportes` | `/modelos/<id>/reportes` | PDF download endpoints (WeasyPrint) |
| `herramientas` | `/herramientas` | Config, catalogs (materials, VSV, bolts, gaskets, fluids), declarations |

**Pattern — templates:** Each blueprint has its own subdirectory under `templates/`. All extend `base.html` (Bootstrap 5 + sidebar).

**Pattern — live calculation:** Component forms post to `/modelos/<id>/api/calc_*` JSON endpoints on field change and update result cells without a page reload. API endpoints are in `routes/componentes.py`.

**Pattern — PDF reports:** `routes/reportes.py` calls `_generar_html()` from the shared `app/reports/` modules, then renders via `weasyprint.HTML(string=html).write_pdf()` and returns as a file download.

**Pattern — sidebar:** `routes/_sidebar.py` injects `sidebar_grupos` into every blueprint via `@bp.context_processor`. The sidebar groups vessels by company.

### Feature parity with desktop

The web UI is **fully feature-complete** — every screen and report in the desktop app has a web equivalent:

- All component forms (shell, 4 head types, flat plate, tubular plate, flanges, welds, safety valve, PSV sizing)
- All inspection/test/measurement forms (inspections, hydrostatic/pneumatic tests, thickness/hardness measurements, verification certificates)
- All 10 PDF reports (memoria de cálculo, actas de inspección/prueba/espesores/dureza/verificación, VSV discharge/calibration, OPDS/CIPBA declarations)
- All catalog editors (materials, VSV models, VSV orifices, bolts, gaskets, fluids)
- Configuration (firm + professional data)

### Reference images

`Imagenes/` in the repo root contains ASME Appendix 2 flange sketch reference images (`.jpg`, `.bmp`, `.DWG`) used as visual aids in the brida form. `BridaRev-Loos.jpg` and `Cat_Sold.jpg` in the root are additional reference images.

---

## What remains (vs VB6 original)

The Python rewrite is **feature-complete** for the core auditing workflow — all ASME calculations, inspection records, tests, PDF reports (including VSV discharge capacity and calibration), legal declarations, and catalogs are implemented.

The following VB6 components are intentionally out of scope and will not be implemented:
- **Calderas** (boilers) — separate sub-project, irrelevant to unfired vessels
- **Honorarios / Aranceles** (billing) — out of scope
- **User / Equipment admin** — out of scope
- **Login / authentication / user profiles** — out of scope for both desktop and web UI; single shared database, no access control needed

---

## VB6 Original (reference only)

The legacy VB6 source lives in the repo root. It is **not actively developed** — it exists as reference for the Python rewrite.

- Entry point: `modMain.bas` (`Sub Main`)
- Database: Microsoft DAO 3.6 against `AuditorRecip_SF.mdb` (Access)
- Reports: Word Automation against `.doc` templates in `Reportes/`
- Build: open `GrupRP.vbg` in the VB6 IDE → File → Make
- Required OCX/DLL: `dao360.dll`, `MSCOMCTL.OCX`, `mscomct2.ocx`, `MSWORD.OLB`
