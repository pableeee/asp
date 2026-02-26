# Models Reference

All models live in `recipientes_presion/app/models/`. Each is a Python `@dataclass` with direct SQLite access — no ORM. Unless noted, all lengths are in mm and pressures in MPa.

---

## Modelo — `modelo.py`

Pressure vessel design record. The root entity; all component and inspection records link to a `Modelo` via `modelo_id`.

| Field | Type | Description |
|-------|------|-------------|
| `id` | int | Primary key |
| `nombre` | str | Vessel name / tag |
| `nro_serie` | str | Serial number |
| `anio_fabricacion` | int | Year of manufacture |
| `nro_inscripcion` | str | OPDS registration number |
| `empresa_id` | int | FK → `empresas` |
| `fluido` | str | Working fluid name |
| `fabricante` | str | Manufacturer |
| `presion_max` | float | PMAD — Maximum allowable design pressure (bar) |
| `temp_max` | float | Maximum design temperature (°C) |
| `codigo` | str | Design standard (e.g., ASME VIII Div. 1) |
| `capacidad_nom` | float | Nominal capacity (litres) |
| `configuracion` | str | Vessel configuration (e.g., Horizontal, Vertical) |
| `disposicion` | str | Arrangement (e.g., Fijo, Portátil) |
| `tipo_apoyo` | str | Support type (e.g., Patas, Silla) |
| `dim_apoyo` | str | Support dimensions |
| `notas` | str | Free-text notes |

**Functions:** `listar_modelos()`, `listar_modelos_empresa(empresa_id)`, `obtener_modelo(modelo_id)`

---

## Empresa — `empresa.py`

Client company (owner of one or more vessels).

| Field | Type | Description |
|-------|------|-------------|
| `id` | int | Primary key |
| `nombre` | str | Company name |
| `direccion` | str | Street address |
| `ciudad` | str | City |
| `provincia` | str | Province |
| `cuit` | str | Tax ID (CUIT) |
| `contacto` | str | Contact person |
| `telefono` | str | Phone |
| `email` | str | Email |
| `expediente` | str | OPDS expediente number |
| `rubro` | str | Industry / business category |

**Functions:** `listar_empresas()`, `obtener_empresa(empresa_id)`

---

## Configuracion — `configuracion.py`

Application settings — firm identity and two professionals. Stored as key-value pairs in the `configuracion` table.

| Field group | Fields |
|-------------|--------|
| **Firm** | `firma_nombre`, `firma_domicilio`, `firma_telefono`, `firma_email` |
| **Professional 1** | `prof1_nombre`, `prof1_domicilio_real`, `prof1_domicilio_legal`, `prof1_matricula_cipba`, `prof1_matricula_opds` |
| **Professional 2** | `prof2_nombre`, `prof2_domicilio_real`, `prof2_domicilio_legal`, `prof2_matricula_cipba`, `prof2_matricula_opds` |

**Methods:** `Configuracion.cargar()` (class method — loads from DB), `guardar()`

---

## Material utilities — `material.py`

Not a dataclass. Provides allowable-stress lookups against the `materiales_astm` table.

| Function | Description |
|----------|-------------|
| `listar_materiales()` | Returns list of ASTM designations (e.g., `"SA-516-70"`) |
| `obtener_material(designacion)` | Returns dict of stress values per temperature |
| `tension_admisible(designacion, temp_C)` | Linear interpolation → allowable stress S (MPa) at `temp_C` |

Temperature columns: 100, 150, 200, 250, 300, 350, 400, 450, 500, 550, 600, 650, 700, 750, 800, 850, 900 °C.

---

## Envolvente — `envolvente.py`

Cylindrical shell. Single record per vessel.

**ASME reference:** UG-27(c)(1) — `t = P·R / (S·E − 0.6·P)`

| Field | Description |
|-------|-------------|
| `diametro` | Inner diameter (mm) |
| `longitud` | Shell length (mm) |
| `tipo_soldadura` | Weld type |
| `metodo_soldadura` | Inspection method |
| `radio_soldadura` | Weld radiography |
| `eficiencia` | Joint efficiency E (0.1–1.0) |
| `material` | ASTM designation |
| `espesor_calc` | Calculated minimum thickness tc (mm) |
| `espesor_nom` | Nominal (actual) thickness tnom (mm) |
| `desarrollo` | Shell plate area (m²) |
| `capacidad` | Inner volume (m³) |
| `peso` | Shell weight (kg) |

**Static methods:**
- `calcular_espesor(P, D, S, eta)` → tc
- `calcular_desarrollo(D, L, t)` → m²
- `calcular_capacidad(D, L)` → m³
- `calcular_peso(D, L, t, densidad=7850)` → kg

**Functions:** `obtener_envolvente(modelo_id)`

---

## CabezaElipt — `cabeza_elipt.py`

2:1 Elliptic head. Single record per vessel.

**ASME reference:** UG-32(d) — `t = P·D·K / (2·S·E − 0.2·P)`, K = (2 + (D/2h)²) / 6

| Field | Description |
|-------|-------------|
| `cantidad` | Number of heads |
| `diametro` | Inner diameter (mm) |
| `pollera` | Skirt height (mm) |
| `eficiencia` | Joint efficiency |
| `material` | ASTM designation |
| `espesor_calc` | Calculated tc (mm) |
| `espesor_nom` | Nominal thickness (mm) |
| `desarrollo` | Surface area per head (m²) |
| `capacidad` | Volume per head (m³) |
| `peso` | Total weight of all heads (kg) |

**Static methods:** `factor_K(d, h)`, `calcular_espesor(P, D, S, eta, h=None)`, `calcular_desarrollo(D, t)`, `calcular_capacidad(D)`, `calcular_peso(D, t, pollera, cantidad, densidad=7850)`

---

## CabezaConic — `cabeza_conic.py`

Conical head (full cone or truncated cone). Single record per vessel.

**ASME reference:** UG-32(f) — `t = P·D / (2·cos(α)·(S·E − 0.6·P))`

| Field | Description |
|-------|-------------|
| `cantidad` | Number of heads |
| `diam_mayor` | Large end diameter D₁ (mm) |
| `diam_menor` | Small end diameter D₂ (mm, 0 if full cone) |
| `altura` | Cone height H (mm) |
| `eficiencia` | Joint efficiency |
| `material` | ASTM designation |
| `espesor_calc` | Calculated tc (mm) |
| `espesor_nom` | Nominal thickness (mm) |
| `desarrollo` | Lateral surface area (m²) |
| `capacidad` | Inner volume (m³) |
| `peso` | Total weight (kg) |

**Static methods:** `angulo_semiapice(D1, D2, H)` → degrees, `calcular_espesor(P, D, D2, H, S, eta)`, `calcular_desarrollo(D1, D2, H, t)`, `calcular_capacidad(D1, D2, H)`, `calcular_peso(D1, D2, H, t, cantidad, densidad=7850)`

---

## CabezaToris — `cabeza_toris.py`

Torispherical (Klopper) head. Single record per vessel.

**ASME reference:** UG-32(i) — `t = 0.885·P·L / (S·E − 0.1·P)` with M factor for non-standard proportions.

| Field | Description |
|-------|-------------|
| `cantidad` | Number of heads |
| `diametro` | Inner diameter D (mm) |
| `radio_corona` | Crown radius L (mm) |
| `radio_torico` | Knuckle radius r (mm) |
| `pollera` | Skirt height (mm) |
| `eficiencia` | Joint efficiency |
| `material` | ASTM designation |
| `espesor_calc` | Calculated tc (mm) |
| `espesor_nom` | Nominal thickness (mm) |
| `desarrollo` | Approximate surface area (m²) |
| `capacidad` | Approximate volume (m³) |
| `peso` | Total weight (kg) |

**Static methods:** `factor_M(L, r)` → M = (3 + √(L/r)) / 4, `calcular_espesor(P, L, r, S, eta)`, `calcular_desarrollo(D, t)`, `calcular_capacidad(D)`, `calcular_peso(D, t, pollera, cantidad, densidad=7850)`

---

## CabezaEsfer — `cabeza_esfer.py`

Spherical / hemispherical head. Single record per vessel.

**ASME reference:** UG-32(e) — `t = P·L / (2·S·E − 0.2·P)` where L is crown radius.

| Field | Description |
|-------|-------------|
| `cantidad` | Number of heads |
| `radio` | Inner radius R (mm) |
| `eficiencia` | Joint efficiency |
| `material` | ASTM designation |
| `espesor_calc` | Calculated tc (mm) |
| `espesor_nom` | Nominal thickness (mm) |
| `desarrollo` | Hemisphere surface area (m²) |
| `capacidad` | Hemisphere volume (m³) |
| `peso` | Total weight (kg) |

**Static methods:** `calcular_espesor(P, L, S, eta)`, `calcular_desarrollo(R, t)`, `calcular_capacidad(R)`, `calcular_peso(R, t, cantidad, densidad=7850)`

---

## TapaPlana — `tapa.py`

Flat plate. Single record per vessel.

**ASME reference:** UG-34(c) — `t = d × √(C·P / (S·η))` where C depends on attachment type.

| Field | Description |
|-------|-------------|
| `cantidad` | Number of plates |
| `diametro` | Effective diameter d (mm) |
| `tipo_union` | Attachment letter (a–s) → determines C |
| `eficiencia` | Joint efficiency η |
| `material` | ASTM designation |
| `espesor_calc` | Calculated tc (mm) |
| `espesor_nom` | Nominal thickness (mm) |
| `peso` | Total weight (kg) |

`C_FACTORS` dict maps each tipo_union letter to its C value from ASME UG-34 Table.

**Static methods:** `factor_C(tipo_union)`, `calcular_espesor(P, d, S, eta, tipo_union)`, `calcular_peso(d, t, cantidad, densidad=7850)`

---

## PlacaTubular — `placa.py`

Tubular plate / tubesheet. Single record per vessel.

**Formula:** `t = d × k × √(C × P / (S × e))` with C = 0.33 (fixed).

| Field | Description |
|-------|-------------|
| `cantidad` | Number of plates |
| `D0` | Outer diameter (mm) |
| `d` | Effective diameter of tube area (mm) |
| `tipo_placa` | Plate type description (a–m) |
| `factor_k` | Application factor k |
| `eficiencia` | Joint efficiency e |
| `espesor_env` | Measured shell thickness at junction (mm) |
| `material` | ASTM designation |
| `espesor_calc` | Calculated tc (mm) |
| `espesor_nom` | Nominal thickness (mm) |
| `desarrollo` | Plate area = π·D₀²/4 (m²) |
| `peso` | Total weight (kg) |

**Static methods:** `calcular_espesor(P, d, k, S, eta)`, `calcular_desarrollo(D0)`, `calcular_peso(D0, t_nom, cantidad, densidad=7850)`

---

## Brida — `brida.py`

Flange calculation per vessel. Multi-record (many flanges per vessel).

**ASME reference:** ASME VIII Division 1, Appendix 2.

**Flange types:** LOOSE, INTEGRAL, OPTIONAL (determined by sketch number).

**Sketch → type mapping:**
- Sketches 1/1a/2/2a/3/3a/4/4a/Rev-Loos → **LOOSE**
- Sketches 5/6/6a/6b/7/Rev-Int → **INTEGRAL**
- Sketches 8/8a/9/9a/10/10a/11 → **OPTIONAL**

| Field group | Fields |
|-------------|--------|
| **Identity** | `nombre`, `tipo` (LOOSE/INTEGRAL/OPTIONAL), `sketch` |
| **Geometry** | `A` (OD), `B` (ID/bore), `C` (bolt circle), `G` (gasket reaction diameter), `go` (hub small end), `g1` (hub large end), `h` (hub length), `cf` (flange thickness at bolt circle) |
| **Material stresses** | `Sf` (flange), `Sn` (hub), `Sbd` (bolt design), `Sba` (bolt at assembly) |
| **Bolt data** | `nbulon`, `Ab` (bolt root area), `diametro_bulon` |
| **Gasket** | `N` (width), `m` (factor), `yo` (seating stress), `columna` (I or II), `b`, `bo` (effective widths) |
| **Computed loads** | `Wm1`, `Wm2`, `Am1`, `Am2`, `W` (actual bolt load) |
| **Moments** | `Mo1` (operating), `Mo2` (gasket seating), `mo` (governing) |
| **Hub factors** | `f`, `e`, `d`, `L`, `FL`, `VL` (from C36 polynomial) |
| **Dimensionless** | `T`, `Y`, `Z`, `U` (functions of K = A/B) |
| **Results** | `tc` (required thickness), `SH`, `SR`, `ST` (computed stresses), pass/fail flags |

**Key functions:**
- `calcular_brida(br)` — runs full Appendix 2 calculation in-place on a `Brida` instance
- `listar_bridas(modelo_id)`, `obtener_brida(brida_id)`

---

## Inspeccion — `inspeccion.py`

Inspection records. Multi-record per vessel.

| Field | Description |
|-------|-------------|
| `fecha` | Date |
| `tipo` | Periódica / Inicial / Post-reparación / Extraordinaria |
| `inspector` | Inspector name |
| `resultado` | Aprobado / Rechazado / Con observaciones |
| `observaciones` | Notes |
| `fecha_vencimiento` | Expiry date |
| `nro_acta` | Certificate number |

**Functions:** `listar_inspecciones(modelo_id)`, `obtener_inspeccion(id)`

---

## PruebaH — `prueba_h.py`

Hydrostatic test records. Multi-record per vessel.

| Field | Description |
|-------|-------------|
| `fecha` | Test date |
| `presion_prueba` | Test pressure (bar) |
| `duracion` | Duration (minutes) |
| `temp_fluido` | Fluid temperature (°C) |
| `fluido` | Test fluid (e.g., Agua) |
| `resultado` | Aprobado / Rechazado |
| `observaciones` | Notes |

---

## PruebaN — `prueba_n.py`

Pneumatic test records. Multi-record per vessel.

| Field | Description |
|-------|-------------|
| `fecha` | Test date |
| `presion_prueba` | Test pressure (bar) |
| `duracion` | Duration (minutes) |
| `resultado` | Aprobado / Rechazado |
| `observaciones` | Notes |

---

## ValvulaSeg — `valvula_seg.py`

Safety valve (PSV) record. Single record per vessel.

| Field group | Fields |
|-------------|--------|
| **Identification** | `cantidad`, `marca`, `modelo_vsv`, `nro_serie`, `orificio`, `fluido` |
| **Pressures** | `presion_apertura` (bar), `presion_reposicion` (bar) |
| **Capacity** | `capacidad_descarga` (kg/h) |
| **Calibration dates** | `fecha_calibracion`, `prox_calibracion`, `nro_cert_calib` |
| **Calibration detail** | `nro_acta`, `nro_acta_ver`, `presion_timbre` (bar), `fluido_cal`, `norma_cal`, `manometro`, `rango_mano`, `taller`, `otras_rep` |
| **Repair flags** | `limpieza`, `reem_obturador`, `reem_resorte`, `mec_asiento`, `mec_obturador` (all bool) |

---

## MedicionEsp — `medicion_esp.py`

Ultrasonic thickness measurement records. Multi-record per vessel.

**Grid layout:**
- Shell: 4 zones × 4 points = 16 readings (`e11`–`e44`)
- Head: 2 zones × 6 points = 12 readings (`c11`–`c26`)

| Field | Description |
|-------|-------------|
| `fecha` | Measurement date |
| `inspector` | Inspector name |
| `equipo_med` | Measurement equipment |
| `nro_acta` | Certificate number |
| `resultado` | Aprobado / Rechazado / Con observaciones |
| `observaciones` | Notes |
| `e11`–`e44` | Shell grid readings (mm) |
| `c11`–`c26` | Head grid readings (mm) |

**Aggregation methods:** `min_env()`, `avg_env()`, `min_cab()`, `avg_cab()`

---

## MedicionDur — `medicion_dur.py`

Hardness measurement records. Multi-record per vessel.

**Grid layout:**
- Shell: 2 zones × 4 points = 8 readings (`e11`–`e24`)
- Head: 2 zones × 4 points = 8 readings (`c11`–`c24`)

| Field | Description |
|-------|-------------|
| `fecha` | Measurement date |
| `inspector` | Inspector name |
| `equipo_med` | Measurement equipment |
| `escala` | Hardness scale (HB / HRC / HRB / HV) |
| `nro_acta` | Certificate number |
| `resultado` | Aprobado / Rechazado / Con observaciones |
| `observaciones` | Notes |
| `e11`–`e24` | Shell grid readings |
| `c11`–`c24` | Head grid readings |

**Aggregation methods:** `avg_env()`, `avg_cab()`, `max_env()`, `max_cab()`

---

## ActaVer — `acta_ver.py`

Verification certificate. Multi-record per vessel.

| Field | Description |
|-------|-------------|
| `fecha` | Date |
| `nro_acta` | Certificate number |
| `inspector` | Inspector name |
| `nro_matricula` | Inspector registration number |
| `marco` | Habilitación / Inspección Periódica / Extensión de Vida Útil / Post-reparación / Extraordinaria |
| `resultado` | Apto para operar / No apto / Apto con observaciones |
| `observaciones` | Notes |
| `ref_inspeccion` | Reference inspection record |
| `ref_prueba_h` | Reference hydrostatic test |
| `ref_prueba_n` | Reference pneumatic test |
| `ref_espesores` | Reference thickness measurement |
| `ref_dureza` | Reference hardness measurement |
| `ref_valvula` | Reference valve calibration |

---

## SoldaduraInsp — `soldadura_insp.py`

Weld inspection record. Single record per vessel.

| Field group | Fields |
|-------------|--------|
| **Longitudinal weld** | `long_tipo`, `long_metodo`, `long_radiografiado`, `long_refuerzos`, `long_otros` |
| **Circumferential weld** | `circ_tipo`, `circ_metodo`, `circ_radiografiado`, `circ_refuerzos`, `circ_otros` |
| **Stress relief** | `alivio_tipo`, `alivio_metodo` |
| **Other** | `notas` |

---

## Fluido — `fluido.py`

Fluid properties catalog entry. No per-vessel FK — shared reference table.

| Field | Description |
|-------|-------------|
| `nombre` | Fluid name |
| `M` | Molar mass (kg/kmol) |
| `k` | Heat capacity ratio Cp/Cv |
| `Z` | Compressibility factor (default 1.0) |
| `sgg` | Specific gravity (vs air) |
| `sgl` | Specific gravity (vs water) |
| `punto_inf` | Flash point (°C) |
| `punto_ebul` | Boiling point (°C) |
| `densidad` | Density (kg/m³) |

21 industrial fluids pre-seeded (air, N₂, O₂, CO₂, CH₄, H₂, NH₃, Cl₂, steam, LPG, etc.).

---

## VsvCatalogo / VsvOrificio — `vsv_catalogo.py`

**VsvCatalogo** — Valve model catalog. No per-vessel FK.

| Field | Description |
|-------|-------------|
| `marca` | Manufacturer |
| `modelo` | Model name |
| `tipo` | Valve type |
| `rango_presion` | Pressure range |
| `rango_temp` | Temperature range |
| `material_cpo` | Body material |
| `material_int` | Internal material |
| `material_res` | Spring material |

33 valve models pre-seeded.

**VsvOrificio** — Orifice sizing data per brand. No per-vessel FK.

| Field | Description |
|-------|-------------|
| `marca` | Manufacturer |
| `orificio` | Orifice letter (API 526: D–T) |
| `diametro` | Orifice diameter (mm) |
| `kd` | Discharge coefficient |

70 orifice entries pre-seeded.

---

## BulonCatalogo — `bulon_catalogo.py`

Bolt catalog. No per-vessel FK.

| Field | Description |
|-------|-------------|
| `norma` | Standard (e.g., "Métrica ISO 898", "ASTM A193 B7") |
| `denominacion` | Designation (e.g., "M16", "3/4"-10") |
| `dia_nom` | Nominal diameter (mm) |
| `dia_core` | Core diameter (mm) |
| `hilos_pulg` | Threads per inch (UNC) or pitch (metric) |
| `root_area` | Tensile stress area (mm²) |

38 bolts pre-seeded: 21 metric ISO 898 (M6–M52) + 17 ASTM A193 B7 UNC (1/4"–2").

---

## JuntaCatalogo — `junta_catalogo.py`

Gasket catalog. No per-vessel FK.

| Field | Description |
|-------|-------------|
| `tipo` | Gasket type description |
| `esp_jta` | Thickness (mm); 0 = N/A |
| `factor_m` | Gasket factor m |
| `yo` | Minimum seating stress (MPa) |
| `columna` | Column I or II (ASME App. 2 Fig. 2-4) |

23 gasket types pre-seeded from ASME VIII Table 2-5.1.

---

## valvula_sizing.py — PSV Sizing

Not a dataclass. Module of pure calculation functions; no database access.

See [calculations.md](calculations.md) for formula details.

| Function | Description |
|----------|-------------|
| `next_api526(area_mm2)` | Next standard API 526 orifice ≥ area |
| `calc_C_factor(k)` | Gas flow constant C_SI |
| `ksh_superheat(T_C, P_set_bar)` | Superheat correction Ksh for steam |
| `size_gas(W, k, M, T, Z, Kd, P_set, P_back, accum)` | API 520 gas sizing → dict with A (mm²), orifice, C, Kd |
| `size_steam(W, Kd, P_set, T, accum)` | API 520 steam sizing → dict with A (mm²), orifice |
| `size_liquid(Q, G, Kd, P_set, P_back, accum, Kw, Kv)` | API 520 liquid sizing → dict with A (mm²), orifice |
