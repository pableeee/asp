# Reports Reference

All report modules live in `recipientes_presion/app/reports/`. Each module exposes one public function that builds an HTML string and renders it to a PDF.

In the **desktop app**, reports use `QTextDocument` → `QPrinter` and prompt the user for a save path.
In the **web app**, reports are generated via POST requests and returned as file downloads.

---

## Memoria de Cálculo

**Module:** `memoria_calculo.py`
**Function:** `imprimir_memoria_calculo(modelo_id, parent=None)`
**Route (web):** `POST /modelos/<id>/reportes/memoria`

The main design report. Includes:

1. **Vessel identification** — name, serial number, company, fluid, fabricator, PMAD, design temperature, code, nominal capacity, year of manufacture, OPDS registration number
2. **Envolvente (shell)** — formula, all inputs, tc vs tnom comparison
3. **Cabeza Elíptica** — formula, K factor, inputs, tc vs tnom
4. **Cabeza Cónica** — formula, half-apex angle α, inputs, tc vs tnom
5. **Cabeza Torisférica** — formula, M factor, inputs, tc vs tnom
6. **Cabeza Esférica** — formula, inputs, tc vs tnom
7. **Tapa Plana** — formula, C factor table, inputs, tc vs tnom
8. **Placa Tubular** — formula with C = 0.33, k, inputs, tc vs tnom, measured shell thickness at junction
9. **Bridas** (conditional — only when at least one flange exists) — per flange: geometry, material stresses, bolt loads Am1/Am2, moments Mo1/Mo2, hub factors, stress checks (SH ≤ 1.5·Sf, SR ≤ Sf, ST ≤ Sf), tc, cf, tc+cf, tnom
10. **Soldaduras** (conditional — only when at least one weld field is non-empty) — 3-column table (campo / longitudinal / circumferential) plus stress-relief rows and optional notas
11. **Professional signature block** from `Configuracion`

---

## Acta de Inspección

**Module:** `acta_inspeccion.py`
**Function:** `imprimir_acta_inspeccion(modelo_id, parent=None)`
**Route (web):** `POST /modelos/<id>/reportes/inspeccion`

Generates an inspection certificate. Includes:
- Vessel identification (name, PMAD, fluid, company)
- Most recent inspection record (date, type, inspector, result, observations, expiry date)
- Professional signature block

---

## Acta Prueba Hidrostática / Neumática

**Module:** `acta_prueba.py`
**Function:** `imprimir_acta_prueba(modelo_id, tipo='H', parent=None)`
**Routes (web):**
- `POST /modelos/<id>/reportes/prueba-h` → tipo='H'
- `POST /modelos/<id>/reportes/prueba-n` → tipo='N'

Generates a hydrostatic ('H') or pneumatic ('N') test certificate. Includes:
- Vessel identification and PMAD
- Most recent test record for the selected type (date, test pressure, duration, fluid, result, observations)
- Professional signature block

---

## Acta Medición de Espesores

**Module:** `acta_espesores.py`
**Function:** `imprimir_acta_espesores(modelo_id, parent=None)`
**Route (web):** `POST /modelos/<id>/reportes/espesores`

Generates an ultrasonic thickness measurement certificate. Includes:
- Vessel identification and component data block (includes espesor_calc / espesor_nom for each component as reference, including Placa Tubular espesor_calc / espesor_nom row)
- Most recent measurement record: equipment, inspector, date, certificate number
- Shell grid: 4×4 table of readings (e11–e44), min and average
- Head grid: 2×6 table of readings (c11–c26), min and average
- Result and observations
- Professional signature block

---

## Acta Medición de Dureza

**Module:** `acta_dureza.py`
**Function:** `imprimir_acta_dureza(modelo_id, parent=None)`
**Route (web):** `POST /modelos/<id>/reportes/dureza`

Generates a hardness measurement certificate. Includes:
- Vessel identification
- Most recent hardness measurement record: equipment, scale (HB/HRC/HRB/HV), inspector, date, certificate number
- Shell grid: 2×4 table of readings (e11–e24), average and max
- Head grid: 2×4 table of readings (c11–c24), average and max
- Result and observations
- Professional signature block

---

## Acta de Verificación

**Module:** `acta_verificacion.py`
**Function:** `imprimir_acta_verificacion(modelo_id, parent=None)`
**Route (web):** `POST /modelos/<id>/reportes/verificacion`

Generates a verification certificate. Includes:
- Vessel identification
- Most recent verification certificate record: date, certificate number, inspector, registration number, framework (Habilitación / Inspección Periódica / etc.), result
- Referenced records (inspection, hydrostatic test, pneumatic test, thickness, hardness, valve calibration)
- Observations
- Professional signature block

---

## Acta de Capacidad de Descarga VSV

**Module:** `acta_descarga_vsv.py`
**Function:** `imprimir_acta_descarga_vsv(modelo_id, parent=None)`
**Route (web):** `POST /modelos/<id>/reportes/descarga-vsv`

Generates a PSV discharge capacity certificate. Includes:
- Vessel identification and PMAD
- Valve identification: marca, modelo, nro_serie, orificio, fluido
- Operating pressures: set pressure (presion_apertura) and reseat pressure (presion_reposicion)
  - ⚠ warning if set pressure exceeds PMAD
- API 526 orifice data: standard area and equivalent diameter lookup (from `vsv_orificos` catalog)
- Stored discharge capacity (kg/h)
- Calibration data (date, next calibration) — omitted when blank
- Professional signature block

---

## Acta de Calibración VSV

**Module:** `acta_calib_vsv.py`
**Function:** `imprimir_acta_calib_vsv(modelo_id, parent=None)`
**Route (web):** `POST /modelos/<id>/reportes/calib-vsv`

Generates a PSV calibration certificate. Certificate number appears in the report title. Includes:
- Vessel identification and PMAD
- Valve identification: marca, modelo, nro_serie, orificio, fluido
- Full calibration detail:
  - Date (fecha_calibracion)
  - Timbre pressure (presion_timbre, bar)
  - Test fluid (fluido_cal)
  - Standard applied (norma_cal)
  - Manometer: instrument name and pressure range
  - Workshop/lab (taller)
- Repair table with SÍ / No for each of 5 repair types:
  1. Limpieza (cleaning)
  2. Reemplazo obturador (plug replacement)
  3. Reemplazo resorte (spring replacement)
  4. Mecanizado asiento (seat machining)
  5. Mecanizado obturador (plug machining)
  6. Otras reparaciones (free text)
- Professional signature block

---

## Declaración Jurada OPDS

**Module:** `decl_opds.py`
**Function:** `imprimir_decl_opds(parent=None)`
**Route (web):** `POST /reportes/declaraciones/opds`

Generates the OPDS (Organismo Provincial para el Desarrollo Sostenible) legal declaration for a selected company. Covers all vessels of that company.

**OPDS tariff codes assigned per vessel:**

| Code | Condition |
|------|-----------|
| 1.2 | Vapor service |
| 1.4.1 | Flammable or explosive fluid, V < 1 m³ |
| 1.4.2 | Flammable or explosive fluid, V ≥ 1 m³ |
| 1.5.1 | Other fluids, V < 1 m³ |
| 1.5.2 | Other fluids, V ≥ 1 m³ |

Includes vessel table (tag, serial number, PMAD, fluid, volume, tariff code), firm data, professional signatures, and date.

---

## Declaración Jurada CIPBA

**Module:** `decl_ci.py`
**Function:** `imprimir_decl_ci(parent=None)`
**Route (web):** `POST /reportes/declaraciones/cipba`

Generates the CIPBA (Consejo de Ingeniería de la Provincia de Buenos Aires) honorarios declaration for a selected company.

**Honorarios computation:** Uses `TablaHonor` formula `K1 + K2 × (P × V)^Exp` per task category (f.2–f.11), with grouping coefficient:

```
coef_agrupamiento = 1.12 / N^0.125
```

Where N = number of vessels in the group.

Tasks included (f.2–f.11 from CIPBA table):
- f.2 Inspección
- f.3 Prueba hidrostática
- f.4 Prueba neumática
- f.5 Medición de espesores
- f.6 Medición de durezas
- f.7 Cálculo de resistencia
- f.8 Verificación de válvulas
- f.9 Acta de verificación
- f.10 Declaración jurada OPDS
- f.11 Declaración jurada CIPBA

Includes honorarios table per vessel, totals, firm data, and professional signatures.
