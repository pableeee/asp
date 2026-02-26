# User Guide

This guide covers the web interface. The desktop (PySide6) interface has the same features but uses native dialogs instead of browser pages.

---

## Starting the application

```bash
cd recipientes_presion
python3 web_app.py
```

Open **http://localhost:5000** in your browser. The database is created automatically on first run.

---

## First-time setup

Before creating vessels, configure the firm and professional data used in all PDF reports.

1. Go to **Herramientas → Configuración**
2. Fill in:
   - Firm: name, address, phone, email
   - Professional 1: name, real/legal address, CIPBA matricula, OPDS matricula
   - Professional 2 (optional): same fields
3. Click **Guardar**

---

## Companies (Empresas)

Vessels belong to companies. Create at least one company before creating vessels.

1. Go to **Empresas → Nueva empresa**
2. Fill in company details (name, address, CUIT, OPDS expediente, rubro)
3. Click **Guardar**

---

## Creating a vessel (Modelo)

1. Click **Nuevo recipiente** from the home page or top navigation
2. Fill in:
   - **Nombre**: vessel tag or name (e.g., R-101)
   - **Empresa**: select from dropdown
   - **Nro. de serie**: manufacturer serial number
   - **Año de fabricación**
   - **Nro. de inscripción**: OPDS registration number
   - **Fluido**: working fluid name
   - **PMAD** (presion_max, bar): maximum allowable design pressure
   - **Temp. máx.** (°C): maximum design temperature
   - **Código**: design standard (e.g., ASME VIII Div. 1)
   - **Capacidad nominal** (litres)
   - Other configuration fields as needed
3. Click **Guardar**

You are taken to the **vessel dashboard**, which shows all components and records for this vessel.

---

## Vessel dashboard

The dashboard shows:
- Vessel identification and key parameters
- Cards for each component (shell, heads, plates, flanges, valve, welds)
- Recent inspection, test, and measurement records
- Links to create and edit all records
- PDF report buttons

---

## ASME calculations

### Component forms

Each component form (shell, heads, flat plate, tubular plate) has two sections:

**Left — inputs:** Material, geometry, joint efficiency, nominal thickness.
**Right — results:** Design pressure (from PMAD), calculated minimum thickness, surface area, volume, weight.

Results update **live** as you change any input field — no need to save first. The calculated thickness is highlighted in green.

Click **Guardar y Calcular** to save the record (results are recomputed from saved inputs and stored in the database).

### Shell (Envolvente)

- Navigate to **Componentes → Envolvente**
- Enter: inner diameter, shell length, material, joint efficiency, nominal thickness
- Results: tc (UG-27), surface area, volume, weight

### Elliptic head (Cabeza Elíptica)

- Navigate to **Componentes → Cabeza Elíptica**
- Enter: diameter, skirt height (pollera), material, efficiency, nominal thickness
- Results: tc (UG-32d), surface area per head, volume per head, total weight

### Conical head (Cabeza Cónica)

- Navigate to **Componentes → Cabeza Cónica**
- Enter: large-end and small-end diameters, height, material, efficiency, nominal thickness
- Results: tc (UG-32f, computed with half-apex angle), lateral area, volume, weight

### Torispherical head (Cabeza Torisférica)

- Navigate to **Componentes → Cabeza Torisférica**
- Enter: diameter, crown radius (L), knuckle radius (r), skirt height, material, efficiency, nominal thickness
- Results: tc (UG-32i with M factor), area, volume, weight

### Spherical head (Cabeza Esférica)

- Navigate to **Componentes → Cabeza Esférica**
- Enter: inner radius, material, efficiency, nominal thickness
- Results: tc (UG-32e), hemisphere area and volume, weight

### Flat plate (Tapa Plana)

- Navigate to **Componentes → Tapa Plana**
- Enter: effective diameter, attachment type (tipo_union, a–s), material, efficiency, nominal thickness
- Results: tc (UG-34c with C factor), weight

### Tubular plate (Placa Tubular)

- Navigate to **Componentes → Placa Tubular**
- Enter: outer diameter D₀, effective tube-area diameter d, plate type, factor k, material, efficiency, nominal thickness, measured shell thickness at junction
- Results: tc (with C = 0.33), plate area, weight

---

## Flanges (Bridas) — ASME VIII Appendix 2

1. Navigate to **Componentes → Bridas → Nueva brida**
2. Fill in the 6-tab form:
   - **Tab 1 — Geometría:** sketch number (determines LOOSE/INTEGRAL/OPTIONAL), A, B, C, G, go, g1, h, cf
   - **Tab 2 — Material brida:** ASTM designation → Sf (flange allowable stress)
   - **Tab 3 — Bulones:** select bolt from catalog (Ab, diameter) or enter manually → Sbd, Sba
   - **Tab 4 — Junta:** select gasket from catalog (m, yo, column) or enter manually; N, b, bo
   - **Tab 5 — Cálculo:** click Calcular to run the full Appendix 2 calculation
   - **Tab 6 — Resultados:** view tc, SH, SR, ST and pass/fail against ASME limits
3. Click **Guardar**

The Memoria de Cálculo report includes a Bridas section when at least one flange exists.

---

## PSV Sizing (Dimensionamiento VSV)

1. Navigate to **Componentes → Dimensionamiento VSV**
2. Select the service type tab: **Gas/Vapor**, **Vapor de agua**, or **Líquido**
3. Fill in the required parameters:
   - **Gas:** mass flow (W, kg/h), k, M, T (°C), Z, Kd, set pressure (bar), back pressure (bar), accumulation (%)
   - **Steam:** mass flow (W, kg/h), Kd, set pressure (bar), temperature (°C), accumulation (%)
   - **Liquid:** flow rate (Q, L/min), specific gravity (G), Kd, set pressure (bar), back pressure (bar), accumulation (%), Kw, Kv
4. For gas service, select a fluid from the dropdown to auto-populate M, k, Z
5. Click **Calcular** to get the required orifice area and next standard API 526 orifice
6. Click **Aplicar a válvula** to copy the result to the valve record

---

## Weld inspection (Soldaduras)

1. Navigate to **Componentes → Soldaduras**
2. Fill in longitudinal and circumferential weld fields (type, inspection method, radiography, reinforcements)
3. Fill in stress relief data if applicable
4. Click **Guardar**

The Memoria de Cálculo includes a Soldaduras section when at least one field is filled.

---

## Safety valve (Válvula de Seguridad)

1. Navigate to **Componentes → Válvula de Seguridad**
2. The form has two sections:
   - **Identification:** marca, modelo, serial number, orifice letter, fluid, set pressure, reseat pressure, discharge capacity
   - **Calibration detail** (expandable): certificate numbers, timbre pressure, test fluid, standard, manometer, workshop, repair checkboxes

---

## Inspection records

### Creating an inspection

1. Navigate to **Inspecciones → Nueva inspección**
2. Fill in date, type (Periódica / Inicial / Post-reparación / Extraordinaria), inspector, result, observations, expiry date, certificate number
3. Click **Guardar**

### Tests

Same workflow for hydrostatic tests (Pruebas Hidrostáticas) and pneumatic tests (Pruebas Neumáticas).

### Thickness measurements (Medición de Espesores)

1. Navigate to **Inspecciones → Nueva medición de espesores**
2. Fill in equipment, inspector, date, certificate number
3. Enter readings in the shell grid (4 zones × 4 points) and head grid (2 zones × 6 points)
4. Minimum and average are computed automatically
5. Set result and observations

### Hardness measurements (Medición de Durezas)

Same workflow. Shell grid: 2×4, head grid: 2×4. Select hardness scale (HB/HRC/HRB/HV).

### Verification certificates (Actas de Verificación)

1. Navigate to **Inspecciones → Nueva acta de verificación**
2. Fill in framework (Habilitación / Inspección Periódica / etc.), inspector, result, references to other records
3. Click **Guardar**

---

## Generating PDF reports

From the vessel dashboard, use the **Reportes** section to generate any available report:

| Button | Report |
|--------|--------|
| Memoria de Cálculo | Design calculation report |
| Acta de Inspección | Inspection certificate |
| Acta Prueba H | Hydrostatic test certificate |
| Acta Prueba N | Pneumatic test certificate |
| Acta de Espesores | Thickness measurement certificate |
| Acta de Dureza | Hardness measurement certificate |
| Acta de Verificación | Verification certificate |
| Acta Calibración VSV | PSV calibration certificate |
| Acta Descarga VSV | PSV discharge capacity certificate |

Each report uses the most recent record of the relevant type. All reports include a professional signature block from the settings configured in Herramientas → Configuración.

### Legal declarations

Go to **Herramientas → Declaraciones** to generate company-level declarations:
- **OPDS** — selects all vessels of a company and assigns tariff codes
- **CIPBA** — computes honorarios per vessel and task

---

## Catalogs (Herramientas)

All catalogs are editable via the **Herramientas** menu.

| Catalog | Menu item | Pre-seeded |
|---------|-----------|-----------|
| ASTM materials | Catálogo de Materiales (read-only) | 17 ASTM designations |
| Fluids | Catálogo de Fluidos | 21 industrial fluids |
| Valve models | Catálogo de Válvulas | 33 models |
| Orifice data | Catálogo de Válvulas → Orificios | 70 entries |
| Bolts | Catálogo de Bulones | 38 bolts |
| Gaskets | Catálogo de Juntas | 23 gasket types |

To add or edit a catalog entry: navigate to the catalog, click **Nuevo** or **Editar**, fill in the form, click **Guardar**.

---

## Tips

- **Live calculation**: All component forms update results instantly as you type — you don't need to save to see if the required thickness is met.
- **PMAD in MPa**: Internally the application stores PMAD in bar (as entered) but converts to MPa for all ASME formulas (`P = PMAD × 0.1`).
- **Material lookup**: Select an ASTM material to see the allowable stress at the vessel's design temperature (interpolated automatically).
- **Multiple heads**: Enter `cantidad` (e.g., 2 for a vessel with two elliptic heads) — the weight calculation multiplies by this count.
- **Reports use the latest record**: Each PDF report uses the most recent record of its type. If you need to print an older record, edit it to be the latest or generate reports before adding new records.
