# Web Routes Reference

All routes are in `recipientes_presion/app/web/routes/`. The Flask app is created by `create_app()` in `app/web/__init__.py`.

---

## Modelos blueprint

**URL prefix:** `/`
**File:** `routes/modelos.py`

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/` | `index()` | List all vessels grouped by company |
| GET, POST | `/modelos/nuevo` | `nuevo()` | Create new vessel |
| GET, POST | `/modelos/<modelo_id>/editar` | `editar()` | Edit vessel metadata |
| POST | `/modelos/<modelo_id>/eliminar` | `eliminar()` | Delete vessel and all related records |
| GET | `/modelos/<modelo_id>` | `dashboard()` | Vessel dashboard — shows all component summaries, inspection history, and report links |

---

## Empresas blueprint

**URL prefix:** `/empresas`
**File:** `routes/empresas.py`

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/empresas/` | `lista()` | List all companies |
| GET, POST | `/empresas/nueva` | `nueva()` | Create new company |
| GET, POST | `/empresas/<empresa_id>/editar` | `editar()` | Edit company |
| POST | `/empresas/<empresa_id>/eliminar` | `eliminar()` | Delete company |

---

## Componentes blueprint

**URL prefix:** `/modelos/<modelo_id>/componentes`
**File:** `routes/componentes.py`

All component forms are single-record (one per vessel). GET renders the form; POST saves and recalculates.

The `/api/calc_*` endpoints are AJAX — they accept a JSON POST body and return a JSON response with computed values. The frontend JavaScript calls these on every field `change` event to provide live calculation previews.

### Envolvente (cylindrical shell)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/envolvente` | `form_envolvente()` | Edit shell |
| POST | `/api/calc_env` | `api_calc_env()` | Live calc → `{S, espesor_calc, desarrollo, capacidad, peso}` |

**JSON body for `/api/calc_env`:**
```json
{
  "diametro": 800,
  "longitud": 2000,
  "material": "SA-516-70",
  "eficiencia": 1.0,
  "espesor_nom": 10
}
```

### Cabeza Elíptica (2:1 elliptic head)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/cabeza-elipt` | `form_cabeza_elipt()` | Edit elliptic head |
| POST | `/api/calc_elipt` | `api_calc_elipt()` | Live calc → `{S, espesor_calc, desarrollo, capacidad, peso}` |

**JSON body:**
```json
{
  "diametro": 800,
  "pollera": 50,
  "material": "SA-516-70",
  "eficiencia": 1.0,
  "espesor_nom": 10
}
```

### Cabeza Cónica (conical head)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/cabeza-conic` | `form_cabeza_conic()` | Edit conical head |
| POST | `/api/calc_conic` | `api_calc_conic()` | Live calc → `{S, espesor_calc, desarrollo, capacidad, peso}` |

**JSON body:**
```json
{
  "diam_mayor": 800,
  "diam_menor": 400,
  "altura": 300,
  "material": "SA-516-70",
  "eficiencia": 1.0,
  "espesor_nom": 8
}
```

### Cabeza Torisférica (torispherical head)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/cabeza-toris` | `form_cabeza_toris()` | Edit torispherical head |
| POST | `/api/calc_toris` | `api_calc_toris()` | Live calc → `{S, espesor_calc, desarrollo, capacidad, peso}` |

**JSON body:**
```json
{
  "diametro": 800,
  "radio_corona": 800,
  "radio_torico": 48,
  "pollera": 50,
  "material": "SA-516-70",
  "eficiencia": 1.0,
  "espesor_nom": 10
}
```

### Cabeza Esférica (spherical/hemispherical head)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/cabeza-esfer` | `form_cabeza_esfer()` | Edit spherical head |
| POST | `/api/calc_esfer` | `api_calc_esfer()` | Live calc → `{S, espesor_calc, desarrollo, capacidad, peso}` |

**JSON body:**
```json
{
  "radio": 400,
  "material": "SA-516-70",
  "eficiencia": 1.0,
  "espesor_nom": 8
}
```

### Tapa Plana (flat plate)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/tapa` | `form_tapa()` | Edit flat plate |
| POST | `/api/calc_tapa` | `api_calc_tapa()` | Live calc → `{S, espesor_calc, peso}` |

**JSON body:**
```json
{
  "diametro": 800,
  "material": "SA-516-70",
  "eficiencia": 0.7,
  "espesor_nom": 25
}
```

### Placa Tubular (tubular plate)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/placa` | `form_placa()` | Edit tubular plate |
| POST | `/api/calc_placa` | `api_calc_placa()` | Live calc → `{S, espesor_calc, desarrollo, peso}` |

**JSON body:**
```json
{
  "D0": 820,
  "d": 800,
  "factor_k": 1.0,
  "material": "SA-516-70",
  "eficiencia": 1.0,
  "espesor_nom": 20
}
```

### Bridas (flanges)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/bridas` | `lista_bridas()` | List flanges for vessel |
| GET, POST | `/bridas/nueva` | `form_brida()` | Create flange |
| GET, POST | `/bridas/<brida_id>/editar` | `form_brida()` | Edit flange |
| POST | `/bridas/<brida_id>/eliminar` | `del_brida()` | Delete flange |

### Soldadura (weld inspection)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/soldadura` | `form_soldadura()` | Edit weld inspection record |

### Válvula de Seguridad (safety valve)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/valvula` | `form_valvula()` | Edit safety valve record (single per vessel, includes calibration detail) |

### PSV Sizing

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/sizing` | `form_sizing()` | PSV sizing calculator — 3 tabs (gas, steam, liquid) |
| POST | `/sizing` | `form_sizing()` | Run sizing calculation |
| POST | `/sizing/aplicar` | `aplicar_sizing()` | Copy sizing result to valve record |

---

## Inspeccion blueprint

**URL prefix:** `/modelos/<modelo_id>`
**File:** `routes/inspeccion.py`

### Inspecciones

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/inspecciones` | `lista_inspecciones()` | List inspection records |
| GET, POST | `/inspecciones/nueva` | `form_inspeccion()` | Create inspection |
| GET, POST | `/inspecciones/<item_id>/editar` | `form_inspeccion()` | Edit inspection |
| POST | `/inspecciones/<item_id>/eliminar` | `del_inspeccion()` | Delete inspection |

### Pruebas Hidrostáticas

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/pruebas-h` | `lista_pruebas_h()` | List hydrostatic tests |
| GET, POST | `/pruebas-h/nueva` | `form_prueba_h()` | Create test |
| GET, POST | `/pruebas-h/<item_id>/editar` | `form_prueba_h()` | Edit test |
| POST | `/pruebas-h/<item_id>/eliminar` | `del_prueba_h()` | Delete test |

### Pruebas Neumáticas

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/pruebas-n` | `lista_pruebas_n()` | List pneumatic tests |
| GET, POST | `/pruebas-n/nueva` | `form_prueba_n()` | Create test |
| GET, POST | `/pruebas-n/<item_id>/editar` | `form_prueba_n()` | Edit test |
| POST | `/pruebas-n/<item_id>/eliminar` | `del_prueba_n()` | Delete test |

### Mediciones de Espesor

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/med-esp` | `lista_med_esp()` | List thickness measurements |
| GET, POST | `/med-esp/nueva` | `form_med_esp()` | Create measurement |
| GET, POST | `/med-esp/<item_id>/editar` | `form_med_esp()` | Edit measurement |
| POST | `/med-esp/<item_id>/eliminar` | `del_med_esp()` | Delete measurement |

### Mediciones de Dureza

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/med-dur` | `lista_med_dur()` | List hardness measurements |
| GET, POST | `/med-dur/nueva` | `form_med_dur()` | Create measurement |
| GET, POST | `/med-dur/<item_id>/editar` | `form_med_dur()` | Edit measurement |
| POST | `/med-dur/<item_id>/eliminar` | `del_med_dur()` | Delete measurement |

### Actas de Verificación

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/actas-ver` | `lista_actas_ver()` | List verification certificates |
| GET, POST | `/actas-ver/nueva` | `form_acta_ver()` | Create certificate |
| GET, POST | `/actas-ver/<item_id>/editar` | `form_acta_ver()` | Edit certificate |
| POST | `/actas-ver/<item_id>/eliminar` | `del_acta_ver()` | Delete certificate |

---

## Reportes blueprint

**URL prefix:** `/modelos/<modelo_id>/reportes` (per-vessel) or `/reportes` (global)
**File:** `routes/reportes.py`

All report routes respond with a PDF file download.

| Method | URL | Function | Report |
|--------|-----|----------|--------|
| POST | `/reportes/memoria` | `memoria()` | Memoria de Cálculo |
| POST | `/reportes/inspeccion` | `inspeccion()` | Acta de Inspección |
| POST | `/reportes/prueba-h` | `prueba_h()` | Acta Prueba Hidrostática |
| POST | `/reportes/prueba-n` | `prueba_n()` | Acta Prueba Neumática |
| POST | `/reportes/espesores` | `espesores()` | Acta Medición de Espesores |
| POST | `/reportes/dureza` | `dureza()` | Acta Medición de Dureza |
| POST | `/reportes/verificacion` | `verificacion()` | Acta de Verificación |
| POST | `/reportes/calib-vsv` | `calib_vsv()` | Acta Calibración VSV |
| POST | `/reportes/descarga-vsv` | `descarga_vsv()` | Acta Descarga VSV |
| GET | `/reportes/declaraciones` | `declaraciones()` | Legal declarations selector |
| POST | `/reportes/declaraciones/opds` | `decl_opds()` | Declaración Jurada OPDS |
| POST | `/reportes/declaraciones/cipba` | `decl_cipba()` | Declaración Jurada CIPBA |

---

## Herramientas blueprint

**URL prefix:** `/herramientas`
**File:** `routes/herramientas.py`

### Configuration

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET, POST | `/config` | `config()` | Edit firm and professional settings |

### Material catalog (read-only)

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/materiales` | `materiales()` | View ASTM material allowable stresses |

### Fluid catalog

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/fluidos` | `fluidos()` | List fluids |
| GET, POST | `/fluidos/nuevo` | `fluidos_nuevo()` | Create fluid |
| GET, POST | `/fluidos/<item_id>/editar` | `fluidos_editar()` | Edit fluid |
| POST | `/fluidos/<item_id>/eliminar` | `fluidos_eliminar()` | Delete fluid |

### Valve model catalog

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/vsv-catalogo` | `vsv_catalogo()` | List valve models |
| GET, POST | `/vsv-catalogo/nueva` | `vsv_catalogo_nueva()` | Create valve model |
| GET, POST | `/vsv-catalogo/<item_id>/editar` | `vsv_catalogo_editar()` | Edit valve model |
| POST | `/vsv-catalogo/<item_id>/eliminar` | `vsv_catalogo_eliminar()` | Delete valve model |

### Orifice sizing data

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/vsv-orificos` | `vsv_orificos()` | List orifice entries |
| GET, POST | `/vsv-orificos/nuevo` | `vsv_orificos_nuevo()` | Create orifice entry |
| GET, POST | `/vsv-orificos/<item_id>/editar` | `vsv_orificos_editar()` | Edit orifice entry |
| POST | `/vsv-orificos/<item_id>/eliminar` | `vsv_orificos_eliminar()` | Delete orifice entry |

### Bolt catalog

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/bulones` | `bulones()` | List bolts |
| GET, POST | `/bulones/nuevo` | `bulones_nuevo()` | Create bolt |
| GET, POST | `/bulones/<item_id>/editar` | `bulones_editar()` | Edit bolt |
| POST | `/bulones/<item_id>/eliminar` | `bulones_eliminar()` | Delete bolt |

### Gasket catalog

| Method | URL | Function | Description |
|--------|-----|----------|-------------|
| GET | `/juntas` | `juntas()` | List gaskets |
| GET, POST | `/juntas/nueva` | `juntas_nueva()` | Create gasket |
| GET, POST | `/juntas/<item_id>/editar` | `juntas_editar()` | Edit gasket |
| POST | `/juntas/<item_id>/eliminar` | `juntas_eliminar()` | Delete gasket |
