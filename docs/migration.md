# Access Database Migration

The script `recipientes_presion/migrate_access.py` migrates data from the legacy `AuditorRecip_SF.mdb` (Microsoft Access) into the SQLite database.

---

## Prerequisites

The script requires `mdbtools` binaries. Install them without sudo:

```bash
cd "/home/pable/hugo/Recipientes a Presion"

# Download .deb packages (already present in repo root)
apt-get download mdbtools libmdb3
# OR use the existing packages:
# mdbtools_1.0.0+dfsg-1_amd64.deb
# libmdb3_1.0.0+dfsg-1_amd64.deb

# Extract to /tmp (no sudo needed)
dpkg -x mdbtools_*.deb /tmp/mdbtools_extracted
dpkg -x libmdb3_*.deb /tmp/libmdb3_extracted
```

The migration script expects:
- `mdb-export` at `/tmp/mdbtools_extracted/usr/bin/mdb-export`
- `libmdb3.so` at `/tmp/libmdb3_extracted/usr/lib/...`

---

## Running the migration

```bash
cd recipientes_presion
echo "y" | python3 migrate_access.py
```

The `echo "y"` confirms overwriting the existing SQLite database. The script migrates into `data/recipientes.db`.

**The Access database must be at** `../AuditorRecip_SF.mdb` relative to the script (i.e., in the repo root).

---

## Migration steps

| Step | Access table(s) | SQLite table(s) | Notes |
|------|-----------------|-----------------|-------|
| 1 | `Empresas` | `empresas` | Direct field mapping |
| 2–3 | `Modelos` + `Aparatos` | `modelos` | Merges two Access tables; maps composite text keys `(Usuario, Modelo)` to SQLite integer PKs |
| 4 | `Envolvente`, `Eliptico`, `Conos`, `Torisferico`, `Esferico`, `Tapas`, `Placas` | Component tables | One row per vessel per component type |
| 5 | `Inspec` | `inspecciones` | Multi-record; maps composite keys to integer FK |
| 6 | `PruebaH` | `pruebas_h` | Multi-record |
| 7 | `PruebaN` | `pruebas_n` | Multi-record |
| 8 | `ValSeg` | `valvulas_seg` | Single per vessel |
| 9 | `ActasVer` | `actas_verificacion` | 277 records migrated |
| 10 | `ValSegMod`, `ValSegNor` | `vsv_catalogo`, `vsv_orificos` | Valve model + orifice catalog |

---

## Access tables NOT migrated

These Access tables are intentionally excluded:

| Access table | Reason |
|-------------|--------|
| `Bridas`, `Bridas1` | Superseded by new `bridas` table with full Appendix 2 engine |
| `BulonesMET`, `BulonesUNC`, `MatBulon`, `Juntas` | Replaced by pre-seeded `bulones_catalogo` / `juntas_catalogo` |
| `Calderas` | Boilers — out of scope |
| `Honorarios`, `TablaHonor`, `Aranceles` | Billing/fees — out of scope |
| `RadSol` | 2 rows, superseded by `soldaduras_insp` |
| `*Imp`, `PrintActas` | VB6 print-staging tables — replaced by PDF reports |
| `ASTM`, `IRAM` | Replaced by `materiales_astm` (pre-seeded from standard references) |
| `Fluidos` | Replaced by new `fluidos` table with standardized properties |

---

## Key mapping

The Access database uses composite text keys — `(Usuario, Modelo)` for vessels and `(Usuario, Modelo, IDInterno)` for inspection/test records. The migration script:

1. Reads all vessel records, assigns sequential integer IDs
2. Builds a `(Usuario, Modelo) → model_id` lookup table
3. Uses this lookup when migrating all related records

---

## After migration

After running the migration:
1. Start the web or desktop app — all migrated vessels appear in the vessel list
2. Review vessel records and update any fields that did not exist in the Access schema (e.g., `nro_serie`, `nro_inscripcion`, `empresa_id`)
3. Re-run component calculations via **Guardar y Calcular** on each component form to populate the new computed fields (desarrollo, capacidad, peso)
4. The valve catalog (`vsv_catalogo`, `vsv_orificos`) is populated from migration step 10 — verify the data via Herramientas → Catálogo de Válvulas
