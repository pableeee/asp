# Architecture

## Directory structure

```
recipientes_presion/
├── main.py                  Entry point — PySide6 desktop app
├── web_app.py               Entry point — Flask web app
├── requirements.txt         Python dependencies
├── migrate_access.py        One-time migration from Access .mdb
├── data/
│   └── recipientes.db       SQLite database (created automatically)
└── app/
    ├── database.py          Schema definition, init_db(), migrations
    ├── models/              Dataclass models + SQL (no ORM)
    ├── views/               PySide6 QDialog / QMainWindow forms
    ├── reports/             HTML → PDF report generators
    └── web/
        ├── __init__.py      Flask app factory (create_app)
        ├── static/          CSS, JS, images
        ├── routes/          Flask blueprints
        └── templates/       Jinja2 HTML templates
```

---

## Entry points

### Desktop — `main.py`

```python
init_db()               # create/migrate schema
app = QApplication()
window = MainWindow()   # app/views/main_window.py
window.show()
app.exec()
```

### Web — `web_app.py`

```python
app = create_app()      # app/web/__init__.py
app.run(debug=True, port=5000)
```

`create_app()` calls `init_db()` and registers all Flask blueprints.

---

## Pattern — models

Each model is a `@dataclass` with direct SQL access via `get_connection()` from `database.py`. There is no ORM.

**Single-record models** (one per vessel): `obtener_*(modelo_id)` returns an existing record or a blank instance if none exists. Examples: `Envolvente`, `CabezaElipt`, `ValvulaSeg`, `SoldaduraInsp`.

**Multi-record models** (many per vessel): `listar_*(modelo_id)` returns a list; `obtener_*(id)` fetches one by primary key. Examples: `Inspeccion`, `PruebaH`, `MedicionEsp`, `Brida`.

**Catalog models** (no per-vessel FK): Shared reference data. Examples: `Fluido`, `VsvCatalogo`, `BulonCatalogo`, `JuntaCatalogo`.

Every model has:
- `save()` — INSERT OR REPLACE if id exists, else INSERT
- `delete()` — DELETE by primary key (multi-record models only)

---

## Pattern — ASME calculations

Component models expose `@staticmethod` methods for each ASME formula:

```python
Envolvente.calcular_espesor(P, D, S, eta)    # → tc (mm)
Envolvente.calcular_desarrollo(D, L, t)      # → m²
Envolvente.calcular_capacidad(D, L)          # → m³
Envolvente.calcular_peso(D, L, t, densidad)  # → kg
```

The web layer calls these via AJAX endpoints (`/api/calc_*`) that return JSON; JavaScript updates result fields instantly without a page reload.

---

## Pattern — reports

Each report module has one public function:

```python
imprimir_*(modelo_id, parent=None) → None  # desktop: PDF via QPrinter
```

In the web interface, report routes call the same underlying HTML-building functions and serve the PDF as a download.

Sequence:
1. Fetch all required records from SQLite
2. Build an HTML string
3. Render via `QTextDocument` → `QPrinter` (desktop) or WeasyPrint (web)
4. Prompt user for save path or send as download

---

## Pattern — database migrations

`init_db()` in `database.py` runs `CREATE TABLE IF NOT EXISTS` for all tables, then calls `_add_column(conn, table, col, type)` for every column added after the initial release. `_add_column` silently ignores `OperationalError: duplicate column name`, making it safe to re-run on any database version.

---

## Flask blueprint organization

| Blueprint | URL prefix | Responsibility |
|-----------|-----------|----------------|
| `modelos` | `/` | Vessel list, create, edit, dashboard |
| `empresas` | `/empresas` | Company CRUD |
| `componentes` | `/modelos/<id>/componentes` | ASME component forms + AJAX calc endpoints |
| `inspeccion` | `/modelos/<id>` | Inspections, tests, measurements, verification certificates |
| `reportes` | `/modelos/<id>/reportes` | PDF report generation |
| `herramientas` | `/herramientas` | Settings, catalogs (materials, fluids, VSV, bolts, gaskets) |

---

## Desktop vs. web

Both interfaces share the same models and database. The desktop (PySide6) uses `QDialog` forms and generates PDFs via `QPrinter`. The web interface (Flask + Jinja2 + Bootstrap 5) uses browser forms, AJAX for live calculations, and WeasyPrint for PDFs.

The desktop UI is the original implementation; the web UI was added later and covers the same functionality with live calculation previews on all component forms.
