# Recipientes a Presión — AuditorRecip SF

Software for auditing unfired pressure vessels (*Recipientes a Presión Sin Fuego*) in Argentina, producing ASME VIII design calculations, inspection records, hydrostatic/pneumatic test records, ultrasonic thickness and hardness measurements, PSV sizing, flange calculations, and PDF reports for OPDS and CIPBA regulatory submissions.

---

## Repository structure

```
/                              Root
├── recipientes_presion/       Python rewrite (PRIMARY — active development)
├── *.frm / *.cls / *.vbp      VB6 original source (reference only)
├── AuditorRecip_SF.mdb        Legacy Access database (migration source)
└── docs/                      Documentation
```

---

## Python rewrite — quick start

### Prerequisites

- Python 3.10+
- pip packages: `pip install -r recipientes_presion/requirements.txt`

### Desktop app (PySide6)

```bash
cd recipientes_presion
python3 main.py
```

### Web app (Flask)

```bash
cd recipientes_presion
python3 web_app.py
# Open http://localhost:5000
```

No build step is required. The SQLite database is created automatically at `data/recipientes.db` on first run.

---

## Feature overview

| Area | Features |
|------|----------|
| **Vessels** | Create, edit, and manage pressure vessel records with full design data |
| **ASME Calculations** | Shell (UG-27), elliptic heads (UG-32d), conical heads (UG-32g), torispherical heads (UG-32i), spherical heads (UG-32e), flat plates (UG-34), tubular plates |
| **Flanges** | ASME VIII Appendix 2 — Loose, Integral, Optional types; full bolt load, moment, and stress checks |
| **PSV Sizing** | API 520 — gas/vapour (critical flow), steam (Napier), liquid; next API 526 standard orifice lookup |
| **Inspections** | Periodic, initial, post-repair, and extraordinary inspection records |
| **Tests** | Hydrostatic and pneumatic test records |
| **Measurements** | Ultrasonic thickness (4×4 shell + 2×6 head grid) and hardness (2×4 shell + 2×4 head grid) |
| **Safety Valves** | Valve identification, operating pressures, discharge capacity, calibration detail, repair records |
| **Welds** | Longitudinal and circumferential weld inspection + stress relief records |
| **Reports (PDF)** | Memoria de Cálculo, Acta de Inspección, Acta Prueba H/N, Acta Espesores, Acta Dureza, Acta Verificación, Acta Descarga VSV, Acta Calibración VSV |
| **Legal Declarations** | Declaración Jurada OPDS and CIPBA (per company, with tariff codes and honorarios) |
| **Catalogs** | ASTM materials, fluid properties (21 fluids), valve models (33), orifice sizing data (70), bolts (38), gaskets (23) |

---

## Documentation

| Document | Description |
|----------|-------------|
| [Architecture](docs/architecture.md) | Project structure, patterns, blueprint organization |
| [Models](docs/models.md) | All dataclass models — fields, methods, ASME references |
| [Web Routes](docs/web_routes.md) | All Flask routes organized by blueprint |
| [Reports](docs/reports.md) | PDF report generators |
| [Calculations](docs/calculations.md) | ASME and API formulas used |
| [Database](docs/database.md) | SQLite schema and migration strategy |
| [User Guide](docs/user_guide.md) | Step-by-step usage guide |
| [Migration](docs/migration.md) | Migrating from the legacy Access database |

---

## VB6 original (reference only)

The legacy VB6 application lives in the repository root. It is **not actively developed** — it exists as reference for the Python rewrite.

- Entry point: `modMain.bas` (`Sub Main`)
- Database: Microsoft DAO 3.6 against `AuditorRecip_SF.mdb`
- Reports: Word Automation against `.doc` templates in `Reportes/`
- Build: open `GrupRP.vbg` in the VB6 IDE → File → Make
