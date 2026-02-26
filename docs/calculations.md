# Calculation Reference

All calculations use SI units internally: pressures in MPa, lengths in mm, areas in mm², masses in kg.

---

## Shell — ASME UG-27(c)(1)

Cylindrical shell under internal pressure.

```
tc = (P × R) / (S × E − 0.6 × P)
```

Where:
- `P` = design pressure (MPa) = PMAD × 0.1
- `R` = inner radius (mm) = D / 2
- `S` = allowable stress at design temperature (MPa)
- `E` = joint efficiency (0.1–1.0)
- `tc` = required minimum thickness (mm)

**Implementation:** `Envolvente.calcular_espesor(P, D, S, eta)`

---

## Elliptic Head — ASME UG-32(d)

2:1 semi-ellipsoidal head.

```
K  = (2 + (D / 2h)²) / 6
tc = (P × D × K) / (2 × S × E − 0.2 × P)
```

For a true 2:1 head, h = D/4, so K = 1.0 and the formula simplifies to:
```
tc = (P × D) / (2 × S × E − 0.2 × P)
```

**Implementation:** `CabezaElipt.calcular_espesor(P, D, S, eta, h=None)`

---

## Conical Head — ASME UG-32(f)

```
α  = atan((D₁ − D₂) / (2 × H))    [half-apex angle, radians]
tc = (P × D₁) / (2 × cos(α) × (S × E − 0.6 × P))
```

Where:
- `D₁` = large-end inner diameter (mm)
- `D₂` = small-end inner diameter (mm, 0 for full cone)
- `H` = cone height (mm)
- `α` = half-apex angle

**Implementation:** `CabezaConic.calcular_espesor(P, D, D2, H, S, eta)`

---

## Torispherical Head — ASME UG-32(i)

```
M  = (3 + √(L / r)) / 4
tc = (0.885 × P × L × M) / (S × E − 0.1 × P)
```

Where:
- `L` = crown radius (mm)
- `r` = knuckle radius (mm)
- `M` = stress intensification factor

For standard Klopper proportions: L = D, r = 0.06 × D.

**Implementation:** `CabezaToris.calcular_espesor(P, L, r, S, eta)`

---

## Spherical Head — ASME UG-32(e)

```
tc = (P × L) / (2 × S × E − 0.2 × P)
```

Where L = inner crown radius (mm) = inner radius R.

For a full hemisphere, the formula is the same as for a spherical shell.

**Implementation:** `CabezaEsfer.calcular_espesor(P, L, S, eta)`

---

## Flat Plate — ASME UG-34(c)

```
tc = d × √(C × P / (S × η))
```

Where:
- `d` = effective diameter (mm)
- `C` = factor from ASME UG-34 Table depending on attachment type (a–s)
- `η` = joint efficiency

Typical C values:
| Type | C | Description |
|------|---|-------------|
| a | 0.33 | Plate integral with shell |
| b | 0.33 | Plate screwed or bolted |
| c | 0.33 | Plate with full-face gasket |
| d | 0.20 | Cover plate with full penetration weld |

**Implementation:** `TapaPlana.calcular_espesor(P, d, S, eta, tipo_union)`

---

## Tubular Plate

```
tc = d × k × √(C × P / (S × e))
```

Where:
- `d` = effective diameter of tube bundle area (mm)
- `k` = application factor (depends on plate type)
- `C` = 0.33 (fixed)
- `e` = joint efficiency

**Implementation:** `PlacaTubular.calcular_espesor(P, d, k, S, eta)`

---

## Flange — ASME VIII Appendix 2

Full implementation in `brida.py`. All results written in-place to a `Brida` dataclass via `calcular_brida(br)`.

### Dimensionless hub factors (K = A/B)

```
T(K) = (K² × (1 + 8.55246 × log K) − 1) / (1.04720 + 1.9448 × K²) × (K − 1)
Z(K) = (K² + 1) / (K² − 1)
Y(K) = (1 / (K − 1)) × (0.66845 + 5.71690 × (K² × log K) / (K² − 1))
U(K) = (1 / (K − 1)) × (1.36136 × (K² − 1) × log K / K²) ...  [ASME formula]
```

### C36 polynomial (ASME App. 2 Table 2-7.1)

Used to determine hub factors `F`, `V` (for INTEGRAL and OPTIONAL flanges) and `FL`, `VL` (for LOOSE flanges).

### Bolt loads

```
Wm1 = 0.785 × G² × P + 2 × b × π × G × m × P      [operating]
Wm2 = π × b × G × yo                                 [gasket seating]
Am1 = Wm1 / Sbd
Am2 = Wm2 / Sba
Am  = max(Am1, Am2)
W   = (Am + Ab) / 2 × Sba                            [actual bolt load at assembly]
```

Where:
- `G` = mean gasket reaction diameter (mm)
- `b` = effective gasket seating width (mm)
- `bo` = basic gasket seating width (mm): if bo ≤ 6.3 mm → b = bo, else b = 2.53√bo
- `m` = gasket factor
- `yo` = minimum gasket seating stress (MPa)
- `Sbd` = bolt allowable stress at design temperature
- `Sba` = bolt allowable stress at assembly temperature
- `Ab` = actual total bolt root area (mm²)

### Moments

```
Mo1 = HD × hD + HT × hT + HG × hG    [operating moment]
Mo2 = W × hG                          [gasket seating moment]
mo  = max(Mo1, Mo2)                   [governing moment]
```

Lever arms `hD`, `hT`, `hG` depend on flange type (LOI: LOOSE, INTEGRAL, OPTIONAL).

### Flange thickness

**LOOSE:**
```
tc = √(Y × mo / (Sf × B))
```

**INTEGRAL / OPTIONAL:** Iterate `tc` by 0.001 mm until all stress checks pass:
```
SH = f × mo / (L × g1² × B)        ≤ 1.5 × Sf
SR = (1.33 × tc × e + 1) × mo / (L × tc² × B)   ≤ Sf
ST = |Y × mo / (tc² × B) − Z × SR|               ≤ Sf
```

### Final output per flange

For each flange, `calcular_brida` stores `tc`, `SH`, `SR`, `ST`, plus intermediate values `f`, `e`, `d`, `L`, `T`, `Y`, `Z`, `U`, `Wm1`, `Wm2`, `Mo1`, `Mo2`.

---

## PSV Sizing — API 520

### Gas / vapour (critical flow)

```
C_SI = 0.03948 × √[k × (2/(k+1))^((k+1)/(k−1))]
A    = W / (C_SI × Kd × Kb × P₁) × √(T × Z / M)
```

Where:
- `W` = mass flow rate (kg/h)
- `k` = Cp/Cv ratio
- `M` = molar mass (kg/kmol)
- `T` = absolute inlet temperature (K)
- `Z` = compressibility factor
- `Kd` = effective discharge coefficient (typically 0.975 for gas)
- `Kb` = back-pressure correction factor (1.0 for critical flow)
- `P₁` = absolute relieving pressure (MPa abs) = P_set × (1 + accum/100) × 0.1 + 0.101325

**Implementation:** `size_gas(W, k, M, T_C, Z, Kd, P_set_bar, P_back_bar, accum_pct)`

### Steam (Napier approximation)

```
A = 190.7 × W / (Kd × Ksh × P₁_kPa)
```

Where:
- `P₁_kPa` = absolute relieving pressure in kPa
- `Ksh` = superheat correction factor (computed automatically from inlet temperature and set pressure using ASME steam tables approximation)

**Implementation:** `size_steam(W, Kd, P_set_bar, T_C, accum_pct)`

### Liquid

```
A = 11.78 × Q / (Kd × Kw × Kv × √(ΔP / G))
```

Where:
- `Q` = volumetric flow rate (L/min)
- `G` = specific gravity (vs water at 15°C)
- `ΔP` = differential pressure (bar) = P₁ − P_back
- `Kw` = back-pressure correction (1.0 for spring-loaded conventional)
- `Kv` = viscosity correction (1.0 unless highly viscous)

**Implementation:** `size_liquid(Q_lmin, G, Kd, P_set_bar, P_back_bar, accum_pct, Kw, Kv)`

### API 526 standard orifices

`next_api526(area_mm2)` returns the next standard orifice letter and area ≥ the required area:

| Letter | Area (mm²) | Letter | Area (mm²) |
|--------|-----------|--------|-----------|
| D | 71 | J | 1451 |
| E | 126 | K | 2323 |
| F | 198 | L | 2839 |
| G | 324 | M | 4116 |
| H | 506 | N | 7126 |
| — | — | P | 10323 |
| — | — | Q | 16774 |
| — | — | R | 23226 |
| — | — | T | 29032 |

---

## Geometric calculations

### Shell

```
desarrollo  = π × (D + t) × L          [outer surface area, m²]
capacidad   = π/4 × D² × L / 1e9       [inner volume, m³]
peso        = (π/4 × ((D + 2t)² − D²) × L × ρ) / 1e6   [kg]
```

### Elliptic head

```
desarrollo  ≈ π/4 × D² × (1 + 2k²) / (3k²) × (head factor)   [approximate, m²]
capacidad   = π/24 × D³ / 1e9                                  [m³, 2:1 head]
```

### Conical head (truncated)

```
slant = √(H² + ((D₁ − D₂) / 2)²)
desarrollo  = π/4 × (D₁ + D₂) × slant_outer   [lateral surface, m²]
capacidad   = π × H / 12 × (D₁² + D₁D₂ + D₂²) / 1e9   [m³]
```

### Tubular plate

```
desarrollo  = π/4 × D₀²    [plate area, m²]
peso        = desarrollo × t_nom × ρ × cantidad / 1e3   [kg]
```
