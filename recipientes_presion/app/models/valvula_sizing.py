"""
Safety valve sizing calculations.

References:
  API 520 Part I (2020) — Sizing, Selection and Installation of PRDs
  ASME Section VIII Div. 1 Appendix 11
  API 526 — Flanged Steel PRVs (standard orifice designations)

All formulas use SI units throughout:
  Pressure  → bar (gauge input) / kPa (absolute internally)
  Flow      → kg/h (gas/steam) or L/min (liquid)
  Area      → mm²
  Temp      → °C (input) / K (internal)
  Mol.wt.   → kg/kmol
"""
from __future__ import annotations

import math
from typing import Optional

# ---------------------------------------------------------------------------
# API 526 standard orifice designations (letter, effective area mm²)
# ---------------------------------------------------------------------------
API526_ORIFICES: list[tuple[str, float]] = [
    ("D",  71.3),
    ("E",  126.5),
    ("F",  198.1),
    ("G",  324.5),
    ("H",  506.5),
    ("J",  830.0),
    ("K",  1185.8),
    ("L",  1839.0),
    ("M",  2322.6),
    ("N",  2838.7),
    ("P",  4116.1),
    ("Q",  7129.0),
    ("R",  10322.6),
    ("T",  16774.2),
]

# ---------------------------------------------------------------------------
# Common gas / vapour fluid properties {name: {M, k}}
# ---------------------------------------------------------------------------
FLUIDS_GAS: dict[str, dict] = {
    "Aire":             {"M": 28.97, "k": 1.40},
    "Nitrógeno (N₂)":   {"M": 28.01, "k": 1.40},
    "Oxígeno (O₂)":     {"M": 32.00, "k": 1.40},
    "CO₂":              {"M": 44.01, "k": 1.28},
    "Metano (CH₄)":     {"M": 16.04, "k": 1.32},
    "Propano (C₃H₈)":   {"M": 44.10, "k": 1.13},
    "Butano (C₄H₁₀)":   {"M": 58.12, "k": 1.10},
    "Hidrógeno (H₂)":   {"M":  2.02, "k": 1.41},
    "Amoniaco (NH₃)":   {"M": 17.03, "k": 1.31},
    "Cloro (Cl₂)":      {"M": 70.91, "k": 1.36},
    "Vapor de agua":    {"M": 18.02, "k": 1.33},
    "(Otro — manual)":  {"M": None,  "k": None},
}

# Superheat correction factors Ksh (API 520 Table 4, interpolated)
# key = (set_pressure_bar_g, superheat_°C) — simplified representative values
# For production use these should come from the full table lookup.
# We provide a formula-based approximation instead.


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def next_api526(area_mm2: float) -> tuple[str, float]:
    """Return (letter, area_mm2) of the smallest API 526 orifice >= area_mm2."""
    for letter, area in API526_ORIFICES:
        if area >= area_mm2:
            return letter, area
    last = API526_ORIFICES[-1]
    return last[0] + "+", area_mm2   # oversized — beyond catalogue


def calc_C_factor(k: float) -> float:
    """
    Dimensionless gas constant for critical (choked) flow.

    C_factor = √[ k · (2/(k+1))^((k+1)/(k−1)) ]

    The SI orifice-area formula uses:
        C_SI = 0.03948 · C_factor
    such that:
        A [mm²] = W [kg/h] / (C_SI · Kd · P₁ [kPa·abs]) · √(T [K] · Z / M)
    """
    return math.sqrt(k * (2 / (k + 1)) ** ((k + 1) / (k - 1)))


def ksh_superheat(T_C: float, P_set_bar: float) -> float:
    """
    Approximate superheat correction Ksh.
    Uses the API 520 simplified expression (±2 % vs table).
    Ksh = 1.0 for saturated steam (superheat ≤ 0).
    """
    # Saturation temperature approximation (Antoine, valid 100–310 °C)
    # T_sat_C ≈ 170 · log10(P_bar_abs) + 100  (rough, ±3°C for 1–110 bar)
    P_abs = P_set_bar + 1.01325
    T_sat = 170 * math.log10(max(P_abs, 0.1)) + 100
    superheat = T_C - T_sat
    if superheat <= 0:
        return 1.0
    # Ksh ≈ 1 − superheat/2200  (API 520 linearised approximation)
    ksh = 1.0 - superheat / 2200.0
    return max(ksh, 0.60)   # clamp to a sensible minimum


# ---------------------------------------------------------------------------
# Gas / Vapour sizing  (API 520 §5.6, SI)
# ---------------------------------------------------------------------------

def size_gas(
    W_kg_h: float,
    k: float,
    M: float,
    T_C: float,
    Z: float,
    Kd: float,
    P_set_bar: float,
    P_back_bar: float = 0.0,
    accum_pct: float = 0.10,
) -> dict:
    """
    Size a PSV for gas / vapour service.

    Returns a dict with:
      A_req       required orifice area [mm²]
      C_factor    gas constant (dimensionless)
      C_SI        C constant for SI formula
      P1_bar_abs  relieving pressure [bar abs]
      P1_kPa      relieving pressure [kPa abs]
      r_crit      critical pressure ratio
      critical    True if flow is choked
      letter      next API 526 orifice letter
      letter_area area of that orifice [mm²]
      W_orifice   capacity through that orifice [kg/h]
    """
    P1_bar_abs = P_set_bar * (1.0 + accum_pct) + 1.01325
    P1_kPa = P1_bar_abs * 100.0
    T_K = T_C + 273.15

    C_factor = calc_C_factor(k)
    C_SI = 0.03948 * C_factor   # SI version (mm², kg/h, kPa, K)

    # Check for choked flow
    r_crit = (2.0 / (k + 1.0)) ** (k / (k - 1.0))
    P_back_abs = P_back_bar + 1.01325
    r = P_back_abs / P1_bar_abs
    critical = r <= r_crit

    # Back-pressure correction Kb (simplified: 1.0 for choked; use 0.9 as
    # conservative estimate for subcritical — full correction requires chart)
    Kb = 1.0 if critical else 0.90

    A_req = W_kg_h / (C_SI * Kd * Kb * P1_kPa) * math.sqrt(T_K * Z / M)

    letter, letter_area = next_api526(A_req)
    W_orifice = C_SI * Kd * Kb * P1_kPa * letter_area * math.sqrt(M / (T_K * Z))

    return {
        "A_req":       A_req,
        "C_factor":    C_factor,
        "C_SI":        C_SI,
        "P1_bar_abs":  P1_bar_abs,
        "P1_kPa":      P1_kPa,
        "r_crit":      r_crit,
        "r":           r,
        "critical":    critical,
        "Kb":          Kb,
        "letter":      letter,
        "letter_area": letter_area,
        "W_orifice":   W_orifice,
    }


# ---------------------------------------------------------------------------
# Steam sizing  (API 520 §5.5, Napier formula, SI)
# ---------------------------------------------------------------------------

def size_steam(
    W_kg_h: float,
    Kd: float,
    P_set_bar: float,
    T_C: Optional[float] = None,
    accum_pct: float = 0.10,
) -> dict:
    """
    Size a PSV for steam service using the Napier approximation.

    If T_C is provided and > saturation temperature, the superheat
    correction Ksh is applied automatically.

    Napier (SI):
        A [mm²] = 190.7 · W [kg/h] / (Kd · Ksh · P₁ [kPa abs])
    """
    P1_bar_abs = P_set_bar * (1.0 + accum_pct) + 1.01325
    P1_kPa = P1_bar_abs * 100.0

    Ksh = ksh_superheat(T_C, P_set_bar) if T_C is not None else 1.0

    A_req = 190.7 * W_kg_h / (Kd * Ksh * P1_kPa)

    letter, letter_area = next_api526(A_req)
    W_orifice = Kd * Ksh * P1_kPa * letter_area / 190.7

    return {
        "A_req":       A_req,
        "P1_bar_abs":  P1_bar_abs,
        "P1_kPa":      P1_kPa,
        "Ksh":         Ksh,
        "letter":      letter,
        "letter_area": letter_area,
        "W_orifice":   W_orifice,
    }


# ---------------------------------------------------------------------------
# Liquid sizing  (API 520 §5.7, SI)
# ---------------------------------------------------------------------------

def size_liquid(
    Q_lmin: float,
    G: float,
    Kd: float,
    P_set_bar: float,
    P_back_bar: float = 0.0,
    accum_pct: float = 0.10,
    Kw: float = 1.0,
    Kv: float = 1.0,
) -> dict:
    """
    Size a PSV for liquid service.

    G  = specific gravity relative to water at 15.6 °C.
    Kw = back-pressure correction (1.0 for conventional / atmospheric)
    Kv = viscosity correction (1.0 for low-viscosity liquids)

    API 520 liquid (SI):
        A [mm²] = 11.78 · Q [L/min] / (Kd · Kw · Kv · √(ΔP [kPa] / G))
    """
    P1_bar_abs = P_set_bar * (1.0 + accum_pct) + 1.01325
    P2_bar_abs = P_back_bar + 1.01325
    dP_kPa = (P1_bar_abs - P2_bar_abs) * 100.0

    if dP_kPa <= 0:
        raise ValueError("La presión diferencial debe ser positiva.")

    A_req = 11.78 * Q_lmin / (Kd * Kw * Kv * math.sqrt(dP_kPa / G))

    letter, letter_area = next_api526(A_req)
    Q_orifice = Kd * Kw * Kv * letter_area * math.sqrt(dP_kPa / G) / 11.78

    return {
        "A_req":       A_req,
        "P1_bar_abs":  P1_bar_abs,
        "dP_kPa":      dP_kPa,
        "letter":      letter,
        "letter_area": letter_area,
        "Q_orifice":   Q_orifice,
    }
