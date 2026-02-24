"""
ASME VIII División 1 — Apéndice 2: Cálculo de Bridas

Implementa el motor de cálculo de bridas de presión según ASME VIII App. 2,
traducido fielmente desde clsBrida.cls (VB6).

Unidades internas: mm, MPa (N/mm²), N, N·mm.

Tipos soportados:
  LOOSE   — Sketches 1, 1a, 2, 2a, 3, 3a, 4, 4a, Rev-Loos
  INTEGRAL— Sketches 5, 6, 6a, 6b, 7, Rev-Int
  OPTIONAL— Sketches 8, 8a, 9, 9a, 10, 10a, 11
"""
from __future__ import annotations

import math
from dataclasses import dataclass, field
from datetime import date
from typing import Optional

from app.database import get_connection

PI = math.pi


# ── Dimensionless factor functions (ASME App. 2) ─────────────────────────────

def _T(K: float) -> float:
    return (K**2 * (1 + 8.55246 * math.log10(K)) - 1) / ((1.0472 + 1.9448 * K**2) * (K - 1))


def _Y(K: float) -> float:
    return 1 / (K - 1) * (0.66845 + 5.7169 * K**2 * math.log10(K) / (K**2 - 1))


def _Z(K: float) -> float:
    return (K**2 + 1) / (K**2 - 1)


def _U(K: float) -> float:
    return (K**2 * (1 + 8.55246 * math.log10(K)) - 1) / (1.36136 * (K**2 - 1) * (K - 1))


# ── Sketch → LOI mapping ─────────────────────────────────────────────────────

SKETCHES_LOOSE    = ("1", "1a", "2", "2a", "3", "3a", "4", "4a", "Rev-Loos")
SKETCHES_INTEGRAL = ("5", "6", "6a", "6b", "7", "Rev-Int")
SKETCHES_OPTIONAL = ("8", "8a", "9", "9a", "10", "10a", "11")

ALL_SKETCHES = SKETCHES_LOOSE + SKETCHES_INTEGRAL + SKETCHES_OPTIONAL


def sketch_to_loi(sketch: str) -> str:
    if sketch in SKETCHES_LOOSE:
        return "LOOSE"
    if sketch in SKETCHES_INTEGRAL:
        return "INTEGRAL"
    if sketch in SKETCHES_OPTIONAL:
        return "OPTIONAL"
    return "LOOSE"


# ── C36 polynomial (ASME App. 2, Table 2-7.1) ────────────────────────────────

def _c36_poly(
    go: float, g1: float, h: float, ho: float
) -> tuple[float, float, float, float, float, float]:
    """
    Compute C36 (FL precursor) and auxiliary E4, E6, C18, C21, C24.

    Returns (C36, E4, E6, C18, C21, C24).
    Translated verbatim from VB6 clsBrida.cls :: C36().
    """
    A = (g1 / go) - 1
    C = 43.68 * (h / ho) ** 4

    C1  = 1/3  + A/12
    C2  = 5/42 + 17*A/336
    C3  = 1/210 + A/360
    C4  = 11/360 + 59*A/5040 + (1 + 3*A) / C
    C5  = 1/90 + 5*A/1008 - (1 + A)**3 / C
    C6  = 1/120 + 17*A/5040 + 1/C
    C7  = 215/2772 + 51*A/1232 + (60/7 + 225*A/14 + 75*A**2/7 + 5*A**3/2) / C
    C8  = 31/6930 + 128*A/45045 + (6/7 + 15*A/7 + 12*A**2/7 + 5*A**3/11) / C
    C9  = 533/30240 + 653*A/73920 + (1/2 + 33*A/14 + 39*A**2/28 + 25*A**3/84) / C
    C10 = 29/3780 + 3*A/704 - (1/2 + 33*A/14 + 81*A**2/28 + 13*A**3/12) / C
    C11 = 31/6048 + 1763*A/665280 + (1/2 + 6*A/7 + 15*A**2/28 + 5*A**3/42) / C
    C12 = 1/2925 + 71*A/300300 + (8/35 + 18*A/35 + 156*A**2/385 + 6*A**3/55) / C
    C13 = 761/831600 + 937*A/1663200 + (1/35 + 6*A/35 + 11*A**2/70 + 3*A**3/70) / C
    C14 = 197/415800 + 103*A/332640 - (1/35 + 6*A/35 + 17*A**2/70 + A**3/10) / C
    C15 = 233/831600 + 97*A/554400 + (1/35 + 3*A/35 + A**2/14 + 2*A**3/105) / C

    C16 = (C1*C7*C12 + C2*C8*C3 + C3*C8*C2
           - (C3**2*C7 + C8**2*C1 + C2**2*C12))

    C17 = (C4*C7*C12 + C2*C8*C13 + C3*C8*C9
           - (C13*C7*C3 + C8**2*C4 + C12*C2*C9)) / C16
    C18 = (C5*C7*C12 + C2*C8*C14 + C3*C8*C10
           - (C14*C7*C3 + C8**2*C5 + C12*C2*C10)) / C16
    C19 = (C6*C7*C12 + C2*C8*C15 + C3*C8*C11
           - (C15*C7*C3 + C8**2*C6 + C12*C2*C11)) / C16
    C20 = (C1*C9*C12 + C4*C8*C3 + C3*C13*C2
           - (C3**2*C9 + C13*C8*C1 + C12*C4*C2)) / C16
    C21 = (C1*C10*C12 + C5*C8*C3 + C3*C14*C2
           - (C3**2*C10 + C14*C8*C1 + C12*C5*C2)) / C16
    C22 = (C1*C11*C12 + C6*C8*C3 + C3*C15*C2
           - (C3**2*C11 + C15*C8*C1 + C12*C6*C2)) / C16
    C23 = (C1*C7*C13 + C2*C9*C3 + C4*C8*C2
           - (C3*C7*C4 + C8*C9*C1 + C2**2*C13)) / C16
    C24 = (C1*C7*C14 + C2*C10*C3 + C5*C8*C2
           - (C3*C7*C5 + C8*C10*C1 + C2**2*C14)) / C16
    C25 = (C1*C7*C15 + C2*C11*C3 + C6*C8*C2
           - (C3*C7*C6 + C8*C11*C1 + C2**2*C15)) / C16

    C26 = -(C/4) ** (1/4)
    C27 = C20 - C17 - 5/12 + C17*C26
    C28 = C22 - C19 - 1/12 + C19*C26
    C29 = -(C/4) ** (1/2)
    C30 = -(C/4) ** (3/4)
    C31 = 3*A/2 - C17*C30
    C32 = 1/2 - C19*C30
    C33 = 0.5*C26*C32 + C28*C31*C29 - (0.5*C30*C28 + C32*C27*C29)
    C34 = 1/12 + C18 - C21 - C18*C26
    C35 = -C18 * (C/4) ** (3/4)

    c36 = (C28*C35*C29 - C32*C34*C29) / C33
    C37 = (0.5*C26*C35 + C34*C31*C29 - (0.5*C30*C34 + C35*C27*C29)) / C33

    E1 = C17*c36 + C18 + C19*C37
    E2 = C20*c36 + C21 + C22*C37
    E3 = C23*c36 + C24 + C25*C37
    E4 = 1/4 + C37/12 + c36/4 - E3/5 - 3*E2/2 - E1
    E5 = E1*(1/2 + A/6) + E2*(1/4 + 11*A/84) + E3*(1/70 + A/105)
    E6 = E5 - c36*(7/120 + A/36 + 3*A/C) - 1/40 - A/72 - C37*(1/60 + A/120 + 1/C)

    return c36, E4, E6, C18, C21, C24


# ── f, e, d, L factors ────────────────────────────────────────────────────────

def _f_factor(
    loi: str, go: float, g1: float, h: float, ho: float
) -> tuple[float, float, float]:
    """Return (f, FL, VL).  loi must be 'INTEGRAL' or 'OPTIONAL'."""
    if loi == "INTEGRAL":
        if go == g1:
            return 1.0, 0.90892, 0.550103
        A = (g1 / go) - 1
        C = 43.68 * (h / ho) ** 4
        c36, E4, E6, C18, C21, C24 = _c36_poly(go, g1, h, ho)
        f  = c36 / (1 + A)
        FL = -E6 / ((C / 2.73) ** (1/4) * (1 + A)**3 / C)
        VL =  E4 / ((2.73 / C) ** (1/4) * (1 + A)**3)
        return f, FL, VL
    else:  # OPTIONAL
        A = (g1 / go) - 1
        C = 43.68 * (h / ho) ** 4
        _c36, _E4, _E6, C18, C21, C24 = _c36_poly(go, g1, h, ho)
        f  = 1.0
        FL = -((C18*(0.5 + A/6) + C21*(0.25 + 11*A/84) + C24*(1/70 + A/105)
                - (0.025 + A/72)) / ((C / 2.73)**(1/4) * (1 + A)**3 / C))
        VL = (0.25 - C24/5 - 3*C21/2 - C18) / ((2.73/C)**(1/4) * (1 + A)**3)
        return f, FL, VL


def _e(FL: float, ho: float) -> float:
    return FL / ho


def _d(U: float, VL: float, ho: float, go: float) -> float:
    return U / VL * ho * go**2


def _L(tc: float, e: float, T: float, d: float) -> float:
    return (tc * e + 1) / T + tc**3 / d


# ── Gasket effective width (ASME App. 2, Fig. 2-4) ───────────────────────────
# Input/output in mm (threshold 6.3 mm = 0.25 in)

def effective_seating_width(bo_mm: float) -> float:
    """b = bo if bo ≤ 6.3 mm, else b = 2.53√bo (ASME App.2)."""
    if bo_mm <= 6.3:
        return bo_mm
    return 2.53 * math.sqrt(bo_mm)


# ── Bolt load / area calculations ────────────────────────────────────────────

def calc_Wm1(G: float, P: float, b: float, m: float) -> float:
    """Minimum bolt load — operating condition (N)."""
    return PI/4 * G**2 * P + 2*b * PI * G * m * P


def calc_Wm2(G: float, b: float, yo: float) -> float:
    """Minimum bolt load — gasket seating (N)."""
    return PI * b * G * yo


# ── Moment calculations ───────────────────────────────────────────────────────

def calc_Mo1(
    loi: str, tipo_brida: str,
    W: float, P: float,
    G: float, B: float, C: float,
    go: float, g1: float, A: float,
) -> tuple[float, float, float, float, float, float, float]:
    """
    Returns (Mo1, HDo, HTo, HGo, hD, hT, hG).
    loi: 'LOOSE', 'INTEGRAL', 'OPTIONAL'
    tipo_brida: suffix 'NORMAL' or 'REVERSA' (appended to loi by caller)
    """
    R = (C - B) / 2 - g1
    tipo = f"{loi} {tipo_brida}"

    if tipo in ("LOOSE NORMAL",):
        hD  = (C - B) / 2
        hG  = (C - G) / 2
        hT  = (hD + hG) / 2
        HDo = PI/4 * B**2 * P
        HTo = PI/4 * (G**2 - B**2) * P
    elif tipo in ("INTEGRAL NORMAL", "OPTIONAL NORMAL"):
        hD  = R + 0.5 * g1
        hG  = (C - G) / 2
        hT  = (R + g1 + hG) / 2
        HDo = PI/4 * B**2 * P
        HTo = PI/4 * (G**2 - B**2) * P
    elif tipo == "LOOSE REVERSA":
        hD  = (C - (A - 2*go)) / 2
        hG  = (C - G) / 2
        hT  = (C - (A - 2*go + G) / 2) / 2
        HDo = PI/4 * (A - 2*go)**2 * P
        HTo = PI/4 * (G**2 - (A - 2*go)**2) * P
    else:  # LAP or unrecognised → treat as LOOSE NORMAL
        hD  = (C - B) / 2
        hG  = (C - G) / 2
        hT  = (hD + hG) / 2
        HDo = PI/4 * B**2 * P
        HTo = PI/4 * (G**2 - B**2) * P

    HGo  = W - PI/4 * G**2 * P
    Mo1  = HDo*hD + HGo*hG + HTo*hT
    return Mo1, HDo, HTo, HGo, hD, hT, hG


def calc_Mo2(W: float, C: float, G: float) -> float:
    """Moment for gasket seating — all flanges (N·mm)."""
    return W * (C - G) / 2


# ── Flange stresses ────────────────────────────────────────────────────────────

def _SH(f: float, mo: float, L: float, g1: float, B: float) -> float:
    return f * mo / (L * g1**2 * B)


def _SR(tc: float, e: float, mo: float, L: float, B: float) -> float:
    return (1.33 * tc * e + 1) * mo / (L * tc**2 * B)


def _ST(K: float, tc: float, mo: float, B: float, SR: float) -> float:
    return abs(_Y(K) * mo / (tc**2 * B) - _Z(K) * SR)


# ── Minimum thickness iteration ───────────────────────────────────────────────

def calc_tmin(
    loi: str, A: float, B: float,
    go: float, g1: float, h: float, mo: float, Sf: float,
) -> tuple[float, float, float, float, float, float, float, float, float]:
    """
    Returns (tc, f, e, FL, VL, d, L, SH, SR, ST).
    For LOOSE: iterates only tc (no SH/SR).
    For INTEGRAL/OPTIONAL: iterates tc until all stresses ≤ allowable.
    """
    K  = A / B
    ho = math.sqrt(B * go)

    if loi == "LOOSE":
        Yv = _Y(K)
        tc = math.sqrt(Yv * mo / (Sf * B))
        ST = abs(Yv * mo / (tc**2 * B))
        return tc, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, ST

    # INTEGRAL or OPTIONAL
    f_val, FL, VL = _f_factor(loi, go, g1, h, ho)
    e_val = _e(FL, ho)
    U_val = _U(K)
    d_val = _d(U_val, VL, ho, go)
    T_val = _T(K)

    tc = 0.5
    for _ in range(50_000):
        L_val = _L(tc, e_val, T_val, d_val)
        SH_val = _SH(f_val, mo, L_val, g1, B)
        SR_val = _SR(tc, e_val, mo, L_val, B)
        ST_val = _ST(K, tc, mo, B, SR_val)
        if SH_val < 1.5*Sf and SR_val < Sf and ST_val < Sf:
            break
        tc += 0.001
    else:
        pass  # return whatever tc we reached

    return tc, f_val, e_val, FL, VL, d_val, L_val, SH_val, SR_val, ST_val


# ── Full calculation entry point ───────────────────────────────────────────────

def calcular_brida(br: "Brida") -> "Brida":
    """
    Run the complete ASME VIII App.2 calculation for a Brida instance.
    All result fields are written back to the dataclass in-place.
    Returns the same instance.
    """
    loi = sketch_to_loi(br.sketch)
    br.loi = loi
    K   = br.A / br.B
    br.ho = math.sqrt(br.B * br.go)

    # Dimensionless factors
    br.T_factor = _T(K)
    br.Y_factor = _Y(K)
    br.Z_factor = _Z(K)
    br.U_factor = _U(K)

    # Effective gasket seating width
    b = effective_seating_width(br.b1 if br.b1 else br.bo)

    # W (bolt load to use in moment calc) — operating:
    #   W = (Am1 + Am2)/2 × Sba  (ASME 2-5(e)(1))
    # For gasket seating: W = Am2 × Sba (ASME 2-5(e)(2))
    br.Wm1 = calc_Wm1(br.G, br.P, b, br.m)
    br.Wm2 = calc_Wm2(br.G, b, br.yo)
    br.Am1 = br.Wm1 / br.Sbd if br.Sbd else 0.0
    br.Am2 = br.Wm2 / br.Sba if br.Sba else 0.0
    Am = max(br.Am1, br.Am2)

    # Actual bolt area available
    Ad = br.Nb * br.Abu if br.Nb and br.Abu else 0.0

    # W for operating moment — max of Wm1 or (Am+Ad)/2 × Sb
    if br.Sbd:
        W_op = max(br.Wm1, (Am + Ad) / 2 * br.Sbd)
    else:
        W_op = br.Wm1
    br.W = W_op

    # Moments
    tipo_brida = "REVERSA" if "Rev" in br.sketch else "NORMAL"
    (br.Mo1, br.HDo, br.HTo, br.HGo,
     br.hD, br.hT, br.hG) = calc_Mo1(
        loi, tipo_brida,
        W_op, br.P,
        br.G, br.B, br.C,
        br.go, br.g1, br.A,
    )

    # W for gasket seating moment
    if br.Sba and Ad:
        W_seat = (Am + Ad) / 2 * br.Sba
    elif br.Sba:
        W_seat = Am * br.Sba
    else:
        W_seat = br.Wm2
    br.Mo2 = calc_Mo2(W_seat, br.C, br.G)

    # Controlling moment
    br.mo = max(br.Mo1, br.Mo2)

    # Allowable stress for thickness — use design stress of flange
    Sf = br.Sfd if br.Sfd else 1.0

    # Thickness iteration
    (br.tc, br.f_factor, br.e_factor,
     br.FL, br.VL, br.d_factor,
     br.L_factor, br.SH, br.SR, br.ST) = calc_tmin(
        loi, br.A, br.B,
        br.go, br.g1, br.h,
        br.mo, Sf,
    )

    return br


# ── Dataclass ─────────────────────────────────────────────────────────────────

@dataclass
class Brida:
    modelo_id: int
    id: Optional[int]          = None
    nro: int                   = 1
    tipo_brida: str            = ""
    sketch: str                = ""
    loi: str                   = ""
    funcion: str               = ""
    plano: str                 = ""
    revision: str              = ""
    fecha: str                 = ""

    # Design conditions
    P: float                   = 0.0   # MPa
    temp: int                  = 0     # °C

    # Flange geometry (mm)
    A: float                   = 0.0   # OD
    B: float                   = 0.0   # bore
    C: float                   = 0.0   # bolt circle
    G: float                   = 0.0   # gasket reaction diameter
    go: float                  = 0.0   # hub small end thickness
    g1: float                  = 0.0   # hub large end thickness
    h: float                   = 0.0   # hub height
    cf: float                  = 0.0   # corrosion allowance

    # Materials and allowable stresses (MPa)
    mater_brida: str           = ""
    Sfa: float                 = 0.0   # flange allowable — assembly
    Sfd: float                 = 0.0   # flange allowable — design
    mater_cuello: str          = ""
    Sna: float                 = 0.0   # neck allowable — assembly
    Snd: float                 = 0.0   # neck allowable — design
    mater_bulon: str           = ""
    Sba: float                 = 0.0   # bolt allowable — assembly
    Sbd: float                 = 0.0   # bolt allowable — design

    # Gasket data
    mater_junta: str           = ""
    clase_junta: str           = ""
    facing_sketch: str         = ""
    m: float                   = 0.0   # gasket factor
    yo: float                  = 0.0   # min design seating stress (MPa)
    columna: str               = ""
    N: float                   = 0.0   # gasket contact width (mm)
    Wo: float                  = 0.0   # outer gasket contact width (mm)
    Tn: float                  = 0.0   # gasket thickness (mm)

    # Bolt data
    norma_bulon: str           = ""
    medida: str                = ""
    Abu: float                 = 0.0   # area per bolt (mm²)
    Nb: int                    = 0     # number of bolts

    # ── Calculated results (filled by calcular_brida) ─────────────────────────
    bo: float                  = 0.0
    b1: float                  = 0.0
    Wm1: float                 = 0.0
    Wm2: float                 = 0.0
    W: float                   = 0.0
    Am1: float                 = 0.0
    Am2: float                 = 0.0
    HDo: float                 = 0.0
    HGo: float                 = 0.0
    HTo: float                 = 0.0
    hD: float                  = 0.0
    hG: float                  = 0.0
    hT: float                  = 0.0
    Mo1: float                 = 0.0
    Mo2: float                 = 0.0
    mo: float                  = 0.0
    ho: float                  = 0.0
    f_factor: float            = 0.0
    e_factor: float            = 0.0
    FL: float                  = 0.0
    VL: float                  = 0.0
    d_factor: float            = 0.0
    T_factor: float            = 0.0
    Y_factor: float            = 0.0
    Z_factor: float            = 0.0
    U_factor: float            = 0.0
    L_factor: float            = 0.0
    tnom: float                = 0.0
    tc: float                  = 0.0
    SH: float                  = 0.0
    SR: float                  = 0.0
    ST: float                  = 0.0

    # ── Persistence ───────────────────────────────────────────────────────────

    def save(self) -> None:
        conn = get_connection()
        fields = [
            "nro", "tipo_brida", "sketch", "loi", "funcion",
            "plano", "revision", "fecha",
            "P", "temp", "A", "B", "C", "G", "go", "g1", "h", "cf",
            "mater_brida", "Sfa", "Sfd",
            "mater_cuello", "Sna", "Snd",
            "mater_bulon", "Sba", "Sbd",
            "mater_junta", "clase_junta", "facing_sketch",
            "m", "yo", "columna", "N", "Wo", "Tn",
            "bo", "b1",
            "Wm1", "Wm2", "W", "Am1", "Am2",
            "norma_bulon", "medida", "Abu", "Nb",
            "HDo", "HGo", "HTo", "hD", "hG", "hT",
            "Mo1", "Mo2", "mo", "ho",
            "f_factor", "e_factor", "FL", "VL", "d_factor",
            "T_factor", "Y_factor", "Z_factor", "U_factor", "L_factor",
            "tnom", "tc", "SH", "SR", "ST",
        ]
        values = [getattr(self, f) for f in fields]
        if self.id is None:
            placeholders = ", ".join(["?"] * (len(fields) + 1))
            cols = "modelo_id, " + ", ".join(fields)
            cur = conn.execute(
                f"INSERT INTO bridas ({cols}) VALUES ({placeholders})",
                [self.modelo_id] + values,
            )
            self.id = cur.lastrowid
        else:
            sets = ", ".join(f"{f}=?" for f in fields)
            conn.execute(
                f"UPDATE bridas SET {sets} WHERE id=?",
                values + [self.id],
            )
        conn.commit()
        conn.close()

    def delete(self) -> None:
        if self.id is None:
            return
        conn = get_connection()
        conn.execute("DELETE FROM bridas WHERE id=?", (self.id,))
        conn.commit()
        conn.close()


# ── Query helpers ─────────────────────────────────────────────────────────────

def _row_to_brida(r) -> Brida:
    br = Brida(modelo_id=r["modelo_id"])
    for col in r.keys():
        if col == "modelo_id":
            continue
        if hasattr(br, col):
            setattr(br, col, r[col] if r[col] is not None else getattr(br, col))
    return br


def listar_bridas(modelo_id: int) -> list[Brida]:
    conn = get_connection()
    rows = conn.execute(
        "SELECT * FROM bridas WHERE modelo_id=? ORDER BY nro",
        (modelo_id,),
    ).fetchall()
    conn.close()
    return [_row_to_brida(r) for r in rows]


def obtener_brida(brida_id: int) -> Optional[Brida]:
    conn = get_connection()
    row = conn.execute("SELECT * FROM bridas WHERE id=?", (brida_id,)).fetchone()
    conn.close()
    return _row_to_brida(row) if row else None
