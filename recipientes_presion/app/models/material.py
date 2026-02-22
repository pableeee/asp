from app.database import get_connection

TEMP_COLUMNS = [100, 150, 200, 250, 300, 350, 400, 450, 500,
                550, 600, 650, 700, 750, 800, 850, 900]


def listar_materiales() -> list:
    conn = get_connection()
    cur = conn.execute("SELECT designacion FROM materiales_astm ORDER BY designacion")
    result = [r[0] for r in cur.fetchall()]
    conn.close()
    return result


def obtener_material(designacion: str) -> dict | None:
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM materiales_astm WHERE designacion = ?", (designacion,)
    )
    row = cur.fetchone()
    conn.close()
    return dict(row) if row else None


def tension_admisible(designacion: str, temp: int) -> float | None:
    """Linear interpolation of allowable stress (MPa) at given temperature (°C).
    Returns None if material not found or temperature out of range."""
    conn = get_connection()
    cur = conn.execute(
        "SELECT * FROM materiales_astm WHERE designacion = ?", (designacion,)
    )
    row = cur.fetchone()
    conn.close()
    if row is None:
        return None

    pairs = [
        (t, row[f"t{t}"])
        for t in TEMP_COLUMNS
        if row[f"t{t}"] is not None
    ]
    if not pairs:
        return None

    temps = [p[0] for p in pairs]
    stresses = [p[1] for p in pairs]

    if temp <= temps[0]:
        return stresses[0]
    if temp >= temps[-1]:
        return stresses[-1]

    for i in range(len(temps) - 1):
        if temps[i] <= temp <= temps[i + 1]:
            t0, t1 = temps[i], temps[i + 1]
            s0, s1 = stresses[i], stresses[i + 1]
            return s0 + (s1 - s0) * (temp - t0) / (t1 - t0)

    return None
