"""Modelo del simulador (Certamen 3): producción de dietil éter con reciclo de etanol.

Mismas ecuaciones que la hoja «Simulador» del Excel, celda por celda.
Reacción: 2 C2H5OH -> (C2H5)2O + H2O. Conversión por paso X = (n_et8 - n_et5) / n_et8.
"""
from dataclasses import dataclass, asdict
import math

COMPONENTES = ("Ácido sulfúrico", "Agua", "Etanol", "Dietil éter")
PM = (98.0, 18.0, 46.0, 74.0)  # kg/kmol, valores de clase
NU = (0.0, 1.0, -2.0, 1.0)  # coeficientes estequiométricos
CORRIENTES = (1, 2, 3, 4, 5, 6, 7, 8)
NOMBRE_CORRIENTE = {
    1: "Ácido fresco → reactor",
    2: "Etanol fresco → mezcla",
    3: "Éter producto (Sep. 1)",
    4: "Ácido diluido (Sep. 2)",
    5: "Salida reactor → Sep. 1",
    6: "Sep. 1 → Sep. 2",
    7: "Reciclo de etanol",
    8: "Mezcla → reactor",
}


@dataclass(frozen=True)
class Parametros:
    eter_kg_h: float = 1480.0
    conversion: float = 0.85
    etanol_fresco: float = 0.95
    acido_entrada: float = 0.93
    acido_salida: float = 0.50
    etanol_reciclo: float = 0.92


def validar(p: Parametros) -> None:
    for k, v in asdict(p).items():
        if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v):
            raise ValueError(f"{k} debe ser un número finito")
    if p.eter_kg_h <= 0:
        raise ValueError("La producción de éter debe ser positiva")
    if not 0 < p.conversion <= 1:
        raise ValueError("La conversión debe estar entre 0 (excluido) y 1")
    if not (0 < p.etanol_fresco <= 1 and 0 < p.etanol_reciclo <= 1):
        raise ValueError("Las fracciones de etanol deben estar en (0, 1]")
    if not 0 < p.acido_salida < p.acido_entrada <= 1:
        raise ValueError("El ácido de entrada debe ser más concentrado que el de salida")


def resolver(p: Parametros) -> dict:
    """Devuelve {corriente: [kg/h por componente]} y variables intermedias."""
    validar(p)
    xi = p.eter_kg_h / PM[3]  # kmol/h de avance
    etanol_cons = 2 * PM[2] * xi
    agua_gen = PM[1] * xi
    m2 = etanol_cons / p.etanol_fresco
    agua2 = m2 * (1 - p.etanol_fresco)
    m1 = (agua2 + agua_gen) / (p.acido_entrada / p.acido_salida - 1)
    m4 = m1 * p.acido_entrada / p.acido_salida
    etanol7 = etanol_cons * (1 - p.conversion) / p.conversion
    m7 = etanol7 / p.etanol_reciclo
    s = {
        1: [m1 * p.acido_entrada, m1 * (1 - p.acido_entrada), 0.0, 0.0],
        2: [0.0, agua2, etanol_cons, 0.0],
        3: [0.0, 0.0, 0.0, p.eter_kg_h],
        4: [m4 * p.acido_salida, m4 * (1 - p.acido_salida), 0.0, 0.0],
        7: [0.0, m7 * (1 - p.etanol_reciclo), etanol7, 0.0],
    }
    s[8] = [a + b for a, b in zip(s[2], s[7])]
    s[5] = [s[1][j] + s[8][j] + NU[j] * PM[j] * xi for j in range(4)]
    s[6] = [s[5][j] - s[3][j] for j in range(4)]
    return {"masa": {c: s[c] for c in CORRIENTES}, "avance_kmol_h": xi}


def tablas(r: dict) -> dict:
    """Las cuatro tablas por componente: kg/h, kmol/h, % molar y % en peso."""
    masa = r["masa"]
    mol = {c: [m / PM[j] for j, m in enumerate(masa[c])] for c in CORRIENTES}

    def pct(d):
        out = {}
        for c in CORRIENTES:
            t = sum(d[c])
            out[c] = [100 * v / t if t > 1e-12 else float("nan") for v in d[c]]
        return out

    return {"masa": masa, "mol": mol, "pct_molar": pct(mol), "pct_peso": pct(masa)}


def verificar(p: Parametros, r: dict) -> dict:
    """Residuos de balance por equipo y conversión recalculada."""
    m, xi = r["masa"], r["avance_kmol_h"]
    gen = [NU[j] * PM[j] * xi for j in range(4)]
    res = {
        "Mezcla": [m[2][j] + m[7][j] - m[8][j] for j in range(4)],
        "Reactor": [m[1][j] + m[8][j] + gen[j] - m[5][j] for j in range(4)],
        "Separador 1": [m[5][j] - m[3][j] - m[6][j] for j in range(4)],
        "Separador 2": [m[6][j] - m[4][j] - m[7][j] for j in range(4)],
        "Global": [m[1][j] + m[2][j] + gen[j] - m[3][j] - m[4][j] for j in range(4)],
    }
    conv = (m[8][2] - m[5][2]) / m[8][2]
    peor = max(abs(v) for vals in res.values() for v in vals)
    return {"residuos": res, "conversion": conv, "max_residuo": peor,
            "ok": peor < 1e-6 and abs(conv - p.conversion) < 1e-9}


def escenarios(p: Parametros, conversiones) -> list[dict]:
    """Barrido de conversión manteniendo todo lo demás fijo."""
    filas = []
    for x in conversiones:
        q = Parametros(**{**asdict(p), "conversion": x})
        m = resolver(q)["masa"]
        filas.append({
            "Conversión %": round(100 * x, 2),
            "Reciclo m7 (kg/h)": sum(m[7]),
            "Alim. reactor m8 (kg/h)": sum(m[8]),
            "Salida reactor m5 (kg/h)": sum(m[5]),
            "Sep. 1→2 m6 (kg/h)": sum(m[6]),
            "Etanol fresco m2 (kg/h)": sum(m[2]),
            "Ácido fresco m1 (kg/h)": sum(m[1]),
            "Razón reciclo/fresco": sum(m[7]) / sum(m[2]),
        })
    return filas


if __name__ == "__main__":
    p = Parametros()
    r = resolver(p)
    for c in CORRIENTES:
        print(c, round(sum(r["masa"][c]), 6))
    print(verificar(p, r)["ok"])
