"""Réplica de la Calculadora de absorciones ex ante de CO2 del MITECO, versión V8 (8-jun-2026).

Fuente: calculadora_absorciones_ex_ante__V8.xlsx, hoja oculta 'Datos y cálculos'.
  - Tabla de factores:   B85:I173 (Tabla_datos_absorciones_por_edades), t CO2/pie a 20..50 años.
  - Opción A (filas 182-197, columnas N:T): masa sin aprovechamiento o no intensivo.
  - Opción B (filas 210-224, columnas N:Y): cortas a hecho con turno.
  - Resultado (filas 241-261): redondeos, 20 % registrable y bolsa de garantía.

Cada función cita la celda que reproduce. Las rarezas del Excel se replican tal cual
(ver QUIRKS en README.md); no se corrigen.
"""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path

AGES = (20, 25, 30, 35, 40, 45, 50)  # columnas C..I del rango -> índices VLOOKUP 2..8
CEDRUS = "Cedrus atlantica"
_TABLE_PATH = Path(__file__).with_name("factores_v8.json")


def load_table(path: Path = _TABLE_PATH) -> dict[str, dict[int, float]]:
    raw = json.loads(path.read_text(encoding="utf-8"))
    return {sp: {int(k): v for k, v in row["abs"].items()} for sp, row in raw["species"].items()}


TABLE = load_table()


def _f(sp: str, age_col: int) -> float:
    return TABLE[sp][age_col]


def _seg(sp: str, a0: int, a1: int, age: float) -> float:
    """Interpolación/extrapolación lineal entre dos columnas, truncada a 0 (patrón IF(x>0,x,0))."""
    v = _f(sp, a0) + (age - a0) * (_f(sp, a1) - _f(sp, a0)) / 5
    return v if v > 0 else 0.0


# ---------------------------------------------------------------- Opción A (filas 182-197)
def factor_option_a(sp: str, permanence: int, offset: int) -> float:
    """t CO2/pie. offset = año plantación - año inicio (col. O). Reproduce P/Q/R/S182."""
    age = permanence - offset

    def p() -> float:  # P182: tramo "30-35"
        if sp == CEDRUS and permanence == 30:
            return _f(sp, 30) - offset * _f(sp, 30) / 30
        if sp == CEDRUS and permanence == 35:
            return _f(sp, 35) - offset * _f(sp, 35) / 35
        return _seg(sp, 30, 35, age)

    def cedrus_long() -> float | None:  # rama común de Q182 y R182
        for perm, col in ((40, 40), (45, 45), (50, 50)):
            if sp == CEDRUS and permanence == perm:
                return _f(sp, col) - offset * _f(sp, col) / perm
        return None

    def q() -> float:  # Q182: tramo "35-40"
        c = cedrus_long()
        return c if c is not None else _seg(sp, 35, 40, age)

    def r() -> float:  # R182: "mayor 40" -> proporcional a Abs40 (sin truncar a 0)
        c = cedrus_long()
        return c if c is not None else _f(sp, 40) * age / 40

    # S182
    if age == 30 or age < 35:
        return p()
    if age == 35 or 35 < age < 40:
        return q()
    return r()


# ---------------------------------------------------------------- Opción B (filas 210-224)
def factor_option_b_standing(sp: str, rotation: int, offset: int) -> float:
    """t CO2/pie antes de dividir por 2 (col. V210). Edad = turno - desfase."""
    age = rotation - offset

    def cedrus() -> float | None:  # S/T/U210: Cedrus con turno 40/45/50 -> valor de tabla
        if sp == CEDRUS and rotation in (40, 45, 50):
            return _f(sp, rotation)
        return None

    if age < 20:  # P210
        v = _f(sp, 20) * age / 20
        return v if v > 0 else 0.0
    if age < 25:  # Q210
        return _seg(sp, 20, 25, age)
    if age < 30:  # R210
        return _seg(sp, 25, 30, age)
    if age < 35:  # S210
        c = cedrus()
        return c if c is not None else _seg(sp, 30, 35, age)
    if age < 40:  # T210
        c = cedrus()
        return c if c is not None else _seg(sp, 35, 40, age)
    c = cedrus()  # U210
    if c is not None:
        return c
    v = _f(sp, 40) * age / 40
    return v if v > 0 else 0.0


def factor_option_b(sp: str, rotation: int, offset: int) -> float:
    """W210 = V210 / 2 (media de lo que hay en pie entre cortas)."""
    return factor_option_b_standing(sp, rotation, offset) / 2


# ---------------------------------------------------------------- Proyecto
@dataclass
class PlantingA:
    species: str
    year: int
    stems: float  # nº pies objetivo TOTALES (no por ha)


@dataclass
class PlantingB:
    species: str
    year: int
    rotation: int
    area_ha: float
    stems: float  # nº pies objetivo TOTALES


@dataclass
class Project:
    start_year: int
    permanence: int
    option_a: list[PlantingA] = field(default_factory=list)
    option_b: list[PlantingB] = field(default_factory=list)
    extra_years: list[int] = field(default_factory=list)  # años plantación 2-4 (ya ejecutadas)

    def planting_years(self) -> list[int]:
        return [self.start_year, *self.extra_years[:3]]


def calculate(p: Project) -> dict:
    if not 30 <= p.permanence <= 50:
        raise ValueError("Permanencia fuera de 30-50 (validación S16)")
    if p.start_year < 2012:
        raise ValueError("Año de inicio < 2012 (validación I16)")
    for b in p.option_b:
        if b.rotation < 8:
            raise ValueError("Turno mínimo 8 años")
    years = p.planting_years()

    rows_a, rows_b = [], []
    for pl in p.option_a:
        off = pl.year - p.start_year
        f = factor_option_a(pl.species, p.permanence, off)
        rows_a.append(dict(species=pl.species, year=pl.year, stems=pl.stems, offset=off,
                           age=p.permanence - off, factor=f, tco2=f * pl.stems,
                           credited=pl.year in years))
    for pl in p.option_b:
        off = pl.year - p.start_year
        f = factor_option_b(pl.species, pl.rotation, off)
        rows_b.append(dict(species=pl.species, year=pl.year, stems=pl.stems, offset=off,
                           rotation=pl.rotation, area_ha=pl.area_ha, factor=f,
                           tco2=f * pl.stems, tco2_ha=f * pl.stems / pl.area_ha,
                           credited=pl.year in years))

    # Filas 203 / 230: SUMIFS por año de plantación (solo los años declarados cuentan).
    # Filas 244-247: ROUND(A+B, 0) por año. Filas 255-259: 20 %, bolsa = ROUND(0.1*B/1.1).
    by_year = []
    for i, y in enumerate(years):
        if i and y in years[:i]:
            continue  # SUMIFS duplicaría; el Excel lo permitiría (ver QUIRKS)
        sa = sum(r["tco2"] for r in rows_a if r["year"] == y)
        sb = sum(r["tco2"] for r in rows_b if r["year"] == y)
        A = round_half_up(sa + sb)
        B = round_half_up(A * 0.2)
        C = round_half_up(0.1 * B / 1.1)
        by_year.append(dict(year=y, option_a=sa, option_b=sb, A=A, B=B, C=C, available=B - C))

    tot = {k: sum(r[k] for r in by_year) for k in ("A", "B", "C", "available")}
    return dict(option_a=rows_a, option_b=rows_b, by_year=by_year, totals=tot,
                uncredited_tco2=sum(r["tco2"] for r in rows_a + rows_b if not r["credited"]))


def round_half_up(x: float) -> int:
    """ROUND de Excel (redondeo al alejarse de cero), no el redondeo bancario de Python."""
    from decimal import Decimal, ROUND_HALF_UP
    return int(Decimal(repr(x)).quantize(Decimal(1), rounding=ROUND_HALF_UP))
