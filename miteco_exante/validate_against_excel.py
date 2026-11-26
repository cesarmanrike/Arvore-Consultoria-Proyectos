"""Valida engine.py contra la calculadora V8 oficial recalculada con LibreOffice.

Uso:  python3 validate_against_excel.py RUTA/calculadora_absorciones_ex_ante__V8.xlsx [N_CASOS]

Para cada caso aleatorio: escribe las entradas en el xlsx, lo recalcula en LibreOffice
(headless), lee los resultados y los compara con engine.calculate().
"""
from __future__ import annotations

import random
import shutil
import subprocess
import sys
import tempfile
import warnings
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).parent))
import engine  # noqa: E402

warnings.filterwarnings("ignore")
S1, S2, DC = "1. Datos generales proyecto", "2. Estimación absorción total", "Datos y cálculos"


def random_project(rng: random.Random) -> engine.Project:
    sp = list(engine.TABLE)
    start = rng.randint(2012, 2027)
    perm = rng.randint(30, 50)
    extra = sorted(rng.sample(range(start + 1, start + 8), rng.randint(0, 3)))
    years = [start, *extra]
    a = [engine.PlantingA(rng.choice(sp + [engine.CEDRUS] * 8), rng.choice(years),
                          rng.randint(50, 20000)) for _ in range(rng.randint(0, 6))]
    b = [engine.PlantingB(rng.choice(sp + [engine.CEDRUS] * 8), rng.choice(years),
                          rng.choice([8, 10, 12, 15, 18, 20, 22, 25, 28, 30, 33, 35, 38, 40, 45, 50,
                                      rng.randint(8, 60)]),
                          round(rng.uniform(0.5, 30), 2), rng.randint(50, 20000))
         for _ in range(rng.randint(0, 4))]
    if not a and not b:
        a = [engine.PlantingA(rng.choice(sp), start, 1000)]
    return engine.Project(start, perm, a, b, extra)


def fill(src: Path, dst: Path, p: engine.Project) -> None:
    wb = openpyxl.load_workbook(src)
    s1, s2 = wb[S1], wb[S2]
    s1["I16"], s1["S16"] = p.start_year, p.permanence
    for cell, y in zip(("F22", "L22", "S22"), p.extra_years):
        s1[cell] = y
    total_b = sum(x.area_ha for x in p.option_b)
    s1["P27"] = total_b + 10  # superficie total (solo afecta a celdas informativas)
    for i, x in enumerate(p.option_a):
        r = 13 + i
        s2[f"D{r}"], s2[f"E{r}"], s2[f"F{r}"] = x.species, x.year, x.stems
    for i, x in enumerate(p.option_b):
        r = 39 + i
        s2[f"D{r}"], s2[f"E{r}"], s2[f"F{r}"] = x.species, x.year, x.rotation
        s2[f"G{r}"], s2[f"H{r}"] = x.area_ha, x.stems
    wb.save(dst)


def recalc(files: list[Path], outdir: Path) -> None:
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                    "--outdir", str(outdir), *map(str, files)],
                   check=True, capture_output=True, timeout=600)


def read(path: Path, p: engine.Project) -> dict:
    ws = openpyxl.load_workbook(path, data_only=True)[DC]
    rows_a = [ws[f"T{182 + i}"].value for i in range(len(p.option_a))]
    rows_b = [ws[f"Y{210 + i}"].value for i in range(len(p.option_b))]
    tot = {"A": ws["L255"].value, "B": ws["L256"].value, "C": ws["L257"].value,
           "available": ws["L259"].value}
    return dict(rows_a=rows_a, rows_b=rows_b, totals=tot)


def main() -> int:
    src = Path(sys.argv[1])
    n = int(sys.argv[2]) if len(sys.argv) > 2 else 40
    rng = random.Random(20261126)
    projects = [random_project(rng) for _ in range(n)]
    tmp = Path(tempfile.mkdtemp())
    (tmp / "in").mkdir(), (tmp / "out").mkdir()
    files = []
    for i, p in enumerate(projects):
        f = tmp / "in" / f"case{i:03d}.xlsx"
        fill(src, f, p)
        files.append(f)
    recalc(files, tmp / "out")

    fails = 0
    for i, p in enumerate(projects):
        xl = read(tmp / "out" / f"case{i:03d}.xlsx", p)
        me = engine.calculate(p)
        diffs = []
        for k, (a, b) in enumerate(zip(xl["rows_a"], [r["tco2"] for r in me["option_a"]])):
            if a is None or abs(a - b) > 1e-6:
                diffs.append(f"A{k} excel={a} engine={b} {p.option_a[k]}")
        for k, (a, b) in enumerate(zip(xl["rows_b"], [r["tco2"] for r in me["option_b"]])):
            if a is None or abs(a - b) > 1e-6:
                diffs.append(f"B{k} excel={a} engine={b} {p.option_b[k]}")
        for key, v in xl["totals"].items():
            if v != me["totals"][key]:
                diffs.append(f"total {key} excel={v} engine={me['totals'][key]}")
        status = "OK " if not diffs else "ERR"
        fails += bool(diffs)
        print(f"{status} case{i:03d} start={p.start_year} perm={p.permanence} "
              f"A={len(p.option_a)} B={len(p.option_b)} totals={me['totals']}")
        for d in diffs:
            print("     ", d)
    shutil.rmtree(tmp)
    print(f"\n{n - fails}/{n} casos idénticos al Excel V8")
    return 1 if fails else 0


if __name__ == "__main__":
    raise SystemExit(main())
