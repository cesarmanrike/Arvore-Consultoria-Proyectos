# Réplica del motor de la Calculadora de absorciones ex ante del MITECO (V8)

Reimplementación en Python de la calculadora oficial
`calculadora_absorciones_ex_ante__V8.xlsx` (MITECO, versión del 8 de junio de 2026),
obtenida de <https://www.miteco.gob.es/es/cambio-climatico/temas/mitigacion-politicas-y-medidas/calculadoras.html>.

| Archivo | Contenido |
|---|---|
| `factores_v8.json` | Tabla `'Datos y cálculos'!B85:J173`: 89 especies × factores en t CO₂/pie a 20, 25, 30, 35, 40, 45 y 50 años, con su fuente |
| `engine.py` | Motor de cálculo: cada función reproduce una celda concreta del Excel |
| `validate_against_excel.py` | Rellena el xlsx oficial, lo recalcula con LibreOffice y compara el resultado con `engine.py` |

**Validación:** 60 de 60 proyectos aleatorios dan el mismo resultado que el Excel, tanto por planta como en los totales A, B, C y disponibles (tolerancia de 1e-6 t por planta). Los casos combinan opciones A y B, Cedrus y hasta 4 años de plantación.

## Metodología (tal como la implementa el Excel)

Notación:

- **desfase** = año de plantación − año de inicio del proyecto.
- **Fx** = factor de la tabla a la edad x.

### Opción A: sin aprovechamiento o no intensivo (filas 182-197)

La edad de la plantación es la permanencia menos el desfase. El factor (t CO₂/pie) depende del tramo de edad:

| Edad | Factor (t CO₂/pie) |
|---|---|
| < 35 | `F30 + (edad−30)·(F35−F30)/5`, mínimo 0 |
| 35 a 39 | `F35 + (edad−35)·(F40−F35)/5`, mínimo 0 |
| ≥ 40 | `F40 · edad/40` |

Las absorciones de cada planta son el factor por el número de pies objetivo. Son pies **totales** que seguirán en pie al final, no pies por hectárea.

### Opción B: cortas a hecho con turno (filas 210-224)

La edad es el turno menos el desfase. El factor en pie se interpola por tramos:

| Edad | Factor en pie |
|---|---|
| < 20 | `F20·edad/20` |
| 20 a 39 | Interpolación lineal entre columnas consecutivas (20-25, 25-30, 30-35, 35-40) |
| ≥ 40 | `F40·edad/40` |

En todos los tramos el resultado se trunca a 0. El factor acreditado es la mitad del factor en pie, y las absorciones son ese factor por el número de pies.

### Agregación (filas 244-261)

El cálculo se hace por cada año de plantación declarado (el de inicio y hasta 3 más):

- **A** = `ROUND(ΣA + ΣB, 0)`, la suma de las absorciones de las opciones A y B de ese año.
- **B** = `ROUND(0,2·A, 0)`, la parte inscribible ex ante.
- **C** = `ROUND(0,1·B/1,1, 0)`, la bolsa de garantía. Equivale al 10 % de lo disponible, **no** al 10 % de B.
- **Disponible** = B − C.

Los totales del proyecto son la suma de los resultados de cada año, que ya llegan redondeados.

## Rarezas del Excel que el motor replica tal cual (QUIRKS)

1. **La opción A no usa las columnas de 20, 25, 45 y 50 años.** Por debajo de 30 años extrapola hacia atrás con la pendiente del tramo 30-35, y a partir de 40 escala F40 de forma proporcional a la edad. Las columnas de 45 y 50 solo se usan para *Cedrus atlantica*.
2. ***Cedrus atlantica* tiene ramas propias.**
   - En la opción A, cuando la permanencia es 30, 35, 40, 45 o 50, aplica `F_perm·(1 − desfase/perm)`.
   - Con otra permanencia cae en las fórmulas genéricas. Con permanencia 30 o 35 y desfase mayor que 0, el resultado depende del tramo en que caiga la edad.
   - En la opción B, con turno de 40, 45 o 50 toma el valor de la tabla sin interpolar y sin restar el desfase.
3. **En la opción B, el desfase se resta del turno.** Una plantación posterior obtiene un factor menor aunque complete turnos enteros. El turno tampoco está limitado por la permanencia.
4. **Solo cuentan los años de plantación declarados** (`SUMIFS` por año): el de inicio y hasta 3 más, que han de ser plantaciones ya ejecutadas, no futuras. Una plantación con otro año no suma. El Excel lo impide con una validación de datos; el motor la marca con `credited=False` y suma sus toneladas en `uncredited_tco2`.
5. **Los redondeos se hacen por año** antes de sumar, así que el total puede diferir en ±1 t del redondeo de la suma global. `ROUND` de Excel redondea alejándose de cero (half-up), no con el redondeo bancario de Python.
6. **Validaciones del xlsx:** año de inicio ≥ 2012, permanencia de 30 a 50 años, turno ≥ 8 años, hasta 16 filas en la opción A y 15 en la B.

## Relación con calculadoramiteco.naturebrain.earth

Ese simulador declara reproducir esta misma V8 (su `/api/species` cita el mismo rango y las mismas 89 especies). Su interfaz pide **pies por hectárea** y la superficie, y calcula `pies = round(pies/ha × ha)`, mientras que el Excel pide pies totales. Su campo `uncredited` encaja con la rareza 4. No se ha podido comparar con sus resultados porque `/api/calculate` exige un token de Firebase App Check.

## Uso

```python
from engine import Project, PlantingA, calculate
r = calculate(Project(2026, 40, option_a=[PlantingA("Pinus pinea", 2026, 25000)]))
r["totals"]   # {'A': ..., 'B': ..., 'C': ..., 'available': ...}
```

```bash
python3 validate_against_excel.py calculadora_absorciones_ex_ante__V8.xlsx 60
```
