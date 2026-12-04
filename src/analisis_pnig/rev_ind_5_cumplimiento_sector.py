"""REV_IND.5: cumplimiento de los indicadores por sector (ADR-022; pedido del 2026-12-04).

Agrupa por sector los 62 indicadores de la base (49 de servicio y 13 de objetivo) con el nivel de avance que les da la
semaforización de los reportes de seguimiento, y cruza cada sector con los servicios que tuvo a cargo y su estado de
implementación. La asignación de cada entidad a su sector está en 02_insumos/sectores.yaml (decisión del usuario): cada
sector con sus organismos adscritos y programas, y el JNE, la ONPE, el Poder Judicial y el Ministerio Público aparte.

Planos: el nivel de avance es el de los reportes de seguimiento de la PNIG (regla del CEPLAN y del MIMP, numeral 2.4);
la agrupación por sector y su lectura son del equipo evaluador. La comparación entre sectores es descriptiva: los
sectores tienen distinto número de indicadores, solo tienen indicador los servicios con protocolo aprobado y un nivel
alto con posible falla de planeación indica una meta mal fijada antes que un buen desempeño.

Uso (desde la raíz del repositorio, después de rev_ind_indicadores.py y rev_doc_estado_servicios.py):
    uv run python src/analisis_pnig/rev_ind_5_cumplimiento_sector.py
Salida: evaluaciones/pnig_2026/04_analisis/REV_IND_5_cumplimiento_sector.xlsx
"""
import os as _os
import sys as _sys

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

_sys.path.insert(0, _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), ".."))  # src/, núcleo
from nucleo.config import cargar as _cargar_config  # noqa: E402
from nucleo.config import insumo  # noqa: E402

EVAL = _cargar_config().raiz
A = f"{EVAL}/04_analisis"
BASE = f"{A}/REV_IND_base_indicadores.xlsx"
GRD = f"{A}/REV_DOC_estado_implementacion_servicios.xlsx"
SALIDA = f"{A}/REV_IND_5_cumplimiento_sector.xlsx"
SEC = insumo("sectores.yaml")
ANIOS = range(2021, 2026)
# niveles de la semaforización, en el orden de la Tabla 19 del informe
CON_NIVEL = ["Alto", "Alto con posible falla de planeación", "Medio", "Bajo", "Bajo con posible falla de planeación"]
NIVELES = CON_NIVEL + ["Sin valor", "Sin sentido definido o no interpretable", "Sin meta"]


def nivel(x):
    """Nivel agrupado de un semáforo de la base («Alto (fuente no comparable)» cuenta como alto)."""
    x = "" if pd.isna(x) else str(x)
    for k in ("Alto con posible falla de planeación", "Bajo con posible falla de planeación", "Alto", "Medio", "Bajo"):
        if x.startswith(k):
            return k
    if x.startswith("Sin meta"):
        return "Sin meta"
    if x.startswith(("Sin sentido", "No interpretable")):
        return "Sin sentido definido o no interpretable"
    return "Sin valor"


def orden(df, col="Sector"):
    o = {s: i for i, s in enumerate(SEC["orden"])}
    return df.assign(_o=df[col].map(o)).sort_values("_o").drop(columns="_o")


b = pd.read_excel(BASE, sheet_name="Base REV_IND.1")
falta = sorted(set(b.Entidad) - set(SEC["indicadores"]))
assert not falta, f"entidades sin sector en sectores.yaml: {falta}"
b["Sector"] = b.Entidad.map(SEC["indicadores"])
b["Entidad"] = b.Entidad.replace(SEC.get("nombres", {}))
for a in ANIOS:
    b[f"Nivel {a}"] = b[f"Semáforo {a}"].map(nivel)
srv, op = b[b.Nivel == "Servicio"], b[b.Nivel == "OP"]
assert (len(srv), len(op)) == (49, 13), (len(srv), len(op))

# 1. indicadores de servicio por sector y nivel de avance 2025
t25 = pd.crosstab(srv.Sector, srv["Nivel 2025"]).reindex(columns=NIVELES[:-1], fill_value=0)
t25.insert(0, "Indicadores de servicio", srv.groupby("Sector").size())
t25["Con nivel de avance 2025"] = t25[CON_NIVEL].sum(axis=1)
t25 = orden(t25.reset_index())
t25 = pd.concat([t25, pd.DataFrame([{"Sector": "Total", **t25.drop(columns="Sector").sum().to_dict()}])],
                ignore_index=True)

# 2. indicadores de servicio con nivel de avance por año
anual = pd.DataFrame({str(a): srv.assign(c=srv[f"Nivel {a}"].isin(CON_NIVEL)).groupby("Sector").c.sum()
                      for a in ANIOS}).astype(int)
anual.insert(0, "Indicadores de servicio", srv.groupby("Sector").size())
anual = orden(anual.reset_index())
anual = pd.concat([anual, pd.DataFrame([{"Sector": "Total", **anual.drop(columns="Sector").sum().to_dict()}])],
                  ignore_index=True)

# 3. indicadores de objetivo por sector (nivel 2025 del reporte oficial)
op_sec = orden(op[["Código", "Indicador", "Entidad", "Sector", "Semáforo 2025", "Nivel 2025"]].rename(
    columns={"Semáforo 2025": "Nivel 2025 (reporte oficial)", "Nivel 2025": "Nivel agrupado"}))

# 4. servicios a cargo de cada sector y su estado (un servicio con varios responsables cuenta en cada sector)
g = pd.read_excel(GRD, sheet_name="Estado por servicio", dtype={"Código": str})
filas = []
for _, r in g.iterrows():
    sectores = set()
    for ent in str(r["Entidad u órgano responsable"]).split(";"):
        clave = ent.strip().split(" (")[0].strip()
        assert clave in SEC["responsables"], f"responsable sin sector en sectores.yaml: {clave} ({r['Código']})"
        sectores.add(SEC["responsables"][clave])
    for s in sectores:
        filas.append({"Sector": s, "Código": r["Código"], "Estado": r["Estado asignado (preliminar)"],
                      "Con indicador aprobado": int(r["Indicadores del servicio"]) > 0,
                      "Varios sectores": len(sectores) > 1})
sv = pd.DataFrame(filas)
servicios = pd.DataFrame({
    "Servicios a cargo": sv.groupby("Sector").size(),
    "Implementados": sv[sv.Estado == "Implementado"].groupby("Sector").size(),
    "Implementados parcialmente": sv[sv.Estado == "Implementado parcialmente"].groupby("Sector").size(),
    "No implementados": sv[sv.Estado == "No implementado"].groupby("Sector").size(),
    "Con indicador aprobado": sv[sv["Con indicador aprobado"]].groupby("Sector").size(),
    "Compartidos con otro sector": sv[sv["Varios sectores"]].groupby("Sector").size(),
}).fillna(0).astype(int)
servicios["Indicadores de servicio"] = srv.groupby("Sector").size().reindex(servicios.index).fillna(0).astype(int)
servicios = orden(servicios.reset_index().rename(columns={"index": "Sector"}))
assert set(srv.Sector) <= set(servicios.Sector), "un sector con indicadores no tiene servicios a cargo"

detalle = orden(b[["Código", "Nivel", "OP", "Indicador", "Entidad", "Sector"] + [f"Semáforo {a}" for a in ANIOS]
                  + [f"Nivel {a}" for a in ANIOS]])
criterios = pd.DataFrame([
    ("Sector", "Cada entidad se asigna a su sector con sus organismos adscritos y programas (02_insumos/sectores.yaml): "
               "MIMP con el Programa Nacional Warmi Ñan (antes AURORA); PCM con SERVIR y el INEI; MINJUSDH con el INPE; "
               "MVCS con COFOPRI y SENCICO; MINCETUR con PROMPERÚ; PRODUCE con FONDEPES; MIDAGRI con la ANA; MIDIS con "
               "Juntos. El JNE, la ONPE, el Poder Judicial y el Ministerio Público van aparte: no son sectores del "
               "Poder Ejecutivo.", "Decisión del usuario (2026-12-04)"),
    ("Nivel de avance", "El de la semaforización de los reportes de seguimiento (numeral 2.4 del informe): alto, medio o "
                        "bajo, con la marca de posible falla de planeación cuando el avance supera 150 % o no llega a "
                        "15 %. Un indicador sin meta, sin valor o sin sentido definido no tiene nivel.",
     "Reportes de seguimiento de la PNIG"),
    ("Servicios por sector", "Un servicio con varios responsables cuenta en cada uno de sus sectores; por eso la suma de "
                             "los servicios por sector supera 52.", "Equipo evaluador"),
    ("Lectura", "Descriptiva, no un ranking: los sectores tienen distinto número de indicadores, solo tienen indicador "
                "los servicios con protocolo aprobado y un nivel alto con posible falla de planeación indica una meta mal "
                "fijada antes que un buen desempeño.", "Equipo evaluador"),
], columns=["Elemento", "Criterio", "Plano"])

hojas = [("Servicio 2025 por sector", t25), ("Con nivel por año", anual), ("Objetivo por sector", op_sec),
         ("Servicios por sector", servicios), ("Por indicador", detalle), ("Criterios", criterios)]
with pd.ExcelWriter(SALIDA, engine="openpyxl") as xw:
    for nombre, df in hojas:
        df.to_excel(xw, sheet_name=nombre, index=False)
        ws = xw.sheets[nombre]
        ws.freeze_panes = "B2"
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F3864")
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 60 if col[0].value in ("Indicador", "Criterio") else 14
print(t25.to_string(index=False))
print(anual.to_string(index=False))
print(servicios.to_string(index=False))
print("Salida:", SALIDA)
