"""Revisión de evidencia: cantidad y dirección de la evidencia de un tipo de intervención y su plausibilidad.

Cantidad de evidencia (ADR-021, decisión del usuario del 2026-12-01, que reemplaza la «solidez» del Anexo 6 de la nota):
cada estudio incluido de contexto comparable suma un puntaje según su diseño (por defecto, 2 una revisión sistemática o
metaanálisis y 1 una evaluación experimental o cuasi experimental; los demás estudios no suman) y el puntaje del tipo
decide el nivel (por defecto, abundante desde 6, moderada desde 2 y escasa por debajo). La regla solo cuenta y pondera
lo encontrado: no juzga la calidad de los estudios ni exige que sus resultados sean favorables, porque la revisión leyó
sobre todo los resúmenes. La dirección de los resultados se informa aparte.
"""
PESOS_POR_DEFECTO = {"Revisión sistemática": 2, "Experimental": 1, "Cuasi experimental": 1}
NIVELES_POR_DEFECTO = ((6, "Abundante"), (2, "Moderada"), (0, "Escasa"))
SIN_EVIDENCIA = "Sin evidencia identificada"


def parametros(escala=None):
    """Pesos y niveles de la escala `cantidad_evidencia` de config.yaml (o los valores por defecto)."""
    escala = escala or {}
    pesos = dict(escala.get("pesos") or PESOS_POR_DEFECTO)
    niveles = tuple((float(n["desde"]), n["nivel"]) for n in escala["niveles"]) if escala.get("niveles") \
        else NIVELES_POR_DEFECTO
    return pesos, tuple(sorted(niveles, reverse=True))


def puntaje(g, pesos=None):
    """Suma de los pesos de los estudios de contexto comparable (columnas comparable y diseno)."""
    pesos = pesos or PESOS_POR_DEFECTO
    comp = g[g.comparable]
    return int(sum(float(pesos.get(d, 0)) for d in comp.diseno))


def cantidad_evidencia(g, pesos=None, niveles=None):
    """g: estudios incluidos de un tipo, con las columnas comparable, diseno y direccion.
    Devuelve (nivel, dirección, puntaje)."""
    pesos = pesos or PESOS_POR_DEFECTO
    niveles = niveles or NIVELES_POR_DEFECTO
    if not len(g):
        return SIN_EVIDENCIA, "", 0
    p = puntaje(g, pesos)
    nivel = next(n for desde, n in sorted(niveles, reverse=True) if p >= desde)
    comp = g[g.comparable]
    base = comp[[float(pesos.get(d, 0)) > 0 for d in comp.diseno]]
    base = base if len(base) else g
    dirs = base.direccion[base.direccion != "Sin estimación"]
    if dirs.empty:
        direccion = "sin estimación de efectos"
    elif (dirs == "Favorable").all():
        direccion = "favorable"
    elif dirs.isin(["Nulo", "Desfavorable"]).all():
        direccion = "nula o desfavorable"
    else:
        direccion = "mixta"
    return nivel, direccion, p


def plausibilidad(nivel, direccion, pertinencia):
    if nivel == SIN_EVIDENCIA:
        return nivel
    texto = f"{nivel}, {direccion}" if direccion else nivel
    return texto + (" (evidencia parcial)" if pertinencia == "Parcial" else "")
