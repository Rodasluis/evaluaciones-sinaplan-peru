"""Presentación resumida de los resultados de la evaluación de la PNIG (2019–2025): ocho láminas con el
estilo del MIMP Lab, para exposiciones breves y para leerse sin expositor (pedidos del usuario del 2026-11-17,
ADR-016).

Cada lámina de contenido abre con una bajada (K.bajada) que dice qué muestra y qué concluye. La evaluación se presenta
como culminada: sin próximos pasos (informe validado por la DGIGND el 2026-11-17).

Las cifras se leen de las mismas fuentes que el informe (sintesis_hallazgos.cifras(), hallazgos, valoraciones y libros
de 04_analisis), para que coincidan con el informe, la presentación completa y la infografía. Como la presentación
completa, el script sirve para la primera versión: después, la presentación se edita a mano sobre el archivo del
repositorio (CLAUDE.md), no se regenera.

Uso (desde la raíz del repositorio):
    uv run python src/analisis_pnig/presentacion_resumida.py
Salida: evaluaciones/pnig_2026/06_informe/2026_mimp-ogmepgd_presentacion-resumida-resultados-evaluacion-cierre-pnig.pptx
"""
import os
import sys
from pathlib import Path

import pandas as pd
import os as _os, sys as _sys  # noqa: E401
_sys.path.insert(0, _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), ".."))  # src/, núcleo
from nucleo.config import cargar as _cargar_config  # noqa: E402
EVAL = _cargar_config().raiz

sys.path.insert(0, os.path.dirname(__file__))
_SKILL = Path(__file__).resolve().parents[2] / ".claude" / "skills" / "presentacion-evaluacion" / "scripts"
sys.path.insert(0, str(_SKILL))

import componentes as K  # noqa: E402
from mimp_lab_deck import GOLD, GREEN, PETROL, RED, TEAL, VIOLET, MimpLabDeck  # noqa: E402

import informe_cierre as IC  # noqa: E402
import sintesis_hallazgos as S  # noqa: E402
from docx_mimp import comillas, fmt_num  # noqa: E402
from presentacion_resultados import TEMA  # noqa: E402

SALIDA = f"{EVAL}/06_informe/2026_mimp-ogmepgd_presentacion-resumida-resultados-evaluacion-cierre-pnig.pptx"
q = lambda t: comillas(t)[0]
# explicación breve de cada recomendación (resumen de su texto en el informe, capítulo 7)
EXPLICA = {
    "temas vigentes": "retomar las brechas que no se cerraron",
    "enfoques": "operacionalizar los que la PNIG solo mencionó",
    "coherencia": "cada lineamiento con servicio, protocolo e indicadores",
    "evidencia": "priorizar los servicios con evidencia abundante",
    "priorización": "acotar problema y servicios a lo factible",
    "articulación horizontal": "ordenar los servicios que la PNIG compartía con otras políticas",
    "alineamiento": "explicitar el vínculo con la PGG 2026–2031 y el PESEM",
    "indicadores": "fichas con línea de base y desagregación",
    "lineamientos sin servicio": "definir responsable y medio de verificación",
    "gestión del conocimiento": "conservar la documentación de la PNIG",
    "componentes a preservar": "incorporar en la nueva política los servicios que se implementaron",
    "transición normativa": "usar la matriz de incompatibilidades e informar al CEPLAN",
    "asignación de recursos": "identificar el gasto de cada servicio de la nueva política",
    "capacidades": "retener capacidades ante la rotación de personal",
}


def main():
    C = S.cifras()
    H = S.hallazgos(C)
    V = S.valoraciones(C)
    g = C["grd"]
    n = len(g)
    est = "Estado asignado (preliminar)"
    nombre_serv = dict(zip(g["Código"].map(str), g["Servicio"]))
    documentos = len(pd.read_csv("docs/fuentes/inventario_fuentes.csv"))
    asign = int((g["Asignación presupuestal identificable"] == "Sí").sum())
    sin_prot = n - C["serv_prot_si"]
    noimpl = C["serv_noimpl_cod"]
    red, sinc, amp = len(C["brechas_reduce"]), len(C["brechas_sincambio"]), len(C["brechas_amplia"])
    parc = sum(v[0] == "Parcial" for v in V.values())
    insu = sum(v[0] == "Insuficiente" for v in V.values())
    conf = pd.Series([h["confianza"] for h in H]).value_counts()
    w4 = (d_cw := 11.49 - 0.6) / 4

    d = MimpLabDeck()
    # 1. portada
    d.cover("Evaluación de la PNIG (2019–2025)", "Resultados de la evaluación · versión resumida",
            unidad="Oficina General de Monitoreo, Evaluación de Políticas y Gestión Descentralizada · OMEP",
            fecha="Diciembre de 2026")

    # 2. qué se evaluó y cómo
    s = d.content("Qué se evaluó y cómo", icon="investigacion", accent=TEAL)
    y = K.bajada(d, s, q("Se evaluó el diseño y la implementación de la Política Nacional de Igualdad de Género en todo "
                         "su periodo, de 2019 a 2025."))
    for i, (num, etq, col) in enumerate([
            (str(IC.NP), f"preguntas de evaluación: {IC.NP_D} sobre el diseño y {IC.NP - IC.NP_D} sobre la "
                         f"implementación", TEAL),
            (str(n), "servicios de los 6 objetivos prioritarios, a cargo de entidades de los tres niveles de gobierno",
             GOLD),
            (str(documentos), f"documentos revisados (normas, planes e informes) y {C['rev_fuentes']} estudios sobre "
                              f"los servicios", VIOLET),
            (str(len(H)), f"hallazgos: {conf.get('Sólido', 0)} sólidos, {conf.get('Con respaldo parcial', 0)} con "
                          f"respaldo parcial y {conf.get('Indicio', 0)} indicios", GREEN)]):
        K.tarjeta_cifra(d, s, d.M + i * (w4 + 0.2), y, w4, 1.95, num, etq, col)
    d.icon_bullets(s, d.M, y + 2.2, d.CW, 2.0, [
        ("documento", GOLD, q("Seis instrumentos: revisión documental, entrevistas a la OGPPM, la OGMEPGD y la DGIGND, "
                              "reportes de las entidades, coherencia y alineamiento, indicadores y recursos, y revisión "
                              "de evidencia.")),
        ("check", VIOLET, q("Cada hallazgo indica su confianza: sólido si lo respaldan dos o más fuentes de origen "
                            "independiente; con respaldo parcial si coinciden con discrepancias; indicio si tiene un "
                            "solo origen.")),
    ], size=12.5, gap=0.75)

    # 3. mensajes principales
    s = d.content("Mensajes principales", icon="objetivo", accent=GOLD)
    y = K.bajada(d, s, q("La PNIG respondía a brechas que no se cerraron, y sus servicios se implementaron en parte."))
    for i, (num, etq, col) in enumerate([
            (f"{C['serv_impl']} de {n}", f"servicios implementados; {C['serv_parc']} lo estuvieron en parte y "
                                         f"{C['serv_noimpl']} no se implementaron", GOLD),
            (str(C["brechas_n"]), f"brechas del diagnóstico no se cerraron: {red} se redujeron y {amp} se amplió",
             TEAL),
            (f"{C['op_mejora']} de {C['op_ind']}", "indicadores de objetivo prioritario mejoraron frente a su línea de "
                                                   "base", GREEN),
            (f"0 de {IC.NP}", f"preguntas alcanzan una valoración satisfactoria: {parc} parciales y {insu} insuficiente",
             RED)]):
        K.tarjeta_cifra(d, s, d.M + i * (w4 + 0.2), y, w4, 1.95, num, etq, col)
    d.icon_bullets(s, d.M, y + 2.2, d.CW, 2.1, [
        ("alerta", RED, q(f"{sin_prot} de los {n} servicios siguieron sin protocolo aprobado, aunque la comisión de alto "
                          f"nivel (CONAIG) acordó cada año culminarlos.")),
        ("crecimiento", GREEN, q(f"El reporte oficial no tuvo valor 2025 para {C['op_sinvalor_2025']} de los "
                                 f"{C['op_ind']} indicadores; esta evaluación estimó los que pudo con microdatos.")),
        ("idea", VIOLET, q("La DPIGND, a cargo de la conducción desde 2023, ejecutó casi todo su presupuesto; según "
                           "la DGIGND, la conducción no contó con los recursos necesarios.")),
    ], size=12.5, gap=0.62)

    # 4. valoración de las preguntas
    s = d.content(f"Valoración de las {IC.NP_TXT} preguntas", icon="check", accent=VIOLET)
    y = K.bajada(d, s, q("Satisfactoria: el atributo se cumple; parcial: hay avances con vacíos; insuficiente: no se "
                         "cumple en lo crítico."))
    filas = []
    for p in S.PREGUNTAS:
        hs = [h for h in H if h["pregunta"] == p]
        filas.append([p, TEMA[p], S.PREGUNTAS[p][0], V[p][0], K.resumen_confianza([h["confianza"] for h in hs])])
    K.tabla_valoracion(d, s, filas, y=y, h=4.2)

    # 5. implementación de los servicios
    s = d.content("Implementación de los servicios", icon="engranaje", accent=GREEN)
    y = K.bajada(d, s, q(f"{C['serv_impl']} de los {n} servicios se implementaron y {len(noimpl)} no llegaron a "
                         f"implementarse."))
    filas = []
    for op, x in g.groupby("OP"):
        e_ = x[est].value_counts()
        filas.append([op.replace("OP.0", "OP"), str(len(x)), str(int(e_.get("Implementado", 0))),
                      str(int(e_.get("Implementado parcialmente", 0))), str(int(e_.get("No implementado", 0))),
                      str(int((x["Protocolo aprobado"] == "Sí").sum()))])
    e_ = g[est].value_counts()
    filas.append(["Total", str(n), str(int(e_.get("Implementado", 0))), str(int(e_.get("Implementado parcialmente", 0))),
                  str(int(e_.get("No implementado", 0))), str(C["serv_prot_si"])])
    K.tabla_estado(d, s, filas, y=y, h=3.3)
    d.text(s, d.M, y + 3.42, 6.6, 0.95, q(f"OP: objetivo prioritario. Implementado: al menos dos de tres componentes "
           f"(protocolo aprobado, recursos identificados en el MEF, que se hallaron para {asign} de {n} servicios, e "
           f"indicadores con valor) y ejecución en 2024 o 2025."), size=10, color=PETROL)
    K.caja(d, s, d.M + 6.95, y, d.CW - 6.95, 4.3, "Qué explica el resultado", [q(t) for t in [
        f"El protocolo aprobado fue el componente que más separó a los servicios implementados de los parciales; "
        f"{sin_prot} servicios no lo tuvieron.",
        f"No se implementaron {IC.lista_es(noimpl)}: siguieron en diseño o solo tuvieron acciones preparatorias.",
        "Las entidades atribuyeron las dificultades al presupuesto, al contexto externo y al personal.",
    ]], GOLD, size=11.5)

    # 6. recomendaciones
    s = d.content("Recomendaciones", icon="documento", accent=TEAL)
    recs = IC.recomendaciones(C, nombre_serv)
    y = K.bajada(d, s, q(f"{len(recs)} recomendaciones para la formulación de las políticas públicas, a manera de "
                         f"lecciones aprendidas, cada una con su responsable y su plazo (informe, capítulo 7)."))
    grupos = {}
    for r in recs:
        tema, sub = r[0].split(":", 1)
        sub = sub.strip()
        grupos.setdefault(tema.strip(), []).append(f"{sub[0].upper()}{sub[1:]}: {EXPLICA[sub.lower()]}.")
    cols = [{"titulo": f"{t} ({len(v)})", "icon": {"Diseño": "idea", "Implementación": "engranaje"}.get(t, "datos"),
             "items": [q(x) for x in v]} for t, v in grupos.items()]
    d.columns(s, y, 4.25, cols, body_size=10.5, header_size=12, header_h=0.55)

    # 7. qué deja la evaluación
    s = d.content("Lecciones que deja la evaluación", icon="idea", accent=VIOLET)
    y = K.bajada(d, s, q("Las lecciones de la PNIG sirven para formular las políticas públicas: diagnóstico, servicios "
                         "con protocolo, medición y recursos identificables."))
    w2 = (d.CW - 0.3) / 2
    for i, (titulo, texto, col) in enumerate([
            ("Un problema que no se cerró", f"Las {C['brechas_n']} brechas que motivaron la PNIG no se cerraron: "
                                            f"{red} se redujeron, {sinc} no cambiaron de forma significativa y {amp} "
                                            f"se amplió.", TEAL),
            ("Servicios con protocolo", f"{C['serv_impl']} servicios estuvieron implementados; contar con protocolo "
                                        f"aprobado fue lo que más separó a los implementados de los parciales.",
             GREEN),
            ("Lo que hay que fortalecer", f"Los protocolos ({sin_prot} servicios no los tuvieron), los indicadores con "
                                          f"línea de base y el seguimiento de los lineamientos sin servicio.", GOLD),
            ("Recursos y memoria", "Identificar en el presupuesto el gasto de cada servicio y de su conducción, y "
                                   "conservar la documentación de seguimiento de la PNIG.", VIOLET)]):
        x = d.M + (i % 2) * (w2 + 0.3)
        yy = y + (i // 2) * 2.15
        K.caja(d, s, x, yy, w2, 1.95, titulo, [q(texto)], col, size=12)

    # 8. cierre
    d.closing("Gracias", pie="OGMEPGD · OMEP · Diciembre de 2026")
    d.save(SALIDA)
    print("Presentación resumida:", SALIDA, f"({len(d.prs.slides)} láminas); ancho de tarjeta {w4:.2f} in sobre "
          f"{d_cw:.2f}")


if __name__ == "__main__":
    main()
