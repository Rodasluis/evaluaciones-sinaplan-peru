# ADR-018. Informe y presentaciones en tiempo pasado (PNIG derogada)

**Fecha:** 2026-11-18 · **Estado:** aprobada por el usuario

## Contexto
- **Observación de la DGIGND:** la PNIG perdió vigencia el 25 de diciembre de 2025 (criterio de la OGAJ, ADR-015 y
  ADR-016), así que los productos deben referirse a ella en pasado. Ejemplo del usuario: «De los siete enfoques
  transversales, solo el de género se operacionaliza con amplitud» pasa a «se operacionalizó».
- **Archivos para enviar:** en la carpeta administrativa (`Para enviar`), el usuario dejó el Word del informe y una
  presentación de 11 láminas. El Word tenía dos ediciones suyas:
  - en el resumen, el formulario de seguimiento de la OMEP, sin el conteo de segmentos codificados;
  - un pie de página más breve.
- **Pedidos del usuario:**
  - pasar a pasado lo que corresponde a la PNIG;
  - mejorar la presentación, sobre todo sus dos últimas láminas;
  - agregar al Word la barra de desplazamiento vertical.

## Decisión
1. **Criterio verbal** (equipo evaluador):
   - **Pasado:** lo que la PNIG fue, tuvo, previó y estableció, y cómo se implementó, midió, condujo y articuló en
     2019–2025. Incluye los servicios, los protocolos, las fichas, los indicadores y sus reportes, el PEMIG, la CONAIG y
     la rectoría.
   - **Presente:**
     - los hechos actuales: las brechas persisten, el diagnóstico conserva vigencia, las normas vigentes;
     - lo que hace el propio informe y su metodología;
     - las definiciones y escalas, y la evidencia de la literatura;
     - el análisis de la transición;
     - las recomendaciones;
     - las citas textuales.
2. **Informe** (decisión del usuario: en el código y regenerado):
   - unos 300 cambios en `informe_cierre.py`, `sintesis_hallazgos.py`, `informe_evidencia.py`,
     `informe_referencias.py` y `figuras_informe.py`;
   - en `04_analisis/seguimiento_recomendaciones/valoracion_recomendaciones.csv`, el estado de las recomendaciones
     previas al cierre;
   - las dos ediciones del usuario se llevan al código;
   - se regeneran el seguimiento de recomendaciones, la triangulación, las figuras con texto y el informe, que Word
     termina.
3. **Preguntas** (decisión del usuario):
   - pasan a pasado las que describen la PNIG: D2, D3, D4, D5, D6 e I4 (`config.yaml`);
   - quedan en presente D1 (vigencia actual), D7 (nuevo marco) e I5 (capacidades actuales);
   - I1 a I3 ya estaban en pasado.
4. **Presentaciones e infografía** (decisión del usuario: también las del repositorio):
   - la completa se edita sobre el archivo (19 cambios);
   - la resumida y la infografía se regeneran con sus scripts.
5. **Presentación de 11 láminas de `Para enviar`**, editada sobre el archivo:
   - 75 cambios a pasado en las láminas 2 a 9 y en sus notas;
   - lámina 10, rehecha en el estilo institucional de las láminas 2 a 9: tres columnas por aspecto, cada
     recomendación con su unidad responsable y su plazo (Tabla 25) y un recuadro de quién responde y cuándo;
   - lámina 11, rehecha como cierre: tres mensajes finales en pasado sobre el fondo de la portada;
   - la versión anterior y la del Word están en `informe_borradores_anteriores\2026-11-18_antes-tiempo-pasado\`.
6. **Barra de desplazamiento:** la barra vertical (y el panel de navegación) es una opción de Word en cada equipo, no
   del documento; se probó con Word que el archivo no la guarda. En una instalación normal aparece sola; si no, se
   activa en Archivo > Opciones > Avanzadas > Mostrar.

## Verificación
- **Diff del texto del informe:** solo cambian verbos y las dos ediciones del usuario. Las únicas cifras distintas son
  los números de página de los índices (el informe pasa de 213 a 214 páginas).
- **Auditorías:**
  - la de estilo, sin observaciones nuevas;
  - la del anexo técnico rearmado, sin problemas (208 archivos, 0 posibles datos personales).
- **Pruebas:** 58 en verde. La referencia del piloto se recapturó por el texto del informe, tres figuras, dos libros
  y un CSV.
- **Presentaciones:** las tres pasan la validación y se revisaron renderizadas; la de 11 láminas, sin `effectLst`
  duplicados.
- **SHA-256 de lo que quedó en `Para enviar`:**
  - Word: `7bf1c6abba85850b539bad927a69bb321760ff89f160646d83b703f5866d26b5`;
  - presentación: `272fe09f924d92d0424185103210187d82f4076eba38c95f228cbca9f262b16a`.

## Adenda (ronda 42, 2026-11-18): recomendaciones para una política derogada
- **Observación del usuario:** el capítulo 7 empezaba con «Por tratarse del cierre de una política que será sustituida», y
  algunas recomendaciones estaban redactadas como si la PNIG siguiera vigente.
- **Criterio** (equipo evaluador): las recomendaciones siguen en presente (punto 1), pero se dirigen a la nueva política y
  a la transición. Lo que se refiere a la PNIG va en pasado: sus servicios, los protocolos que quedaron en trámite y las
  entidades que prestaban los servicios.
- **Informe** (`informe_cierre.py`, regenerado y terminado con Word):
  - introducción del capítulo 7: la PNIG fue derogada tácitamente desde el 25 de diciembre de 2025, por incompatibilidad
    de su objeto con la Ley N.° 32535 (MIMP, 2026e). Por eso las recomendaciones no se dirigen a ella, sino a la
    formulación de la Política Nacional de Igualdad de Oportunidades entre Mujeres y Hombres y a la transición;
  - cierre del capítulo 7 y tema de transición del resumen y del capítulo 6: «los protocolos que quedaron en trámite»,
    «los servicios que no se implementaron» y «el mecanismo que asuma las funciones de la CONAIG»;
  - recomendaciones 6, 9, 10, 12 y 15:
    - los servicios de la PNIG se incorporan a la nueva política;
    - el gasto que se identifica es el de los servicios de la nueva política;
    - la matriz de compromisos se elabora con las entidades que prestaban los servicios y se orienta a la nueva
      política y a la transición.
- **Sin cambio:**
  - «componentes a preservar»: según la OGAJ, los contenidos compatibles con la ley siguen ejecutándose;
  - «temas vigentes»: las brechas persisten;
  - la pregunta D1, que sigue en presente.
- **Presentaciones e infografía:**
  - resumida: textos breves en `presentacion_resumida.py`, regenerada;
  - completa: cinco frases de la lámina 16, editadas sobre el archivo. Como sumaban una línea, las tres tarjetas se
    alargaron 0,35 in y la nota bajó lo mismo;
  - infografía: «La nueva política debe reemplazar a la PNIG» pasa a «La Ley N.° 32535 dispuso una nueva política en
    reemplazo de la PNIG; las funciones de la CONAIG, cuyo objeto se agotó, requieren un nuevo mecanismo de
    articulación»;
  - presentación de 11 láminas de `Para enviar`: cinco frases de la lámina 10 y una de las notas de la 9.
- **Word de `Para enviar`:**
  - se rearmó desde el informe del repositorio, con la denominación que el usuario fijó para esos archivos;
  - Word actualizó los índices (214 páginas);
  - el diff de texto con la versión anterior muestra solo los cambios de esta adenda;
  - las versiones anteriores están en `informe_borradores_anteriores\2026-11-18_antes-recomendaciones-derogada\`.
- **Verificación:**
  - pruebas: 58 en verde; la referencia del piloto se recapturó solo por el texto del informe;
  - anexo técnico rearmado: 208 archivos, 0 problemas;
  - las presentaciones pasan la validación, sin `effectLst` duplicados, y se revisaron renderizadas.
- **SHA-256 de lo que quedó en `Para enviar`:**
  - Word: `398ef36a4100a86d5f17dcddbc92aa78d12ea3f43b7d473ab441c158a387643d`;
  - presentación: `85cac02d272ee00b1c9ca146a855ac869ea4cf386a452175b7422702bd777191`.
