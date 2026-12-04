# ADR-021. Cantidad de evidencia, alineamiento explicado, ámbitos, criterios por servicio y control de cambios en capas

**Fecha:** 2026-12-02 · **Estado:** ejecutado; recaptura de la referencia del piloto y commit pendientes de la
aprobación del usuario

## Contexto
- El usuario revisó la versión levantada con las observaciones de la DGIGND (ADR-020) y pidió, el 2026-12-01, siete
  ajustes.
- **Respuesta a la DGIGND:**
  - redactar las respuestas en lenguaje claro y explicativo, no como respuesta de IA;
  - marcar los cambios del equipo a nombre de quien firma;
  - conservar el autor original de los cambios que propuso la DGIGND.
- **Informe:**
  - listar los tipos de servicio y su criterio de agrupación;
  - quitar los paréntesis de «pandemia» y «personal»;
  - dejar de llamar «sólida» a la evidencia;
  - explicar el alineamiento y rediseñar la figura 7;
  - explicar los ámbitos territoriales;
  - mostrar en las figuras de servicios los criterios que cumple cada uno.

## Planos
- **CEPLAN:**
  - la Guía de políticas nacionales define el alineamiento vertical como el que busca vincular «los objetivos
    prioritarios de la política nacional con los ejes y lineamientos u otros elementos expresados en la PGG, la que a
    su vez se vincula con el PEDN» (CEPLAN, 2024b, p. 63);
  - no fija una escala para clasificar la evidencia sobre los servicios.
- **DGIGND:**
  - pregunta qué concepto es la evidencia «sólida» (comentario 445) y advierte que puede ser subjetiva (comentario
    1541);
  - pide definir «amplio» (627) y corregir los «264 departamentos» (1215 y 1223);
  - pide considerar solo instrumentos internacionales vinculantes (6427), indicar los tipos de servicio (372) y
    precisar el personal (406).
- **Usuario y equipo evaluador (2026-12-01):**
  - la evidencia se clasifica por su cantidad, ponderada por el tipo de estudio;
  - la confianza de los hallazgos conserva sus nombres;
  - los instrumentos no vinculantes quedan fuera y la figura 7 se rediseña;
  - las respuestas van en voz impersonal explicativa.

## Decisión
1. **Cantidad de evidencia (reemplaza la solidez del Anexo 6 de la nota).**
   - **Puntaje:** suman los estudios incluidos de contexto comparable:
     - 2 cada revisión sistemática o metaanálisis;
     - 1 cada evaluación experimental o cuasiexperimental;
     - 0 los estudios descriptivos y las revisiones narrativas.
   - **Niveles:** abundante con 6 puntos o más, moderada con 2 a 5, escasa con 0 o 1, sin evidencia identificada sin
     ningún estudio.
   - **Qué no juzga:** la calidad de los estudios ni si sus resultados son favorables, porque la revisión leyó sobre
     todo los resúmenes. La dirección y la pertinencia siguen como atributos aparte.
   - **Dónde vive:** los pesos y los niveles están en `config.yaml` (escala `cantidad_evidencia`) y la regla en
     `nucleo.evidencia.cantidad_evidencia`. El instrumento genérico, la tipología de diseño, la plantilla y las pruebas
     la usan.
   - **Resultado:** 14 abundante, 7 moderada y 3 escasa (antes 13 sólida, 8 moderada y 3 limitada).
   - **Los niveles son un mínimo:** el puntaje cuenta solo las fuentes extraídas. En la búsqueda, 274 registros
     pertinentes quedaron identificados y no extraídos, porque con la regla anterior no cambiaban la clasificación.
     Con la regla de cantidad podrían elevar el puntaje de los tipos con evidencia moderada o escasa, y el informe lo
     dice en el numeral 2.4. Los motivos de no extracción se reescribieron en esos términos.
   - **Pregunta de las entrevistas:** conserva el texto con que se aplicó, que hablaba de solidez.
2. **Confianza de los hallazgos.** Mantiene «sólido», «con respaldo parcial» e «indicio». El numeral 2.4 aclara que
   mide el número de fuentes de origen independiente que coinciden, no la profundidad de la lectura de cada fuente.
3. **Tipos de servicio.**
   - El resumen da el criterio de agrupación (lo que entregan y la causa o el efecto del problema público que
     atienden) y, en nota al pie, la lista de los 24 tipos.
   - El numeral 2.3 agrega la población a la que se dirigen y que cada servicio pertenece a un solo tipo.
4. **Paréntesis.** Se reescriben sin paréntesis las frases de la pandemia y del personal (resumen y numeral 3.1).
5. **Alineamiento.**
   - **Numeral 1.7:** se reescribe con la definición del CEPLAN, la escala con un ejemplo directo y uno indirecto, y
     el resultado en lugar de «amplio»: 44 de 48 relaciones (92 %) con correspondencia.
   - **Detalle del resultado:** los objetivos y los instrumentos que lo explican, y las 4 relaciones sin
     correspondencia con su motivo.
   - **Alineamiento declarado:** las 17 relaciones que la PNIG declaró en 2019 (14 consistentes).
   - **Instrumentos internacionales:** por qué solo los vinculantes.
   - **Figura 7:** pasa de una matriz de dos columnas a dos tarjetas, una por convención, con el artículo, el inicio
     de su texto literal y la correspondencia de cada objetivo.
6. **Ámbitos de inferencia.**
   - En la primera mención (hallazgo D1-H5), una nota al pie explica qué es un ámbito de inferencia y cuáles son los
     26.
   - Las fuentes son las fichas técnicas de la ENAHO 2025, p. 10, y de la ENDES 2025, p. 8 (INEI, 2025b), y la
     publicación de brechas de género del INEI (2025a, p. 15), que define Lima Metropolitana y Región Lima.
7. **Criterios por servicio (figuras 22 a 27).**
   - **Matriz por objetivo:** cada servicio, agrupado por lineamiento, lleva un check en cada criterio que cumple:
     protocolo aprobado, recursos identificables, indicador con valor reportado, ejecución en 2019–2025 y ejecución en
     2024 o 2025. Al final, su estado.
   - **Indicador sin valor:** el aprobado que nunca tuvo valor se marca «aprobado, sin valor». Era el caso del 6.3.1:
     tiene protocolo y ejecución en 2024, pero cumple un solo componente y queda como implementado parcialmente. La
     figura anterior resaltaba «indicador vigente», que no es criterio de la escala.
   - **Servicios ajustados:** los 8 con ajuste por lectura cualitativa fijan su ejecución en `estado_servicios.yaml`,
     y `rev_doc_estado_servicios.py` comprueba que el estado ajustado salga de la regla con esa ejecución.
8. **Control de cambios en capas** (`src/nucleo/capas_revisiones.py`).
   - **Por qué no basta Word:** «Comparar» pierde al autor de los cambios pendientes. «Combinar» los conserva, pero
     no registra los rechazos del equipo (prueba sintética del 2026-12-01), de modo que al aceptar todo no se obtiene
     la versión final.
   - **Flujo:**
     1. `aceptar` deja el texto con los cambios del revisor aceptados (A0);
     2. `comparar_word.ps1` marca los cambios del equipo frente a A0, a nombre de quien firma;
     3. `inyectar` reinserta cada cambio de texto del revisor con su autor y su fecha. Una inserción no adoptada queda
        como inserción del revisor eliminada por el equipo, y las filas eliminadas se reinsertan como filas
        eliminadas.
   - **Comprobaciones:** aceptar todo da la versión final y rechazar todo, el texto revisado. Los cambios de formato
     del revisor no se reinyectan.
   - **Autoría:** el nombre de quien firma se pasa solo en la llamada.

## Verificación
- **Informe:**
  - 212 páginas, con índices actualizados por Word;
  - 14 recomendaciones, 0 términos internos y 0 problemas de formato;
  - la auditoría no deja leyendas sin párrafo de análisis (58);
  - en el texto ya no queda «sólida» para la evidencia: las dos menciones restantes son resultados de los propios
    estudios;
  - «sólido» queda solo en la confianza de los hallazgos, definido.
- **Anexo técnico:** rearmado; la auditoría revisó 207 archivos, con 0 problemas y 0 posibles datos personales.
- **Pruebas:** 56 de 60 en verde.
  - Las 4 que fallan son de la referencia del piloto: huellas de libros, CSV y figuras, y texto del informe.
  - Cambian por esta decisión y se recapturan solo con la aprobación del usuario.
  - La prueba nueva `test_capas_revisiones` cubre el flujo en capas con un caso sintético.
- **Presentaciones e infografía:**
  - completa (láminas 7 y 15) y de 11 láminas de «Para enviar» (láminas 10 y 11): editadas sobre el archivo,
    validadas y revisadas renderizadas;
  - resumida e infografía: regeneradas.
- **Respuesta a la DGIGND** (carpeta administrativa; respaldo en
  `informe_borradores_anteriores\2026-12-02_antes-ajustes-usuario\`):
  - las 42 respuestas, en voz impersonal explicativa;
  - copia con control de cambios en capas:
    - 2786 revisiones tras incorporar los siete aportes de la DGIGND que faltaban (ADR-020, ajustes posteriores), 84
      comentarios (42 de la DGIGND y 42 respuestas) y 0 pares con problema;
    - de la DGIGND se reubicaron 319 inserciones, 347 eliminaciones, 10 marcas de párrafo y 3 filas;
    - Word la abre sin reparar;
    - al aceptar todo da la versión final;
    - al rechazar todo, el texto revisado, salvo los resultados de campos (índices y números de figuras y tablas) y
      las imágenes de las dos figuras eliminadas por la DGIGND, que Word ya no trae en la base de su comparación;
  - Word de «Para enviar» con la nota del CEPLAN (212 páginas);
  - matriz de levantamiento con las respuestas nuevas.
