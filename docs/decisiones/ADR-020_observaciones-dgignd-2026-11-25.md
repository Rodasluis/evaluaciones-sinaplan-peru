# ADR-020. Levantamiento de las observaciones de la DGIGND al informe de evaluación (revisión del 25-11-2026)

**Fecha:** 2026-12-01 · **Estado:** plan aprobado por el usuario el 2026-11-30; ejecutado; recaptura de la referencia y commit pendientes de su aprobación

## Contexto
- **Revisión de la DGIGND:** el Word «Informe de Evaluación de Cierre PNIG 25-11» (carpeta administrativa, fuera del
  repositorio) trae 42 comentarios de cuatro revisores, 675 cambios con control de cambios y siete instrucciones escritas
  en el texto («ELIMINAR EL CUADRO», «ADECUAR SIN CONSIDERAR LA LEY 32535», etc.). Los revisores se identifican por su
  función, sin nombres.
- **Criterio del usuario:** lo que la DGIGND indica quitar, se quita.
- **Decisiones del usuario (2026-11-30):**
  1. denominación: el 2026-11-30 se decidió mantener «evaluación de cierre», justificada con el texto literal de la
     Guía de seguimiento y evaluación (p. 73); el 2026-12-01 el usuario decidió retirarla, como recomendó la DGIGND
     (ver «Denominación»);
  2. la conducción se mide con la meta de la DPIGND desde 2023; de 2019 a 2022 no puede separarse de la meta de la
     DGIGND;
  3. los servicios del OP6 que solo tuvieron acciones preparatorias o conexas se reclasifican como no implementados,
     con el criterio aplicado al 6.4.1;
  4. los cambios se hacen en el código y se regenera (como en el ADR-018).

## Planos
- **CEPLAN:** la Guía de seguimiento y evaluación (p. 73) prevé la evaluación de cierre cuando la política va a ser
  actualizada o reemplazada por una nueva estrategia; no prevé el supuesto de pérdida de vigencia. La Guía de Políticas
  Nacionales (p. 67) admite lineamientos sin servicio y lista enfoques que deben considerar los servicios.
- **DGIGND:** observa que la Guía no prevé la pérdida de vigencia y que no corresponde un informe de cierre; pide quitar
  el análisis de la transición, la correspondencia con la Ley N.° 32535 y la pregunta D7
  (la PNIOMH aborda otro problema público y no es continuidad de la PNIG); dirigir las recomendaciones a las políticas
  públicas en general; medir la conducción con la DPIGND; corregir responsables, quórum y desagregación; considerar
  solo instrumentos internacionales vinculantes.
- **Equipo evaluador y usuario:** las decisiones 1 a 4; los identificadores de los hallazgos no se renumeran tras las
  supresiones (quedan huecos: D1-H4, D4-H2, D7-H1, D7-H2 e I5-H2), para conservar la traza con las guías de entrevista
  y el anexo técnico.

## Decisión
1. **Supresiones:** el análisis de la transición (instrumentos de 2026), la correspondencia con la Ley N.° 32535, la
   pregunta D7 con su numeral 3.2 y sus dos figuras, el párrafo de los mecanismos y Oficiales para la Igualdad, las
   recomendaciones sobre el destino de los protocolos y sobre el mecanismo que asumiría las funciones de la CONAIG, la
   denominación «de cierre» con la cita de la Guía en el 2.1 y las demás supresiones marcadas. La sección 3 se renumera (3.2 a 3.7).
2. **Preguntas:** quedan 11 (6 de diseño y 5 de implementación). D1 pregunta en qué medida se resolvió el problema
   público; D4, I4 e I5 se reformulan como propuso la DGIGND.
3. **Redacción:** «Decreto Supremo» y «Resolución Ministerial» completos (también en los textos que vienen de los libros
   de datos, en una pasada final sobre el Word); «conducción» por «rectoría» donde se marcó; condicional pasado en la
   situación futura deseada; «no se cerraron» por «persisten».
4. **Recomendaciones:** se dirigen, a manera de lecciones aprendidas, a la formulación de las políticas públicas; se
   agrega una sobre los lineamientos sin servicio (comentarios 1778 y 1855). CEPLAN-64 pasa de «sin objeto» a «no
   implementada».
5. **Verificaciones:**
   - responsables conciliados con el anexo 5 del Decreto Supremo N.° 008-2019-MIMP y las precisiones de la DGIGND:
     23 entidades de la PNIG y 2 por protocolo (PROMPERÚ y FONDEPES); 16 servicios del MIMP
     (`02_insumos/estado_servicios.yaml`, claves `responsables` y `responsables_por_protocolo`);
   - 6.2.1, 6.3.3 y 6.3.5 pasan a no implementados tras releer los informes LIO 2019–2025; el 6.3.4 sigue parcial;
   - conducción con la meta de la DPIGND (2023–2025), con la figura y la tabla rehechas;
   - quórum: la ayuda memoria no lo registra; se consigna la precisión de la DGIGND (segunda citación) junto a lo que
     dijo en la entrevista;
   - «264 departamentos»: eran 26 ámbitos de inferencia del INEI; se nombran como ámbitos;
   - desagregación: no era campo obligatorio de la ficha; deja de calificarse como atributo crítico;
   - instrumentos internacionales: solo la CEDAW y la Convención de Belém do Pará;
   - Ley N.° 32535 y educación sexual integral: nota al pie con la Sexta Disposición Complementaria Final.
6. **Inserciones de la DGIGND**, con su atribución: papel de la DGIGND, la DPIGND y la OMEP; propósito de los protocolos;
   explicación de los servicios 5.2.1 y 6.4.1; fechas de la CONAIG; enseñanza sobre el presupuesto de los servicios.
7. **No adoptados, con sustento:** «se solicitó información nueva» (contradice el 2.1 aceptado; se quitó la frase sin
   afirmar lo contrario; el usuario confirmó el 2026-12-02 que no se pidió información nueva); «evaluación de culminación» (se escribió «esta
   evaluación»); «informa» con «et al.»;
   «Metaanálisis» para un metametaanálisis; el nombre del servicio 2.1.1, que es literal del decreto.

## Denominación (2026-12-01)
- **Decisión del usuario:** el informe deja de denominarse «de cierre», como recomendó la DGIGND (comentarios 349 y 665).
  Revierte la decisión 1 del 2026-11-30.
- **Cambios:** portada (`config/portada.yaml`), pie y propiedades del Word, resumen ejecutivo («Este informe presenta la
  evaluación de la PNIG»), numeral 2.1 sin la denominación ni la cita de la Guía, y 2.2 («esta evaluación»). También el
  anexo técnico, la infografía y las presentaciones resumida y completa (esta, editada sobre el archivo).
- **Lo que no cambia:** «al cierre» cuando indica el fin del periodo (por ejemplo, «al cierre de 2025»); los nombres de
  archivo y de los módulos (`informe_cierre.py`, `…-evaluacion-cierre-pnig.*`); la tipología `cierre` del repositorio,
  que es la estructura metodológica de la evaluación; y el `titulo` de `config.yaml`, que alimenta los instrumentos ya
  aplicados (guías de entrevista, formulario y memorandos), emitidos con ese nombre.
- **`Para enviar`:** conserva la nota al pie sobre la respuesta pendiente del CEPLAN al Oficio N.° D000418-2026-MIMP-OGPPM
  (ronda 41).

## Verificación
- **Informe:** 11 preguntas, 38 hallazgos (21 sólidos, 8 con respaldo parcial y 9 indicios), 14 recomendaciones;
  servicios 24 implementados, 23 parciales y 5 no implementados. Word actualizó los índices (206 páginas tras retirar «de cierre»); 0 términos
  internos y 0 problemas de formato; la auditoría del informe no deja tablas ni figuras sin análisis.
- **Anexo técnico:** rearmado; 206 archivos revisados, 0 problemas y 0 posibles datos personales.
- **Pruebas:** 54 de 58 en verde. Las 4 que fallan son de la referencia del piloto (huellas de libros, CSV y figuras, y
  texto del informe), que cambian por este levantamiento; se recaptura solo con la aprobación del usuario. Las cifras
  clave de `test_referencia_pnig.py`, `test_equivalencia_pnig.py` y `test_nucleo.py` se actualizaron (estados 24/23/5,
  confianza 21/8/9, 10 parciales y 1 insuficiente, 57 figuras, 11 preguntas).
- **Presentaciones e infografía:**
  - completa: editada sobre el archivo (16 láminas; sale la de D7), validada y revisada renderizada;
  - resumida e infografía: regeneradas sin la transición; la infografía cambia ese bloque por las lecciones aprendidas;
  - `Para enviar`: Word rearmado desde el informe con la nota del CEPLAN sobre la denominación y presentación de 11
    láminas editada sobre el archivo, validadas. Respaldo de las versiones anteriores en
    `informe_borradores_anteriores\2026-12-01_antes-observaciones-dgignd\`.
- **Respuesta a la DGIGND** (carpeta administrativa):
  - copia con control de cambios (1727 revisiones) con las 42 respuestas firmadas por el usuario; dos comentarios
    duplicados por la comparación se retiraron; rehecha el 2026-12-01 con las respuestas 349 y 665 sobre la
    denominación;
  - matriz de levantamiento (Excel): 42 observaciones con su acción, su estado y la página del informe nuevo, y una hoja
    de cambios no adoptados con su sustento.
- **Documentos de la carpeta administrativa:** el resumen (estructura, metodología y presupuesto) y la presentación de
  indicadores se rearmaron con la conducción de la DPIGND y los responsables conciliados.
- **SHA-256 de lo que quedó en `Para enviar`:**
  - Word: `6f3f771135fd00d21ed76e370a6bb0b8e0e52e1b042a0765c5be635fc4bf22ab` (2026-12-01, sin «de cierre»; la versión
    anterior está en `informe_borradores_anteriores\2026-12-01_antes-quitar-de-cierre\`);
  - presentación: `24110c2d027b9721791f196129692aa559d4bf32a63da250f6efb7a8ed63a957`.

## Ajustes posteriores (2026-12-01 y 2026-12-02)
- **Ajustes del usuario (ADR-021):**
  - la evidencia se clasifica por su cantidad, ponderada por el diseño, en lugar de su «solidez» (comentarios 445 y
    1541);
  - el 1.7 explica el alineamiento (627), con la figura 7 rediseñada;
  - una nota al pie define los ámbitos de inferencia (1215 y 1223);
  - las figuras de los servicios muestran los criterios que cumple cada uno;
  - las respuestas van en voz impersonal explicativa;
  - la copia con control de cambios conserva el autor de los cambios de la DGIGND.
- **Versiones anteriores:** en `informe_borradores_anteriores\2026-12-02_antes-ajustes-usuario\`.
- **Siete aportes de la DGIGND que no habían quedado (2026-12-02):** al revisar la copia en capas aparecieron siete
  cambios con control de cambios de la DGIGND que no estaban en el informe ni en la hoja de no adoptados. Por decisión
  del usuario se incorporan con su redacción en lo posible:
  1. nota al pie del resumen sobre qué es un servicio implementado, precisada con la ejecución en 2024 o 2025;
  2. nota al pie del 1.1 con el número y la fecha del Informe N.° D000926-2026-MIMP-OGAJ;
  3. nota al pie del 2.4 sobre por qué solo 6 de los 13 indicadores tuvieron valor en 2025: por precisión del
     usuario, sobre todo porque al cierre del reporte de seguimiento aún no se publicaban los resultados de la ENDES,
     fuente de 4 de los 7 indicadores sin valor;
  4. en el hallazgo D5-H2, los indicadores de los protocolos incluidos como «complementarios» en 2025, con el texto
     de la DGIGND y sin atribución (pedido del usuario), sin «del PEMIG, y no», que la DGIGND también había quitado;
  5. en el D5-H3, «conocer el servicio y»;
  6. tildes en las denominaciones del MEF del Anexo 3, con nota;
  7. descripción de la ayuda memoria de la CONAIG en el Anexo 10 «al 2025», sin cambiar el registro de fuentes.
