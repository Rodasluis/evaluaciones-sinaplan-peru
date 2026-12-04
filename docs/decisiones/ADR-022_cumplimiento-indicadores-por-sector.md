# ADR-022. Análisis del cumplimiento de los indicadores por sector, sin preguntas nuevas

**Fecha:** 2026-12-04 · **Estado:** ejecutado; recaptura de la referencia del piloto y commit pendientes de la
aprobación del usuario

## Contexto
A la OMEP le pidieron que el cuerpo del informe incluyera el análisis del cumplimiento de los indicadores por sector. El
informe ya analizaba los indicadores de objetivo (numeral 5.1, I2-H1 a I2-H3) y los de servicio en conjunto (I2-H4),
pero no su desagregación por sector.

## Planos
- **CEPLAN:** el nivel de avance es el de la semaforización de los reportes de seguimiento (numeral 2.4 del informe).
  No agregar preguntas es una decisión del usuario, no un requisito del CEPLAN.
- **Quien pide el informe:** el análisis por sector en el cuerpo del informe.
- **Usuario (2026-12-04):**
  - no se agregan preguntas: el análisis va dentro de la pregunta I2, que ya analizaba los indicadores de servicio;
  - agrupación por sector:
    - el MIMP con el Programa Nacional Warmi Ñan (antes AURORA, que se nombra Warmi Ñan);
    - la PCM con SERVIR y el INEI;
    - el MINJUSDH con el INPE;
    - cada sector con sus organismos adscritos y programas;
    - el JNE, la ONPE, el Poder Judicial y el Ministerio Público, aparte, porque no son sectores del Poder Ejecutivo;
  - las conclusiones incluyen una conclusión sobre este análisis.
- **Equipo evaluador:**
  - la lectura es descriptiva y no un ranking;
  - un nivel con posible falla de planeación se lee como meta mal fijada;
  - un servicio con varios responsables cuenta en cada sector.

## Decisión
1. **Datos:**
   - agrupación en `02_insumos/sectores.yaml`;
   - `src/analisis_pnig/rev_ind_5_cumplimiento_sector.py` escribe `REV_IND_5_cumplimiento_sector.xlsx`, que en el
     anexo técnico se publica como `Cumplimiento_indicadores_sector.xlsx`. Tiene las hojas: indicadores de servicio
     por sector y nivel 2025, indicadores con nivel por año, indicadores de objetivo por sector, servicios por sector y
     estado, detalle y criterios.
2. **Informe:**
   - **numeral 5.3 nuevo, «Cumplimiento de los indicadores por sector»:** método, I2-H4, tabla y figura de 2025,
     tabla por año, indicadores de objetivo por sector, cruce con los servicios y su estado, y el hallazgo nuevo I2-H5
     (indicio, como I2-H4);
   - «Otros resultados» y «Perspectivas» pasan a 5.4 y 5.5;
   - la conclusión de la I2 y el resumen agregan una oración;
   - el capítulo 6 tiene un apartado «Cumplimiento de los indicadores por sector»;
   - las entidades del consolidado se muestran con su nombre vigente (Warmi Ñan).
3. **Valoraciones:** sin cambios. Los hallazgos pasan a 39: 21 sólidos, 8 con respaldo parcial y 10 indicios.

## Resultados (2025)
- **Sectores con todos sus indicadores de servicio con nivel de avance:** 8 de 14 (MINEDU, MTPE, PRODUCE, MINCETUR,
  MIDAGRI, MIDIS, JNE y ONPE), con entre 1 y 4 indicadores cada uno.
- **MIMP:** 15 de los 49 indicadores, con niveles alto, medio y bajo.
- **Indicadores sin valor:** en el MINSA (2 de 2), el MINJUSDH (2 de 4), la PCM (3 de 7) y el MIMP (1 de 15).
- **Posible falla de planeación:** 9 de los 39 niveles.
- **Sin ningún indicador aprobado:** 4 sectores u organismos con servicios a cargo (MEF, MINAM, MININTER y Ministerio
  Público).

## Productos actualizados
- **Repositorio:**
  - informe regenerado con Word (216 páginas), auditoría sin observaciones y anexo técnico rearmado;
  - presentación resumida e infografía, regeneradas;
  - presentación completa, lámina 4 (fila de la I2), editada sobre el archivo.
- **Carpeta administrativa** (respaldo en `informe_borradores_anteriores\2026-12-04_antes-cumplimiento-por-sector\`):
  - Word de «Para enviar» con la nota del CEPLAN (216 páginas);
  - presentación de 11 láminas de «Para enviar», láminas 2 y 9 editadas sobre el archivo;
  - copia con control de cambios en capas, con 2835 revisiones, 84 comentarios y 0 pares con problema; reemplaza la
    del 2026-12-02 que registra ADR-021;
  - matriz de levantamiento con las páginas al día.

## Adenda (2026-12-04, tarde): numeral repetido y versión final de la carpeta administrativa
- **Corrección:** al renumerar el capítulo 5 quedaron dos numerales 5.5. «Factores que influyeron en los resultados»
  pasa a 5.6 y «Elementos críticos al cierre» a 5.7 (`informe_cierre.py`). Se regeneraron el informe (216 páginas) y
  el anexo técnico. También se rehicieron la copia con control de cambios para la DGIGND (en capas, 0 pares con
  problema) y la matriz de levantamiento.
- **Versión final de la carpeta administrativa** («Informe de evaluacion PNIG vf.docx»):
  - el 2026-12-03 se guardó en la carpeta administrativa una versión con ediciones de fondo sobre la del 2026-12-02;
    entre ellas, la D1 como eficacia, cinco enfoques con base normativa, los resultados frente a la meta 2025, el
    apartado «Resultados al término del periodo» y 17 recomendaciones;
  - **decisión del usuario:** agregarle este análisis sin tocar esas ediciones. Entraron el numeral 5.3 con sus tablas,
    su figura y el I2-H5, el apartado de conclusión (después de «Resultados al término del periodo»), la fila de la I2
    en la tabla de conclusiones, los 39 hallazgos, la oración del resumen, el Anexo 2 y los nombres de Warmi Ñan. Los
    rótulos llevan campos SEQ y los renumeró Word;
  - resultado: 217 páginas, con 31 tablas y 58 figuras. Hay una copia con control de cambios a nombre del usuario, y
    la versión final pasó a ser el Word de «Para enviar».
- **Divergencia:** el informe del repositorio y la versión pública no tienen las ediciones de la versión final. Por
  decisión del usuario, llevarlas al código queda para otra ronda.
- **Figura 11 de la versión final (valoración y confianza):** rotulaba la D1 como pertinencia y la D5 como calidad
  técnica, aunque la Tabla 4 de esa versión las cambió a eficacia y a coherencia (calidad técnica). Se rehízo con los
  rótulos de la Tabla 4 y se reemplazó la imagen en la versión final, en el Word de «Para enviar» y en la copia con
  control de cambios (respaldo en `informe_borradores_anteriores\2026-12-04_antes-figura-11\`). Las valoraciones y la
  confianza de los hallazgos ya coincidían. La figura del repositorio conserva sus rótulos hasta que se lleven al código
  las ediciones de la versión final.

## Adenda 2 (2026-12-04, noche): efecto no previsto, hallazgos de la D2 y copia para la DGIGND
- **Efecto no previsto (I5-H4):**
  - **Problema:** al crear el 5.3, el numeral «Otros resultados» quedó con un solo párrafo, el hallazgo I5-H4 (efecto
    no previsto del servicio 4.3.5), aunque la respuesta a la I5 ya lo citaba.
  - **Decisión del usuario:** el I5-H4 pasa al final del 4.6, con la I5. El capítulo 5 queda de 5.1 a 5.6 (5.4
    Perspectivas, 5.5 Factores y 5.6 Elementos críticos).
  - **Remisión:** el numeral de factores remite al 4.6, para que los resultados sigan mencionando el efecto no previsto,
    como pide la Tabla A7.1 de la guía (p2.1.2).
  - **Dónde se aplicó:** en el código (`informe_cierre.py` y `sintesis_hallazgos.py`) y en la versión final. Se
    regeneraron el informe y el anexo técnico, y se recapturó la referencia del piloto.
- **Hallazgos D2-H2 y D2-H3 en la versión final:**
  - **Problema:** la edición del 2026-12-03 quitó sus párrafos del numeral de la D2. También quitó la cláusula de las
    fallas de estimación de la síntesis del diseño y de la conclusión de la D2. Sin embargo, la respuesta a la D2 y la
    tabla de conclusiones los siguen citando, y el informe dice que cada hallazgo es un párrafo en recuadro con su nota.
  - **Decisión del usuario:** restituir los dos párrafos con sus notas, tomados de la versión de la que partió la
    edición. La síntesis y la conclusión quedan como las dejó la edición.
- **Copia con control de cambios para la DGIGND y matriz de levantamiento:**
  - **Decisión del usuario:** se arman sobre la versión final y no sobre el informe del repositorio, para que terminen
    en lo que se envía.
  - **Respuestas ajustadas,** con el visto bueno del usuario (cinco):
    - la de la evidencia: el resumen de la versión final ya no explica la regla, así que la respuesta remite al 2.4;
    - las dos de las fallas de estimación: remiten al D2-H3, en el numeral 5.4;
    - la de la duración de las entrevistas: ese párrafo pasó de «Enseñanzas del proceso de evaluación» al 2.6;
    - la de la CONAIG en las conclusiones: dice «segunda citación», como el texto.
  - **Matriz:** la fila de las entrevistas remite al 2.6.
- **Resultado:**
  - **Versión final:** 217 páginas y 39 hallazgos con párrafo y nota. Es también el Word de «Para enviar», y su copia con
    control de cambios se rehízo frente a la versión del 2026-12-03.
  - **Copia para la DGIGND:**
    - 42 observaciones con su respuesta y 0 pares con problema;
    - la autoría de la DGIGND se conserva;
    - Word la abre sin reparar.
  - **Matriz:** con la página de las 42 observaciones.
  - **Respaldo:** en `informe_borradores_anteriores\2026-12-04_antes-i5h4-y-dgignd-sobre-vf\`.
