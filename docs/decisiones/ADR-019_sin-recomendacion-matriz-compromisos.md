# ADR-019. Sin la recomendación de la matriz de compromisos

**Fecha:** 2026-11-18 · **Estado:** aprobada por el usuario

## Contexto
- **Matriz de recomendaciones:** tenía 16 recomendaciones. La 15 («Seguimiento y evaluación: compromisos») pedía:
  - elaborar con las entidades la matriz de compromisos de esta evaluación (Tabla 6 de la Guía de seguimiento y
    evaluación), dentro de los 30 días de aprobado el informe, y registrar su cumplimiento;
  - trasladar a la nueva política las recomendaciones de diseño pendientes de las evaluaciones anteriores.
- **Pedido del usuario** (2026-11-18): quitar esa recomendación.

## Planos
- **CEPLAN:** la guía pide la matriz de compromisos (Tabla 6) en el paso 10. En `docs/marco/matriz_requisitos_ceplan.csv`
  es el requisito RQ06, obligatorio y pendiente. Quitar la recomendación no cambia esa exigencia.
- **Equipo evaluador:** la PNIG perdió vigencia el 25 de diciembre de 2025 (ADR-015 y ADR-016), y las recomendaciones se
  dirigen a la nueva política y a la transición (ADR-018).
- **Decisión del usuario:** el informe no recomienda elaborar la matriz de compromisos.

## Decisión
1. **Informe** (`informe_cierre.py`, regenerado y terminado con Word):
   - se quita la recomendación, y la de gestión del conocimiento pasa a ser la 15;
   - quedan 15: 7 de diseño, 6 de implementación y 2 de seguimiento y evaluación. La DGIGND participa en 14 y la
     OGMEPGD está a cargo de 1;
   - en la sección de las recomendaciones de las evaluaciones anteriores se quita «acompañar las recomendaciones de esta
     evaluación con una matriz de compromisos cuyo cumplimiento se registre»;
   - la otra mitad de la recomendación quitada (trasladar las recomendaciones de diseño pendientes) ya está en esa misma
     sección y en las recomendaciones 3 y 8.
2. **Sin cambio:** el hallazgo de que la matriz de compromisos de la PNIG se elaboró una sola vez, en 2023, porque es un
   hecho del periodo.
3. **Matriz de requisitos:** RQ06 sigue pendiente, con la nota de que el informe no la recomienda.
4. **Presentaciones e infografía:**
   - resumida e infografía: regeneradas (los conteos salen de la matriz);
   - completa: lámina 16 editada sobre el archivo;
   - presentación de 11 láminas de `Para enviar`: láminas 9, 10 y 11 y sus notas (15 recomendaciones, 2 de seguimiento y
     evaluación, la OGMEPGD a cargo de 1 y los plazos sin el de los 30 días).
5. **Word de `Para enviar`:** se rearmó desde el informe del repositorio, con la denominación de esos archivos, y Word
   actualizó los índices (214 páginas).
6. **Ediciones que faltaban en el Word anterior:** el código del commit `b787535` ya tenía dos ediciones que el Word de
   esa ronda no recogía, y este informe las incluye:
   - en el resumen, «Como la PNIG perdió vigencia por derogación tácita y la Ley N.° 32535 dispuso su sustitución»;
   - en la recomendación 10, «las entidades que tenían esos servicios a su cargo».

## Verificación
- **Pruebas:** 58 en verde; la referencia del piloto se recapturó solo por el texto del informe.
- **Diff del texto del Word de `Para enviar`:** solo la recomendación quitada, los conteos, la frase de la sección de las
  recomendaciones anteriores y las dos ediciones del punto 6. Los índices conservan su paginación.
- **Anexo técnico rearmado:** 208 archivos, 0 problemas.
- **Presentaciones:** las tres pasan la validación y se revisaron renderizadas.
- **Respaldo:** las versiones anteriores de `Para enviar` están en
  `informe_borradores_anteriores\2026-11-18_antes-quitar-compromisos\`.
- **SHA-256 de lo que quedó en `Para enviar`:**
  - Word: `5769a1d6fb2c4040ca644797005660631c82d9c5d944314b2d244caac03ab506`;
  - presentación: `8aa5819b717ddc1b5dd63ad4083af5811163fab489809760749f3e191fbc5112`.
