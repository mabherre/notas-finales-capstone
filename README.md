# Notas finales Capstone

**Abrir la app:** https://claude.ai/artifact/4P1HofHN8R5bqbynKtWTsv

Aplicación para registrar la evaluación de la Fase 3 (presentación final) de Capstone, calcular **CP4 (30%)** y la nota final **CE1 (100%)**.

## Cómo funciona
- Se carga el *registro de calificaciones* (.xlsx) con las hojas «Registro de calificaciones», «GRUPOS», «Docente» y «Comisión». Los alumnos se unen a su grupo por el RUT sin dígito verificador; los que no tienen grupo no se consideran.
- Cada docente o miembro de comisión se identifica una sola vez (su nombre queda ligado a su cuenta), elige un grupo y marca el nivel de logro de los 7 indicadores para cada integrante. Cuando todo está marcado puede registrar las notas.
- Solo los docentes ven el resumen y exportan a Excel (una hoja por grupo, con fórmulas).

## Cálculo
- Puntaje por evaluador = Σ ponderación × (100% / 60% / 30% / 0%) y nota según la tabla ESCALA_IEP (60% = 4,0).
- CP4 = 70% promedio docentes + 30% promedio comisión, redondeado a un decimal.
- CE1 = 20% CP1 + 20% CP2 + 30% CP3 + 30% CP4, redondeado a un decimal.

## Acceso
La app guarda los datos en la base compartida de la página de claude.ai. Cada evaluador necesita una cuenta de claude.ai y una invitación como **Editor** en la página.

`index.html` es el código fuente de la página publicada.
