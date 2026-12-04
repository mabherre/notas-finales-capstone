# Notas finales Capstone

**Abrir la app:** https://mabherre.github.io/notas-finales-capstone/

Aplicación web para registrar la evaluación de la Fase 3 (presentación final) de Capstone, calcular **CP4 (30%)** y la nota final **CE1 (100%)**. Funciona en GitHub Pages; los evaluadores **no necesitan cuenta**: entran con su nombre y un PIN.

Los datos se guardan en una planilla de Google Sheets de la docente responsable, a través de un pequeño script (Google Apps Script).

## Cómo funciona
- Un docente carga el *registro de calificaciones* (.xlsx) con las hojas «Registro de calificaciones», «GRUPOS», «Docente» y «Comisión». Los alumnos se unen a su grupo por el RUT sin dígito verificador; los que no tienen grupo no se consideran.
- Cada docente o miembro de comisión elige su nombre y la primera vez crea un PIN (4 a 8 dígitos). Desde ahí ese nombre solo se usa con ese PIN, así no hay registros duplicados.
- El evaluador elige un grupo y marca el nivel de logro de los 7 indicadores para cada integrante. Cuando todo está marcado puede **registrar las notas**; después ya no se pueden cambiar (un docente puede reabrirlas).
- Se pueden cargar **varias planillas** (por ejemplo, distintas secciones) y elegir con cuál trabajar en la barra «Planilla». Cada planilla tiene sus propias notas; el PIN de cada evaluador sirve para todas.
- En el resumen, cada grupo tiene el botón **«Limpiar notas del grupo»**, que borra las notas de todos sus evaluadores para volver a registrarlas.
- Solo los docentes ven el resumen (el servidor no entrega notas a la comisión) y exportan a Excel: una hoja por grupo con el formato de la rúbrica y fórmulas.

## Cálculo
- Puntaje por evaluador = Σ ponderación × (100% / 60% / 30% / 0%); nota según la tabla ESCALA_IEP (60% = 4,0).
- CP4 = 70% promedio docentes + 30% promedio comisión, redondeado a un decimal (editable en «Cargar planilla»).
- CE1 = 20% CP1 + 20% CP2 + 30% CP3 + 30% CP4, redondeado a un decimal.

## Instalación (una vez, unos 5 minutos)
1. **Crear la planilla y el script**
   - Crea una planilla nueva en Google Sheets (por ejemplo «Notas Capstone – datos»).
   - Menú **Extensiones → Apps Script**. Borra lo que aparece y pega todo el contenido de [`apps-script/Code.gs`](apps-script/Code.gs).
   - En la línea `const CLAVE_ADMIN = 'CAMBIA-ESTA-CLAVE';` escribe una clave tuya. Guarda (ícono de disquete).
2. **Publicarlo como aplicación web**
   - Botón **Implementar → Nueva implementación**. En «Tipo» elige **Aplicación web**.
   - *Ejecutar como*: **Yo**. *Quién tiene acceso*: **Cualquier usuario**.
   - Pulsa **Implementar**, autoriza los permisos con tu cuenta Google y copia la **URL de la aplicación web** (termina en `/exec`).
3. **Conectar la página**: pega esa URL en [`config.js`](config.js) en lugar de `PEGAR_AQUI_LA_URL_DEL_SCRIPT`.
4. **Primera carga**: abre la página, ve a «Cargar planilla», escribe la clave de administración y sube el registro de calificaciones.

### Actualizar el script a una versión nueva
Abre la planilla → **Extensiones → Apps Script**, reemplaza todo el código por el nuevo [`apps-script/Code.gs`](apps-script/Code.gs) **y vuelve a escribir tu clave en `CLAVE_ADMIN`**. Guarda y luego **Implementar → Gestionar implementaciones → ✏️ Editar → Versión: Nueva versión → Implementar**. La URL no cambia. Las notas ya guardadas se conservan (la versión 2 las pasa automáticamente a la primera planilla).

Si más adelante cambias el código del script, usa **Implementar → Gestionar implementaciones → Editar → Nueva versión** para que la URL siga siendo la misma.

## Dónde quedan los datos
En la planilla de Google se crean las hojas:
- **Evaluaciones**: una fila por evaluador y alumno, con el nivel de cada indicador, puntaje, nota y fecha.
- **Evaluadores**: nombres que ya crearon PIN (el PIN se guarda cifrado). Para que alguien cree un PIN nuevo, un docente usa «Liberar» en la página.
- **Cursos**: una fila por planilla cargada (nombre, fecha y datos del curso). La columna «Planilla» de Evaluaciones indica a cuál pertenece cada nota.

## Archivos
- `index.html`: la aplicación.
- `config.js`: URL del servidor.
- `apps-script/Code.gs`: el servidor (Google Apps Script).
