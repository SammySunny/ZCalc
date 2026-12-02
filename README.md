# ZCalc

Hoja de cálculo **instalable** (PWA) que funciona sin conexión en Windows y Linux, compatible con archivos de
Excel y LibreOffice Calc.

- Grilla de 1.048.576 filas × 16.384 columnas, dibujada en Canvas (fluida con cientos de miles de filas).
- Cerca de 400 funciones (SUM, IF, VLOOKUP, XLOOKUP, SUMIFS, fechas, financieras, estadísticas…) con
  recálculo automático, referencias entre hojas, nombres definidos y referencias absolutas ($A$1, F4).
- Edición como en Excel: escribir directamente, F2, Alt+Enter, Ctrl+Enter, señalar referencias con el mouse
  o las flechas mientras se escribe una fórmula, autocompletado de funciones con ayuda en castellano.
- Selección, Ctrl+flechas, copiar/cortar/pegar (con Excel y Calc incluidos), pegar valores, controlador de
  relleno con series (1, 2, 3…, fechas, "Ítem 1"), Ctrl+D / Ctrl+R, autosuma.
- Deshacer/rehacer hasta 500 pasos de datos, formato y estructura.
- Formato: fuente, tamaño, negrita, cursiva, subrayado, tachado, colores, relleno, bordes, alineación,
  ajuste de texto, combinar celdas, formatos de número (moneda, %, fechas, personalizados), formato
  condicional (comparaciones, texto, escala de colores), inmovilizar paneles, ancho/alto y autoajuste.
- Varias hojas: insertar, duplicar, renombrar, mover y eliminar.
- Archivos: abrir y guardar **.xlsx** (con formato), **.ods** y **.csv**; abrir también .xls y .xlsb.
  Imprimir o exportar a **PDF**. Lista de copias de archivos abiertos/guardados en documentos recientes.
- Buscar y reemplazar, Ir a, zoom, estadísticas de la selección en la barra de estado.
- **Datos:** ordenar por varios criterios, filtros por valores o condiciones, validación (listas desplegables,
  enteros, decimales, fechas y longitud del texto), quitar duplicados, ocultar y mostrar filas/columnas.
- **Análisis (fase 6):** gráficos de columnas, líneas, torta y dispersión; tablas dinámicas actualizables en
  ZCalc; vista previa de impresión, orientación, papel, área, ajuste al ancho y encabezados repetidos.
- **Modo oscuro** (interruptor arriba a la derecha o *Ver → Modo oscuro*): fondos negros, bordes y detalles en
  `#00FFBC`. Es solo visual: los archivos guardados, impresos o exportados a PDF no cambian.

## Usar

Abrí **https://sammysunny.github.io/ZCalc/** en **Firefox**, **Chrome** o **Edge**.

**Instalar como aplicación:** botón **Instalar** de la barra de herramientas o menú
*Archivo → Instalar ZCalc como aplicación*. Si el navegador permite mostrar su instalador desde la página,
se abre directamente; de lo contrario, aparece una guía adaptada al dispositivo.
El aviso nativo de Chrome se captura desde el inicio de la página, incluso mientras cargan las fuentes,
y se conserva para el siguiente toque en **Instalar**. Si aparece mientras la guía está abierta, esta muestra
**Instalar ahora**. Cada aviso solo puede utilizarse una vez; si se cancela, Chrome decide cuándo ofrecer otro.

- abre en su propia ventana y funciona **sin conexión**;
- en Chrome/Edge se puede usar *Abrir con → ZCalc* sobre archivos .xlsx, .ods y .csv;
- *Guardar* (Ctrl+S) escribe directamente en el archivo abierto.

- **Chrome / Edge / Chromium:** instalación desde su icono o menú de aplicaciones.
- **Firefox en Windows:** botón de aplicaciones web en la barra de direcciones (Firefox 143+, o 150+
  para la versión de Microsoft Store). No utiliza `beforeinstallprompt`; la página solo puede indicar los pasos.
- **Chrome en Android:** el botón abre la confirmación nativa cuando Chrome la ofrece. Como alternativa,
  menú ⋮ → **Instalar y crear acceso directo** → Instalar (o «Añadir a pantalla de inicio», según la versión).
- **Firefox en Android:** menú ⋮ → Instalar / Añadir a pantalla de inicio (según la versión).
- **Firefox en Linux/macOS:** si la versión no ofrece instalación nativa, se puede seguir en una pestaña,
  instalar desde otro navegador o usar opcionalmente [PWAsForFirefox](https://addons.mozilla.org/firefox/addon/pwas-for-firefox/).
  Esta alternativa de terceros requiere una extensión **y un componente local**; ZCalc no los instala.
- **iPhone/iPad:** Compartir → Añadir a pantalla de inicio; si no aparece, abrir el enlace en Safari.

La disponibilidad de instalación depende del navegador y del sistema. La página no puede forzarla.
En navegadores sin acceso directo al sistema de archivos, *Guardar* descarga el archivo.
Las copias de Recientes pertenecen al navegador y perfil usados: guardá tus archivos para trasladarlos
a otro navegador. Los cambios nuevos sin guardar no se conservan al cerrar.

### Compartir archivos desde Android

Con ZCalc instalada desde Chrome, en un gestor de archivos o aplicación que comparta documentos:
seleccioná `.xls`, `.xlsx`, `.ods`, `.csv`, `.tsv` o `.txt` → **Compartir → ZCalc**.
Esto es una opción de **Compartir**, no un registro universal en «Abrir con».
Chrome/Android decide cuándo actualizar el registro de la app instalada. Si ZCalc no aparece, abrila con
conexión y cerrala/abrila nuevamente. Si sigue sin aparecer, guardá primero tus documentos y probá
reinstalar la PWA. No se garantiza esta integración en Firefox, iOS o accesos directos que no sean una PWA.

El POST de recepción se procesa en el service worker local y no se envía a GitHub. Se aceptan hasta 10 archivos,
20 MB por archivo y 50 MB en total. La bandeja temporal guarda como máximo tres envíos y descarta los vencidos
(una hora) cuando se usa. Cada envío se consume una sola vez. Si llegan varios archivos, podés elegir y
volver a los restantes desde **Archivo → Archivos compartidos** durante esa sesión. No se reemplaza trabajo
sin guardar sin confirmarlo. Después de abrir un compartido, la siguiente apertura normal vuelve a estar vacía.

### Manjaro / i3: rofi y dmenu

Una PWA instalada por Chrome suele registrar un `.desktop`, pero no un comando de terminal:
`rofi -show drun` busca aplicaciones y `rofi -show run` / `dmenu_run` buscan comandos en `PATH`.

Descargá [install-zcalc.py](https://sammysunny.github.io/ZCalc/linux/install-zcalc.py), revisalo y ejecutá:

```bash
python3 install-zcalc.py
```

No necesita sudo. Reutiliza el `.desktop` de ZCalc creado por Chrome, conservando su perfil.
Si hay varios perfiles, indicá cuál con `--desktop /ruta/al/acceso.desktop`.
Si no encuentra una PWA instalada, crea una ventana `Chrome --app` con el sitio (no equivale a instalar la PWA).
Genera exclusivamente:

- `~/.local/bin/zcalc`, para `dmenu_run` y `rofi -show run`.
- `${XDG_DATA_HOME:-~/.local/share}/applications/zcalc-launcher.desktop`, para `rofi -show drun`.

No modifica el navegador predeterminado, asociaciones MIME, perfiles de shell ni atajos de i3.
Para `dmenu`, `~/.local/bin` debe estar en el `PATH` **de la sesión i3**, no solo de una terminal:

```bash
export PATH="$HOME/.local/bin:$PATH"
```

Agregá esa línea al archivo de inicio que realmente cargue tu sesión y volvé a iniciar sesión.
Si la lista de dmenu quedó vieja, podés quitar únicamente `~/.cache/dmenu_run`.
Para deshacer esta integración sin desinstalar la PWA: `python3 install-zcalc.py --uninstall`.
Este lanzador no acepta archivos como argumentos; abrilos desde ZCalc o desde la asociación registrada
por Chrome en los sistemas que soporten `file_handlers`.

Los documentos se guardan solo en el dispositivo: nada se envía a ningún servidor.

### Apertura y cierre

- Cada apertura (app instalada o pestaña) empieza con una **planilla vacía**. La excepción es abrir
  expresamente un archivo desde el sistema operativo o desde Recientes.
- Se avisa al cerrar, recargar o abandonar la página si hay cambios sin guardar, incluido texto que todavía
  se está escribiendo. **Cancelar** conserva la ventana; confirmar descarta los cambios pendientes.
- El diálogo de cierre y sus botones son del navegador: la web no puede personalizar su texto.
  Requiere interacción previa y no está garantizado cuando un celular o el sistema termina el proceso.
  Guardá antes de salir; no hay autoguardado de borradores nuevos.
- **Recientes** mantiene la copia al abrir/guardar, no las ediciones posteriores sin guardar. Los borradores
  anteriores a esta versión no se eliminan, pero ya no se restauran automáticamente.
- Al cambiar de documento dentro de ZCalc, un diálogo propio permite descartar o cancelar si hay cambios.

### En celulares

La cabecera se adapta a pantallas de hasta 760 px: el botón **☰** abre los menús y sus subopciones
mediante toques, sin depender del mouse. La fila de acciones rápidas permite deshacer, rehacer y guardar;
**Formato** despliega u oculta las herramientas completas para dejar más espacio a la hoja.
Con el menú hamburguesa abierto, **Atrás** cierra el menú sin abandonar ZCalc, incluso con subopciones
desplegadas. Una vez cerrado, Atrás vuelve a su comportamiento habitual de navegación.

**Instalar** queda visible en la cabecera mientras no se esté usando la app en ventana independiente.
Además aparece un aviso pequeño, no modal, que abre la instalación o sus instrucciones según el navegador.
Al cerrarlo se oculta durante siete días; el botón de la cabecera sigue disponible.
En horizontal con poca altura se omite ese aviso para no tapar la hoja.

### Fórmulas

Los nombres de función van en inglés (como se guardan en los .xlsx): `=SUM(A1:A10)`, `=IF(B2>0,"Sí","No")`.
Los argumentos se pueden separar con coma o con punto y coma. El separador decimal es el punto.
Las fechas se escriben `dd/mm/aaaa`.

### Fuentes

Se incluyen Carlito, Caladea, Arimo, Tinos, Cousine, Comic Neue, Roboto y Gelasio, con variantes normal,
cursiva, negrita y negrita cursiva, para usarlas también sin conexión. Si falta una fuente del equipo,
el selector indica su alternativa: por ejemplo Calibri → Carlito, Cambria → Caladea y Consolas → Cousine.
El dibujo, el editor y la impresión usan la misma familia de reemplazo; los archivos guardados mantienen
el nombre original elegido. No se distribuyen fuentes propietarias de Windows.
Las licencias de las fuentes incluidas están en `public/licenses/`.

### Datos (fase 5)

- **Datos → Ordenar…**: revisá que el rango incluya todas las columnas relacionadas. Podés agregar criterios
  y decidir si la primera fila es un encabezado. Las fórmulas y los estilos acompañan a sus filas.
- **Datos → Filtro** (Ctrl+Mayús+L): activa las flechas en los encabezados. Cada flecha permite elegir
  valores, buscar o definir una condición. Los filtros de varias columnas se combinan.
- Al copiar datos filtrados se copian solo los valores visibles; las flechas del teclado saltan filas
  ocultas y la barra de estado calcula sobre las visibles. Para mover con Cortar, quitá antes el filtro.
- **Datos → Volver a aplicar filtro** actualiza el resultado después de editar datos.
- **Datos → Validación de datos…**: listas literales (`Sí,No`) o desde rangos (`=$A$1:$A$5`), límites,
  mensajes y errores que detienen o piden confirmación. Se valida al confirmar la edición (también desde
  la barra de fórmulas y con Ctrl+Enter). Pegar/rellenar y borrar con Supr no verifican las reglas.
- Para mostrar columnas o filas ocultas, seleccioná un rango que las incluya (también podés escribir
  `A:C` o `1:10` en el cuadro de nombres) y usá **Datos → Mostrar…**.
- `.xlsx` conserva validaciones, criterios básicos de filtros y filas/columnas ocultas.
  `.ods` y `.csv` no conservan filtros ni validaciones.

## Desarrollo

### Gráficos, tablas dinámicas e impresión (fase 6)

- **Insertar → Gráfico…** (`Alt+F1`): seleccioná un rango con categorías en la primera columna y series
  numéricas en las restantes. Dispersión requiere números en la primera columna; torta usa solo la primera
  serie y no admite negativos. Cada hoja admite hasta 20 gráficos de hasta 1000 filas y 12 series.
- **Insertar → Ver gráficos de la hoja…** (`F11`): ver, editar, eliminar, consultar los datos y descargar SVG.
  Se actualizan desde las celdas; «solo datos visibles» respeta los filtros y las filas ocultas.
  Los gráficos se muestran en su propio panel, no son objetos arrastrables sobre la grilla.
- **Datos → Crear tabla dinámica…**: elegí de uno a tres campos de filas, un campo de columnas opcional,
  un campo de valores y Suma / Recuento / Promedio / Mínimo / Máximo. Permite un filtro por valor exacto y
  usar solo filas visibles. El origen debe incluir una fila de encabezados. El resultado se crea en una
  **hoja separada**, con totales calculados desde los registros (no desde promedios parciales).
- **Datos → Actualizar tabla dinámica** o **Editar tabla dinámica…** en la hoja de resumen: incorpora los
  cambios del origen. Actualizar reemplaza las celdas y el formato de esa hoja; puede deshacerse.
  El rango es explícito: si agregás registros fuera de él, ampliá el origen al editar. Se permiten hasta
  500.000 celdas de origen y 100.000 celdas de salida, con hasta 10.000 grupos y 200 columnas.
- **Archivo → Imprimir / Exportar PDF…** (`Ctrl+P`): configurar A4/Carta, orientación, área (también selección),
  cuadrícula, ajuste al ancho, repetir encabezado e incluir gráficos. La vista previa se muestra dentro de
  ZCalc; la impresión y «Guardar como PDF» se confirman en el diálogo del navegador. Las opciones de ese
  diálogo pueden modificar el papel y la escala finales. No se repiten encabezados combinados verticalmente.
- **Mayús+F11** agrega una hoja y **Ctrl+1** abre el formato de número personalizado.

**Compatibilidad de análisis:** `.xlsx` exporta gráficos nativos con referencias y datos en caché;
Excel y Calc pueden mostrarlos. ZCalc reabre los gráficos que creó mediante sus metadatos propios y
conserva la configuración del resumen para poder actualizarlo. La tabla dinámica se exporta como
**celdas con sus resultados**, no como una tabla dinámica nativa de Excel.
Estos metadatos pueden perderse si otro editor vuelve a guardar el archivo. No se importan en general
gráficos o tablas dinámicas ajenos; al detectarlos se advierte que hay que conservar el original.
`.ods` y `.csv` guardan las celdas, pero no los gráficos ni la configuración del resumen.

### Ejecutar el proyecto

Requiere Node.js 22 o superior.

```bash
npm install
npm run dev          # servidor de desarrollo en http://localhost:5173
npm test             # pruebas unitarias (motor, archivos, formato)
python3 tests/linux_launcher_test.py # instalación Linux aislada en directorios temporales
npm run build        # compilación de producción en dist/
npm run test:e2e     # pruebas de punta a punta con Google Chrome (usa dist/)
npx playwright install firefox
npm run test:firefox # instalación guiada, archivos, offline y fuentes en Firefox real
VISUAL=1 npx playwright test tests/e2e/visual.spec.ts   # capturas y medición de rendimiento
```

Para usar el Chromium de Playwright en lugar de Google Chrome: `npx playwright install chromium` y
`PW_CHANNEL=chromium npm run test:e2e`.

### Estructura

| Carpeta | Contenido |
|---|---|
| `src/engine/` | Modelo del libro, deshacer/rehacer, estilos, combinaciones, formato de números, formato condicional (sobre HyperFormula) |
| `src/grid/` | Grilla en Canvas: geometría, dibujo, mouse, teclado y edición |
| `src/ui/` | Menús, barra de herramientas, barra de fórmulas, pestañas, diálogos |
| `src/io/` | Importar/exportar .xlsx (ExcelJS), .ods/.xls/.csv (SheetJS), impresión/PDF, archivos del disco |
| `src/storage/` | Copias de archivos abiertos/guardados y recientes en IndexedDB |
| `tests/unit/`, `tests/e2e/` | Pruebas con Vitest y Playwright |

## Publicar en GitHub Pages

El repositorio es [SammySunny/ZCalc](https://github.com/SammySunny/ZCalc) y GitHub Pages está configurado con
**Source: GitHub Actions**. Cada push a `main` ejecuta `.github/workflows/deploy.yml`: verifica tipos, corre las
pruebas unitarias y de punta a punta, compila y publica en https://sammysunny.github.io/ZCalc/.
Los pull requests solo ejecutan las pruebas.

Las actualizaciones se descargan y activan automáticamente. Se comprueban al abrir, cada 15 minutos con
la app visible y al recuperar conexión o volver a ella. No hace falta pulsar Actualizar.
Cada ventana se recarga automáticamente cuando está lista y no tiene cambios, edición, diálogos ni operaciones
de archivos pendientes. Si hay trabajo sin guardar, el reinicio espera hasta guardarlo o hasta la siguiente apertura;
una ventana limpia no fuerza el reinicio de otra con cambios. Es una recarga de la ventana web, no un reinicio
forzado del proceso del navegador. No se puede buscar actualizaciones mientras la aplicación está cerrada.

Al actualizar desde una versión anterior con actualización manual puede hacer falta recargar/reabrir una vez
para comenzar a usar este comportamiento.

## Licencia

**GNU GPL v3** (ver `LICENSE`). El motor de cálculo es [HyperFormula](https://hyperformula.handsontable.com/)
**3.5.0** usado bajo GPLv3 (clave `gpl-v3`). Importante: HyperFormula 4.x pasó a licencia propietaria, por eso
la versión está fijada en `3.5.0`; no la actualices a 4.x sin una licencia comercial.

Otras dependencias: ExcelJS (MIT), SheetJS Community Edition (Apache 2.0), React (MIT), idb (ISC),
vite-plugin-pwa (MIT), JSZip (MIT) y fast-xml-parser (MIT).

## Límites conocidos y próximos pasos

- En **.ods** se guardan datos, fórmulas, formatos de número, combinaciones y tamaños; colores, fuentes y bordes
  por ahora se conservan solo en .xlsx.
- **.csv** guarda solo la hoja activa.
- No hay todavía comentarios, macros ni colaboración en tiempo real (fase 7).
- Los resúmenes dinámicos y la relectura de gráficos tienen los límites de compatibilidad detallados en fase 6.
- Ordenar y quitar duplicados requieren datos sin celdas combinadas en el área que se mueve. Los filtros
  avanzados de Excel (por color, iconos, grupos de fecha o criterios personalizados múltiples) no están soportados.
- Nombres de función en inglés; la traducción al castellano (SUMA, SI, BUSCARV) y la coma decimal quedan como
  opción a futuro.
