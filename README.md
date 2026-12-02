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
- Deshacer/rehacer ilimitado (hasta 500 pasos) de datos, formato y estructura.
- Formato: fuente, tamaño, negrita, cursiva, subrayado, tachado, colores, relleno, bordes, alineación,
  ajuste de texto, combinar celdas, formatos de número (moneda, %, fechas, personalizados), formato
  condicional (comparaciones, texto, escala de colores), inmovilizar paneles, ancho/alto y autoajuste.
- Varias hojas: insertar, duplicar, renombrar, mover y eliminar.
- Archivos: abrir y guardar **.xlsx** (con formato), **.ods** y **.csv**; abrir también .xls y .xlsb.
  Imprimir o exportar a **PDF**. Autoguardado en el dispositivo y lista de documentos recientes.
- Buscar y reemplazar, Ir a, zoom, estadísticas de la selección en la barra de estado.
- **Modo oscuro** (interruptor arriba a la derecha o *Ver → Modo oscuro*): fondos negros, bordes y detalles en
  `#00FFBC`. Es solo visual: los archivos guardados, impresos o exportados a PDF no cambian.

## Usar

Abrí la dirección publicada (por ejemplo `https://<usuario>.github.io/ZCalc/`) en **Chrome** o **Edge**.

**Instalar como aplicación** (Windows y Linux): botón **Instalar** de la barra de herramientas, menú
*Archivo → Instalar ZCalc*, o el ícono de instalación en la barra de direcciones. Una vez instalada:

- abre en su propia ventana y funciona **sin conexión**;
- en Chrome/Edge se puede usar *Abrir con → ZCalc* sobre archivos .xlsx, .ods y .csv;
- *Guardar* (Ctrl+S) escribe directamente en el archivo abierto.

Firefox puede usar la aplicación como página web, pero no la instala como PWA. En navegadores sin acceso al
sistema de archivos, *Guardar* descarga el archivo.

Los documentos se guardan solo en el dispositivo: nada se envía a ningún servidor.

### Fórmulas

Los nombres de función van en inglés (como se guardan en los .xlsx): `=SUM(A1:A10)`, `=IF(B2>0,"Sí","No")`.
Los argumentos se pueden separar con coma o con punto y coma. El separador decimal es el punto.
Las fechas se escriben `dd/mm/aaaa`.

## Desarrollo

Requiere Node.js 22 o superior.

```bash
npm install
npm run dev          # servidor de desarrollo en http://localhost:5173
npm test             # pruebas unitarias (motor, archivos, formato)
npm run build        # compilación de producción en dist/
npm run test:e2e     # pruebas de punta a punta con Google Chrome (usa dist/)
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
| `src/storage/` | Autoguardado y recientes en IndexedDB |
| `tests/unit/`, `tests/e2e/` | Pruebas con Vitest y Playwright |

## Publicar en GitHub Pages

1. Creá un repositorio en GitHub (por ejemplo `ZCalc`) y subí el proyecto:
   ```bash
   git remote add origin git@github.com:<usuario>/ZCalc.git
   git push -u origin main
   ```
2. En el repositorio: **Settings → Pages → Build and deployment → Source: GitHub Actions**.
3. Cada push a `main` ejecuta `.github/workflows/deploy.yml`: verifica tipos, corre las pruebas unitarias y de
   punta a punta, compila y publica en `https://<usuario>.github.io/<repositorio>/`.

Cuando se publica una versión nueva, la aplicación instalada muestra el aviso *Hay una versión nueva* y se
actualiza al aceptar.

## Licencia

**GNU GPL v3** (ver `LICENSE`). El motor de cálculo es [HyperFormula](https://hyperformula.handsontable.com/)
**3.5.0** usado bajo GPLv3 (clave `gpl-v3`). Importante: HyperFormula 4.x pasó a licencia propietaria, por eso
la versión está fijada en `3.5.0`; no la actualices a 4.x sin una licencia comercial.

Otras dependencias: ExcelJS (MIT), SheetJS Community Edition (Apache 2.0), React (MIT), idb (ISC),
vite-plugin-pwa (MIT).

## Límites conocidos y próximos pasos

- En **.ods** se guardan datos, fórmulas, formatos de número, combinaciones y tamaños; colores, fuentes y bordes
  por ahora se conservan solo en .xlsx.
- **.csv** guarda solo la hoja activa.
- No hay todavía gráficos, tablas dinámicas, ordenar/filtrar, validación de datos, comentarios, macros ni
  colaboración en tiempo real (fases 5 a 7 del plan).
- Nombres de función en inglés; la traducción al castellano (SUMA, SI, BUSCARV) y la coma decimal quedan como
  opción a futuro.
