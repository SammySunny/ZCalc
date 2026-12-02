import { HyperFormula } from 'hyperformula';

/** Descripciones breves (y sintaxis) de las funciones más usadas. */
export const FUNCTION_HELP: Record<string, [string, string]> = {
  SUM: ['SUM(número1, [número2], …)', 'Suma los valores.'],
  AVERAGE: ['AVERAGE(número1, [número2], …)', 'Promedio de los valores.'],
  COUNT: ['COUNT(valor1, [valor2], …)', 'Cuenta las celdas con números.'],
  COUNTA: ['COUNTA(valor1, [valor2], …)', 'Cuenta las celdas no vacías.'],
  COUNTBLANK: ['COUNTBLANK(rango)', 'Cuenta las celdas vacías.'],
  COUNTIF: ['COUNTIF(rango, criterio)', 'Cuenta las celdas que cumplen un criterio.'],
  COUNTIFS: ['COUNTIFS(rango1, criterio1, …)', 'Cuenta con varios criterios.'],
  SUMIF: ['SUMIF(rango, criterio, [rango_suma])', 'Suma las celdas que cumplen un criterio.'],
  SUMIFS: ['SUMIFS(rango_suma, rango1, criterio1, …)', 'Suma con varios criterios.'],
  AVERAGEIF: ['AVERAGEIF(rango, criterio, [rango_promedio])', 'Promedio con un criterio.'],
  MAX: ['MAX(número1, [número2], …)', 'Valor máximo.'],
  MIN: ['MIN(número1, [número2], …)', 'Valor mínimo.'],
  MAXIFS: ['MAXIFS(rango_max, rango1, criterio1, …)', 'Máximo con criterios.'],
  MINIFS: ['MINIFS(rango_min, rango1, criterio1, …)', 'Mínimo con criterios.'],
  IF: ['IF(prueba, valor_si_verdadero, [valor_si_falso])', 'Devuelve un valor según una condición.'],
  IFS: ['IFS(prueba1, valor1, …)', 'Varias condiciones en orden.'],
  IFERROR: ['IFERROR(valor, valor_si_error)', 'Reemplaza un error por otro valor.'],
  IFNA: ['IFNA(valor, valor_si_nd)', 'Reemplaza #N/A por otro valor.'],
  AND: ['AND(lógico1, [lógico2], …)', 'VERDADERO si todas son verdaderas.'],
  OR: ['OR(lógico1, [lógico2], …)', 'VERDADERO si alguna es verdadera.'],
  NOT: ['NOT(lógico)', 'Invierte un valor lógico.'],
  VLOOKUP: ['VLOOKUP(valor, tabla, columna, [aproximado])', 'Busca en la primera columna y devuelve otra columna.'],
  HLOOKUP: ['HLOOKUP(valor, tabla, fila, [aproximado])', 'Busca en la primera fila y devuelve otra fila.'],
  XLOOKUP: ['XLOOKUP(valor, matriz_búsqueda, matriz_devuelta, [si_no_se_encuentra], …)', 'Búsqueda flexible.'],
  INDEX: ['INDEX(rango, fila, [columna])', 'Valor en una posición del rango.'],
  MATCH: ['MATCH(valor, rango, [tipo])', 'Posición de un valor en un rango.'],
  ROUND: ['ROUND(número, decimales)', 'Redondea a la cantidad de decimales.'],
  ROUNDUP: ['ROUNDUP(número, decimales)', 'Redondea hacia arriba.'],
  ROUNDDOWN: ['ROUNDDOWN(número, decimales)', 'Redondea hacia abajo.'],
  INT: ['INT(número)', 'Parte entera (hacia abajo).'],
  ABS: ['ABS(número)', 'Valor absoluto.'],
  MOD: ['MOD(número, divisor)', 'Resto de la división.'],
  POWER: ['POWER(número, potencia)', 'Potencia.'],
  SQRT: ['SQRT(número)', 'Raíz cuadrada.'],
  PRODUCT: ['PRODUCT(número1, [número2], …)', 'Multiplica los valores.'],
  SUMPRODUCT: ['SUMPRODUCT(matriz1, [matriz2], …)', 'Suma de productos.'],
  CONCATENATE: ['CONCATENATE(texto1, [texto2], …)', 'Une textos.'],
  CONCAT: ['CONCAT(texto1, [texto2], …)', 'Une textos y rangos.'],
  TEXTJOIN: ['TEXTJOIN(separador, ignorar_vacías, texto1, …)', 'Une textos con un separador.'],
  LEFT: ['LEFT(texto, [n])', 'Primeros caracteres.'],
  RIGHT: ['RIGHT(texto, [n])', 'Últimos caracteres.'],
  MID: ['MID(texto, inicio, n)', 'Caracteres del medio.'],
  LEN: ['LEN(texto)', 'Longitud del texto.'],
  TRIM: ['TRIM(texto)', 'Quita espacios sobrantes.'],
  UPPER: ['UPPER(texto)', 'Pasa a mayúsculas.'],
  LOWER: ['LOWER(texto)', 'Pasa a minúsculas.'],
  PROPER: ['PROPER(texto)', 'Primera letra de cada palabra en mayúscula.'],
  SUBSTITUTE: ['SUBSTITUTE(texto, viejo, nuevo, [instancia])', 'Reemplaza texto.'],
  FIND: ['FIND(buscar, texto, [inicio])', 'Posición de un texto (distingue mayúsculas).'],
  SEARCH: ['SEARCH(buscar, texto, [inicio])', 'Posición de un texto.'],
  TEXT: ['TEXT(valor, formato)', 'Da formato a un número como texto.'],
  VALUE: ['VALUE(texto)', 'Convierte texto en número.'],
  TODAY: ['TODAY()', 'Fecha de hoy.'],
  NOW: ['NOW()', 'Fecha y hora actuales.'],
  DATE: ['DATE(año, mes, día)', 'Construye una fecha.'],
  YEAR: ['YEAR(fecha)', 'Año de una fecha.'],
  MONTH: ['MONTH(fecha)', 'Mes de una fecha.'],
  DAY: ['DAY(fecha)', 'Día de una fecha.'],
  WEEKDAY: ['WEEKDAY(fecha, [tipo])', 'Día de la semana.'],
  EDATE: ['EDATE(fecha, meses)', 'Suma meses a una fecha.'],
  EOMONTH: ['EOMONTH(fecha, meses)', 'Último día del mes.'],
  DATEDIF: ['DATEDIF(inicio, fin, unidad)', 'Diferencia entre fechas.'],
  NETWORKDAYS: ['NETWORKDAYS(inicio, fin, [feriados])', 'Días hábiles entre fechas.'],
  PMT: ['PMT(tasa, nper, va, [vf], [tipo])', 'Pago de un préstamo.'],
  NPV: ['NPV(tasa, valor1, …)', 'Valor actual neto.'],
  IRR: ['IRR(valores, [estimación])', 'Tasa interna de retorno.'],
  RAND: ['RAND()', 'Número aleatorio entre 0 y 1.'],
  RANDBETWEEN: ['RANDBETWEEN(inferior, superior)', 'Entero aleatorio.'],
  MEDIAN: ['MEDIAN(número1, …)', 'Mediana.'],
  STDEV: ['STDEV(número1, …)', 'Desviación estándar (muestra).'],
  FILTER: ['FILTER(matriz, incluir, [si_vacío])', 'Filtra filas que cumplen una condición.'],
  SORT: ['SORT(matriz, [índice], [orden], [por_columna])', 'Ordena un rango.'],
  UNIQUE: ['UNIQUE(matriz, …)', 'Valores únicos.'],
};

let cached: string[] | null = null;

export function allFunctionNames(): string[] {
  if (!cached) {
    cached = [...new Set(HyperFormula.getRegisteredFunctionNames('enGB'))]
      .filter((n) => !n.startsWith('VERSION') && n !== 'OFFSET')
      .concat('OFFSET')
      .sort();
  }
  return cached;
}

export function matchFunctions(prefix: string, limit = 12): string[] {
  const p = prefix.toUpperCase();
  const names = allFunctionNames();
  const starts = names.filter((n) => n.startsWith(p));
  const rank = Object.keys(FUNCTION_HELP);
  const popular = starts.filter((n) => FUNCTION_HELP[n]).sort((a, b) => rank.indexOf(a) - rank.indexOf(b));
  const rest = starts.filter((n) => !FUNCTION_HELP[n]);
  return [...popular, ...rest].slice(0, limit);
}
