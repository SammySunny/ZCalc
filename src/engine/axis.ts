/**
 * Posiciones en píxeles de filas o columnas con tamaños personalizados dispersos.
 * offsetOf/indexAt son O(log n) sobre la cantidad de tamaños personalizados.
 */
export class Axis {
  private keys: number[] = [];
  /** prefix[i] = suma de (tamaño - defecto) de keys[0..i-1] */
  private prefix: number[] = [0];

  constructor(
    readonly defaultSize: number,
    private readonly custom: ReadonlyMap<number, number>,
    readonly count: number,
  ) {
    this.keys = [...custom.keys()].sort((a, b) => a - b);
    let acc = 0;
    this.prefix = [0];
    for (const k of this.keys) {
      acc += (custom.get(k) ?? defaultSize) - defaultSize;
      this.prefix.push(acc);
    }
  }

  sizeOf(i: number): number {
    return this.custom.get(i) ?? this.defaultSize;
  }

  /** Cantidad de claves personalizadas menores que i. */
  private lowerCount(i: number): number {
    let lo = 0;
    let hi = this.keys.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (this.keys[mid] < i) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  }

  /** Posición del borde inicial del índice i (desde 0). */
  offsetOf(i: number): number {
    return i * this.defaultSize + this.prefix[this.lowerCount(i)];
  }

  /** Índice que contiene la posición px. */
  indexAt(px: number): number {
    if (px <= 0) return 0;
    let lo = 0;
    let hi = this.count - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (this.offsetOf(mid) <= px) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  total(): number {
    return this.offsetOf(this.count);
  }
}
