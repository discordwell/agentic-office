// A number as a formula writes it.

/**
 * A number as a formula literal the engine reads back to the same double. It keeps 15 digits of a literal, so 19:00
 * written as 0.7916666666666666 would come back 0.791666666666667: the rest is added on.
 */
export function literalOf(n: number): string {
  const hi = Number(n.toPrecision(15));
  const lo = n - hi;
  const text = (x: number): string => String(x).toUpperCase();
  return lo === 0 ? `(${text(hi)})` : `(${text(hi)}${lo < 0 ? "" : "+"}${text(lo)})`;
}
