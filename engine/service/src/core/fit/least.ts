// The least length that holds words laid along it, found by halving: a longer one holds what a shorter one does.

/** Any line is shorter than this, in points. */
export const ENDLESS_PT = 100_000;
const HALVINGS = 40;

/** The least length from `from` up to `endless` at which `holds` is so, where it is so at `endless`. */
export function leastLength(holds: (length: number) => boolean, from: number, endless: number): number {
  let [least, most] = [Math.max(from, 0), endless];
  for (let k = 0; k < HALVINGS; k++) {
    const mid = (least + most) / 2;
    if (holds(mid)) most = mid;
    else least = mid;
  }
  return most;
}
