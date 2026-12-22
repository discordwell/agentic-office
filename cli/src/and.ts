/** "a", "a and b", "a, b and c". */
export const and = (xs: readonly (string | number)[]): string =>
  xs.length < 2 ? String(xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;
