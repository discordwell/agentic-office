// Words quoted in a line a person reads: one text cut short, several as a list.

const QUOTED = 48;

export const cut = (t: string, most: number = QUOTED): string => {
  const line = t.replace(/\s+/gu, " ").trim();
  return line.length <= most ? line : `${line.slice(0, most - 1).trimEnd()}…`;
};
export const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;
