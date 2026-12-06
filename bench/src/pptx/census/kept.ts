// A kept part by what it says (reader/parts.ts's facts hash), with the parts it relates to folded in, so a chart whose
// embedded workbook was dropped differs from its input though the chart's own XML is unchanged.
import type { DeckRead } from "../reader/index.ts";

export function keptHash(
  deck: DeckRead,
  name: string,
  seen: ReadonlySet<string> = new Set(),
): string {
  const key = name.toLowerCase();
  const part = deck.parts.find((p) => p.name.toLowerCase() === key);
  if (part === undefined) return "missing";
  const below = deck.parts
    .filter(
      (p) => p.sources.some((s) => s.toLowerCase() === key) && !seen.has(p.name.toLowerCase()),
    )
    .map((p) => keptHash(deck, p.name, new Set([...seen, key])))
    .sort();
  return below.length === 0 ? part.facts : `${part.facts}+${below.join("+")}`;
}
