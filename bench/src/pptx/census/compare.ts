// Two deck censuses compared line by line, by area and key: a line only one side has, or a line whose facts differ.
import type { Census, CensusArea } from "./census.ts";

export interface Finding {
  readonly area: CensusArea;
  readonly key: string;
  /** The facts before and after; null for a line that side lacks. */
  readonly before: string | null;
  readonly after: string | null;
}

export function compareCensus(before: Census, after: Census): Finding[] {
  const out: Finding[] = [];
  for (const [id, line] of before.lines) {
    const other = after.lines.get(id);
    if (other === undefined)
      out.push({ area: line.area, key: line.key, before: line.value, after: null });
    else if (other.value !== line.value)
      out.push({ area: line.area, key: line.key, before: line.value, after: other.value });
  }
  for (const [id, line] of after.lines)
    if (!before.lines.has(id))
      out.push({ area: line.area, key: line.key, before: null, after: line.value });
  return out;
}
