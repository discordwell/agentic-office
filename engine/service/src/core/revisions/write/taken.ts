// The ranges of a source that elements taken whole held: any two stand apart, or one holds the other. The outermost of
// them in order say by halves whether one holds a place, so asking takes no longer where hundreds were taken.
export interface Range {
  readonly from: number;
  readonly to: number;
}

/** The ranges that no other of these holds, in order. */
export function outermost(ranges: readonly Range[]): Range[] {
  const out: Range[] = [];
  let end = 0;
  for (const r of [...ranges].sort((a, b) => a.from - b.from || b.to - a.to)) {
    if (out.length > 0 && r.from < end) continue;
    out.push(r);
    end = r.to;
  }
  return out;
}

/** The one of `outer`, as outermost gives them, that holds `r` or is it. */
export function holder(outer: readonly Range[], r: Range): Range | null {
  let [lo, hi] = [0, outer.length];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((outer[mid]?.to ?? 0) < r.to) lo = mid + 1;
    else hi = mid;
  }
  const at = outer[lo];
  return at !== undefined && at.from <= r.from ? at : null;
}
