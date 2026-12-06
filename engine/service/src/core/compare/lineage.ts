// Whether two versions' anchor maps are of one lineage. Anchors are drawn at random, six characters with a check
// character, so two maps minted apart can share an anchor by chance (about one in 33 million per pair of blocks,
// which a corpus of long documents meets). A chance anchor would pair two unrelated blocks. Versions of one lineage
// share most of their anchors, so the maps count as one lineage when at least half the blocks of the smaller version
// keep an anchor of the other.
import type { Side } from "./sides.ts";

export function oneLineage(a: Side, b: Side): boolean {
  const anchors = (side: Side): Set<string> =>
    new Set(
      side.stories.flatMap((s) => s.items.flatMap((x) => (x.anchor === null ? [] : [x.anchor]))),
    );
  const [x, y] = [anchors(a), anchors(b)];
  if (x.size === 0 || y.size === 0) return false;
  let shared = 0;
  for (const anchor of x) if (y.has(anchor)) shared++;
  return shared * 2 >= Math.min(x.size, y.size);
}
