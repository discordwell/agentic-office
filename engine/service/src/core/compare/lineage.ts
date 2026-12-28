// Whether two versions' anchor maps are of one lineage. Anchors are drawn at random, six characters with a check
// character, so two maps minted apart can share an anchor by chance (about one in 33 million per pair of blocks,
// which a corpus of long documents meets). A chance anchor would pair two unrelated blocks. Versions of one lineage
// share most of their anchors, so the maps count as one lineage when at least half the blocks of the smaller version
// keep an anchor of the other.
import type { Side } from "./sides.ts";

/** Whether half the blocks and more are the very same in both, each under its anchor, as in two drafts of one file. */
function mostlySame(a: Side, b: Side): boolean {
  let same = 0;
  a.stories.forEach((s, k) => {
    const beside = b.stories[k]?.items ?? [];
    for (let i = 0; i < s.items.length; i++) if (s.items[i] === beside[i] && s.items[i]?.anchor !== null) same++;
  });
  const count = (side: Side): number => side.stories.reduce((n, s) => n + s.items.length, 0);
  return same > 0 && same * 2 >= Math.min(count(a), count(b));
}

export function oneLineage(a: Side, b: Side): boolean {
  if (mostlySame(a, b)) return true;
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
