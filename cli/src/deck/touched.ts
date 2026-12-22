// The slides a save changed or was asked to change, by anchor: what it draws, and what its receipt reads again.
import type { Change } from "./change.ts";
import type { FolderDiff } from "./diff-deck.ts";
import { isMasterOp } from "./diff-master.ts";
import type { DeckBase, Layout } from "./folder.ts";
import type { Sent } from "./send.ts";
import { sizeWritten } from "./sized.ts";

/** The slides a save's lines ask to change, by anchor, written or not. */
export const askedOf = (diff: FolderDiff, base: DeckBase): string[] => [
  ...diff.changes.flatMap((c) => (c.slide === null ? [] : [c.slide])),
  ...diff.problems.flatMap((q) => base.slides.find((s) => s.file === q.at.file)?.anchor ?? []),
];

/** The slides that draw what the save wrote on their masters and layouts. */
function onMasters(written: readonly Change[], now: Layout): string[] {
  const all = written.filter(isMasterOp).map((c) => c.op.masters as { readonly on?: readonly string[]; readonly words?: string; readonly drawn?: string });
  const worded = now.masters.words.filter((w) => all.some((o) => o.words === w.words));
  const drawn = all.flatMap((o) => (o.drawn === undefined ? [] : [now.masters.pictures.find((p) => p.anchor === o.drawn) ?? null]));
  // The layouts that drew a picture now taken off are named nowhere: it may have been on any slide.
  if (drawn.includes(null)) return now.base.slides.map((s) => s.anchor);
  // Words taken off are on no slide the file read back names.
  const ops = all.filter((o) => o.drawn === undefined && (o.words === undefined || o.words === ""));
  const blocks = now.masters.used.filter((b) => ops.some((o) => o.on?.includes(b.label) ?? true));
  const draws = new Set([...blocks.flatMap((b) => b.draws), ...[...worded, ...drawn].flatMap((w) => w?.slides ?? [])]);
  return now.base.slides.flatMap((s) => (draws.has(s.number) ? [s.anchor] : []));
}

/**
 * The slides a save changed, by anchor: those its written changes are on, its new slides, and each slide a write left
 * not proven unchanged though no line on it changed. A new slide size changes every slide's drawing.
 */
export const touchedOf = (
  sent: Sent,
  deleted: ReadonlySet<string>,
  base: DeckBase,
  now: Layout,
): Set<string> =>
  new Set([
    ...onMasters(sent.written, now),
    ...(sizeWritten(sent.written)
      ? base.slides.flatMap((s) => (deleted.has(s.anchor) ? [] : [s.anchor]))
      : []),
    ...sent.written.flatMap((c) => (c.slide === null || deleted.has(c.slide) ? [] : [c.slide])),
    ...sent.made.values(),
    ...sent.applied.flatMap((a) =>
      a.surfaces.flatMap((f) =>
        "slide" in f.surface && f.state !== "proven_unchanged" && !deleted.has(f.surface.slide)
          ? [f.surface.slide]
          : [],
      ),
    ),
  ]);
