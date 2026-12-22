// Format writes as the receipt and the turn statement name them (doc.format): one unit per block, with what changed
// and the block's style, list and formatted runs before and after. A format is no text change.
import type {
  ChangedUnit,
  DocState,
  FormatEffect,
  FormatFacts,
  FormatWhat,
} from "@agentic-office/contracts";
import type { AnchorId, DocOp, FormatOp, ToolActor } from "@agentic-office/types";
import { byAnchor, formattedBlocks, shownStories, type Shown } from "../../core/checks/index.ts";
import { formatFactsOf } from "../../core/ops/index.ts";

const NONE: FormatFacts = { style: "", list: null, runs: [] };
const FORMAT_KINDS: ReadonlySet<DocOp["op"]> = new Set([
  "set_style",
  "set_list",
  "format_runs",
  "set_paragraph",
]);
/** A doc.format write: a style, a list, runs or a paragraph's spacing (not a table's look, which has no block). */
export const isFormat = (op: DocOp): op is FormatOp => FORMAT_KINDS.has(op.op);
const WHAT: readonly FormatWhat[] = ["style", "list", "run", "paragraph"];

function unit(
  anchor: AnchorId,
  what: readonly FormatWhat[],
  spans: readonly { from: number; to: number }[],
  before: DocState,
  after: DocState,
  shown: Shown | undefined,
  actor: ToolActor,
): ChangedUnit {
  const spacing = what.includes("paragraph");
  return {
    change: "format",
    anchor,
    place: shown?.place ?? { under: null, nth: 0 },
    what: WHAT.filter((w) => what.includes(w)),
    text: shown?.text ?? "",
    before: formatFactsOf(before, anchor, spans, spacing) ?? NONE,
    after: formatFactsOf(after, anchor, spans, spacing) ?? NONE,
    actor,
  };
}

/** The draft's blocks by anchor, read once for all the units of a write: a long table's look is one for each cell. */
const shownAfter = (after: DocState, units: number): ReadonlyMap<AnchorId, Shown> =>
  units === 0 ? new Map() : byAnchor(shownStories(after) ?? []);

/** A batch's format writes, one unit per block, in the order the batch first names each. */
export function formatUnits(
  formatted: readonly FormatEffect[],
  before: DocState,
  after: DocState,
  actor: ToolActor,
): ChangedUnit[] {
  const byBlock = new Map<AnchorId, FormatEffect[]>();
  for (const f of formatted) byBlock.set(f.anchor, [...(byBlock.get(f.anchor) ?? []), f]);
  const shown = shownAfter(after, byBlock.size);
  return [...byBlock].map(([anchor, fs]) =>
    unit(
      anchor,
      fs.map((f) => f.what),
      fs.flatMap((f) => (f.span === undefined ? [] : [f.span])),
      before,
      after,
      shown.get(anchor),
      actor,
    ),
  );
}

/**
 * The blocks whose formatting alone differs from the base, as the turn statement names them; `engine`'s, whose only
 * write is the engine's own keep, are none.
 */
export function netFormatUnits(
  base: DocState,
  draft: DocState,
  actor: ToolActor,
  engine: ReadonlySet<AnchorId>,
): ChangedUnit[] {
  const blocks = formattedBlocks(base, draft, engine) ?? [];
  const shown = shownAfter(draft, blocks.length);
  return blocks.map((anchor) => {
    const whole = [{ from: 0, to: Number.MAX_SAFE_INTEGER }];
    const was = formatFactsOf(base, anchor, whole, true);
    const now = formatFactsOf(draft, anchor, whole, true);
    const what: FormatWhat[] = [];
    if (was?.style !== now?.style) what.push("style");
    const list = (f: FormatFacts | null): string =>
      f?.list === null || f?.list === undefined ? "" : `${f.list.listId}/${f.list.level}`;
    if (list(was) !== list(now)) what.push("list");
    // Spacing is named alone: a new style brings its own, which its style line says.
    const spaced = JSON.stringify(was?.paragraph) !== JSON.stringify(now?.paragraph);
    if (what.length === 0 && spaced) what.push("paragraph");
    if (what.length === 0) what.push("run");
    return unit(anchor, what, what.includes("run") ? whole : [], base, draft, shown.get(anchor), actor);
  });
}
