// A save that changed the slide size: the masters and layouts followed it, and each slide's own pieces stayed where
// they were. The receipt names each piece the new size leaves past an edge, newly over another piece, or drawn smaller
// than it was, by its line, so the agent moves and sizes it with the lines it has.
import {
  parseSlide,
  SIZE_KEY,
  sizeOf,
  type InchBox,
  type PieceNode,
} from "@agentic-office/service/ao/deck";
import type { Change } from "./change.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";

interface Size {
  readonly w: number;
  readonly h: number;
}

/** Whether a written change set the slide size. */
export const sizeWritten = (written: readonly Change[]): boolean =>
  written.some((c) => {
    const file = c.op.file;
    return c.tool === "deck.style" && typeof file === "object" && file !== null && "size" in file;
  });

function sizeIn(deckMd: string): Size | null {
  const line = deckMd.split("\n").find((l) => l.startsWith(`${SIZE_KEY}:`));
  return line === undefined ? null : sizeOf(line.slice(SIZE_KEY.length + 1));
}

const SIDES = ["left", "top", "right", "bottom"] as const;

/** How far a box runs past each edge of a slide of size s; negative inside. */
const beyond = (b: InchBox, s: Size): readonly number[] => [
  -b.x,
  -b.y,
  b.x + b.w - s.w,
  b.y + b.h - s.h,
];

const meet = (a: InchBox, b: InchBox): boolean =>
  Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 0.01 &&
  Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > 0.01;

const inch = (v: number): string => v.toFixed(2);

interface Sides {
  readonly was: ReadonlyMap<string, PieceNode>;
  readonly now: readonly PieceNode[];
  readonly from: Size;
  readonly to: Size;
}

/** What the new size did to one top-level piece: past an edge by more than before, smaller, over another. */
function factsOf(x: Sides, p: PieceNode): string[] {
  const b = p.box;
  if (b === null || p.anchor === null) return [];
  const old = x.was.get(p.anchor)?.box ?? null;
  const before = old === null ? [0, 0, 0, 0] : beyond(old, x.from);
  const past = beyond(b, x.to).flatMap((d, i) =>
    d > 0.005 && d - Math.max(0, before[i] ?? 0) > 0.005
      ? [`${inch(d)} in past the ${SIDES[i] ?? ""} edge`]
      : [],
  );
  const smaller =
    old !== null && (b.w < old.w - 0.005 || b.h < old.h - 0.005)
      ? [`drawn smaller: w ${inch(b.w)} h ${inch(b.h)}, was w ${inch(old.w)} h ${inch(old.h)}`]
      : [];
  const moved = old === null || old.x !== b.x || old.y !== b.y || old.w !== b.w || old.h !== b.h;
  const over = x.now.flatMap((o) => {
    const ob = o.box;
    const was = o.anchor === null ? null : (x.was.get(o.anchor)?.box ?? null);
    if (o === p || ob === null || !moved || !meet(b, ob)) return [];
    return old !== null && was !== null && meet(old, was) ? [] : [`now over {${o.anchor ?? ""}}`];
  });
  return [...past, ...smaller, ...over];
}

/** The receipt's lines for a save that changed the slide size; none for any other save. */
export function sizedLines(base: DeckBase, disk: Layout, written: readonly Change[]): string[] {
  const from = sizeIn(base.files["deck.md"] ?? "");
  const to = sizeIn(disk.files.get("deck.md")?.text ?? "");
  if (!sizeWritten(written) || from === null || to === null) return [];
  const lines = disk.base.slides.flatMap((s) => {
    const before = base.slides.find((b) => b.anchor === s.anchor);
    const doc = (text: string, b: DeckBase) => parseSlide(text, knownOf(b), b.layouts);
    const was = before === undefined ? [] : doc(base.files[before.file] ?? "", base).pieces;
    const now = doc(disk.files.get(s.file)?.text ?? "", disk.base).pieces;
    const x: Sides = {
      was: new Map(was.flatMap((p) => (p.anchor === null ? [] : [[p.anchor, p] as const]))),
      now,
      from,
      to,
    };
    return now.flatMap((p) => {
      const facts = factsOf(x, p);
      return facts.length === 0
        ? []
        : [`- ${s.file} line ${p.line} {${p.anchor ?? ""}} ${p.label}: ${facts.join("; ")}`];
    });
  });
  const head = `The slides are ${inch(to.w)} × ${inch(to.h)} in now; the masters and layouts moved and sized their pieces with them, and each slide's own pieces stayed where they were.`;
  return lines.length === 0
    ? [`${head} No piece is left past an edge, over another or drawn smaller by it.`]
    : [
        `${head} Each piece the new size leaves past an edge, over another piece or drawn smaller, to move or size on its line:`,
        ...lines,
      ];
}
