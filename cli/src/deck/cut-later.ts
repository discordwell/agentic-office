// A deletion that waited for a line the save's next pass writes: a piece whose lines stand on the file of a slide this
// pass added, or that slide's whole old one. The pass before could not delete it, as the piece is copied from there, and
// laid its lines out again: they are taken out of the folder's file once more, and the next pass deletes the piece once
// its copy stands. A deletion that waits for a line refused for good too stays refused.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import type { Paths } from "@agentic-office/host/state";
import { allPieces, parseSlide, type SlideDoc } from "@agentic-office/service/ao/deck";
import type { Change, Problem } from "./change.ts";
import { knownOf, type DeckBase, type SlideBase } from "./folder.ts";
import type { Sent } from "./send.ts";
import { andCarried, heldBy, unitsOf } from "./waits.ts";

/**
 * The changes with the deletion of a piece the next pass copies onto a slide this one adds waiting for that line, as its
 * whole slide's does (whole-copy.ts copiesLater); `slides`: the base's.
 */
export function waitingForCopies(
  slides: readonly { readonly slide: SlideBase; readonly doc: SlideDoc }[],
  changes: readonly Change[],
  problems: readonly Problem[],
): Change[] {
  const copied = new Set(problems.flatMap((x) => (x.later === "piece" ? (x.holds ?? []) : [])));
  const goes = (c: Change): readonly string[] => {
    if (c.tool === "doc.delete") return c.anchors.slice(0, 1);
    const doc = c.tool === "deck.slides" ? slides.find((x) => x.slide.anchor === c.op.delete)?.doc : undefined;
    return doc === undefined ? [] : unitsOf(doc);
  };
  return changes.map((c) => {
    const waits = goes(c).filter((a) => copied.has(a));
    return waits.length === 0 ? c : { ...c, waits: [...new Set([...(c.waits ?? []), ...waits])] };
  });
}

const FLAG = /^\s*⚑/u;

/** A slide's file without the lines of the piece or the paragraph `anchor` heads; null where no line is its own. */
function without(text: string, anchor: string, base: DeckBase): string | null {
  const pieces = allPieces(parseSlide(text, knownOf(base), base.layouts).pieces);
  const own =
    pieces.find((p) => p.anchor === anchor) ??
    pieces.flatMap((p) => p.paras.map((x) => ({ anchor: x.anchor, line: x.line, last: x.line }))).find((x) => x.anchor === anchor);
  if (own === undefined) return null;
  const lines = text.split("\n");
  let end = own.last;
  while (FLAG.test(lines[end] ?? "")) end++;
  return [...lines.slice(0, own.line - 1), ...lines.slice(end)].join("\n");
}

export interface CutLater {
  readonly refused: Sent["refused"];
  /** The slides' files the next pass deletes from, as it is to read them; null for one it deletes. */
  readonly texts: ReadonlyMap<string, string | null>;
}

/**
 * The refusals but the deletions that wait only for lines the next pass writes, whose problems `later` are, among all
 * the `problems`; `now`: the new layout's base and the slides' files as this pass left them.
 */
export function cutLater(
  refused: Sent["refused"],
  problems: readonly Problem[],
  later: ReadonlySet<Problem>,
  now: { readonly base: DeckBase; readonly textOf: (file: string) => string | undefined },
): CutLater {
  const awaited = heldBy([...later]);
  const others = andCarried(heldBy(problems.filter((x) => !later.has(x))), refused.map((r) => r.change));
  const texts = new Map<string, string | null>();
  const left = refused.filter(({ change: c }) => {
    const waits = c.waits ?? [];
    const file = now.base.slides.find((s) => s.anchor === c.slide)?.file;
    if (file === undefined || !waits.some((a) => awaited.has(a)) || waits.some((a) => others.has(a))) return true;
    if (c.tool === "deck.slides" && "delete" in c.op) {
      texts.set(file, null);
      return false;
    }
    const text = texts.get(file) ?? now.textOf(file);
    const cut = c.tool === "doc.delete" && text !== undefined ? without(text, c.anchors[0] ?? "", now.base) : null;
    if (cut !== null) texts.set(file, cut);
    return cut === null;
  });
  return { refused: left, texts };
}

/** Those files as the next pass is to read them, written into the folder. */
export function layCuts(p: Paths, texts: CutLater["texts"]): void {
  for (const [file, text] of texts)
    if (text === null) rmSync(join(p.folder, file), { force: true });
    else writeFileSync(join(p.folder, file), text);
}
