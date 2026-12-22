// A connector goes where the pieces it joins go (core/deck-ops/look/lead.ts), so a box typed on its line is not read: a
// save says so once a slide, where the file then holds another box than the lines asked. And the receipt's count of the
// connectors that followed the pieces a save moved or sized, with the words beside them.
import type { DeckApplied } from "@agentic-office/contracts";
import { allPieces, parseSlide, type InchBox, type PieceNode } from "@agentic-office/service/ao/deck";
import { joinedBy } from "./arrows.ts";
import { sameBox, type Noted } from "./change.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";
import { boxText, byAnchor } from "./refits.ts";

const BOX = /\bx \S+ y \S+ w [\d.]+ h [\d.]+/u;

/** The pieces whose boxes a slide's lines change, each with what a moved group holds, and those its lines lack. */
function movedOf(was: ReadonlyMap<string, PieceNode>, now: readonly PieceNode[]): Set<string> {
  const there = new Set(now.map((p) => p.anchor));
  const moved = now.filter((p) => {
    const b = was.get(p.anchor ?? "")?.box;
    return b != null && p.box !== null && !sameBox(b, p.box);
  });
  return new Set([...allPieces(moved).map((p) => p.anchor ?? ""), ...[...was.keys()].filter((a) => !there.has(a))]);
}

const ARROWS = (n: number): string => (n === 1 ? "an arrow" : `${n} arrows`);
/** Which way a sentence on `n` arrows ends: where its own pieces, or theirs, go. */
const FOLLOW = (n: number): string => (n === 1 ? "it goes where the pieces it joins go" : "each goes where the pieces it joins go");

/** The agent's files with the box of each joined connector as the folder showed it, and what a save says of those typed. */
export function arrowsLed(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const [file, text] of files) {
    const had = base.files[file];
    if (!file.startsWith("slides/") || had === undefined || had === text) continue;
    const was = byAnchor(had, base);
    const now = allPieces(parseSlide(text, knownOf(base), base.layouts).pieces);
    const moved = movedOf(was, now);
    const lines = text.split("\n");
    const typed = now.flatMap((p) => {
      const b = was.get(p.anchor ?? "");
      if (b?.box == null || p.box === null || sameBox(b.box, p.box) || joinedBy(b.label).length === 0) return [];
      lines[p.line - 1] = (lines[p.line - 1] ?? "").replace(BOX, boxText(b.box));
      const led = joinedBy(b.label).some((a) => moved.has(a));
      return [{ anchor: p.anchor ?? "", line: p.line, box: p.box, led }];
    });
    if (typed.length === 0) continue;
    out.set(file, lines.join("\n"));
    const [led, alone] = [typed.filter((t) => t.led), typed.filter((t) => !t.led)];
    if (led.length > 0)
      noted.push({
        at: { file, line: led[0]?.line ?? null },
        note: "",
        boxes: new Map(led.map((t) => [t.anchor, t.box])),
      });
    if (alone.length > 0)
      noted.push({
        at: { file, line: alone[0]?.line ?? null },
        note: `the box typed for ${alone.map((t) => `{${t.anchor}}`).join(", ")}: ${FOLLOW(alone.length)}, so move those`,
        left: "arrow",
      });
  }
  return { files: out, noted };
}

/** The notes on boxes typed for arrows beside moves of what they join, less those the file now holds as typed. */
export function boxesNoted(noted: readonly Noted[], disk: Layout): Noted[] {
  return noted.flatMap((n) => {
    if (n.boxes === undefined) return [n];
    const now = new Map([...disk.files.values()].flatMap((f) => [...byAnchor(f.text, disk.base)]));
    const other = [...n.boxes].filter(([a, b]: [string, InchBox]) => {
      const box = now.get(a)?.box;
      return box != null && !sameBox(box, b);
    });
    if (other.length === 0) return [];
    return [{ ...n, note: `the box typed for ${ARROWS(other.length)} is not read: ${FOLLOW(other.length)}` }];
  });
}

/** The connectors that followed the pieces a save placed, with the words beside them, a line a slide. */
export function ledLines(applied: readonly DeckApplied[], disk: Layout): string[] {
  const led = new Map(applied.flatMap((a) => a.pieces.flatMap((p) => (p.led === undefined ? [] : [[p.anchor as string, p.led] as const]))));
  return disk.base.slides.flatMap((s) => {
    const here = [...byAnchor(disk.files.get(s.file)?.text ?? "", disk.base).keys()].map((a) => led.get(a));
    const [arrows, labels] = [here.filter((x) => x === "arrow").length, here.filter((x) => x === "label").length];
    if (arrows === 0) return [];
    const words = labels === 0 ? "" : `, and the words beside ${labels === 1 ? "one" : `${labels} of them`}`;
    return [`- ${s.file}: ${arrows === 1 ? "1 arrow follows" : `${arrows} arrows follow`} the pieces ${arrows === 1 ? "it joins" : "they join"}${words}`];
  });
}

/** The pieces a save led along, which its receipt counts and does not list. */
export const ledBy = (applied: readonly DeckApplied[]): Set<string> =>
  new Set(applied.flatMap((a) => a.pieces.flatMap((p) => (p.led === undefined ? [] : [p.anchor as string]))));
