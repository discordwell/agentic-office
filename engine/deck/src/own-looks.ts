// A text size, typeface, alignment or spacing set on a piece itself, and the one its layout gives it. One taken off the piece's line goes,
// and the layout's holds again; a size typed that is the layout's own is not written on the piece, so its line states
// none. The receipt names the layout's size in both. A free text box has no layout to give it a size, and a table's
// sizes are its cells', so a size taken off either stays, which the line not written says (diff-size.ts).
import type { DeckModel, PieceModel } from "@agentic-office/service/core/pml";
import { effectiveRun } from "@agentic-office/service/core/pml";
import { isLines, type PieceNode } from "@agentic-office/service/ao/deck";
import { COMES } from "./comes.ts";
import { change, q, sameBox, type At, type Change } from "./change.ts";
import type { PieceCtx } from "./diff-piece.ts";
import { isMeasured } from "./facts.ts";
import { PARA_KEYS, PARA_LOOKS, paraFact, type ParaLook, type PiecesOf } from "./para-looks.ts";
import type { Layout } from "./folder.ts";
import { fontOf, showsFont, themeFonts } from "./piece-font.ts";
import { linkSet } from "./piece-link.ts";
import { sizeText } from "./text-size.ts";
import { putsBack } from "./put-back.ts";

/** What a line states of a piece's own that a save takes off with it: the key of the op's `set`, and how it is shown. */
export type Own = "size" | "font" | ParaLook;
const OWN: Readonly<Record<Own, RegExp>> = {
  size: /^text \d/u,
  font: /^(?:(?:Latin|East Asian|complex script) )?fonts? /iu,
  align: PARA_LOOKS.align.is,
  lineSpacing: PARA_LOOKS.lineSpacing.is,
  spaceBefore: PARA_LOOKS.spaceBefore.is,
  spaceAfter: PARA_LOOKS.spaceAfter.is,
};

const factOf = (p: PieceNode, own: Own): string | undefined => p.facts.find((f) => OWN[own].test(f));

/** The sizes of each piece's words where its runs set none, by its anchor: those its layout gives it. */
export function sizesGiven(
  deck: DeckModel,
  fits: readonly (PiecesOf | null)[],
  anchorOf: (p: PieceModel) => string | null,
): Map<string, readonly number[]> {
  const out = new Map<string, readonly number[]>();
  for (const sf of fits)
    for (const [p, path] of sf?.all ?? []) {
      const a = anchorOf(p);
      const runs = (p.text?.paragraphs ?? []).flatMap((x, i) => x.runs.map((r, j) => ({ r, i, j })));
      if (a === null || sf === null || runs.some(({ r }) => r.kind !== "math" && r.props.size !== undefined)) continue;
      const sizes = new Set(runs.map(({ i, j }) => effectiveRun(deck, sf.slide, { piece: path }, i, j).sizePt));
      if (sizes.size > 0) out.set(a, [...sizes].sort((x, y) => x - y));
    }
  return out;
}

/** Whether the piece is a placeholder, whose layout gives it its looks. */
export const isPlaced = (c: Pick<PieceCtx, "layouts">, p: PieceNode): boolean => {
  const name = p.label.split(" · ")[0] ?? "";
  return COMES.has(name) || Object.values(c.layouts).some((places) => places.includes(name));
};

/**
 * Whether a line lost one of its facts by a hand that took it off: the line is else as ao wrote it, or still has what
 * ao works out of it. One typed again, with other words and none of those, leaves out what it was not told of.
 */
export const tookOff = (base: PieceNode, now: PieceNode, own: Own): boolean =>
  lostFact(base, now, (f) => OWN[own].test(f));

/** The same of any fact, by its kind. */
export function lostFact(base: PieceNode, now: PieceNode, is: (fact: string) => boolean): boolean {
  if (!base.facts.some(is) || now.facts.some(is) || putsBack(base, now)) return false;
  const boxed = base.box === null || now.box === null ? base.box === now.box : sameBox(base.box, now.box);
  const measured = base.facts.filter(isMeasured);
  return (boxed && now.text === base.text) || measured.some((f) => now.facts.includes(f));
}

/** A piece's own look taken off its line: its runs' and its list style's go, and its layout's holds. */
export function lookOff(c: PieceCtx, a: string, at: At, base: PieceNode, now: PieceNode, own: Own): Change[] {
  if (!tookOff(base, now, own)) return [];
  const op = {
    set: { [own]: null },
    targets: [{ anchor: a, expect: c.names.get(a) ?? "" }],
    departure: true,
  };
  // A face as its line names it, without what draws it here.
  const said = (factOf(base, own) ?? "").replace(/ \(drawn here with [^)]*\)/gu, "");
  return [change(at, `{${a}} ${said} taken off`, "deck.style", op, [a], c.slide)];
}

/** What a change sets of a piece's look; empty for one of anything else. */
export const setOf = (c: Change): Record<string, unknown> =>
  c.tool === "deck.style" && typeof c.op.set === "object" && c.op.set !== null ? (c.op.set as Record<string, unknown>) : {};

/** The fact a change takes off its piece's line, by its kind; undefined where it takes none. */
export const offOf = (c: Change): ((fact: string) => boolean) | undefined => {
  if (linkSet(c) === "") return (fact) => fact.startsWith("link ");
  if (c.tool === "deck.table" && c.op.lines === null) return isLines;
  const own = (Object.keys(OWN) as Own[]).find((k) => setOf(c)[k] === null);
  return own === undefined ? undefined : (fact) => OWN[own].test(fact);
};

/** The one size a piece's layout gives its words, where the piece sets none of its own; null else. */
export const givenSize = (disk: Pick<Layout, "sizes">, anchor: string | undefined): number | null => {
  const sizes = disk.sizes?.get(anchor ?? "") ?? [];
  return sizes.length === 1 ? (sizes[0] ?? null) : null;
};

/** The facts a piece's layout gives it, as its line would show them were they its own, and the theme's fonts, which no line states. */
export const givenFacts = (disk: Pick<Layout, "sizes" | "paras" | "files">, anchor: string | undefined): readonly string[] => {
  const sizes = disk.sizes?.get(anchor ?? "") ?? [];
  const [first, last] = [sizes[0], sizes.at(-1)];
  return [...(first === undefined || last === undefined ? [] : [sizeText(first, last)]), ...(disk.paras?.get(anchor ?? "") ?? []), ...themeFonts(disk.files.get("theme.md")?.text ?? "")];
};

/** A written alignment or spacing told so: undefined for a change of none. */
function paraTold(c: Change, disk: Pick<Layout, "paras">): Change | undefined {
  const set = setOf(c);
  const k = PARA_KEYS.find((x) => x in set);
  if (k === undefined) return undefined;
  const given = paraFact(disk.paras?.get(c.anchors[0] ?? "") ?? [], k);
  if (set[k] === null) return { ...c, what: `${c.what}: ${given === undefined ? "its layout's holds" : `${q(given)}, its layout's, holds`} now` };
  const same = given !== undefined && PARA_LOOKS[k].value(given) === set[k];
  return same ? { ...c, what: `${c.what}, as its layout has it, so its line states none` } : c;
}

/** Whether a set takes one script's typeface off. */
const takesOff = (fonts: unknown): boolean => typeof fonts === "object" && fonts !== null && Object.values(fonts).includes(null);

/** Written changes of a piece's own look, each told with what its layout gives the piece now that it states none. */
export function ownTold(written: readonly Change[], disk: Pick<Layout, "sizes" | "paras" | "files">): readonly Change[] {
  const theme = themeFonts(disk.files.get("theme.md")?.text ?? "");
  return written.map((c) => {
    const para = paraTold(c, disk);
    if (para !== undefined) return para;
    const [set, given] = [setOf(c), givenSize(disk, c.anchors[0])];
    const font = fontOf(c);
    if (font !== null && theme.some((f) => showsFont(f, font))) return { ...c, what: `${c.what}, the theme's, so its line states none` };
    if (set.font === null || takesOff(set.fonts)) return { ...c, what: `${c.what}: the font the deck gives it holds now` };
    if (set.size === null)
      return { ...c, what: `${c.what}: its layout's ${given === null ? "sizes hold" : `${given} pt holds`} now` };
    if (given === null || set.size !== given) return c;
    return { ...c, what: `${c.what}, the size its layout gives it, so its line states none` };
  });
}
