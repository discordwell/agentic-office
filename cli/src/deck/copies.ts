// A copied slide's other lines: a save writes a copy as deck.slides duplicate with its changed words, and the copy's
// lines added or deleted cannot name the new slide's units until it exists. Once it does, what the copy's file changes
// is laid onto the new slide's (copy-asks.ts): the duplicate keeps every unit in order, so the original's anchors map
// one for one onto the new slide's, and a second pass of the same save writes what the copy still asks. The original
// may show a piece's one paragraph on a line of its own where the new slide shows its words on the piece's line.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import type { Paths } from "@agentic-office/host/state";
import { parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { copyAsks } from "./copy-asks.ts";
import { onlyWords } from "./copy.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";

const anchorsOf = (text: string): string[] =>
  [...text.matchAll(/\{([a-z0-9]+)\}/gu)].map((m) => m[1] ?? "");

/** The original's anchors onto the new slide's; "" for a line the new slide shows on its piece's own. */
type Onto = Map<string, string>;

type Unit = { readonly anchor: string | null };
/** Two lists of units, one for one. */
function eachOnto(was: readonly Unit[], is: readonly Unit[], to: Onto): boolean {
  if (was.length !== is.length) return false;
  was.forEach((w, i) => {
    const n = is[i]?.anchor ?? null;
    if (w.anchor !== null && n !== null) to.set(w.anchor, n);
  });
  return true;
}

/** What a piece's line names it: a joined arrow's, `arrow from {a} right to {b} left`, but for the anchors of its ends. */
const kindOf = (p: PieceNode): string => (p.label.split(" · ")[0] ?? "").replace(/ ".*"$/u, "").replace(/\{[a-z0-9]+\}/gu, "{}");

function parasOnto(was: PieceNode, is: PieceNode, to: Onto): boolean {
  if (eachOnto(was.paras, is.paras, to)) return true;
  const [one, words] = [was.paras[0]?.anchor ?? null, was.paras.length === 1 && is.paras.length === 0];
  if (words && is.text !== null && one !== null) to.set(one, "");
  return words ? is.text !== null : was.text !== null && was.paras.length === 0 && is.paras.length === 1;
}

/** What deck.md gives every slide or takes off it, in the save that copies one too. */
const FOOT: ReadonlySet<string> = new Set(["date", "footer", "slide number"]);

/** The pieces of one but a date, footer or number the other has none of. */
const but = (ps: readonly PieceNode[], other: readonly PieceNode[]): PieceNode[] =>
  ps.filter((p) => !FOOT.has(kindOf(p)) || other.some((o) => kindOf(o) === kindOf(p)));

const slidesOnto = (was: readonly PieceNode[], is: readonly PieceNode[], to: Onto): boolean =>
  piecesOnto(but(was, is), but(is, was), to);

/** What stands under a piece onto what stands under its copy. */
export const pieceOnto = (was: PieceNode, is: PieceNode, to: Onto): boolean =>
  parasOnto(was, is, to) &&
  eachOnto(was.rows.flatMap((r) => r.cells), is.rows.flatMap((r) => r.cells), to) &&
  piecesOnto(was.members, is.members, to);

const piecesOnto = (was: readonly PieceNode[], is: readonly PieceNode[], to: Onto): boolean =>
  eachOnto(was, is, to) &&
  was.every((w, i) => {
    const n = is[i];
    return n !== undefined && kindOf(w) === kindOf(n) && pieceOnto(w, n, to);
  });

/** The original's anchors onto its copy's, piece by piece; null where the two do not hold the same pieces. */
function docsOnto(was: SlideDoc, is: SlideDoc): Onto | null {
  const to: Onto = new Map();
  const heads = eachOnto([{ anchor: was.head?.anchor ?? null }], [{ anchor: is.head?.anchor ?? null }], to);
  const notes =
    eachOnto(was.notes === null ? [] : [was.notes], is.notes === null ? [] : [is.notes], to) &&
    eachOnto(was.notes?.paras ?? [], is.notes?.paras ?? [], to);
  return heads && notes && slidesOnto(was.pieces, is.pieces, to) ? to : null;
}

export interface CopiedOnto {
  /** Each new slide's file, with the copy's text in the new slide's anchors, where it asks for more. */
  readonly texts: ReadonlyMap<string, string>;
  /** The agent's files those texts are of, whose lines the second pass answers for. */
  readonly answered: ReadonlySet<string>;
  /** The copies that ask more than their words whose slide did not copy unit for unit, by the agent's file. */
  readonly unmapped: readonly string[];
}

export const NO_COPIES: CopiedOnto = { texts: new Map(), answered: new Set(), unmapped: [] };

export function copiedOnto(
  mine: ReadonlyMap<string, string>,
  base: DeckBase,
  layout: Layout,
  made: ReadonlyMap<string, string>,
): CopiedOnto {
  const texts = new Map<string, string>();
  const answered = new Set<string>();
  const unmapped: string[] = [];
  for (const [file, anchor] of made) {
    const copy = mine.get(file);
    const of = /^#\s*\{([a-z0-9]+)\}/u.exec(copy ?? "")?.[1];
    const original = base.slides.find((s) => s.anchor === of);
    const fresh = layout.base.slides.find((s) => s.anchor === anchor);
    const now = fresh === undefined ? undefined : layout.files.get(fresh.file)?.text;
    if (copy === undefined || original === undefined || fresh === undefined || now === undefined)
      continue;
    const text = base.files[original.file] ?? "";
    const [was, is] = [anchorsOf(text), anchorsOf(now)];
    const read = (t: string): SlideDoc => parseSlide(t, knownOf(base), base.layouts);
    const to =
      docsOnto(read(text), parseSlide(now, knownOf(layout.base), layout.base.layouts)) ??
      (was.length === is.length ? new Map(was.map((a, i) => [a, is[i] ?? a] as const)) : null);
    if (to === null) {
      // The copy's other lines cannot be laid onto the new slide's; one that asks only its words has none.
      if (!onlyWords(read(text), read(copy))) unmapped.push(file);
      continue;
    }
    const onto = copyAsks(copy, { original: text, now, to });
    if (onto === now) continue;
    texts.set(fresh.file, onto);
    answered.add(file);
  }
  return { texts, answered, unmapped };
}

/** Each copied slide's file laid onto its new slide's, written into the folder for the save's second pass. */
export function layCopies(
  p: Paths,
  mine: ReadonlyMap<string, string>,
  base: DeckBase,
  layout: Layout,
  made: ReadonlyMap<string, string>,
): CopiedOnto {
  const onto = copiedOnto(mine, base, layout, made);
  for (const [path, text] of onto.texts) writeFileSync(join(p.folder, path), text);
  return onto;
}

/** What a save's next pass writes: the files it reads alone, the copied slides' among them, and its receipt's head. */
export interface Next {
  readonly files: ReadonlySet<string>;
  readonly slides: ReadonlySet<string>;
  readonly head: string;
}

/** What the next pass writes: the copied slides' other lines, and what the lines of the pieces this one copied, some `whole`, ask; `later`: the files that hold lines of copies to make; `ahead`: those with cards typed above the first of their row. */
export function nextOf(
  onto: CopiedOnto,
  pieces: ReadonlySet<string>,
  whole: ReadonlySet<string> = new Set(),
  later: ReadonlySet<string> = new Set(),
  ahead: ReadonlySet<string> = new Set(),
): Next | null {
  const slides = new Set(onto.texts.keys());
  const heads = [
    ...(slides.size === 0 ? [] : ["the copied slides' added and deleted lines"]),
    ...(pieces.size === 0 ? [] : ["what the lines of the pieces it copied ask besides their words"]),
    ...(later.size === 0 ? [] : ["the lines that waited for a slide, a piece or a layout to be there"]),
    ...(whole.size === 0 ? [] : ["what the lines of the pieces it copied whole change on them"]),
    ...(ahead.size === 0 ? [] : ["the places of the cards typed above the first of their row"]),
  ];
  if (heads.length === 0) return null;
  return { files: new Set([...slides, ...pieces, ...whole, ...later, ...ahead]), slides, head: `Then ${heads.join(", and ")}:` };
}
