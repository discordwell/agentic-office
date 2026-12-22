// A group, a card, a table, a chart, a picture or a text box taken to a slide by its lines, from another slide or a second time
// on its own: the save copies the piece they are of whole (deck.place `copy.on`), its look, its pictures and its links
// with it, at the box its line gives, and writes what else the lines change in the pass after (whole-lines.ts). The
// piece is the one whose anchors the lines were copied with (repeats.ts), or, for lines with none, the one of the deck
// they are most like: of the same kinds of pieces in the same looks. The piece copied stays as it is.
import type { PieceNode, SlideDoc } from "@agentic-office/service/ao/deck";
import { blockLines } from "./blocks.ts";
import { change, type Change, type Problem } from "./change.ts";
import type { SlideBase } from "./folder.ts";
import { copiesWhole, nameOf, SIZED_TABLE } from "./kinds.ts";
import { blockOf, isRow, likeness, sameLines } from "./like-lines.ts";
import { pieceKey, untakenFacts } from "./new-piece.ts";
import { boxText } from "./refits.ts";
import { cellsKey, type CopiedPieces } from "./repeats.ts";
import { copiedFor } from "./shape-copy.ts";

/** A piece of the deck a save can copy whole, with its block's lines in the folder. */
export interface Source {
  readonly anchor: string;
  readonly piece: PieceNode;
  readonly slide: SlideBase;
  readonly block: readonly string[];
  /** Whether it is in a group. */
  readonly member: boolean;
}

export interface WholeCtx {
  readonly file: string;
  readonly slide: string;
  readonly names: ReadonlyMap<string, string>;
  /** The agent's file, line by line. */
  readonly lines: readonly string[];
  readonly pieces: CopiedPieces;
  readonly sources: readonly Source[];
  readonly layouts: Readonly<Record<string, readonly string[]>>;
}

/** Every piece of the base's slides a save copies whole. */
export function sourcesOf(
  slides: readonly { readonly slide: SlideBase; readonly doc: SlideDoc }[],
  files: Readonly<Record<string, string>>,
  layouts: Readonly<Record<string, readonly string[]>>,
): Source[] {
  const places = new Set(Object.values(layouts).flat());
  return slides.flatMap(({ slide, doc }) => {
    const lines = (files[slide.file] ?? "").split("\n");
    const under = (ps: readonly PieceNode[], member: boolean): Source[] =>
      ps.flatMap((p) => [
        ...(p.anchor === null || p.box === null || !copiesWhole(p, places)
          ? []
          : [{ anchor: p.anchor, piece: p, slide, block: blockOf(lines.slice(p.line - 1, p.last)), member }]),
        ...under(p.members, true),
      ]);
    return under(doc.pieces, false);
  });
}

/** Less alike than this, by the looks of their pieces, lines with no anchors are not a copy's of the deck's piece. */
const ALIKE = 0.5;

/** A piece's kind, by which it is like another: its line's name without the title it holds. */
const kindOf = (p: PieceNode): string => (p.chart !== null ? "chart" : nameOf(p).replace(/ ".*"$/u, ""));

/** How alike two blocks of one kind are: by their pieces' looks, a chart's by the lines under it that are the same. */
function alikeness(kind: string, mine: readonly string[], own: readonly string[]): number {
  if (kind !== "chart") return likeness(mine, own);
  return sameLines(mine.slice(1), own.slice(1)) / Math.max(1, mine.length - 1);
}

/** The facts of a text box's line that a new one's does not take, so that a copy's line has them from the box it is of. */
const boxFactsShown = (p: PieceNode): string[] => (nameOf(p) === "text box" ? untakenFacts(p.facts) : []);

/** The piece lines with no anchors are a copy of: the most alike, of those the one that shares the most lines. */
function alike(c: Pick<WholeCtx, "sources">, p: PieceNode, block: readonly string[]): Source | undefined {
  const facts = boxFactsShown(p);
  const kind = kindOf(p);
  const near = c.sources
    .filter((s) => s.block.length > 0 && kindOf(s.piece) === kind)
    .filter((s) => facts.every((f) => s.piece.facts.includes(f)))
    .map((s) => ({ s, like: alikeness(kind, block, s.block) }))
    .filter((x) => x.like >= ALIKE);
  const most = Math.max(...near.map((x) => x.like));
  const best = near.filter((x) => x.like === most).map((x) => ({ ...x, same: sameLines(block, x.s.block) }));
  return best.sort((a, b) => b.same - a.same)[0]?.s;
}

/** Several sizes or colours in one fact, `text 14–18 pt` or `words 000000, accent2 on FFFFFF`, which no new box's line sets. */
const SEVERAL = /^(?:text|words) \S+?(?:–|, )/u;

/** Whether a line names what only the folder's do: several looks in one fact, or a text box's facts no new one takes. */
function onlyShown(now: SlideDoc, p: PieceNode): boolean {
  if (boxFactsShown(p).length > 0) return true;
  const several = p.kind === "table" ? [] : p.facts.filter((f) => SEVERAL.test(f));
  // A shape's line under the one it was copied from is a new shape in that one's look (shape-copy.ts).
  const own = nameOf(p) === "text box" ? undefined : copiedFor(now, p);
  return several.some((f) => own?.facts.includes(f) !== true);
}

/** Whether a line with no anchor is one no other form of a new piece reads: as the folder writes a piece it holds. */
function asShown(c: Pick<WholeCtx, "layouts">, now: SlideDoc, p: PieceNode): boolean {
  if (onlyShown(now, p)) return true;
  if (/^group "|^chart, /u.test(p.label) || SIZED_TABLE.test(p.label)) return true;
  if (/^picture "/u.test(p.label)) return p.text === null;
  const named = Object.values(c.layouts).some((ps) => ps.includes(nameOf(p)));
  return p.kind === "placeholder" && p.box !== null && !named && copiedFor(now, p) === undefined;
}

/** The piece `p`'s lines are a copy of; undefined for a line another form reads, or that no piece of the deck is like. */
function sourceOf(c: WholeCtx, now: SlideDoc, p: PieceNode, block: readonly string[]): Source | undefined {
  const of = c.pieces.get(cellsKey(c.file, p.line));
  const given = c.sources.find((s) => s.anchor === of);
  // A text box's line shows neither its form nor its shadow, so one with its anchors is a copy on its own slide too.
  if (given !== undefined && (given.slide.anchor !== c.slide || nameOf(p) === "text box" || asShown(c, now, p))) return given;
  return asShown(c, now, p) ? alike(c, p, block) : undefined;
}

/** The nearest piece whose line is above `p`'s, right in front of which its copy is drawn; null for none. */
const under = (now: SlideDoc, p: PieceNode): string | null =>
  now.pieces.filter((x) => x.anchor !== null && x.line < p.line).at(-1)?.anchor ?? null;

/** Whether a new slide's table, typed with its size as the folder shows one and no anchor, is `from`'s: half its rows are. */
function itsRows(block: readonly string[], from: Source): boolean {
  const rows = block.filter(isRow);
  return 2 * sameLines(rows, from.block.filter(isRow)) >= rows.length;
}

/** The copies a slide's new lines ask for, and the slide without those lines. */
export function wholeCopies(c: WholeCtx, now: SlideDoc): { readonly now: SlideDoc; readonly copies: Change[] } {
  const done = new Set<PieceNode>();
  const [front, over]: [Change[], Change[]] = [[], []];
  for (const p of now.pieces) {
    if (p.anchor !== null) continue;
    const at = { file: c.file, line: p.line, lines: blockLines([p]) };
    const from = sourceOf(c, now, p, blockOf(c.lines.slice(p.line - 1, p.last)));
    const own = from?.piece.box ?? null;
    if (from === undefined || own === null) continue;
    done.add(p);
    // A table's rows make its height and its columns its width, which its own line sets once it stands.
    const size = from.piece.rows.length > 0 || p.box === null ? own : p.box;
    const box = { x: p.box?.x ?? own.x, y: p.box?.y ?? own.y, w: size.w, h: size.h };
    const below = under(now, p);
    const kind = from.piece.rows.length > 0 ? "table" : kindOf(p);
    const where = from.slide.anchor === c.slide ? "" : ` of slide ${from.slide.number}`;
    const copy = {
      ...change(
        at,
        `${/^[aeiou]/u.test(kind) ? "an" : "a"} ${kind} added at ${boxText(box)}, a copy of {${from.anchor}}${where}`,
        "deck.place",
        {
          targets: [{ anchor: from.anchor, expect: c.names.get(from.anchor) ?? "" }],
          ...(from.member ? { member: true } : {}),
          copy: { ...box, on: c.slide, ...(below === null ? {} : { over: below }) },
        },
        [from.anchor],
        c.slide,
      ),
      makes: pieceKey(c.file, p.line),
      whole: from.anchor,
    };
    // Each is drawn right in front of the piece its line stands under, so of several there the last goes first.
    if (below === null) front.push(copy);
    else over.unshift(copy);
  }
  return done.size === 0
    ? { now, copies: [] }
    : { now: { ...now, pieces: now.pieces.filter((p) => !done.has(p)) }, copies: [...front, ...over] };
}

/** The piece a new slide's lines with no anchor are a copy of; `taken`: a new slide's own forms read such a line. */
function unanchored(c: Pick<WholeCtx, "sources" | "layouts" | "lines">, doc: SlideDoc, p: PieceNode, taken: boolean): Source | undefined {
  if (!asShown(c, doc, p)) return undefined;
  const block = blockOf(c.lines.slice(p.line - 1, p.last));
  if (nameOf(p) === "text box") return onlyShown(doc, p) ? alike(c, p, block) : undefined;
  if (!taken || p.kind === null) return alike(c, p, block);
  const from = SIZED_TABLE.test(p.label) ? alike(c, p, block) : undefined;
  return from !== undefined && itsRows(block, from) ? from : undefined;
}

/**
 * A new slide's lines without those of other slides' pieces it is to hold copies of, each a problem said only where the
 * slide is not added: once it is, its lines stand on it, and the save's next pass makes the copies there. `stands`: the
 * file each piece's own line is on now; one with none goes from its slide once its copy is made (cut-later.ts). A text
 * box's line with no anchor is a new text box's (new-slide.ts), but one only the folder writes so.
 */
export function copiesLater(
  c: Omit<WholeCtx, "slide" | "names" | "pieces">,
  doc: SlideDoc,
  stands: ReadonlyMap<string, string>,
): { readonly doc: SlideDoc; readonly later: Problem[] } {
  const own = new Set(c.layouts[doc.head?.layout ?? ""] ?? []);
  const later: Problem[] = [];
  const pieces = doc.pieces.filter((p) => {
    const taken = p.kind === "table" || own.has(nameOf(p));
    const from =
      p.anchor === null
        ? unanchored(c, doc, p, taken)
        : c.sources.find((s) => s.anchor === p.anchor);
    if (from === undefined) return true;
    later.push({
      at: { file: c.file, line: p.line, lines: blockLines([p]) },
      why: `it is written as a copy of {${from.anchor}} of slide ${from.slide.number} once this slide is added`,
      later: "piece",
      of: from.anchor,
      ...(stands.has(from.anchor) ? {} : { holds: [from.anchor] }),
    });
    return false;
  });
  return { doc: later.length === 0 ? doc : { ...doc, pieces }, later };
}
