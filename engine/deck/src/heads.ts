// A slide's file whose head line names no slide of the deck: its anchor lost or mistyped, or the line gone. The file
// is still that slide's where the rest of it says so: its name (`03-<anchor>.md`) with an anchor of the slide on a
// line, or, under a name of its own, every piece's line, all of one slide that has no other file. Its head line gets
// the anchor back before anything reads the file, so the slide is edited, never deleted and made anew, which would
// drop what no new slide takes (a group, a picture), and the receipt says how it was read. A number, date or footer
// line the file lacks is put back too, as a file written like a new slide's leaves it to the layout. A file named for
// a slide whose lines are of two slides is refused whole: nothing says which is meant. A file with no line of the
// deck's is a new slide's, whatever its name: its slide goes once the new one is added (diff-deck.ts). A new slide's
// head line with an anchor made up, as its pieces' lines may have theirs, is read without it.
import { parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { COMES } from "./comes.ts";
import { knownOf, type DeckBase, type SlideBase } from "./folder.ts";
import { unitsOf } from "./waits.ts";

export interface Headed {
  /** The agent's files, each such slide's with its anchor on its head line. */
  readonly files: ReadonlyMap<string, string>;
  readonly noted: readonly Noted[];
  /** Why a file is refused whole, by the file, whose head line above names the slide its name does. */
  readonly refused: ReadonlyMap<string, string>;
}

/** The slide a file's name carries the anchor of. */
export const namedFor = (base: DeckBase, file: string): SlideBase | undefined => {
  const a = /-([a-z0-9]+)\.md$/u.exec(file)?.[1];
  return a === undefined ? undefined : base.slides.find((s) => s.anchor === a);
};

/** Each base anchor's slide: its pieces', their paragraphs' and cells', its notes'. */
const ownersOf = (docs: ReadonlyMap<SlideBase, SlideDoc>): Map<string, SlideBase> =>
  new Map([...docs].flatMap(([s, doc]) => unitsOf(doc).map((a) => [a, s] as const)));

const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";

/** The slide's own lines in a file: all but a number, date or footer line, which any slide's file may hold copied. */
const ownLines = (doc: SlideDoc): SlideDoc => ({
  ...doc,
  pieces: doc.pieces.filter((p) => !COMES.has(nameOf(p))),
});

/** The slide's number, date and footer lines the file has none of, as the folder showed them. */
export function comesMissing(doc: SlideDoc, was: SlideDoc, base: DeckBase, s: SlideBase): { names: string[]; lines: string[] } {
  const has = new Set(doc.pieces.map(nameOf));
  const lost = was.pieces.filter((p) => COMES.has(nameOf(p)) && !has.has(nameOf(p)));
  const shown = (base.files[s.file] ?? "").split("\n");
  return { names: lost.map(nameOf), lines: lost.flatMap((p) => shown.slice(p.line - 1, p.last)) };
}

/** `text` with `lines` after its pieces, before its notes. */
export function withLines(text: string, lines: readonly string[]): string {
  if (lines.length === 0) return text;
  const all = text.replace(/\n$/u, "").split("\n");
  const notes = all.findIndex((l) => /^notes\b/u.test(l));
  const at = notes < 0 ? all.length : notes;
  return `${[...all.slice(0, at), ...lines, ...all.slice(at)].join("\n")}\n`;
}

const headLine = (base: DeckBase, s: SlideBase): string => (base.files[s.file] ?? "").split("\n")[0] ?? "";

/** `text` with the slide's anchor on its head line; with the slide's own head line where it has none, or one of no form. */
function withHead(text: string, doc: SlideDoc, base: DeckBase, s: SlideBase): string {
  if (doc.head === null) return `${headLine(base, s)}\n${text}`;
  if (doc.head.layout === null) return text.replace(/^\s*#.*/u, () => headLine(base, s));
  return text.replace(/^(\s*)#\s*(?:\{[^}\n]*\}[^\S\n]*)?/u, `$1# {${s.anchor}} `);
}

/** `text`, a new slide's, with no anchor on its head line. */
const withoutAnchor = (text: string): string => text.replace(/^(\s*#\s*)\{[^}\n]*\}[^\S\n]*/u, "$1");

/** How the file was read, as the receipt says it. */
function noteOf(doc: SlideDoc, s: SlideBase, kept: readonly string[]): string {
  const a = doc.head?.anchor ?? null;
  const why =
    doc.head === null
      ? "the head line was missing"
      : a === null
        ? "the head line's anchor was missing"
        : `the head line's anchor {${a}} is no slide's`;
  const its = kept.length === 0 ? "" : `, its ${kept.join(" and ")} kept`;
  return `${why}: read as slide {${s.anchor}}${its}`;
}

function mixedWhy(base: DeckBase, own: SlideBase, others: readonly SlideBase[]): string {
  const of = others.map((s) => `slide ${s.number} {${s.anchor}}`).join(" and ");
  return `its head line names no slide, its name is slide ${own.number}'s, and lines of ${of} are in it: nothing of it is written, and each of those slides stays as it was. For slide ${own.number}, write its head line again, \`${headLine(base, own)}\`; for a new slide, give the file a name with no slide's anchor, \`slides/${String(own.number).padStart(2, "0")}a.md\``;
}

export function headed(base: DeckBase, files: ReadonlyMap<string, string>): Headed {
  const known = knownOf(base);
  const isSlide = (a: string | null | undefined): boolean => base.slides.some((s) => s.anchor === a);
  const read = [...files]
    .filter(([file]) => file.startsWith("slides/"))
    .map(([file, text]) => ({ file, text, doc: parseSlide(text, known, base.layouts) }));
  const lost = read.filter((x) => !isSlide(x.doc.head?.anchor));
  if (lost.length === 0) return { files, noted: [], refused: new Map() };
  const docs = new Map(
    base.slides.map((s) => [s, parseSlide(base.files[s.file] ?? "", known, base.layouts)] as const),
  );
  const owners = ownersOf(docs);
  // The slides that have a file: one whose head line or name is theirs.
  const has = new Set(read.flatMap((x) => [x.doc.head?.anchor, namedFor(base, x.file)?.anchor]));
  const out = new Map(files);
  const noted: Noted[] = [];
  const refused = new Map<string, string>();
  for (const { file, text, doc } of lost) {
    const own = ownLines(doc);
    const all = [...new Set(unitsOf(own).flatMap((a) => owners.get(a) ?? []))];
    const named = namedFor(base, file);
    const whole = own.pieces.length > 0 && own.pieces.every((p) => known.pieces.has(p.anchor ?? ""));
    const only = whole && all.length === 1 && !has.has(all[0]?.anchor) ? all[0] : undefined;
    const mine = all.length === 0 ? undefined : (named ?? only);
    if (mine === undefined) {
      const a = doc.head?.anchor ?? null;
      if (a === null) continue;
      out.set(file, withoutAnchor(text));
      noted.push({ at: { file, line: 1 }, note: `{${a}} is no slide of this deck: read as a new slide`, adds: true });
      continue;
    }
    has.add(mine.anchor);
    const others = all.filter((s) => s !== mine);
    if (others.length > 0) {
      out.set(file, withHead(text, doc, base, mine));
      refused.set(file, mixedWhy(base, mine, others));
      continue;
    }
    const kept = comesMissing(doc, docs.get(mine) ?? doc, base, mine);
    out.set(file, withLines(withHead(text, doc, base, mine), kept.lines));
    noted.push({ at: { file, line: null }, note: noteOf(doc, mine, kept.names) });
  }
  return { files: out, noted, refused };
}
