// Footnotes and endnotes that a script put in as plain paragraphs: they print as large as the text above them, though
// the file has a style for notes, which Word gives each one it puts in. And their marks, brought over from another file
// without the style that raises them, or put side by side.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, child, NOTE_PARTS, noteStyles, outermost, viewOf, type Named, type Piece, type StyleSheet, type WBlock, type WPara } from "../../core/index.ts";
import { textContent } from "../../core/xml/index.ts";

export interface PlainNotes {
  readonly kind: "footnote" | "endnote";
  /** What they show in and what the file's style for them would show, in points. */
  readonly size: number;
  readonly would: number;
  /** The id and the name of the style for a note's words. */
  readonly style: { readonly id: string; readonly name: string };
}

/** The size of a run no style gives one, in half points. */
const PLAIN = "20";

const parasIn = (blocks: readonly WBlock[]): WPara[] => blocks.flatMap((b) => (b.k === "p" ? [b] : []));
const texts = (pieces: readonly Piece[]): Extract<Piece, { k: "text" }>[] => pieces.flatMap((p) => (p.k === "text" && /\p{L}/u.test(p.text) ? [p] : []));

/** The size most of these paragraphs' words are in, in half points. */
function sizeOf(paras: readonly WPara[]): number {
  const sizes = paras.flatMap((p) => texts(p.pieces).map((t) => Number(t.props.sz ?? PLAIN)));
  return [...Map.groupBy(sizes, (s) => s)].toSorted(([, a], [, b]) => b.length - a.length)[0]?.[0] ?? 0;
}

function sizeBy(sheet: StyleSheet, id: string | null, seen: readonly string[] = []): number {
  const style = id === null || seen.includes(id) ? undefined : sheet.byId.get(id);
  if (style === undefined) return Number(sheet.defaults.sz ?? PLAIN);
  return style.rPr.sz === undefined ? sizeBy(sheet, style.basedOn, [...seen, style.id]) : Number(style.rPr.sz);
}

/** The notes of a file that have no style of their own, all of a kind, and so stand as large as its text. */
export function plainNotes(doc: OpenDocument): PlainNotes[] {
  const { sheet, stories } = viewOf(doc).wdoc;
  const parasOf = (scope: string): WPara[] => parasIn(stories.find((s) => s.scope === scope)?.blocks ?? []);
  const body = sizeOf(parasOf("body"));
  return (["fn", "en"] as const).flatMap((scope): PlainNotes[] => {
    const id = noteStyles(sheet, NOTE_PARTS[scope]).text;
    const paras = parasOf(scope).filter((p) => texts(p.pieces).length > 0);
    if (id === null || paras.length === 0 || paras.some((p) => p.styleId !== null && p.styleId !== sheet.defaultParagraph)) return [];
    const [size, would] = [sizeOf(paras), sizeBy(sheet, id)];
    if (size < body || would >= body) return [];
    return [{ kind: scope === "fn" ? "footnote" : "endnote", size: size / 2, would: would / 2, style: { id, name: sheet.byId.get(id)?.name ?? id } }];
  });
}

export interface FlatMarks {
  readonly kind: PlainNotes["kind"];
  /** The style that the marks name and the file does not have. */
  readonly style: string;
  /** Whether they stand before the notes themselves, or in the text. */
  readonly inNotes: boolean;
  /** The words beside the first of them. */
  readonly beside: string;
}
const KINDS = ["fn", "en"] as const;
const kindOf = (scope: (typeof KINDS)[number]): PlainNotes["kind"] => (scope === "fn" ? "footnote" : "endnote");
const spaced = (t: string): string => t.replace(/\s+/gu, " ").trim();
const has = (n: Named, at: number, name: string): boolean => child(n, at, name) >= 0;
const wordsIn = (n: Named, at: number): string => outermost(n, at, "w:t").map((t) => textContent(n.t, t)).join("");

/** The marks of notes that nothing raises, as the style they name is not in the file: "1Rent" and "midwinter1". */
export function flatMarks(doc: OpenDocument): FlatMarks[] {
  const { sheet, stories } = viewOf(doc).wdoc;
  return KINDS.flatMap((scope) =>
    [true, false].flatMap((inNotes): FlatMarks[] => {
      const n = stories.find((s) => s.scope === (inNotes ? scope : "body"))?.named;
      const mark = `w:${inNotes ? NOTE_PARTS[scope].mark : NOTE_PARTS[scope].reference}`;
      const paras = n === undefined ? [] : outermost(n, n.t.root, "w:p").filter((p) => wordsIn(n, p).trim() !== "");
      const flat = paras.flatMap((p) => {
        const [r] = n === undefined ? [] : outermost(n, p, "w:r").filter((x) => has(n, x, mark));
        if (n === undefined || r === undefined) return [];
        const look = child(n, r, "w:rPr");
        const style = attr(n, child(n, look, "w:rStyle"), "w", "val");
        const isRaised = has(n, look, "w:vertAlign") || has(n, look, "w:position");
        return style === undefined || isRaised || sheet.byId.has(style) ? [] : [{ kind: kindOf(scope), style, inNotes, beside: spaced(wordsIn(n, p)) }];
      });
      return flat.slice(0, 1);
    }),
  );
}

/** The words of each paragraph in which two marks of notes stand side by side with nothing between them: 1 and 2 read as 12. */
export function metMarks(doc: OpenDocument): string[] {
  const n = viewOf(doc).wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return [];
  const isMark = (r: number): boolean => KINDS.some((k) => has(n, r, `w:${NOTE_PARTS[k].reference}`));
  return outermost(n, n.t.root, "w:p").flatMap((p) => {
    const runs = outermost(n, p, "w:r").filter((r) => isMark(r) || wordsIn(n, r) !== "");
    return runs.some((r, k) => isMark(r) && wordsIn(n, r) === "" && runs[k - 1] !== undefined && isMark(runs[k - 1] as number)) ? [spaced(wordsIn(n, p))] : [];
  });
}
