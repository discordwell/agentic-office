// Hand-set faces in the folder: a line's own face, the one most of its words show, goes in its [ ] in styles.md's
// words; a word whose face differs prints in a span, [words]{colour FF0000}. A table's cells share one own face, shown
// on its ⟦table⟧ line, since a row line has no [ ] per cell, but never guidance's colour, which shows on its words, so
// an answer typed over them is not taken for grey. A plain document's lines show none.
import type { InlineToken, ProjectedBlock, RunLook, TextBlock } from "@agentic-office/contracts";
import type { LineFaces } from "@agentic-office/contracts/folder";
import { faceKey, faceWords, numberWord, type FaceOf } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { isGuidanceInk, textInk, type Inked } from "../../../core/styles/guidance.ts";

/** A paragraph's mark, which draws its number, and gives a paragraph with no words its height and words typed there. */
export interface MarkFace {
  /** The font, size, colour and highlight it states of its own. */
  readonly look: RunLook;
  /** Whether it states any property of its own, as bold beside a face. */
  readonly states: boolean;
  /** The points it draws a number in by a size of its own (core/projection/describe.ts numberDrawn); null for none. */
  readonly number: number | null;
}

type Face = { -readonly [K in keyof RunLook]: RunLook[K] };
const FIELDS = ["font", "size", "color", "highlight", "lang"] as const;

/**
 * Each text's face less its highlight, and the characters that show it, a link's words included. A highlight marks
 * words, never a line: a form's blank stays a span, so the words that fill it are written plain.
 */
function weigh(
  tokens: readonly InlineToken[],
  into: Map<string, { look: RunLook; n: number }>,
): void {
  for (const t of tokens) {
    if (t.t === "link") weigh(t.children, into);
    if (t.t !== "text") continue;
    const face: RunLook = t.look ?? {};
    const { highlight: _marker, ...look } = face;
    const key = faceKey(look);
    const had = into.get(key) ?? { look, n: 0 };
    into.set(key, { look: had.look, n: had.n + t.text.replace(/\s/gu, "").length });
  }
}

/** The face most of the texts' characters show, the first on a tie; {} for none. */
function mostOf(texts: readonly (readonly InlineToken[])[]): RunLook {
  const by = new Map<string, { look: RunLook; n: number }>();
  for (const t of texts) weigh(t, by);
  let best: { look: RunLook; n: number } | null = null;
  for (const v of by.values()) if (best === null || v.n > best.n) best = v;
  return best?.look ?? {};
}

const inline = (b: ProjectedBlock): readonly InlineToken[] => ("text" in b ? b.inline : []);

/** Both fields alike: fonts and colours in any case, a field neither sets alike. */
const alike = (a: string | number | undefined, b: string | number | undefined): boolean =>
  typeof a === "string" && typeof b === "string" ? a.toLowerCase() === b.toLowerCase() : a === b;

/** The fields an empty cell takes from the cells around it where its own mark states none: how its words are set. */
const SET = ["font", "size"] as const;
/** A face's font and size alone. */
export const setBy = (f: RunLook): RunLook => ({
  ...(f.font === undefined ? {} : { font: f.font }),
  ...(f.size === undefined ? {} : { size: f.size }),
});
const TAKEN: ReadonlySet<(typeof FIELDS)[number]> = new Set(SET);

/**
 * `face` less each field some of `marks` does not share, since a cell with no words shows no span to say so. A mark
 * that states no font or size of its own shares the table's: a table written by a tool carries them on its words'
 * runs alone, and words typed into its empty cells are set as the cells around them. A colour or a highlight is
 * never taken so: a form's grey prompt is no look for the figures typed beside it. Nor is a font or size that only
 * guidance has, so `words` are the looks of the table's other words.
 */
function sharedBy(face: RunLook, marks: readonly RunLook[], words: readonly RunLook[]): RunLook {
  const out: Face = { ...face };
  for (const k of FIELDS) {
    const share = (m: RunLook): boolean =>
      TAKEN.has(k) && m[k] === undefined
        ? words.some((l) => alike(l[k], face[k]))
        : alike(m[k], face[k]);
    if (!marks.every(share)) delete out[k];
  }
  return out;
}

const WHITE = "FFFFFF";
/**
 * Words that tell a form's reader what to write in the box under them: in a colour, as grey, and not bold, as a head
 * or a label is, or white, as on a head's dark fill.
 */
const guides = (t: InlineToken): boolean =>
  t.t === "text" &&
  t.look?.color !== undefined &&
  t.look.color.toUpperCase() !== WHITE &&
  !t.marks.includes("b");

/** Each table's words that say how its empty cells are set, by its anchor: all but guidance in a row that has none. */
function wordsBeside(
  blocks: readonly ProjectedBlock[],
  empty: ReadonlyMap<AnchorId, RunLook>,
): Map<AnchorId, RunLook[]> {
  const cells = blocks.flatMap((b) => ("text" in b && b.inCell !== null ? [{ b, at: b.inCell }] : []));
  const row = (at: { readonly table: AnchorId; readonly row: number }): string => `${at.table} ${at.row}`;
  const open = new Set(cells.filter((c) => empty.has(c.b.anchor)).map((c) => row(c.at)));
  const out = new Map<AnchorId, RunLook[]>();
  for (const { b, at } of cells) {
    const words = out.get(at.table) ?? [];
    out.set(at.table, words);
    for (const t of b.inline)
      if (t.t === "text" && (open.has(row(at)) || !guides(t))) words.push(t.look ?? {});
  }
  return out;
}

/** The faces a text's words show, with its style's font and size where they set none of their own. */
function setOf(tokens: readonly InlineToken[], style: RunLook): RunLook[] {
  return tokens.flatMap((t): RunLook[] => {
    if (t.t === "link") return setOf(t.children, style);
    if (t.t !== "text" || t.text.trim() === "") return [];
    const [font, size] = [t.look?.font ?? style.font, t.look?.size ?? style.size];
    return [{ ...(font === undefined ? {} : { font }), ...(size === undefined ? {} : { size }) }];
  });
}

/**
 * The face words typed into an empty cell take: each of font and size its mark states none of is the one its row's
 * words share, else the one its column's do, else the table's own.
 */
function emptyOwn(
  table: RunLook,
  mark: RunLook,
  row: readonly RunLook[],
  column: readonly RunLook[],
): RunLook {
  const agree = (k: (typeof SET)[number]): RunLook | undefined => {
    const share = (w: readonly RunLook[]): boolean => w.every((l) => alike(l[k], w[0]?.[k]));
    return mark[k] !== undefined ? undefined : [row, column].find((w) => w.length > 0 && share(w))?.[0];
  };
  const [font, size] = [agree("font") ?? table, agree("size") ?? table];
  const { font: _f, size: _s, ...rest } = table;
  return {
    ...rest,
    ...(font.font === undefined ? {} : { font: font.font }),
    ...(size.size === undefined ? {} : { size: size.size }),
  };
}

/**
 * What each row's words and each column's below the first row, a head's, show; by the table and the number. Guidance in
 * a row of one cell, as over or under a form's answer box, is no word of its column.
 */
function wordsByLine(
  blocks: readonly ProjectedBlock[],
  styles: ReadonlyMap<AnchorId, RunLook>,
): Map<string, RunLook[]> {
  const out = new Map<string, RunLook[]>();
  const add = (key: string, words: readonly RunLook[]): void => {
    out.set(key, [...(out.get(key) ?? []), ...words]);
  };
  const cells = blocks.flatMap((b) => ("text" in b && b.inCell !== null ? [{ b, at: b.inCell }] : []));
  const shared = new Set(cells.filter((c) => c.at.column > 1).map((c) => lineKeys(c.at).row));
  for (const { b, at } of cells) {
    const { row, column } = lineKeys(at);
    const style = styles.get(b.anchor) ?? {};
    add(row, setOf(b.inline, style));
    if (at.row > 1) add(column, setOf(shared.has(row) ? b.inline : b.inline.filter((t) => !guides(t)), style));
  }
  return out;
}
const lineKeys = (c: { readonly table: AnchorId; readonly row: number; readonly column: number }) => ({
  row: `${c.table} row ${c.row}`,
  column: `${c.table} column ${c.column}`,
});

/** The colour the document's text is read in, headings aside. */
function inkOf(blocks: readonly ProjectedBlock[], styles: ReadonlyMap<AnchorId, RunLook>): string {
  const words = (tokens: readonly InlineToken[], style: string): Inked[] =>
    tokens.flatMap((t) => {
      if (t.t === "link") return words(t.children, style);
      return t.t === "text" ? [{ color: t.look?.color ?? style, n: t.text.length }] : [];
    });
  return textInk(
    blocks.flatMap((b) =>
      "text" in b && b.kind !== "heading"
        ? words(b.inline, styles.get(b.anchor)?.color ?? "auto")
        : [],
    ),
  );
}

/**
 * Each text block's faces, and each table's under its anchor: a line's own is its words' most common face, a cell's
 * its table's, less what an empty cell paragraph's mark does not have, which words typed into it take, and less
 * guidance's colour where no empty cell has it too; an empty cell's own is its row's or column's where their words share
 * one. `styles`: each text block's paragraph style face; `faces`: its mark's (source.ts).
 */
export function facesOf(
  blocks: readonly ProjectedBlock[],
  styles: ReadonlyMap<AnchorId, RunLook>,
  faces: ReadonlyMap<AnchorId, MarkFace> = new Map(),
): Map<AnchorId, LineFaces> {
  const empty = new Map<AnchorId, RunLook>();
  for (const b of blocks) {
    const mark = "text" in b && b.text === "" ? faces.get(b.anchor) : undefined;
    if (mark !== undefined) empty.set(b.anchor, mark.look);
  }
  const cells = new Map<AnchorId, (readonly InlineToken[])[]>();
  const marks = new Map<AnchorId, RunLook[]>();
  const first = new Map<AnchorId, RunLook>();
  for (const b of blocks)
    if ("text" in b && b.inCell !== null) {
      const t = b.inCell.table;
      const of = cells.get(t);
      if (of === undefined) cells.set(t, [b.inline]);
      else of.push(b.inline);
      const mark = empty.get(b.anchor);
      if (mark !== undefined) marks.set(t, [...(marks.get(t) ?? []), mark]);
      if (!first.has(t)) first.set(t, styles.get(b.anchor) ?? {});
    }
  const beside = marks.size === 0 ? null : wordsBeside(blocks, empty);
  const ink = cells.size === 0 ? "auto" : inkOf(blocks, styles);
  const shared = (t: AnchorId, texts: readonly (readonly InlineToken[])[]): RunLook => {
    const own = sharedBy(mostOf(texts), marks.get(t) ?? [], beside?.get(t) ?? []);
    if (own.color === undefined || marks.has(t) || !isGuidanceInk(own.color, ink)) return own;
    const { color: _guidance, ...rest } = own;
    return rest;
  };
  const tables = new Map([...cells].map(([t, texts]) => [t, shared(t, texts)]));
  const lines = empty.size === 0 ? new Map<string, RunLook[]>() : wordsByLine(blocks, styles);
  const cellOwn = (b: TextBlock, c: NonNullable<TextBlock["inCell"]>): RunLook => {
    const table = tables.get(c.table) ?? {};
    const mark = empty.get(b.anchor);
    const { row, column } = lineKeys(c);
    return mark === undefined
      ? table
      : emptyOwn(table, mark, lines.get(row) ?? [], lines.get(column) ?? []);
  };
  // An empty line's own is its mark's font and size, which set its height: no other look of it shows.
  const lineOwn = (b: TextBlock, style: RunLook): RunLook => {
    const mark = empty.get(b.anchor);
    return mark === undefined ? mostOf([inline(b)]) : (plainFace(setBy(mark), style) ?? {});
  };
  const out = new Map<AnchorId, LineFaces>();
  for (const [t, own] of tables) out.set(t, { style: first.get(t) ?? {}, own });
  for (const b of blocks) {
    if (!("text" in b)) continue;
    const style = styles.get(b.anchor) ?? {};
    const own = b.inCell === null ? lineOwn(b, style) : cellOwn(b, b.inCell);
    out.set(b.anchor, { style, own, ...(b.inCell === null ? marked(faces.get(b.anchor), style, own) : {}) });
  }
  return out;
}

/** What a line's mark adds to its faces: what it states of its own, and its number's size where the words have another. */
function marked(m: MarkFace | undefined, style: RunLook, own: RunLook): Pick<LineFaces, "mark" | "number"> {
  if (m === undefined || !m.states) return {};
  const other = m.number !== null && m.number !== (own.size ?? style.size);
  return { mark: m.look, ...(other ? { number: m.number } : {}) };
}

/**
 * What the style gives in place of a field a face does not set: auto for colour, none for highlight, its language for
 * a language.
 */
const styleValue = (f: LineFaces, k: (typeof FIELDS)[number]): string | number | undefined =>
  k === "color" ? (f.style.color ?? "auto") : k === "highlight" ? "none" : f.style[k];

/** A line's own face words for its [ ], its font with a size, and its number's size where it is another. */
export const ownWords = (f: LineFaces): string[] => [
  ...faceWords(f.own, f.style),
  ...(f.number === undefined ? [] : [numberWord(f.number)]),
];

/** The words a text's face prints in its span: each field where it differs from its line's own. */
export function spanOf(f: LineFaces): FaceOf {
  return (look) => {
    const l = look ?? {};
    const delta: Face = {};
    for (const k of FIELDS) {
      if (alike(l[k], f.own[k])) continue;
      const v = l[k] ?? styleValue(f, k);
      if (k === "size" && typeof v === "number") delta.size = v;
      else if (k !== "size" && typeof v === "string") delta[k] = v;
    }
    return faceWords(delta, { ...f.style, ...l }).join(" · ");
  };
}

/** A face with each field its style gives taken off, so faces that show alike compare alike. */
export function plainFace(look: RunLook | undefined, style: RunLook): RunLook | undefined {
  if (look === undefined) return undefined;
  const out: Face = {};
  if (look.font !== undefined && look.font.toLowerCase() !== (style.font ?? "").toLowerCase())
    out.font = look.font;
  if (look.size !== undefined && look.size !== style.size) out.size = look.size;
  const ink = (c: string | undefined): string => (c === undefined || c === "000000" ? "auto" : c);
  if (look.color !== undefined && ink(look.color) !== ink(style.color)) out.color = look.color;
  if (look.highlight !== undefined && look.highlight !== "none") out.highlight = look.highlight;
  // A language written as its style's stays: a save that takes the style's language off leaves it on these words.
  if (look.lang !== undefined) out.lang = look.lang;
  return Object.keys(out).length === 0 ? undefined : out;
}
