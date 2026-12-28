// Hand-set faces in the folder: a line's own face, the one most of its words show, goes in its [ ] in styles.md's
// words; a word whose face differs prints in a span, [words]{colour FF0000}. A table's cells share one own face, shown
// on its ⟦table⟧ line, since a row line has no [ ] per cell, but never guidance's colour, which shows on its words, so
// an answer typed over them is not taken for grey. A plain document's lines show none. The typefaces of words in more
// scripts than one are line-fonts.ts'.
import type { InlineToken, RunLook, TextBlock } from "@agentic-office/contracts";
import type { LineFaces } from "@agentic-office/contracts/folder";
import {
  faceIn,
  faceKey,
  facesNamed,
  faceWords,
  numberWord,
  sameFace,
  SCRIPTS,
  scriptsShown,
  type FaceOf,
  type Script,
} from "@agentic-office/contracts/marks";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId } from "@agentic-office/types";
import { joined, keptSteps, keptWith } from "../../../core/kept.ts";
import { isGuidanceInk, textInk, type Inked } from "../../../core/styles/guidance.ts";
import {
  alikeIn,
  mostFonts,
  namesFont,
  oneFont,
  parted,
  plainFonts,
  toldBeside,
  scriptsUsed,
  spanFonts,
  wordsIn,
  type Fonts,
  type Word,
} from "./line-fonts.ts";
import type { Stretch } from "./stretch.ts";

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
/** A face's fields but its typefaces. */
const FIELDS = ["size", "color", "highlight", "lang"] as const;
interface Most {
  readonly look: RunLook;
  /** The scripts the texts are written in. */
  readonly scripts: readonly Script[];
}

/**
 * The face most of the texts' characters show, less its highlight, the first on a tie; {} for none. A highlight marks
 * words, never a line: a form's blank stays a span, so the words that fill it are written plain. Words in several
 * scripts share a face where all but their typefaces is alike, and name the typeface of each script; signs without a
 * letter tell none there.
 */
function mostOf(texts: readonly (readonly InlineToken[])[]): Most {
  const all = wordsIn(texts);
  const scripts = scriptsUsed(all);
  const words = latinAlone(scripts) ? all : all.filter((w) => scriptsShown(w.text).length > 0);
  const several = scripts.length > 1;
  interface Alike {
    readonly look: RunLook;
    n: number;
    readonly words: Word[];
  }
  const by = new Map<string, Alike>();
  for (const w of words) {
    const { highlight: _marker, ...face } = w.look;
    const look = several ? parted(face).rest : face;
    const had: Alike = by.get(faceKey(look)) ?? { look, n: 0, words: [] };
    had.n += w.n;
    had.words.push(w);
    by.set(faceKey(look), had);
  }
  let best: Alike | null = null;
  for (const v of by.values()) if (best === null || v.n > best.n) best = v;
  const look = best?.look ?? {};
  return { look: several ? { ...mostFonts(best?.words ?? []), ...look } : look, scripts };
}

/** Both fields alike: fonts and colours in any case, a field neither sets alike. */
const alike = (a: string | number | undefined, b: string | number | undefined): boolean =>
  typeof a === "string" && typeof b === "string" ? a.toLowerCase() === b.toLowerCase() : a === b;

/** A face's typefaces and size alone: what an empty cell takes from the cells around it where its own mark has none. */
export const setBy = (f: RunLook): RunLook => ({
  ...parted(f).fonts,
  ...(f.size === undefined ? {} : { size: f.size }),
});

/**
 * `face` less each field some of `marks` does not share, since a cell with no words shows no span to say so. A mark
 * that states no font or size of its own shares the table's: a table written by a tool carries them on its words'
 * runs alone, and words typed into its empty cells are set as the cells around them. A colour or a highlight is
 * never taken so: a form's grey prompt is no look for the figures typed beside it. Nor is a font or size that only
 * guidance has, so `words` are the looks of the table's other words.
 */
function sharedBy(most: Most, marks: readonly RunLook[], words: readonly RunLook[]): RunLook {
  const { look: face, scripts } = most;
  const { rest, fonts } = parted(face);
  const out: Face = { ...rest };
  for (const k of FIELDS) {
    const share = (m: RunLook): boolean =>
      k === "size" && m[k] === undefined
        ? words.some((l) => alike(l[k], face[k]))
        : alike(m[k], face[k]);
    if (!marks.every(share)) delete out[k];
  }
  const share = (m: RunLook): boolean =>
    namesFont(m)
      ? alikeIn(m, face, scripts)
      : words.some((l) => scripts.some((s) => alikeIn(l, face, [s])));
  return { ...(marks.every(share) ? fonts : {}), ...out };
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

/** The words of a table that say how its empty cells are set: all but guidance in a row that has none. */
function wordsBeside(cells: readonly CellText[], empty: ReadonlyMap<AnchorId, RunLook>): RunLook[] {
  const open = new Set(cells.flatMap((b) => (empty.has(b.anchor) ? [b.inCell.row] : [])));
  return cells.flatMap((b) =>
    b.inline.flatMap((t) => (t.t === "text" && (open.has(b.inCell.row) || !guides(t)) ? [t.look ?? {}] : [])),
  );
}

/** What a text's words are set in: the typeface of each script they are written in, and their size. */
interface Setting {
  readonly fonts: readonly (readonly [Script, string | undefined])[];
  readonly size: number | undefined;
}
/** The settings a text's words show, with their style's font and size where they set none of their own. */
const setOf = (tokens: readonly InlineToken[], style: RunLook): readonly Setting[] =>
  settings(tokens, [style], () =>
    wordsIn([tokens])
      .filter((w) => w.n > 0)
      .map(({ text, look }) => ({
        fonts: scriptsShown(text).map((s) => [s, faceIn(look, s) ?? faceIn(style, s)] as const),
        size: look.size ?? style.size,
      })),
  );
const settings = keptWith<readonly Setting[]>();

/** The typefaces words share, one for each script they are written in; null where a script has several. */
function fontsShared(words: readonly Setting[]): Fonts | null {
  const by = new Map<Script, string | undefined>();
  for (const [s, font] of words.flatMap((w) => w.fonts))
    if (!by.has(s)) by.set(s, font);
    else if (!sameFace(by.get(s), font)) return null;
  return facesNamed(
    SCRIPTS.filter((s) => by.has(s)),
    (s) => by.get(s),
  );
}

/**
 * The face words typed into an empty cell take: each of font and size its mark states none of is the one its row's
 * words share, else the one its column's do, else the table's own.
 */
function emptyOwn(
  table: RunLook,
  mark: RunLook,
  row: readonly Setting[],
  column: readonly Setting[],
): RunLook {
  const beside = [row, column].filter((w) => w.length > 0);
  const sized = mark.size === undefined ? beside.find((w) => w.every((l) => l.size === w[0]?.size)) : undefined;
  const fonts = namesFont(mark) ? undefined : beside.map(fontsShared).find((f) => f !== null);
  const own = parted(table);
  const { size: _size, ...rest } = own.rest;
  const size = sized === undefined ? table.size : sized[0]?.size;
  return { ...(fonts ?? own.fonts), ...rest, ...(size === undefined ? {} : { size }) };
}

/**
 * What the words of each row of a table and of each column below the first row, a head's, show; by "row" or "column" and
 * the number. Guidance in a row of one cell, as over or under a form's answer box, is no word of its column.
 */
function* wordsByLine(
  cells: readonly CellText[],
  styles: ReadonlyMap<AnchorId, RunLook>,
): Steps<Map<string, Setting[]>> {
  const out = new Map<string, Setting[]>();
  const add = (key: string, words: readonly Setting[]): void => {
    const had = out.get(key);
    if (had === undefined) out.set(key, [...words]);
    else had.push(...words);
  };
  const shared = new Set(cells.flatMap((b) => (b.inCell.column > 1 ? [b.inCell.row] : [])));
  for (const b of cells) {
    yield;
    const { row, column } = b.inCell;
    const style = styles.get(b.anchor) ?? {};
    add(`row ${row}`, setOf(b.inline, style));
    if (row > 1) add(`column ${column}`, setOf(shared.has(row) ? b.inline : b.inline.filter((t) => !guides(t)), style));
  }
  return out;
}

const inksBy = keptWith<readonly Inked[]>();
/** The colour the document's text is read in, headings aside. */
const inkOf = (stretches: readonly Stretch[]): string =>
  textInk(stretches.flatMap((s) => inksBy(s, [], () => inksIn(s))));

/** How many characters of a stretch's text are in each colour. */
function inksIn({ blocks, faces }: Stretch): Inked[] {
  const out = new Map<string, number>();
  const words = (tokens: readonly InlineToken[], style: string): void => {
    for (const t of tokens)
      if (t.t === "link") words(t.children, style);
      else if (t.t === "text") out.set(t.look?.color ?? style, (out.get(t.look?.color ?? style) ?? 0) + t.text.length);
  };
  for (const b of blocks) if ("text" in b && b.kind !== "heading") words(b.inline, faces.get(b.anchor)?.color ?? "auto");
  return [...out].map(([color, n]) => ({ color, n }));
}

/** A cell's paragraph. */
type CellText = TextBlock & { readonly inCell: NonNullable<TextBlock["inCell"]> };
type Faces = ReadonlyMap<AnchorId, LineFaces>;
/** What a stretch holds of a table's cells: none where it holds its head alone. */
interface Cells {
  readonly table: AnchorId;
  readonly texts: readonly CellText[];
  readonly of: Stretch;
}
const cellsBy = keptWith<readonly Cells[]>();
const cellsIn = (of: Stretch): readonly Cells[] =>
  cellsBy(of, [], () => {
    const texts = Map.groupBy(of.blocks.filter((b): b is CellText => "text" in b && b.inCell !== null), (b) => b.inCell.table);
    const tables = new Set([...of.blocks.flatMap((b) => (b.kind === "table" ? [b.anchor] : [])), ...texts.keys()]);
    return [...tables].map((table) => ({ table, texts: texts.get(table) ?? [], of }));
  });

const linesBy = keptWith<Faces>();
const tableBy = keptSteps<Faces>();

/** Each text block's faces, and each table's under its anchor. */
export interface AllFaces {
  readonly all: Faces;
  /** By stretch: the lines' faces and those of the tables whose cells it holds, each the very ones they were. */
  readonly each: readonly (readonly Faces[])[];
}

/**
 * Each text block's faces, and each table's under its anchor: a line's own is its words' most common face, a cell's
 * its table's, less what an empty cell paragraph's mark does not have, which words typed into it take, and less
 * guidance's colour where no empty cell has it too; an empty cell's own is its row's or column's where their words share
 * one. `among`: the stretches of a longer document that these stand in, whose text has a say in what its colour is.
 */
export function* facesOf(stretches: readonly Stretch[], among: readonly Stretch[] = []): Steps<AllFaces> {
  const cells = stretches.map(cellsIn);
  yield;
  const ofTables = [...Map.groupBy(cells.flat(), (c) => c.table)].filter(([, own]) => own.some((c) => c.texts.length > 0));
  const ink = ofTables.length === 0 ? "auto" : inkOf([...among, ...stretches]);
  const tables = new Map<AnchorId, Faces>();
  for (const [t, own] of ofTables) {
    yield;
    tables.set(t, yield* tableBy(own[0] ?? own, [ink, ...own], () => tableFaces(t, own, ink)));
  }
  const lines: Faces[] = [];
  for (const s of stretches) {
    yield;
    lines.push(linesBy(s, [], () => faceLines(s)));
  }
  return {
    all: joined([...tables.values(), ...lines]),
    each: stretches.map((_, k) => [lines[k] ?? new Map(), ...(cells[k] ?? []).flatMap((c) => tables.get(c.table) ?? [])]),
  };
}

/** The faces of the lines of a stretch that stand in no cell. */
function faceLines({ blocks, faces, markFaces }: Stretch): Faces {
  const out = new Map<AnchorId, LineFaces>();
  for (const b of blocks) {
    if (!("text" in b) || b.inCell !== null) continue;
    const [style, mark] = [faces.get(b.anchor) ?? {}, markFaces.get(b.anchor)];
    out.set(
      b.anchor,
      lineFaces(b.inline, [style, mark, b.text === ""], () => {
        // An empty line's own is its mark's font and size, which set its height: no other look of it shows.
        const own = b.text !== "" || mark === undefined ? mostOf([b.inline]).look : (plainFace(setBy(mark.look), style) ?? {});
        return { style, own, ...inScripts(scriptsUsed(wordsIn([b.inline]))), ...marked(mark, style, own) };
      }),
    );
  }
  return out;
}

/** The faces of a table and of its cells' paragraphs. */
function* tableFaces(t: AnchorId, own: readonly Cells[], ink: string): Steps<Faces> {
  const cells = own.flatMap((c) => c.texts);
  const styles = new Map(own.flatMap(({ texts, of }) => texts.flatMap((b) => { const f = of.faces.get(b.anchor); return f === undefined ? [] : [[b.anchor, f] as const]; })));
  const empty = new Map(own.flatMap(({ texts, of }) => texts.flatMap((b) => { const m = b.text === "" ? of.markFaces.get(b.anchor) : undefined; return m === undefined ? [] : [[b.anchor, m.look] as const]; })));
  const shared = (): Most => {
    const most = mostOf(cells.map((b) => b.inline));
    const look = sharedBy(most, [...empty.values()], empty.size === 0 ? [] : wordsBeside(cells, empty));
    if (look.color === undefined || empty.size > 0 || !isGuidanceInk(look.color, ink)) return { ...most, look };
    const { color: _guidance, ...rest } = look;
    return { ...most, look: rest };
  };
  yield;
  const table = shared();
  const lines = empty.size === 0 ? new Map<string, Setting[]>() : yield* wordsByLine(cells, styles);
  const scripts = inScripts(table.scripts);
  const out = new Map<AnchorId, LineFaces>([[t, { style: styles.get(cells[0]?.anchor as AnchorId) ?? {}, own: table.look, ...scripts }]]);
  for (const b of cells) {
    yield;
    const [style, mark] = [styles.get(b.anchor) ?? {}, empty.get(b.anchor)];
    const { row, column } = b.inCell;
    const look = mark === undefined ? table.look : emptyOwn(table.look, mark, lines.get(`row ${row}`) ?? [], lines.get(`column ${column}`) ?? []);
    out.set(b.anchor, { style, own: look, ...scripts });
  }
  return out;
}

const lineFaces = keptWith<LineFaces>();

const latinAlone = (scripts: readonly Script[]): boolean => scripts.length === 1 && scripts[0] === "latin";
/** A line's scripts, said where they are not Latin alone. */
const inScripts = (scripts: readonly Script[]): Pick<LineFaces, "scripts"> =>
  latinAlone(scripts) ? {} : { scripts };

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
  return (look, text = "") => {
    const l = look ?? {};
    const scripts = toldBeside(text, l, f);
    const delta: Face = spanFonts(l, f, scripts);
    for (const k of FIELDS) {
      if (alike(l[k], f.own[k])) continue;
      const v = l[k] ?? styleValue(f, k);
      if (k === "size" && typeof v === "number") delta.size = v;
      else if (k !== "size" && typeof v === "string") delta[k] = v;
    }
    const [font, size] = [oneFont(l, f.style, scripts), l.size ?? f.style.size];
    const fill = { ...(font === undefined ? {} : { font }), ...(size === undefined ? {} : { size }) };
    return faceWords(delta, fill).join(" · ");
  };
}

/**
 * A face with each field its style gives taken off, so faces that show alike compare alike. `text`: the words that
 * have it, whose scripts say which of its typefaces show.
 */
export function plainFace(
  look: RunLook | undefined,
  style: RunLook,
  text?: string,
): RunLook | undefined {
  if (look === undefined) return undefined;
  const out: Face = { ...plainFonts(look, style, text) };
  if (look.size !== undefined && look.size !== style.size) out.size = look.size;
  const ink = (c: string | undefined): string => (c === undefined || c === "000000" ? "auto" : c);
  if (look.color !== undefined && ink(look.color) !== ink(style.color)) out.color = look.color;
  if (look.highlight !== undefined && look.highlight !== "none") out.highlight = look.highlight;
  // A language written as its style's stays: a save that takes the style's language off leaves it on these words.
  if (look.lang !== undefined) out.lang = look.lang;
  return Object.keys(out).length === 0 ? undefined : out;
}
