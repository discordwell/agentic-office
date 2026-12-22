// A deck's folder on disk: README.md, deck.md, theme.md, master.md and slides/NN-<anchor>.md laid out from the projection, each
// written under a temporary name and renamed, the read-only ones with mode 0444. The layout is kept as the base in
// the state folder: the version it was laid out from, each slide's facts, what the anchors are, and each file's text,
// so a save parses the base's text and the agent's alike and compares the two.
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import type { PieceView } from "@agentic-office/contracts";
import type { GuideForm } from "@agentic-office/contracts/folder";
import {
  chartRows,
  deckText,
  folderLists,
  NUMBERS_KEY,
  rowsFile,
  rowsOf,
  rowsText,
  SIZE_KEY,
  sizeOf,
  slidePath,
  slideText,
  themeText,
  type ChartRows,
  type FolderDeck,
  type FolderPiece,
  type Known,
  type SlideSize,
} from "@agentic-office/service/ao/deck";
import { z } from "zod";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { isScratch } from "../working.ts";
import { footFacts, type FootFacts } from "./foot-told.ts";
import { deckGuide } from "./guide.ts";
import type { Advised } from "./advised.ts";
import type { Filled } from "./bands.ts";
import type { DrawnDeck } from "./drawn.ts";
import type { MastersBase } from "./diff-master.ts";
import { withFacts, type MasterFacts } from "./master-facts.ts";
import { MASTER_MD, masterText } from "./master-text.ts";
import type { OversAtOpen } from "./onto-nothing.ts";
import type { Unprinted } from "./unprinted.ts";
import type { OwnAtOpen } from "./untouched.ts";
import type { UsualBack } from "./usual-colours.ts";

export interface SlideBase {
  readonly anchor: string;
  readonly number: number;
  readonly file: string;
  /** The name of its part in the file, `slide3.xml`, as a link to it shows; "" in a folder an older ao laid out. */
  readonly part: string;
  readonly title: string | null;
  readonly layout: string;
  readonly section: string | null;
  readonly hidden: boolean;
}

export interface DeckBase {
  readonly version: string;
  readonly slides: readonly SlideBase[];
  /** Every piece's anchor, members included. */
  readonly pieces: readonly string[];
  /** Each piece's name in the file, by anchor: what an op's `expect` names a piece by. */
  readonly names: readonly (readonly [string, string])[];
  /** Each paragraph's drawn bullet, by anchor. */
  readonly bullets: readonly (readonly [string, string])[];
  /** Each layout's placeholders, by layout name. */
  readonly layouts: Readonly<Record<string, readonly string[]>>;
  /**
   * Each layout's slide number, date and footer placeholders, by layout name; null in a folder an older ao laid out,
   * which does not say.
   */
  readonly footers: Readonly<Record<string, readonly string[]>> | null;
  /**
   * Each layout's footers a new slide of it gets where no slide of the layout is there to copy, by layout name; null
   * in a folder an older ao laid out.
   */
  readonly comes: Readonly<Record<string, readonly string[]>> | null;
  /**
   * What a line that names no colours asks of a piece whose line names some, by anchor (usual-colours.ts); a piece
   * with none here asks nothing.
   */
  readonly usualBacks: Readonly<Record<string, UsualBack>>;
  /**
   * The colours the slides' placeholders with no fill of their own show their words on, by the placeholder's name: what
   * is behind them, which a new slide's line that shows one asks no fill by.
   */
  readonly grounds: Readonly<Record<string, readonly string[]>>;
  /** The text pieces that have a fill of their own, by anchor; null in a folder an older ao laid out. */
  readonly filled: readonly string[] | null;
  /** The slide masters, none in a folder an older ao laid out, which has no master.md. */
  readonly masters: MastersBase;
  /** The ⚑ of the deck's own habits that its slides' files do not show, by the slide's anchor (uneven.ts). */
  readonly quiet: Readonly<Record<string, readonly string[]>>;
  /** The text size a ⚑ told to write on a piece's line, by its anchor (advised.ts). */
  readonly advised: Advised;
  /** Where each slide's ink stands down its content area, by its anchor (bands.ts); none from an older ao. */
  readonly ink: Readonly<Record<string, readonly number[]>>;
  readonly files: Readonly<Record<string, string>>;
}

const SlideSchema = z.strictObject({
  anchor: z.string(),
  number: z.number(),
  file: z.string(),
  part: z.string().default(""),
  title: z.nullable(z.string()),
  layout: z.string(),
  section: z.nullable(z.string()),
  hidden: z.boolean(),
});
const BaseSchema = z.strictObject({
  schema: z.literal(1),
  version: z.string(),
  slides: z.array(SlideSchema),
  pieces: z.array(z.string()),
  names: z.array(z.tuple([z.string(), z.string()])),
  bullets: z.array(z.tuple([z.string(), z.string()])),
  layouts: z.record(z.string(), z.array(z.string())),
  footers: z.nullable(z.record(z.string(), z.array(z.string()))).default(null),
  comes: z.nullable(z.record(z.string(), z.array(z.string()))).default(null),
  usualBacks: z
    .record(
      z.string(),
      z.strictObject({ color: z.nullable(z.string()), usual: z.boolean(), fill: z.nullable(z.string()) }),
    )
    .default({}),
  grounds: z.record(z.string(), z.array(z.string())).default({}),
  filled: z.nullable(z.array(z.string())).default(null),
  masters: z
    .strictObject({
      labels: z.array(z.string()),
      pieces: z.array(z.tuple([z.string(), z.array(z.string())])),
    })
    .default({ labels: [], pieces: [] }),
  quiet: z.record(z.string(), z.array(z.string())).default({}),
  advised: z.record(z.string(), z.number()).default({}),
  ink: z.record(z.string(), z.array(z.number())).default({}),
  files: z.record(z.string(), z.string()),
});

const basePath = (p: Paths): string => join(p.state, "deck-base.json");

export const readBase = (p: Paths): DeckBase | null => readJson(basePath(p), BaseSchema);

/** A base kept as text, as it was. */
export const baseFrom = (text: string): DeckBase => BaseSchema.parse(JSON.parse(text));

/** The slides' size as deck.md's line gives it; null for a text with no such line. */
export function slideSizeIn(deckMd: string | undefined): SlideSize | null {
  const line = deckMd?.split("\n").find((l) => l.startsWith(`${SIZE_KEY}:`));
  return line === undefined ? null : sizeOf(line.slice(SIZE_KEY.length + 1));
}

const listsRead = new WeakMap<DeckBase["files"], ReadonlySet<string>>();

/** The folder's own chart lists, read once a base. */
function listsIn(b: DeckBase): ReadonlySet<string> {
  const had = listsRead.get(b.files);
  if (had !== undefined) return had;
  const lists = folderLists(Object.entries(b.files).flatMap(([f, text]) => (f.startsWith("slides/") ? [text] : [])));
  listsRead.set(b.files, lists);
  return lists;
}

const anchorsRead = new WeakMap<DeckBase["files"], ReadonlySet<string>>();

/** Every anchor the folder's own slide files show, read once a base. */
function anchorsIn(b: DeckBase): ReadonlySet<string> {
  const had = anchorsRead.get(b.files);
  if (had !== undefined) return had;
  const shown = Object.entries(b.files).flatMap(([f, text]) =>
    f.startsWith("slides/") ? [...text.matchAll(/\{([a-z0-9]+)\}/gu)].map((m) => m[1] ?? "") : [],
  );
  const anchors = new Set(shown);
  anchorsRead.set(b.files, anchors);
  return anchors;
}

/** Each long chart's points, by its anchor: as the folder was laid out, and as `files` hold them. */
function rowsIn(b: DeckBase, files: ReadonlyMap<string, string> | null): ReadonlyMap<string, ChartRows> {
  return new Map(
    Object.entries(b.files).flatMap(([path, text]) => {
      const chart = rowsOf(path);
      const rows = chart === null ? null : chartRows(text, files?.get(path) ?? text);
      return chart === null || rows === null ? [] : [[chart, rows] as const];
    }),
  );
}

const rowsRead = new WeakMap<object, ReadonlyMap<string, ChartRows>>();
/** rowsIn, read once a folder. */
function rowsAt(b: DeckBase, files: ReadonlyMap<string, string> | null): ReadonlyMap<string, ChartRows> {
  const key = files ?? b.files;
  const had = rowsRead.get(key);
  if (had !== undefined) return had;
  const rows = rowsIn(b, files);
  rowsRead.set(key, rows);
  return rows;
}

/**
 * `deckMd`: the deck.md whose slide size the lines are read by, the agent's where a save changes it. `files`: the
 * agent's, whose long charts' points its lines are read with; null for the folder's own.
 */
export function knownOf(
  b: DeckBase,
  deckMd: string | undefined = b.files["deck.md"],
  files: ReadonlyMap<string, string> | null = null,
): Known {
  const size = slideSizeIn(deckMd);
  return {
    pieces: new Set(b.pieces),
    bullets: new Map(b.bullets),
    lists: listsIn(b),
    rows: rowsAt(b, files),
    anchors: anchorsIn(b),
    ...(size === null ? {} : { size }),
  };
}

/** A file the agent may change: deck.md, theme.md's colours, master.md, every slide file, new ones included, and a long chart's points. */
export const isEditable = (path: string): boolean =>
  ["deck.md", "theme.md", MASTER_MD].includes(path) ||
  (path.startsWith("slides/") && path.endsWith(".md")) ||
  rowsOf(path) !== null;

interface Walked {
  readonly pieces: string[];
  readonly names: [string, string][];
  readonly bullets: [string, string][];
}

function walk(ps: readonly PieceView[], w: Walked): void {
  for (const p of ps) {
    w.pieces.push(p.anchor);
    w.names.push([p.anchor, p.file.name]);
    // A piece's own line stands for its first paragraph.
    const lead = p.units[0]?.paragraphs[0]?.bullet ?? null;
    if (lead !== null) w.bullets.push([p.anchor, lead]);
    for (const u of p.units)
      for (const x of u.paragraphs)
        if (x.anchor !== null && x.bullet !== null) w.bullets.push([x.anchor, x.bullet]);
    walk(p.children, w);
  }
}

export interface Layout {
  readonly base: DeckBase;
  /** Path to text, and whether the agent may change it. */
  readonly files: ReadonlyMap<string, { readonly text: string; readonly editable: boolean }>;
  /** Where each chart's points come from, by its anchor: its own workbook, a linked one, none. */
  readonly charts: ReadonlyMap<string, string>;
  /** What each slide's content area holds, by its anchor: a save's receipt names its bands with no ink. */
  readonly bands: ReadonlyMap<string, Filled>;
  /** The footers and numbers the slides show, and the text boxes at their feet (foot-told.ts). */
  readonly foot: FootFacts;
  /** What the slide masters draw under the slides (master-facts.ts). */
  readonly masters: MasterFacts;
  /** The bold and italic each line's words all have and the line does not show, by its anchor (unprinted.ts). */
  readonly unprinted: Unprinted;
  /** How far past its box the words of each piece that overflows run, by its anchor (departs.ts). */
  readonly overs?: OversAtOpen;
  /** The sizes the words of a piece that sets none have from its layout, by its anchor (own-looks.ts). */
  readonly sizes?: ReadonlyMap<string, readonly number[]>;
  /** The alignment and spacing its layout gives a piece's words, by its anchor (para-looks.ts). */
  readonly paras?: ReadonlyMap<string, readonly string[]>;
  /** What is the deck's own, for ao open to keep (untouched.ts). */
  readonly own?: OwnAtOpen;
  /** The slides as they are drawn (drawn.ts). */
  readonly drawn?: DrawnDeck;
}

function chartsOf(ps: readonly PieceView[], out: Map<string, string>): Map<string, string> {
  for (const p of ps) {
    if (p.chart !== null) out.set(p.anchor, p.chart.data.from);
    chartsOf(p.children, out);
  }
  return out;
}

/** What a layout adds to the projection's own files. */
export interface LaidWith {
  /** The name of each slide's part, by its anchor. */
  readonly parts: ReadonlyMap<string, string>;
  /** deck.md's lines of the text's languages and usual colours, after its properties, read only (departs.ts). */
  readonly deckLines: readonly string[];
  /** What each slide's content area holds, by its anchor (bands.ts). */
  readonly bands: ReadonlyMap<string, Filled>;
  /** What a line that names no colours asks of a piece whose line names some, by its anchor (usual-colours.ts). */
  readonly usualBacks: ReadonlyMap<string, UsualBack>;
  readonly grounds: DeckBase["grounds"];
  readonly filled: DeckBase["filled"];
  /** The bold and italic each line's words all have and the line does not show, by its anchor (unprinted.ts). */
  readonly unprinted: Unprinted;
  readonly masters: MasterFacts;
  readonly quiet: DeckBase["quiet"];
  readonly advised: Advised;
  /** The form README.md is asked for in. */
  readonly guide?: GuideForm;
}

/** deck.md with `lines` after its properties' block, whose last line is the slide numbers'. */
function deckWith(text: string, lines: readonly string[]): string {
  if (lines.length === 0) return text;
  const at = text.indexOf(`\n${NUMBERS_KEY}:`);
  const end = at < 0 ? -1 : text.indexOf("\n", at + 1);
  return end < 0 ? text : `${text.slice(0, end + 1)}${lines.join("\n")}\n${text.slice(end + 1)}`;
}

const mastersBase = (f: MasterFacts): MastersBase => ({
  labels: f.labels,
  pieces: [...f.shared, ...f.used.flatMap((b) => b.pieces)].map(
    (p) => [p.anchor, [...p.targets]] as [string, string[]],
  ),
});

/** The files of the long charts' points among a slide's pieces, by path. */
const rowsFiles = (ps: readonly FolderPiece[], slide: number): [string, string][] =>
  ps.flatMap((p) => [
    ...(p.chartTable === undefined ? [] : [[rowsFile(p.anchor), rowsText(p.anchor, slide, p.chartTable)] as [string, string]]),
    ...rowsFiles(p.children, slide),
  ]);

export function layoutOf(version: string, deck: FolderDeck, laid: LaidWith): Layout {
  const x = withFacts(deck, laid.masters);
  const of = x.slides.length;
  const w: Walked = { pieces: [], names: [], bullets: [] };
  for (const s of x.slides) {
    walk(s.pieces, w);
    for (const n of s.notes.paragraphs)
      if (n.anchor !== null && n.bullet !== null) w.bullets.push([n.anchor, n.bullet]);
  }
  const { pieces, names, bullets } = w;
  const files = new Map<string, { text: string; editable: boolean }>([
    ["README.md", { text: `${deckGuide(x, laid.guide)}\n`, editable: false }],
    ["deck.md", { text: deckWith(deckText(x), laid.deckLines), editable: true }],
    ["theme.md", { text: themeText(x), editable: true }],
    [MASTER_MD, { text: masterText(laid.masters, sizeOf(x.header.size)), editable: true }],
    ...x.slides.map((s) => [slidePath(s, of), { text: slideText(s), editable: true }] as const),
    ...x.slides.flatMap((s) => rowsFiles(s.pieces, s.number).map(([path, text]) => [path, { text, editable: true }] as const)),
  ]);
  const slides = x.slides.map((s) => ({
    anchor: s.anchor,
    number: s.number,
    file: slidePath(s, of),
    part: laid.parts.get(s.anchor) ?? "",
    title: x.lines.find((l) => l.anchor === s.anchor)?.title ?? null,
    layout: s.layout,
    section: s.section,
    hidden: s.hidden,
  }));
  const layouts = Object.fromEntries(
    x.header.layouts.map((l) => [l.name, l.placeholders.map(String)] as const),
  );
  const footers = Object.fromEntries(
    x.header.layouts.map((l) => [l.name, (l.footers ?? []).map(String)] as const),
  );
  const comes = Object.fromEntries(
    x.header.layouts.map((l) => [l.name, (l.comes ?? []).map(String)] as const),
  );
  const texts = Object.fromEntries([...files].map(([path, f]) => [path, f.text]));
  const charts = new Map<string, string>();
  for (const s of x.slides) chartsOf(s.pieces, charts);
  const usualBacks = Object.fromEntries(laid.usualBacks);
  return {
    base: {
      version,
      slides,
      pieces,
      names,
      bullets,
      layouts,
      footers,
      comes,
      usualBacks,
      grounds: laid.grounds,
      filled: laid.filled,
      masters: mastersBase(laid.masters),
      quiet: laid.quiet,
      advised: laid.advised,
      ink: Object.fromEntries([...laid.bands].map(([a, b]) => [a, b.ink])),
      files: texts,
    },
    files,
    charts,
    bands: laid.bands,
    foot: footFacts(x),
    masters: laid.masters,
    unprinted: laid.unprinted,
  };
}

let temps = 0;
function put(folder: string, path: string, text: string, editable: boolean): void {
  const to = join(folder, path);
  mkdirSync(dirname(to), { recursive: true });
  const temp = join(dirname(to), `.ao-${process.pid}-${++temps}`);
  writeFileSync(temp, text, { mode: editable ? 0o644 : 0o444 });
  try {
    renameSync(temp, to);
  } catch (error) {
    rmSync(temp, { force: true });
    throw error;
  }
}

/**
 * The layout written: every file, but an editable one `keep` holds, which gets that text; `keep` may also hold a file
 * the layout has none of (a new slide the save did not write). A file in neither is removed, but the agent's scratch
 * under work/ and a file of its own that is no slide's, which no layout wrote. Then the base.
 */
export function writeLayout(
  p: Paths,
  layout: Layout,
  keep: ReadonlyMap<string, string> = new Map(),
): void {
  const was = readBase(p)?.files;
  const own = (path: string): boolean => was !== undefined && !isEditable(path) && !(path in was);
  for (const path of filesUnder(p.folder))
    if (!layout.files.has(path) && !keep.has(path) && !isScratch(path) && !own(path))
      rmSync(join(p.folder, path));
  // A deck with no slide has no file there, and its new slides' files go in it.
  mkdirSync(join(p.folder, "slides"), { recursive: true });
  for (const [path, f] of layout.files) put(p.folder, path, keep.get(path) ?? f.text, f.editable);
  for (const [path, text] of keep) if (!layout.files.has(path)) put(p.folder, path, text, true);
  writeJson(basePath(p), { schema: 1, ...layout.base });
}

/** README.md alone, for a folder that holds edits: an open can ask for another form of it. */
export const writeGuide = (p: Paths, layout: Layout): void =>
  put(p.folder, "README.md", layout.files.get("README.md")?.text ?? "", false);

/** A text file's words: with no byte order mark, and a `\n` at each line's end, as some editors write neither. */
const plain = (text: string): string => text.replace(/^\uFEFF/u, "").replaceAll("\r\n", "\n");

/** The folder's editable files as they are now, by path. */
export function folderNow(p: Paths): Map<string, string> {
  return new Map(
    filesUnder(p.folder)
      .filter(isEditable)
      .map((path) => [path, plain(readFileSync(join(p.folder, path), "utf8"))] as const),
  );
}

/** The files that differ from the base: changed, added or gone. */
export function unsavedOf(p: Paths, base: DeckBase): string[] {
  const now = folderNow(p);
  const changed = [...now].filter(([path, text]) => base.files[path] !== text).map(([x]) => x);
  const gone = Object.keys(base.files).filter(
    (path) => isEditable(path) && !existsSync(join(p.folder, path)),
  );
  const strays = filesUnder(p.folder).filter((path) => !isEditable(path) && !(path in base.files));
  return [...changed, ...gone.map((x) => `${x} (deleted)`), ...strays];
}
