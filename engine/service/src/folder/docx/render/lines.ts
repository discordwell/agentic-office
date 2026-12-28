// One block as the lines of a body file: a block line after its anchor with its style tag, facts, marker and computed
// label; a row by grid place, its cells' anchors kept in the base map; a fixed line for a table's head, an opaque
// unit or a section break; and the `more` lines of a long one.
import type {
  GridCell,
  InlineToken,
  Mark,
  OpaqueBlock,
  PendingChange,
  ProjectedBlock,
  RowBlock,
  SectionMark,
  TableBlock,
  TextBlock,
} from "@agentic-office/contracts";
import { plural, type AuthorChanges } from "@agentic-office/contracts/view";
import type { AnchorId } from "@agentic-office/types";
import type { CellForm, LineFaces } from "@agentic-office/contracts/folder";
import { MERGED_ABOVE } from "../parse/cell.ts";
import { readContent, readPlaced, sameRow } from "../parse/line.ts";
import { altLabel, leastEscaped, minimalEscapes, remembering, renderMarked, type FaceOf } from "@agentic-office/contracts/marks";
import { keptWith } from "../../../core/kept.ts";
import { cutMore } from "./escape.ts";
import { ownWords, spanOf } from "./faces.ts";
import type { SectionLines } from "./sections.ts";

/** What a line needs besides its block: the style marks the folder leaves unprinted, and each marker's style. */
export interface LineContext {
  readonly styleMarks: ReadonlyMap<AnchorId, readonly Mark[]>;
  /** The default style of each marker key (markerKey), which needs no tag. */
  readonly defaults: ReadonlyMap<string, string>;
  readonly byAnchor: ReadonlyMap<AnchorId, ProjectedBlock>;
  /** Each table's look words its line shows (table-look.ts); absent: none shown. */
  readonly tableLooks?: ReadonlyMap<AnchorId, readonly string[]>;
  /** Each row's height word, which its line shows in [ ] before its first "|" (source.ts); absent: none. */
  readonly rowHeights?: ReadonlyMap<AnchorId, string>;
  /** Each text block's and table's faces, where lines show hand-set faces (faces.ts). */
  readonly faces?: ReadonlyMap<AnchorId, LineFaces>;
  /**
   * Each text block's own look words, where lines show them; with it, a row shows each cell paragraph's
   * anchor but its cell's first, and its words in [ ].
   */
  readonly paraLooks?: ReadonlyMap<AnchorId, readonly string[]>;
  /**
   * Each table cell's own fill by the cell's anchor, where lines show it: a cell shows [shaded RRGGBB] before its
   * words, and one that continues the merge of the cell above shows ⟨merged above⟩ and keeps its anchors.
   */
  readonly cellFills?: ReadonlyMap<AnchorId, string>;
  /** Each section's page setup on the line where it ends, where a save can set it (sections.ts). */
  readonly sections?: SectionLines;
  /** The style a cell paragraph of each marker key has with no tag (body.ts cellDefaults). */
  readonly cellDefaults?: ReadonlyMap<string, string>;
  /** The last section's changes, listed at the body's end (changes.ts). */
  readonly end?: readonly PendingChange[];
  /** Each author of many changes, all of which one line there decides. */
  readonly many?: readonly AuthorChanges[];
  /** The tables in a cell whose lines follow their row (body.ts nestedTables), and their rows. */
  readonly nested?: ReadonlySet<AnchorId>;
}

/** A cell paragraph's words before its text: its [tag · fill · look · like], its marker and its ⟨label⟩. */
export function partLead(
  form: CellForm | null | undefined,
  look: readonly string[],
  fill: string | null,
): string[] {
  const words = [
    ...(form?.tag === undefined ? [] : [form.tag]),
    ...(fill === null ? [] : [`shaded ${fill}`]),
    ...look,
    ...(form?.like === undefined ? [] : [`like {${form.like}}`]),
  ];
  const m = form?.marker;
  const marker =
    m === undefined
      ? null
      : m.m === "heading"
        ? "#".repeat(m.level)
        : `${"  ".repeat(m.level - 1)}-`;
  return [
    ...(words.length === 0 ? [] : [`[${words.join(" · ")}]`]),
    ...(marker === null ? [] : [marker]),
    ...(form?.label === undefined ? [] : [`⟨${form.label}⟩`]),
  ];
}

/** A cell paragraph's form as its row line shows it: its tag where its style is not its kind's in cells. */
export function cellForm(b: TextBlock, ctx: LineContext): CellForm | null {
  const key = markerKey(b);
  const plain = ctx.cellDefaults?.get(key) ?? ctx.defaults.get(key);
  const label = b.list?.label ?? null;
  const marker =
    b.kind === "heading"
      ? { m: "heading" as const, level: b.headingLevel ?? 1 }
      : b.kind === "list_item"
        ? { m: "item" as const, level: (b.list?.level ?? 0) + 1 }
        : null;
  const form: CellForm = {
    ...(plain === b.style ? {} : { tag: b.style }),
    ...(marker === null ? {} : { marker }),
    ...(marker === null || label === null || label === "" ? {} : { label }),
  };
  return Object.keys(form).length === 0 ? null : form;
}

const markedBy = keptWith<string>();
/** A text block's words as its line, or its row's, prints them. */
function markedWords(b: TextBlock, ctx: LineContext): string {
  const styleMarks = ctx.styleMarks.get(b.anchor) ?? NO_MARKS;
  return markedBy(b.inline, [styleMarks, ctx.faces?.get(b.anchor)], () => renderMarked(b.inline, styleMarks, spanFor(ctx, b.anchor)));
}
const NO_MARKS: readonly Mark[] = [];

/** What a text's face prints in a span on its line, where the folder shows faces. */
const spanFor = (ctx: LineContext, anchor: AnchorId): FaceOf | undefined => {
  const f = ctx.faces?.get(anchor);
  return f === undefined ? undefined : spanOf(f);
};

/** "" for a plain line, "#" to "#########" for a heading, "-" for a list item of any level. */
export function markerKey(b: TextBlock): string {
  if (b.kind === "heading") return "#".repeat(b.headingLevel ?? 1);
  return b.kind === "list_item" ? "-" : "";
}

function markerText(b: TextBlock): string | null {
  if (b.kind === "heading") return "#".repeat(b.headingLevel ?? 1);
  if (b.kind === "list_item") return `${"  ".repeat(b.list?.level ?? 0)}-`;
  return null;
}

const lacks = (tokens: readonly InlineToken[], styleMarks: readonly Mark[]): boolean =>
  tokens.some((t) =>
    t.t === "link"
      ? lacks(t.children, styleMarks)
      : t.t === "text" && t.text.trim() !== "" && styleMarks.some((m) => !t.marks.includes(m)),
  );

/**
 * The facts a line's [META] carries: the folder's words for v1's block facts, then a mark the style gives but a word
 * lacks. `faced`: the line shows its fonts, sizes, colours and highlights, so only a lacking mark is other formatting.
 */
export function factsOf(b: TextBlock, styleMarks: readonly Mark[], faced = false): string[] {
  const out: string[] = [];
  if (b.facts.includes("all_hidden")) out.push("all hidden");
  const lacking = lacks(b.inline, styleMarks);
  const hand = b.facts.includes("other_formatting") || b.facts.includes("mixed_formatting");
  if ((hand && !faced) || lacking) out.push("other formatting");
  return out;
}

/** A tag when the line's style is not its marker's default, then its facts and its own face. `lead`: words in place of the tag. */
export function metaOf(
  b: TextBlock,
  ctx: LineContext,
  lead: readonly string[] | null = null,
): string[] {
  const tag = lead ?? (ctx.defaults.get(markerKey(b)) !== b.style ? [b.style] : []);
  const faces = ctx.faces?.get(b.anchor);
  const own = faces === undefined || b.inCell !== null ? [] : ownWords(faces);
  const looks = ctx.paraLooks?.get(b.anchor) ?? [];
  return [
    ...tag,
    ...factsOf(b, ctx.styleMarks.get(b.anchor) ?? [], faces !== undefined),
    ...own,
    ...looks,
  ];
}

const readBlock = (content: string): string => JSON.stringify(readContent(content, true));
/** A header's or footer's line, which reads a [ ] after its placement's as its own (parse/line.ts readPlaced). */
const readPlacedBlock = (content: string): string => JSON.stringify(readPlaced(content, true));
/** An anchored block's line with no more escapes than it needs to read the same. */
export const escapedBlock: (content: string) => string = remembering((content) => minimalEscapes(content, readBlock));
const escapedPlaced = remembering((content) => minimalEscapes(content, readPlacedBlock));
/** The same of a row, from its first "| " on: what a [ ] before that says is no matter of its cells. */
export const escapedRow: (content: string) => string = remembering((content) =>
  leastEscaped(content, (candidate) => sameRow(content, candidate)),
);

/**
 * A text block's content: [META], marker, ⟨label⟩ and text, escaped as little as the parser allows; `lead`: a header's
 * or footer's placement, read as header-footer.md reads its lines.
 */
export function blockContent(
  b: TextBlock,
  ctx: LineContext,
  lead: readonly string[] | null = null,
): string {
  const meta = metaOf(b, ctx, lead);
  const label = b.list?.label ?? null;
  const pieces = [
    meta.length === 0 ? null : `[${meta.join(" · ")}]`,
    markerText(b),
    label === null || label === "" ? null : `⟨${label}⟩`,
  ].filter((p): p is string => p !== null);
  const text = markedWords(b, ctx);
  return (lead === null ? escapedBlock : escapedPlaced)([...pieces, text].join(" "));
}

/** The lines of one logical line: the anchored line, its content after `indent`, and its `more` lines. */
export function anchoredLines(anchor: AnchorId, content: string, indent = ""): string[] {
  const [first = "", ...rest] = cutMore(content);
  return [
    first === "" ? `{${anchor}}` : `{${anchor}} ${indent}${first}`,
    ...rest.map((p) => `{${anchor}}+ ${p}`),
  ];
}

function tableWords(t: TableBlock, nested: boolean): string {
  const parts = [`${plural(t.rows, "row")} × ${plural(t.columns, "column")}`];
  if (t.headerRow) parts.push("header row");
  if (t.merged) parts.push("merged cells");
  return nested
    ? `⟦nested table · ${parts.join(" · ")} · kept as is⟧`
    : `⟦table · ${parts.join(" · ")} · ${t.style}⟧`;
}

/** A text box's words on its line, each paragraph's in quotes, its ⟦ and ⟧, which would end the line's, as [ and ]. */
const boxQuotes = (words: readonly string[]): string =>
  words
    .map((w) => `"${w.replace(/⟦/gu, "[").replace(/⟧/gu, "]").replace(/[\r\n\t]+/gu, " ")}"`)
    .join(" · ");

/**
 * An object's line: what it is, its words, and that a save keeps it, but a text box's whose words a save changes and a
 * picture's, whose alt text it changes.
 */
function opaqueWords(o: OpaqueBlock): string {
  const alt = o.altText === "n/a" ? "" : ` · ${altLabel(o.alt ?? "")}`;
  const words = o.words === undefined ? "" : `: ${boxQuotes(o.words)}`;
  return `⟦${o.description}${words}${alt}${o.plain === undefined && alt === "" ? " · kept as is" : ""}⟧`;
}

/** A fixed line's content: a table's head, an opaque unit or a section break, read only. */
export function fixedContent(b: TableBlock | OpaqueBlock | SectionMark): string {
  if (b.kind === "table") return tableWords(b, false);
  if (b.kind === "opaque") return opaqueWords(b);
  return `⟦section break · ${b.facts}⟧`;
}

const MERGED = "⟨merged⟩";
/** Where a table whose lines follow its row sits among its cell's paragraphs. */
export const TABLE_HERE = "⟦table⟧";
/** The indent of such a table's lines after their anchor (parse/nested.ts reads one space or more). */
export const INDENT = "    ";

/** One grid place's text and the anchors it shows: a cell's paragraphs joined by " ¶ ", or ⟨merged⟩. */
function placeOf(
  row: RowBlock,
  k: number,
  ctx: LineContext,
): { readonly text: string; readonly anchors: AnchorId[] } {
  const anchors = row.cells[k] ?? [];
  const parts = anchors.flatMap((a): (readonly [AnchorId, string])[] => {
    const b = ctx.byAnchor.get(a);
    if (b === undefined) return [];
    if ("text" in b) return [[a, markedWords(b, ctx)]];
    if (b.kind === "table") return [[a, ctx.nested?.has(a) === true ? TABLE_HERE : tableWords(b, true)]];
    return b.kind === "opaque" ? [[a, opaqueWords(b)]] : [];
  });
  const cell: GridCell | undefined = row.grid[k];
  const continues = cell !== undefined && cell.continues !== null;
  if (continues && parts.every(([, s]) => s === ""))
    return ctx.cellFills === undefined
      ? { text: MERGED, anchors: [] }
      : { text: MERGED_ABOVE, anchors: [...anchors] };
  const fill = cell === undefined ? undefined : ctx.cellFills?.get(cell.anchor);
  const shown = parts.map(([a, t], i) =>
    ctx.paraLooks === undefined ? t : partHead(a, i, t, ctx, i === 0 ? fill : undefined),
  );
  return { text: shown.join(" ¶ "), anchors: [...anchors] };
}

/**
 * A cell paragraph after its cell's first behind its {anchor}, its style tag, its cell's fill (the first paragraph's)
 * and its own indent, tab and alignment words in [ ], and its marker and label, as a block line's.
 */
function partHead(
  anchor: AnchorId,
  i: number,
  text: string,
  ctx: LineContext,
  fill: string | undefined,
): string {
  const b = ctx.byAnchor.get(anchor);
  const form = b !== undefined && "text" in b ? cellForm(b, ctx) : null;
  const lead = partLead(form, ctx.paraLooks?.get(anchor) ?? [], fill ?? null);
  return [...(i === 0 ? [] : [`{${anchor}}`]), ...lead, text].filter((x) => x !== "").join(" ");
}

/** A row's content by grid place, and the cell paragraph anchors each place shows, for the base map. */
/** A cell a pending deletion takes, which the line leaves out as Accept leaves it, as a row's line leaves out a row. */
const deleted = (g: GridCell): boolean => g.pending?.kind === "cell_deletion";

/** A row's cells as its line shows them, each at its grid column among them: those pending deletion left out. */
export function shownGrid(row: RowBlock): GridCell[] {
  let column = 1;
  return row.grid.flatMap((g) => {
    if (deleted(g)) return [];
    const shown = { ...g, column };
    column += g.span;
    return [shown];
  });
}

/** The paragraphs of a row by place of its line: none in one that the cell before it covers. */
export const rowPlaces = (row: RowBlock): (readonly AnchorId[])[] =>
  row.grid.flatMap((g, k) => (deleted(g) ? [] : [row.cells[k] ?? [], ...Array.from({ length: g.span - 1 }, () => [])]));

export function rowContent(
  row: RowBlock,
  ctx: LineContext,
): { readonly content: string; readonly cells: readonly (readonly AnchorId[])[] } {
  const texts: string[] = [];
  const cells: AnchorId[][] = [];
  row.grid.forEach((g, k) => {
    if (deleted(g)) return;
    const place = placeOf(row, k, ctx);
    texts.push(place.text);
    cells.push(place.anchors);
    for (let s = 1; s < g.span; s++) {
      texts.push(MERGED);
      cells.push([]);
    }
  });
  const height = ctx.rowHeights?.get(row.anchor);
  const content = escapedRow(`| ${texts.join(" | ")} |`);
  return { content: height === undefined ? content : `[${height}] ${content}`, cells };
}
