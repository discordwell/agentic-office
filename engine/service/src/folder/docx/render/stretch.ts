// The blocks of a story in stretches of a hundred or so, and what the folder's source reads of each by itself: a change
// leaves every stretch it does not touch the very object it was, with all that is made of it. A table's row is never
// parted from what its cells hold, nor a paragraph from the objects that stand in it.
import type { InlineToken, Mark, ProjectedBlock, RunLook, TextBlock } from "@agentic-office/contracts";
import { heightWord, type EquationPart, type Script } from "@agentic-office/contracts/marks";
import type { AnchorId, StoryScope } from "@agentic-office/types";
import {
  attr,
  bordersText,
  cellFill,
  child,
  headingLevel,
  listIndent,
  paragraphStyleName,
  readBorders,
  styleBorders,
  styleParaProps,
  type Named,
  type StyleSheet,
  type ViewBlock,
  type WDoc,
  type WPara,
  type WTable,
} from "../../../core/index.ts";
import { cutter, keptWith } from "../../../core/kept.ts";
import { styleMarksOf } from "../../../core/marks/index.ts";
import { endsInItself } from "../../../core/ops/paragraph-move.ts";
import { equationShapes } from "./equations.ts";
import type { MarkFace } from "./faces.ts";
import { holdsFields } from "./holds.ts";
import type { SharedSpace } from "./look-words.ts";
import { indentWords, ownLooksInto } from "./own-para.ts";
import { faced } from "./paragraph-face.ts";
import { lookOf, type StyleLook } from "./style-look.ts";
import { cellParas, keeps, sharedSpace, tableLookWords } from "./table-look.ts";

/** Blocks something is so of, by their anchors. */
type Marked = ReadonlyMap<AnchorId, true>;

/** What blocks in a row say of themselves alone, by their anchors. */
export interface Stretch {
  readonly scope: StoryScope | undefined;
  /** The blocks as the folder shows them: each text with its faces, a cell's paragraph in its own style. */
  readonly blocks: readonly ProjectedBlock[];
  /** The names of the styles they have, in small letters, a cell paragraph's own and its table's. */
  readonly used: readonly string[];
  readonly styleMarks: ReadonlyMap<AnchorId, readonly Mark[]>;
  readonly tableBorders: ReadonlyMap<AnchorId, string>;
  readonly tableLooks: ReadonlyMap<AnchorId, readonly string[]>;
  readonly rowHeights: ReadonlyMap<AnchorId, string>;
  readonly cellFills: ReadonlyMap<AnchorId, string>;
  readonly equations: ReadonlyMap<AnchorId, readonly (readonly EquationPart[] | null)[]>;
  readonly listIndents: ReadonlyMap<AnchorId, readonly string[]>;
  readonly faces: ReadonlyMap<AnchorId, RunLook>;
  readonly markFaces: ReadonlyMap<AnchorId, MarkFace>;
  readonly paraLooks: ReadonlyMap<AnchorId, readonly string[]>;
  /** The paragraph each floating object stands in, by the object's anchor, where it shows words. */
  readonly standsOn: ReadonlyMap<AnchorId, AnchorId>;
  /** Each text's anchor by its paragraph's token. */
  readonly texts: ReadonlyMap<number, AnchorId>;
  readonly rowKeeps: Marked;
  readonly bookmarked: Marked;
  readonly styleListed: Marked;
  /** The body's own paragraphs in which all ends that starts there (core/ops/paragraph-move.ts). */
  readonly whole: Marked;
  /** The captions that do not keep with what follows, each with whether that is a table; null at the stretch's end. */
  readonly captions: readonly (readonly [AnchorId, boolean | null])[];
  /** It shows a form field or a check box. */
  readonly forms: boolean;
}

/** A story as its stretches are read. */
export interface Reading {
  readonly blocks: readonly ProjectedBlock[];
  /** The core's own view of the same blocks. */
  readonly shown: readonly ViewBlock[];
  readonly named: Named | undefined;
  readonly scope: StoryScope | undefined;
  readonly withFaces: boolean;
  readonly metric: boolean;
  readonly wdoc: WDoc;
  /** The numbers of the notes. */
  readonly notes: string;
  readonly scripts: readonly Script[];
  readonly author: string | undefined;
}

const stretchesOf = cutter<ViewBlock>((b) => b.path.length === 1 || (b.kind === "row" && b.path.length === 2));

/** Each stretch of a story with its place in it. */
function* overStretches(o: Reading): Generator<{ readonly run: readonly ViewBlock[]; readonly blocks: readonly ProjectedBlock[] }> {
  let from = 0;
  for (const run of stretchesOf(o.shown)) {
    yield { run, blocks: o.blocks.slice(from, from + run.length) };
    from += run.length;
  }
}

/** A paragraph style by the name the folder gives it, and its id. */
export type NamedStyle = readonly [string, string | null];
const namesBy = keptWith<readonly NamedStyle[]>();

/** The styles whose names a story shows, stretch by stretch, each once in a stretch in the order it has them. */
export const stylesShown = (o: Reading): NamedStyle[] =>
  [...overStretches(o)].flatMap(({ run, blocks }) =>
    namesBy(run, [o.wdoc.sheet, o.withFaces, ...blocks], () => {
      const { sheet } = o.wdoc;
      const out = new Map<string, NamedStyle>();
      blocks.forEach((b, i) => {
        const source = run[i]?.source;
        if (!("text" in b) || source?.k !== "p") return;
        const id = source.para.styleId ?? sheet.defaultParagraph;
        const name = b.inCell === null ? b.style : o.withFaces ? paragraphStyleName(sheet, source.para.styleId) : null;
        if (name !== null && !out.has(`${name}\n${id}`)) out.set(`${name}\n${id}`, [name, id]);
      });
      return [...out.values()];
    }),
  );

const tablesBy = keptWith<readonly WTable[]>();
/** The tables whose rows stand in the stretch. */
const tablesIn = (run: readonly ViewBlock[]): readonly WTable[] =>
  tablesBy(run, [], () => [...new Set(run.flatMap(({ source }) => (source.k === "row" ? [source.table] : [])))]);
const spaceBy = keptWith<SharedSpace>();
const spaceOf = (t: WTable): SharedSpace => spaceBy(t, [], () => sharedSpace(t));

const stretchBy = keptWith<Stretch>();
/** The story's stretches. `looks`: the look of each paragraph style, by its name; `kept`: null where two styles have one name. */
export const readStretches = (o: Reading, looks: ReadonlyMap<string, StyleLook>, kept: object | null): Stretch[] =>
  [...overStretches(o)].map(({ run, blocks }) => {
    const spaces = tablesIn(run).map((t) => JSON.stringify(spaceOf(t)));
    const by = [o.scope, o.withFaces, o.metric, o.wdoc.sheet, o.wdoc.numbering, o.notes, o.scripts.join(), o.author, kept, ...spaces, ...blocks];
    return stretchBy(run, by, () => readStretch(o, looks, run, blocks));
  });

function readStretch(o: Reading, looks: ReadonlyMap<string, StyleLook>, run: readonly ViewBlock[], blocks: readonly ProjectedBlock[]): Stretch {
  const { named, withFaces, wdoc } = o;
  const { sheet } = wdoc;
  const out = {
    styleMarks: new Map<AnchorId, readonly Mark[]>(),
    tableBorders: new Map<AnchorId, string>(),
    tableLooks: new Map<AnchorId, readonly string[]>(),
    rowHeights: new Map<AnchorId, string>(),
    cellFills: new Map<AnchorId, string>(),
    equations: new Map<AnchorId, readonly (readonly EquationPart[] | null)[]>(),
    listIndents: new Map<AnchorId, readonly string[]>(),
    faces: new Map<AnchorId, RunLook>(),
    markFaces: new Map<AnchorId, MarkFace>(),
    paraLooks: new Map<AnchorId, readonly string[]>(),
    standsOn: new Map<AnchorId, AnchorId>(),
    texts: new Map<number, AnchorId>(),
    rowKeeps: new Map<AnchorId, true>(),
    bookmarked: new Map<AnchorId, true>(),
    styleListed: new Map<AnchorId, true>(),
    whole: new Map<AnchorId, true>(),
    captions: [] as (readonly [AnchorId, boolean | null])[],
  };
  const shared = new Map<WPara, SharedSpace>();
  for (const { source } of run) if (source.k === "row") for (const p of cellParas(source.row)) shared.set(p, spaceOf(source.table));
  const used = new Set<string>();
  const shown = blocks.map((b, i): ProjectedBlock => {
    const source = run[i]?.source;
    if ("style" in b) used.add(b.style.toLowerCase());
    if (b.kind === "table" && source?.k === "tbl" && named !== undefined) {
      const own = readBorders(named, child(named, child(named, source.table.at, "w:tblPr"), "w:tblBorders"));
      const drawn = styleBorders(sheet, source.table.styleId);
      out.tableBorders.set(b.anchor, bordersText({ ...drawn, ...own }));
      const words = tableLookWords(named, source.table, withFaces, drawn);
      if (words.length > 0) out.tableLooks.set(b.anchor, words);
    }
    if (b.kind === "row" && source?.k === "row") {
      if (keeps(source.row)) out.rowKeeps.set(b.anchor, true);
      if (source.row.height !== null) out.rowHeights.set(b.anchor, heightWord(source.row.height, o.metric));
      // A row's grid names its cells in the order its w:tr holds them (projection/table-view.ts).
      if (withFaces && named !== undefined)
        b.grid.forEach((g, k) => {
          const tc = source.row.cells[k]?.at;
          const fill = tc === undefined ? "none" : cellFill(named, tc);
          if (fill !== "none") out.cellFills.set(g.anchor, fill);
        });
    }
    if (source?.k === "object") {
      const on = blocks[run.findLastIndex((v, k) => k < i && v.source.k === "p" && v.source.para === source.para)];
      if (on !== undefined) out.standsOn.set(b.anchor, on.anchor);
    }
    if (!("text" in b) || source?.k !== "p") return b;
    const { para } = source;
    out.texts.set(para.at, b.anchor);
    if (named !== undefined && holdsBookmark(named, para.at)) out.bookmarked.set(b.anchor, true);
    if (o.scope === "body" && named !== undefined && endsInItself(named, para.at)) out.whole.set(b.anchor, true);
    const shapes = named === undefined ? [] : equationShapes(named, para);
    if (shapes.length > 0) out.equations.set(b.anchor, shapes);
    const id = para.styleId ?? sheet.defaultParagraph;
    if (b.style.toLowerCase() === "caption" && !(para.para.keepNext ?? styleParaProps(sheet, id).keepNext === true))
      out.captions.push([b.anchor, i === blocks.length - 1 ? null : blocks[i + 1]?.kind === "table"]);
    // A cell paragraph shows its own style, whose look styles.md shows as a body line's (styles.ts).
    const own = withFaces && b.inCell !== null ? ownCell(b, para, sheet) : b;
    used.add(own.style.toLowerCase());
    if (withFaces && b.kind === "list_item" && b.inCell === null) {
      out.listIndents.set(b.anchor, indentWords(listIndent(wdoc, para, id)));
      if ((para.numPr?.numId ?? null) === null) out.styleListed.set(b.anchor, true);
    }
    out.styleMarks.set(b.anchor, styleMarksOf(sheet, para));
    const face = withFaces ? faced(b, para, wdoc, markPending(named, para, o.author), o.scripts) : null;
    if (face === null) return own;
    out.faces.set(b.anchor, face.style);
    out.markFaces.set(b.anchor, face.mark);
    const style = b.inCell === null ? looks.get(b.style) : undefined;
    ownLooksInto(out.paraLooks, b.anchor, named, para, style ?? { cell: lookOf(sheet, id), shared: shared.get(para) });
    return withInline(own, face.inline);
  });
  return { ...out, scope: o.scope, blocks: shown, used: [...used], forms: holdsFields(blocks) };
}

/** Whether a change of the face of paragraph `p`'s mark by another than `author` is pending. */
function markPending(n: Named | undefined, p: WPara, author: string | undefined): boolean {
  if (n === undefined) return false;
  const change = child(n, child(n, child(n, p.at, "w:pPr"), "w:rPr"), "w:rPrChange");
  return change >= 0 && attr(n, change, "w", "author") !== author;
}

/** Whether paragraph `p` holds an end of a bookmark but the place of the last edit, which Word marks itself. */
function holdsBookmark(n: Named, p: number): boolean {
  for (let i = p + 1; i < (n.t.pair[p] ?? p); i++)
    if (n.name[i] === "w:bookmarkEnd") return true;
    else if (n.name[i] === "w:bookmarkStart" && attr(n, i, "w", "name") !== "_GoBack") return true;
  return false;
}

const inlined = keptWith<TextBlock>();
const withInline = (b: TextBlock, inline: readonly InlineToken[]): TextBlock => inlined(b, [inline], () => ({ ...b, inline }));

/**
 * A cell paragraph as the folder's row lines show it: its own style and heading level, where the projection gives
 * its table's style and no heading (core/projection/flatten.ts), as a body line's.
 */
function ownCell(b: TextBlock, p: WPara, sheet: StyleSheet): TextBlock {
  return ownCells(b, [sheet, p.styleId, p.outlineLvl], () => {
    const level = headingLevel(sheet, p.styleId ?? sheet.defaultParagraph, p.outlineLvl);
    const kind = level !== null ? "heading" : b.kind;
    return { ...b, style: paragraphStyleName(sheet, p.styleId), headingLevel: level, kind };
  });
}
const ownCells = keptWith<TextBlock>();
