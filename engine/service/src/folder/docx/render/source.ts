// What the Word folder renders: every story's projection read whole, and what the projection does not say. A
// paragraph style's own marks, which the folder leaves unprinted; the looks styles.md names; and the section and
// kind each header and footer serves. These come from the package, the projection's blocks matched to the document's
// view one for one, since both read the same draft.
import type {
  DocState,
  InlineToken,
  Mark,
  OpenDocument,
  ProjectedBlock,
  Projection,
  ProjectionHeader,
  RunLook,
  TextBlock,
  ViewContext,
} from "@agentic-office/contracts";
import type { AnchorId, StoryScope, TabStop } from "@agentic-office/types";
import type { FieldSpan, OwnPages, Pointing } from "@agentic-office/contracts/folder";
import { paraLookWords, type EquationPart } from "@agentic-office/contracts/marks";
import {
  attr,
  borderOf,
  bordersText,
  cellFill,
  child,
  children,
  effectiveProps,
  contentsShown,
  fileProperties,
  storedPages,
  headingLevel,
  listIndent,
  marksOf,
  paragraphStyleName,
  present,
  project,
  readBorders,
  styleBorders,
  styleParaProps,
  viewOf,
  type ContentsShown,
  type FileProperty,
  type Named,
  type StyleSheet,
  type WDoc,
  type WPara,
} from "../../../core/index.ts";
import { dateForms, type DateForm } from "../../../core/constructs/index.ts";
import { styleMarksOf } from "../../../core/marks/index.ts";
import { fieldCopies } from "../../../core/ops/field-copy.ts";
import { equationShapes } from "./equations.ts";
import { alignOf, ownAlignWord, ownLookWords, type SpacingLook } from "./look-words.ts";
import { ownPagesOf, placementOf } from "./placement.ts";
import { pointingOf, spansOf } from "./pointing.ts";
import { shownLanguages } from "./properties.ts";
import { sectionLines, type SectionLines } from "./sections.ts";
import { tableLookWords } from "./table-look.ts";
import { unusedStyles } from "./unused-styles.ts";

/** A style's face, then its paragraph look (look-words.ts). */
export interface StyleLook extends SpacingLook {
  readonly font: string | null;
  /** Points. */
  readonly size: number | null;
  readonly marks: readonly Mark[];
  /** Its text colour, upper-case hex; null when automatic. */
  readonly color: string | null;
}
export interface FolderSource {
  readonly header: ProjectionHeader;
  /** Every block of every story, each story whole: the body, the headers and footers, the notes. */
  readonly blocks: readonly ProjectedBlock[];
  /** Each paragraph's style's own marks, by the paragraph's anchor: the folder prints only marks beyond them. */
  readonly styleMarks: ReadonlyMap<AnchorId, readonly Mark[]>;
  /** The look of each paragraph style a body line has, by the name the projection gives it. */
  readonly looks: ReadonlyMap<string, StyleLook>;
  /** Each table's borders in words, its style's under its own. */
  readonly tableBorders: ReadonlyMap<AnchorId, string>;
  /** Each table's look words its line shows (table-look.ts); a table with none is absent. */
  readonly tableLooks: ReadonlyMap<AnchorId, readonly string[]>;
  /** "section 1 · header": what each header and footer story serves. */
  readonly placement: ReadonlyMap<StoryScope, string>;
  /** Which sections' first pages, and whether even pages, draw their own header and footer. */
  readonly ownPages: OwnPages;
  /** pages.md's text: the draft's pages as drawn. Absent where the host draws no pages. */
  readonly pages?: string;
  /** Each caption paragraph directly above a table that does not keep with it, by its own look or its style's. */
  readonly captions?: readonly AnchorId[];
  /** Each text block's paragraph style face, where its texts carry their own faces. */
  readonly faces?: ReadonlyMap<AnchorId, RunLook>;
  /** The file's own properties and its language, each absent when the file has no part to keep it. */
  readonly properties?: Partial<Record<FileProperty | "language", string>>;
  /** Each table of contents of the body: current, out of date or left as it is, where lines show their faces. */
  readonly contents?: readonly ContentsShown[];
  /**
   * Each text block's own look words (a cell paragraph's indent, tabs and alignment), where faces show; one with none
   * is absent.
   */
  readonly paraLooks?: ReadonlyMap<AnchorId, readonly string[]>;
  /** Each table cell's own fill, upper-case hex, by the cell's anchor, where faces show; one with none is absent. */
  readonly cellFills?: ReadonlyMap<AnchorId, string>;
  /** Each body list item's indent as look words, where faces show (core/projection/describe.ts listIndent). */
  readonly listIndents?: ReadonlyMap<AnchorId, readonly string[]>;
  /** The body's lines that point at nothing, where faces show (pointing.ts). */
  readonly pointing?: readonly Pointing[];
  /** The body's fields over more than one paragraph, where faces show (pointing.ts). */
  readonly spans?: readonly FieldSpan[];
  /** The tokens of the body's fields a save can copy, where faces show (core/ops/field-copy.ts). */
  readonly copies?: readonly string[];
  /** Each line's equations, as the parts of their forms, where a line shows one (equations.ts). */
  readonly equations?: ReadonlyMap<AnchorId, readonly (readonly EquationPart[] | null)[]>;
  /** The paragraph and table styles the file defines that no line uses, where faces show (unused-styles.ts). */
  readonly unused?: readonly string[];
  /** The date pickers a fill takes, with the format each shows its date in. */
  readonly dates?: readonly DateForm[];
  /** Each section's page setup, where faces show (sections.ts). */
  readonly sections?: SectionLines;
  /** The page count the file keeps (core opc/properties.ts storedPages); absent where it keeps none. */
  readonly pageCount?: number;
  /**
   * In a file no section of which draws a header or footer: the session's policy protects neither, so a save may give
   * a section one (render.ts noParts). The session sets it, which alone reads the policy.
   */
  readonly partsOpen?: boolean;
}

const pt = (twips: number | undefined): number | undefined =>
  twips === undefined ? undefined : twips / 20;

/** An indent in twips as look words: indent 35.45 pt · hanging 35.45 pt. */
const indentWords = (twips: { readonly left?: number; readonly first?: number } | null): string[] =>
  paraLookWords(
    twips === null ? null : { left: pt(twips.left) ?? 0, first: pt(twips.first) ?? 0 },
    [],
  );

/** A paragraph's own indent and tab stops as look words; none for a list item, whose list sets its indent. */
function ownParaWords(n: Named, para: WPara): string[] {
  if (para.numPr !== null) return [];
  const own = para.para;
  const tabs = child(n, child(n, para.at, "w:pPr"), "w:tabs");
  const stops = (tabs < 0 ? [] : children(n, tabs)).flatMap((t) => {
    const val = attr(n, t, "w", "val");
    const leader = attr(n, t, "w", "leader");
    if (val === "clear" || n.name[t] !== "w:tab") return [];
    const align = ["center", "right", "decimal", "bar"].find(
      (a) => a === val || (a === "right" && val === "end"),
    );
    const lead = ["dot", "hyphen", "underscore", "heavy", "middleDot"].find((l) => l === leader);
    return [
      {
        pos: Number(attr(n, t, "w", "pos") ?? 0) / 20,
        ...(align === undefined ? {} : { align: align as NonNullable<TabStop["align"]> }),
        ...(lead === undefined ? {} : { leader: lead as NonNullable<TabStop["leader"]> }),
      },
    ];
  });
  const indent = Object.fromEntries(
    (["left", "right", "first"] as const).flatMap((k) => {
      const v = pt(own[k]);
      return v === undefined ? [] : [[k, v]];
    }),
  );
  return paraLookWords(indent, stops);
}

/**
 * A text block's own indent and tab words into `into`, where faces show; with its style's look, a body line's
 * own spacing, alignment, border and fill words too, and a cell paragraph's own alignment where its style gives another,
 * the one of them a cell's [ ] takes (parse/line.ts).
 */
function ownLooksInto(
  into: Map<AnchorId, readonly string[]>,
  anchor: AnchorId,
  named: Named | undefined,
  para: WPara,
  style: StyleLook | { readonly cellAlign: string },
): void {
  const own: (string | null)[] =
    "cellAlign" in style
      ? [ownAlignWord(para.para, style.cellAlign)]
      : ownLookWords(para.para, style);
  const words = [
    ...(named === undefined ? [] : ownParaWords(named, para)),
    ...own.filter((w): w is string => w !== null),
  ];
  if (words.length > 0) into.set(anchor, words);
}

/** Every story of the draft read whole, as doc.read would read it with no window and grid on. */
export function storiesOf(state: DocState, view: ViewContext): Projection[] {
  return viewOf(state.doc).stories.map((s) =>
    project(
      state,
      {
        scope: s.scope,
        limit: Number.MAX_SAFE_INTEGER,
        budgetChars: Number.MAX_SAFE_INTEGER,
        grid: true,
      },
      view,
    ),
  );
}

function lookOf(sheet: StyleSheet, id: string | null): StyleLook {
  const props = effectiveProps(sheet, id, null, {});
  const size = props.sz === undefined ? NaN : Number(props.sz) / 2;
  const para = styleParaProps(sheet, id);
  const auto = (para.lineRule ?? "auto") === "auto";
  const align = alignOf(para.align ?? "left");
  return {
    font: props.font ?? null,
    size: Number.isFinite(size) ? size : null,
    marks: marksOf(props),
    color:
      props.color === undefined || props.color.toLowerCase() === "auto"
        ? null
        : props.color.toUpperCase(),
    before: (para.before ?? 0) / 20,
    after: (para.after ?? 0) / 20,
    line: auto ? Math.round(((para.line ?? 240) / 240) * 100) / 100 : null,
    keep: para.keepNext === true,
    pageBreak: para.pageBreak === true,
    lines: para.keepLines === true,
    align,
    border: borderOf(para),
    fill: para.fill ?? "none",
  };
}

/** A paragraph style's face: its font, size and colour, auto left out. */
function styleFace(sheet: StyleSheet, id: string | null): RunLook {
  const look = lookOf(sheet, id);
  return {
    ...(look.font === null ? {} : { font: look.font }),
    ...(look.size === null ? {} : { size: look.size }),
    ...(look.color === null ? {} : { color: look.color }),
  };
}

/** A text block's words with their own faces, and its style's face, when the read matches the block. */
function faced(
  b: ProjectedBlock,
  para: WPara,
  wdoc: WDoc,
): { readonly inline: readonly InlineToken[]; readonly style: RunLook } | null {
  if (!("text" in b)) return null;
  const pStyle = para.styleId ?? wdoc.sheet.defaultParagraph;
  const read = present(para.pieces, wdoc, { sheet: wdoc.sheet, pStyle });
  return read.text === b.text
    ? { inline: read.inline, style: styleFace(wdoc.sheet, pStyle) }
    : null;
}

/** A body style's look, read once per style name into `looks`, which styles.md shows. */
function styleLook(
  looks: Map<string, StyleLook>,
  sheet: StyleSheet,
  name: string,
  id: string | null,
): StyleLook {
  const had = looks.get(name);
  if (had !== undefined) return had;
  const look = lookOf(sheet, id);
  looks.set(name, look);
  return look;
}

/**
 * The folder's source from each story read whole and the draft's package. Throws when a projection is not its
 * story whole, which is the caller's mistake, not the document's. `withFaces`: each text carries its own face.
 */
export function folderSource(
  stories: readonly Projection[],
  doc: OpenDocument,
  withFaces = false,
): FolderSource {
  const view = viewOf(doc);
  const sheet = view.wdoc.sheet;
  const styleMarks = new Map<AnchorId, readonly Mark[]>();
  const looks = new Map<string, StyleLook>();
  const tableBorders = new Map<AnchorId, string>();
  const tableLooks = new Map<AnchorId, readonly string[]>();
  const captions: AnchorId[] = [];
  const faces = new Map<AnchorId, RunLook>();
  const inlines = new Map<AnchorId, readonly InlineToken[]>();
  const paraLooks = new Map<AnchorId, readonly string[]>();
  const cellFills = new Map<AnchorId, string>();
  const listIndents = new Map<AnchorId, readonly string[]>();
  const cells = new Map<AnchorId, TextBlock>();
  const equations = new Map<AnchorId, (readonly EquationPart[] | null)[]>();
  let pointing: Pointing[] = [];
  let spans: FieldSpan[] = [];
  let copies: string[] = [];
  let sections: SectionLines | undefined;
  for (const p of stories) {
    const scope = p.blocks[0]?.scope;
    const shown =
      view.stories.find((s) => s.scope === scope)?.blocks.filter((b) => b.kind !== "cell") ?? [];
    if (shown.length !== p.blocks.length || !p.footer.complete)
      throw new Error(`the ${scope ?? "empty"} projection is not its story whole`);
    const named = view.wdoc.stories.find((s) => s.scope === scope)?.named;
    if (withFaces && scope === "body" && named !== undefined) {
      pointing = pointingOf(view.wdoc, named, p.blocks, shown);
      spans = spansOf(named, p.blocks, shown);
      const story = view.wdoc.stories.find((s) => s.scope === scope);
      copies = story === undefined ? [] : [...fieldCopies(story, view.wdoc).keys()];
      const marks = p.blocks.flatMap((b, i) => {
        const s = shown[i]?.source;
        return s?.k === "sect" ? [[b.anchor, s.para.sect] as const] : [];
      });
      sections = sectionLines(named, marks, view.stories);
    }
    p.blocks.forEach((b, i) => {
      const source = shown[i]?.source;
      if (b.kind === "table" && source?.k === "tbl" && named !== undefined) {
        const pr = child(named, child(named, source.table.at, "w:tblPr"), "w:tblBorders");
        const own = readBorders(named, pr);
        tableBorders.set(
          b.anchor,
          bordersText({ ...styleBorders(sheet, source.table.styleId), ...own }),
        );
        const words = tableLookWords(named, source.table, withFaces);
        if (words.length > 0) tableLooks.set(b.anchor, words);
      }
      // A row's grid names its cells in the order its w:tr holds them (projection/table-view.ts).
      if (withFaces && b.kind === "row" && source?.k === "row" && named !== undefined)
        b.grid.forEach((g, k) => {
          const tc = source.row.cells[k]?.at;
          const fill = tc === undefined ? "none" : cellFill(named, tc);
          if (fill !== "none") cellFills.set(g.anchor, fill);
        });
      if (!("text" in b) || source?.k !== "p") return;
      const shapes = named === undefined ? [] : equationShapes(named, source.para);
      if (shapes.length > 0) equations.set(b.anchor, shapes);
      const id = source.para.styleId ?? sheet.defaultParagraph;
      if (withFaces && b.inCell !== null) cells.set(b.anchor, ownCell(b, source.para, sheet));
      if (withFaces && b.kind === "list_item" && b.inCell === null)
        listIndents.set(b.anchor, indentWords(listIndent(view.wdoc, source.para, id)));
      const style = b.inCell === null ? styleLook(looks, sheet, b.style, id) : undefined;
      const face = withFaces ? faced(b, source.para, view.wdoc) : null;
      if (face !== null) {
        inlines.set(b.anchor, face.inline);
        faces.set(b.anchor, face.style);
        const look = style ?? { cellAlign: alignOf(styleParaProps(sheet, id).align ?? "left") };
        ownLooksInto(paraLooks, b.anchor, named, source.para, look);
      }
      const kept = source.para.para.keepNext ?? styleParaProps(sheet, id).keepNext === true;
      if (b.style.toLowerCase() === "caption" && p.blocks[i + 1]?.kind === "table" && !kept)
        captions.push(b.anchor);
      styleMarks.set(b.anchor, styleMarksOf(sheet, source.para));
    });
  }
  const header = stories[0]?.header;
  if (header === undefined) throw new Error("a folder needs the body's projection");
  const blocks = stories.flatMap((p) => p.blocks);
  const texts = view.stories.flatMap((s) =>
    s.blocks.flatMap((b) =>
      b.body.k === "text"
        ? [b.body.text]
        : b.body.k === "opaque"
          ? (b.body.held ?? []).map((h) => h.text)
          : [],
    ),
  );
  const language = shownLanguages(doc, texts);
  const pageCount = storedPages(doc);
  return {
    header,
    blocks:
      inlines.size === 0 && cells.size === 0
        ? blocks
        : blocks.map((b) => withInline(cells.get(b.anchor) ?? b, inlines.get(b.anchor))),
    styleMarks,
    looks,
    tableBorders,
    tableLooks,
    placement: placementOf(doc),
    ownPages: ownPagesOf(doc),
    captions,
    ...(equations.size === 0 ? {} : { equations }),
    ...(withFaces
      ? {
          faces,
          paraLooks,
          cellFills,
          listIndents,
          pointing,
          spans,
          copies,
          unused: unusedStyles(sheet, blocks),
          contents: contentsShown(doc),
        }
      : {}),
    properties: { ...fileProperties(doc), ...(language === undefined ? {} : { language }) },
    dates: dateForms(view.stories.flatMap((s) => s.blocks)),
    ...(sections === undefined ? {} : { sections }),
    ...(pageCount === null ? {} : { pageCount }),
  };
}

const withInline = (
  b: ProjectedBlock,
  inline: readonly InlineToken[] | undefined,
): ProjectedBlock => (inline === undefined || !("text" in b) ? b : { ...b, inline });

/**
 * A cell paragraph as the folder's row lines show it: its own style and heading level, where the projection gives
 * its table's style and no heading (core/projection/flatten.ts), as a body line's.
 */
function ownCell(b: TextBlock, p: WPara, sheet: StyleSheet): TextBlock {
  const level = headingLevel(sheet, p.styleId ?? sheet.defaultParagraph, p.outlineLvl);
  const kind = level !== null ? "heading" : b.kind;
  return { ...b, style: paragraphStyleName(sheet, p.styleId), headingLevel: level, kind };
}
