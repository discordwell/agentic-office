// What the Word folder renders: every story's projection read whole, and what the projection does not say. A
// paragraph style's own marks, which the folder leaves unprinted; the looks styles.md names; and the section and
// kind each header and footer serves. These come from the package, the projection's blocks matched to the document's
// view one for one, since both read the same draft.
import type {
  DocState,
  InlineToken,
  Mark,
  OpenDocument,
  PendingChange,
  ProjectedBlock,
  Projection,
  ProjectionHeader,
  RunLook,
  TextBlock,
  ViewContext,
} from "@agentic-office/contracts";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId, StoryScope } from "@agentic-office/types";
import type { FieldSpan, OwnPages, Pointing, StyleGap } from "@agentic-office/contracts/folder";
import { heightWord, type EquationPart, type Script } from "@agentic-office/contracts/marks";
import {
  attr,
  bordersText,
  cellFill,
  changeCount,
  child,
  contentsRebuilt,
  contentsShown,
  shownProperties,
  storedPages,
  headingLevel,
  heldSteps,
  listIndent,
  paragraphStyleName,
  project,
  protectionOf,
  readBorders,
  SLOT_SCRIPT,
  styleBorders,
  metricPage,
  styleParaProps,
  viewOf,
  viewSteps,
  type ContentsShown,
  type Named,
  type Protection,
  type StyleSheet,
  type WPara,
} from "../../../core/index.ts";
import { bookmarkNames, formFacts, slotsInUse, type FormFacts } from "../../../core/constructs/index.ts";
import type { AuthorChanges } from "@agentic-office/contracts/view";
import { styleMarksOf } from "../../../core/marks/index.ts";
import { fieldCopies } from "../../../core/ops/field-copy.ts";
import { goAsTheyStand } from "../../../core/ops/paragraph-move.ts";
import { heldPlaces } from "../../../core/ops/pointers.ts";
import { everyChange, type ShownStory } from "./changes.ts";
import { equationShapes } from "./equations.ts";
import type { SharedSpace } from "./look-words.ts";
import { indentWords, ownLooksInto } from "./own-para.ts";
import type { MarkFace } from "./faces.ts";
import { faced } from "./paragraph-face.ts";
import { keptWith } from "../../../core/kept.ts";
import { ownPagesOf, placementOf } from "./placement.ts";
import { pointingOf, spansOf } from "./pointing.ts";
import { holdsFields } from "./holds.ts";
import { shownEditing } from "./protection.ts";
import { shownLanguages, shownMarks, type Properties } from "./properties.ts";
import { sectionLines, type SectionLines } from "./sections.ts";
import { standsOnOf } from "./stands-on.ts";
import { lookOf, styleLook, type StyleLook } from "./style-look.ts";
import { keeps, sharedSpaces, tableLookWords } from "./table-look.ts";
import { styleGaps, unseenLooks, unusedStyles } from "./unused-styles.ts";

export interface FolderSource {
  readonly header: ProjectionHeader;
  /** Every block of every story, each story whole: the body, the headers and footers, the notes. */
  readonly blocks: readonly ProjectedBlock[];
  /** The last section's changes, which no block lists. */
  readonly end: readonly PendingChange[];
  /** The file's tracked changes, each author's count, as a save's receipt counts them. */
  readonly changes: readonly AuthorChanges[];
  /** Each paragraph's style's own marks, by the paragraph's anchor: the folder prints only marks beyond them. */
  readonly styleMarks: ReadonlyMap<AnchorId, readonly Mark[]>;
  /** The look of each paragraph style a body line has, by the name the projection gives it. */
  readonly looks: ReadonlyMap<string, StyleLook>;
  /** Each table's borders in words, its style's under its own. */
  readonly tableBorders: ReadonlyMap<AnchorId, string>;
  /** Each table's look words its line shows (table-look.ts); a table with none is absent. */
  readonly tableLooks: ReadonlyMap<AnchorId, readonly string[]>;
  /** The table rows whose every paragraph keeps with the next, by the row's anchor. */
  readonly rowKeeps?: ReadonlySet<AnchorId>;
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
  /** Each text block's paragraph mark's face, where faces show. */
  readonly markFaces?: ReadonlyMap<AnchorId, MarkFace>;
  /** The file's own properties and its language, each absent when the file has no part to keep it. */
  readonly properties?: Properties;
  /** Each table of contents of the body: current, out of date or left as it is, where lines show their faces. */
  readonly contents?: readonly ContentsShown[];
  /**
   * Each text block's own look words (a cell paragraph's indent, tabs and alignment), where faces show; one with none
   * is absent.
   */
  readonly paraLooks?: ReadonlyMap<AnchorId, readonly string[]>;
  /** Each table cell's own fill, upper-case hex, by the cell's anchor, where faces show; one with none is absent. */
  readonly cellFills?: ReadonlyMap<AnchorId, string>;
  /** Each row's height as its line's word, by the row's anchor (core's metricPage); one with none is absent. */
  readonly rowHeights?: ReadonlyMap<AnchorId, string>;
  /** Each body list item's indent as look words, where faces show (core/projection/describe.ts listIndent). */
  readonly listIndents?: ReadonlyMap<AnchorId, readonly string[]>;
  /** Each body list item its paragraph style alone numbers, where faces show (core/styles styleNumbering). */
  readonly styleListed?: ReadonlySet<AnchorId>;
  /** Each paragraph style's space before and after, where faces show. */
  readonly gaps?: ReadonlyMap<string, StyleGap>;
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
  /** The look of each paragraph style no line shows, where faces show (unused-styles.ts). */
  readonly unseen?: ReadonlyMap<string, StyleLook>;
  /** What the form fields a fill takes take: a date's format, a list. */
  readonly forms?: FormFacts;
  /** Each section's page setup, where faces show (sections.ts). */
  readonly sections?: SectionLines;
  /** Word's Restrict Editing, where the file enforces it; null where it does not. */
  readonly protection?: Protection | null;
  /** The names of the body's bookmarks (core/constructs/bookmarks.ts), which a link may lead to. */
  readonly bookmarks?: readonly string[];
  /** The paragraphs that hold an end of a bookmark, and those of a place a tracked move would lose (core pointers.ts). */
  readonly bookmarked?: ReadonlySet<AnchorId>;
  readonly held?: ReadonlySet<AnchorId>;
  /** The body's paragraphs that a direct save can take elsewhere as they stand (core ops/paragraph-move.ts). */
  readonly asItIs?: ReadonlySet<AnchorId>;
  /** The paragraph each floating object stands in, by the object's anchor, where it shows words. */
  readonly standsOn?: ReadonlyMap<AnchorId, AnchorId>;
  /** The page count the file keeps (core opc/properties.ts storedPages); absent where it keeps none. */
  readonly pageCount?: number;
  /**
   * In a file no section of which draws a header or footer: the session's policy protects neither, so a save may give
   * a section one (render.ts noParts). The session sets it, which alone reads the policy.
   */
  readonly partsOpen?: boolean;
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

/**
 * The folder's source from each story read whole and the draft's package. Throws when a projection is not its
 * story whole, which is the caller's mistake, not the document's. `withFaces`: each text carries its own face.
 */
export function* folderSource(
  stories: readonly Projection[],
  doc: OpenDocument,
  withFaces = false,
): Steps<FolderSource> {
  const view = yield* viewSteps(doc);
  const sheet = view.wdoc.sheet;
  yield;
  const slots = slotsInUse(view);
  yield;
  const scripts = slots.map((s) => SLOT_SCRIPT[s]);
  const styleMarks = new Map<AnchorId, readonly Mark[]>();
  const looks = new Map<string, StyleLook>();
  const tableBorders = new Map<AnchorId, string>();
  const tableLooks = new Map<AnchorId, readonly string[]>();
  const rowKeeps = new Set<AnchorId>();
  const captions: AnchorId[] = [];
  const bookmarked = new Set<AnchorId>();
  const held = new Set<AnchorId>();
  const asItIs = new Set<AnchorId>();
  const places = heldPlaces(view.wdoc);
  yield;
  const standsOn = new Map<AnchorId, AnchorId>();
  const faces = new Map<AnchorId, RunLook>();
  const markFaces = new Map<AnchorId, MarkFace>();
  const inlines = new Map<AnchorId, readonly InlineToken[]>();
  const paraLooks = new Map<AnchorId, readonly string[]>();
  const shared = new Map<WPara, SharedSpace>();
  const cellFills = new Map<AnchorId, string>();
  const rowHeights = new Map<AnchorId, string>();
  const bodyPart = view.wdoc.stories.find((s) => s.scope === "body")?.named;
  const metric = bodyPart !== undefined && metricPage(bodyPart);
  const listIndents = new Map<AnchorId, readonly string[]>();
  const styleListed = new Set<AnchorId>();
  const cells = new Map<AnchorId, TextBlock>();
  const equations = new Map<AnchorId, (readonly EquationPart[] | null)[]>();
  const shownStories: ShownStory[] = [];
  let pointing: Pointing[] = [];
  let spans: FieldSpan[] = [];
  let copies: string[] = [];
  let sections: SectionLines | undefined;
  for (const p of stories) {
    yield;
    const scope = p.blocks[0]?.scope;
    const shown =
      view.stories.find((s) => s.scope === scope)?.blocks.filter((b) => b.kind !== "cell") ?? [];
    if (shown.length !== p.blocks.length || !p.footer.complete)
      throw new Error(`the ${scope ?? "empty"} projection is not its story whole`);
    const story = view.wdoc.stories.find((s) => s.scope === scope);
    const named = story?.named;
    const stands = scope === "body" && named !== undefined ? goAsTheyStand(named) : undefined;
    yield;
    if (story !== undefined)
      shownStories.push({
        part: story.part,
        named: story.named,
        blocks: p.blocks,
        sources: shown.map((s) => s.source),
      });
    if (withFaces && scope === "body" && named !== undefined) {
      pointing = yield* pointingOf(view.wdoc, named, p.blocks, shown);
      yield* heldSteps(doc);
      yield;
      spans = spansOf(named, p.blocks, shown, contentsRebuilt(doc));
      yield;
      copies = story === undefined ? [] : [...fieldCopies(story, view.wdoc).keys()];
      const marks = p.blocks.flatMap((b, i) => {
        const s = shown[i]?.source;
        return s?.k === "sect" ? [[b.anchor, s.para.sect] as const] : [];
      });
      sections = sectionLines(named, marks, view.stories);
    }
    for (const [a, on] of standsOnOf(p.blocks, shown)) standsOn.set(a, on);
    for (const [i, b] of p.blocks.entries()) {
      yield;
      const source = shown[i]?.source;
      if (b.kind === "table" && source?.k === "tbl" && named !== undefined) {
        const pr = child(named, child(named, source.table.at, "w:tblPr"), "w:tblBorders");
        const own = readBorders(named, pr);
        const drawn = styleBorders(sheet, source.table.styleId);
        tableBorders.set(b.anchor, bordersText({ ...drawn, ...own }));
        for (const [p, space] of sharedSpaces(source.table)) shared.set(p, space);
        const words = tableLookWords(named, source.table, withFaces, drawn);
        if (words.length > 0) tableLooks.set(b.anchor, words);
      }
      if (b.kind === "row" && source?.k === "row" && keeps(source.row)) rowKeeps.add(b.anchor);
      if (b.kind === "row" && source?.k === "row" && source.row.height !== null)
        rowHeights.set(b.anchor, heightWord(source.row.height, metric));
      // A row's grid names its cells in the order its w:tr holds them (projection/table-view.ts).
      if (withFaces && b.kind === "row" && source?.k === "row" && named !== undefined)
        b.grid.forEach((g, k) => {
          const tc = source.row.cells[k]?.at;
          const fill = tc === undefined ? "none" : cellFill(named, tc);
          if (fill !== "none") cellFills.set(g.anchor, fill);
        });
      if (!("text" in b) || source?.k !== "p") continue;
      if (named !== undefined && holdsBookmark(named, source.para.at)) bookmarked.add(b.anchor);
      if (scope === "body" && places.has(source.para.at)) held.add(b.anchor);
      if (stands?.has(source.para.at) === true) asItIs.add(b.anchor);
      const shapes = named === undefined ? [] : equationShapes(named, source.para);
      if (shapes.length > 0) equations.set(b.anchor, shapes);
      const id = source.para.styleId ?? sheet.defaultParagraph;
      // A cell paragraph shows its own style, whose look styles.md shows as a body line's (styles.ts).
      const own = withFaces && b.inCell !== null ? ownCell(b, source.para, sheet) : null;
      if (own !== null) {
        cells.set(b.anchor, own);
        styleLook(looks, sheet, own.style, id, slots);
      }
      if (withFaces && b.kind === "list_item" && b.inCell === null) {
        listIndents.set(b.anchor, indentWords(listIndent(view.wdoc, source.para, id)));
        if ((source.para.numPr?.numId ?? null) === null) styleListed.add(b.anchor);
      }
      const style = b.inCell === null ? styleLook(looks, sheet, b.style, id, slots) : undefined;
      const face = withFaces
        ? faced(b, source.para, view.wdoc, markPending(named, source.para, stories[0]?.header.editAuthor), scripts)
        : null;
      if (face !== null) {
        inlines.set(b.anchor, face.inline);
        faces.set(b.anchor, face.style);
        markFaces.set(b.anchor, face.mark);
        const cell = { cell: lookOf(sheet, id), shared: shared.get(source.para) };
        ownLooksInto(paraLooks, b.anchor, named, source.para, style ?? cell);
      }
      const kept = source.para.para.keepNext ?? styleParaProps(sheet, id).keepNext === true;
      if (b.style.toLowerCase() === "caption" && p.blocks[i + 1]?.kind === "table" && !kept)
        captions.push(b.anchor);
      styleMarks.set(b.anchor, styleMarksOf(sheet, source.para));
    }
  }
  const header = stories[0]?.header;
  if (header === undefined) throw new Error("a folder needs the body's projection");
  yield;
  const every = everyChange(shownStories, view.wdoc, header.editAuthor);
  yield;
  const blocks = stories.flatMap((p) => p.blocks);
  const language = shownLanguages(doc);
  const marked = language === undefined ? undefined : shownMarks(doc);
  const pageCount = storedPages(doc);
  const bookmarks = bookmarkNames(view.wdoc);
  const protection = protectionOf(doc);
  yield;
  const contents = withFaces ? { contents: contentsShown(doc) } : {};
  yield;
  const forms = formFacts(view.stories.flatMap((s) => s.blocks));
  yield;
  const changes = [...changeCount(doc).authors].map(([author, n]) => ({ author, n, yours: author === header.editAuthor }));
  yield;
  return {
    header,
    blocks: blocks.map((b) =>
      withChanges(
        withInline(cells.get(b.anchor) ?? b, inlines.get(b.anchor)),
        every.more.get(b.anchor),
      ),
    ),
    end: every.end,
    changes,
    styleMarks,
    looks,
    tableBorders,
    tableLooks,
    rowKeeps,
    ...(rowHeights.size === 0 ? {} : { rowHeights }),
    placement: placementOf(doc),
    ownPages: ownPagesOf(doc),
    protection,
    captions,
    ...(equations.size === 0 ? {} : { equations }),
    ...(withFaces
      ? {
          faces,
          markFaces,
          paraLooks,
          cellFills,
          listIndents,
          styleListed,
          gaps: styleGaps(sheet),
          pointing,
          spans,
          copies,
          unused: unusedStyles(sheet, [...blocks, ...cells.values()]),
          unseen: unseenLooks(sheet, [...blocks, ...cells.values()], looks, slots),
          ...contents,
        }
      : {}),
    properties: {
      ...shownProperties(doc),
      ...(language === undefined ? {} : { language }),
      ...(marked === undefined ? {} : { marked }),
      ...(protection !== null || holdsFields(blocks) ? { editing: shownEditing(protection) } : {}),
    },
    forms,
    ...(sections === undefined ? {} : { sections }),
    ...(pageCount === null ? {} : { pageCount }),
    ...(bookmarks.length === 0 ? {} : { bookmarks }),
    ...(bookmarked.size === 0 ? {} : { bookmarked, held }),
    ...(asItIs.size === 0 ? {} : { asItIs }),
    ...(standsOn.size === 0 ? {} : { standsOn }),
  };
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

/** A block with the changes its line lists beside the projection's own. */
const withChanges = (
  b: ProjectedBlock,
  more: readonly PendingChange[] | undefined,
): ProjectedBlock =>
  more === undefined || b.kind === "cell" ? b : { ...b, pending: [...(b.pending ?? []), ...more] };

const inlined = keptWith<ProjectedBlock>();
const withInline = (
  b: ProjectedBlock,
  inline: readonly InlineToken[] | undefined,
): ProjectedBlock => (inline === undefined || !("text" in b) ? b : inlined(b, [inline], () => ({ ...b, inline })));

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
