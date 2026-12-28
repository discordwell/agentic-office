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
  type ViewBlock,
  type WDoc,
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
import { keptByRun, keptWith } from "../../../core/kept.ts";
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

/** What blocks say of themselves alone, by their anchors. */
const noFacts = () => ({
  styleMarks: new Map<AnchorId, readonly Mark[]>(),
  tableBorders: new Map<AnchorId, string>(),
  tableLooks: new Map<AnchorId, readonly string[]>(),
  rowKeeps: new Set<AnchorId>(),
  rowHeights: new Map<AnchorId, string>(),
  cellFills: new Map<AnchorId, string>(),
  bookmarked: new Set<AnchorId>(),
  equations: new Map<AnchorId, readonly (readonly EquationPart[] | null)[]>(),
  cells: new Map<AnchorId, TextBlock>(),
  listIndents: new Map<AnchorId, readonly string[]>(),
  styleListed: new Set<AnchorId>(),
  inlines: new Map<AnchorId, readonly InlineToken[]>(),
  faces: new Map<AnchorId, RunLook>(),
  markFaces: new Map<AnchorId, MarkFace>(),
  paraLooks: new Map<AnchorId, readonly string[]>(),
});
type Facts = ReturnType<typeof noFacts>;

function gather(all: Facts, run: Facts): void {
  for (const key of Object.keys(all) as (keyof Facts)[]) {
    const [into, from]: [Facts[keyof Facts], unknown] = [all[key], run[key]];
    if (into instanceof Set) for (const a of from as Set<AnchorId>) into.add(a);
    else for (const [a, x] of from as Map<AnchorId, never>) into.set(a, x);
  }
}

/** A story's blocks, each with the core's own and a cell paragraph's table's shared space, and what they are read by. */
interface Reading {
  readonly blocks: readonly ProjectedBlock[];
  readonly shown: readonly ViewBlock[];
  readonly spaces: readonly (SharedSpace | undefined)[];
  readonly named: Named | undefined;
  readonly scope: StoryScope | undefined;
  readonly withFaces: boolean;
  readonly metric: boolean;
  readonly wdoc: WDoc;
  /** The look of each paragraph style, by its name. */
  readonly looks: ReadonlyMap<string, StyleLook>;
  readonly scripts: readonly Script[];
  readonly author: string | undefined;
}
const factsByRun = keptByRun<Facts>();
const spacesOf = keptWith<ReturnType<typeof sharedSpaces>>();

function factsOf(o: Reading, from: number, to: number): Facts {
  const { named, withFaces, wdoc } = o;
  const { sheet } = wdoc;
  const facts = noFacts();
  for (let i = from; i < to; i++) {
    const [b, source] = [o.blocks[i], o.shown[i]?.source];
    if (b === undefined) continue;
    if (b.kind === "table" && source?.k === "tbl" && named !== undefined) {
      const own = readBorders(named, child(named, child(named, source.table.at, "w:tblPr"), "w:tblBorders"));
      const drawn = styleBorders(sheet, source.table.styleId);
      facts.tableBorders.set(b.anchor, bordersText({ ...drawn, ...own }));
      const words = tableLookWords(named, source.table, withFaces, drawn);
      if (words.length > 0) facts.tableLooks.set(b.anchor, words);
    }
    if (b.kind === "row" && source?.k === "row") {
      if (keeps(source.row)) facts.rowKeeps.add(b.anchor);
      if (source.row.height !== null) facts.rowHeights.set(b.anchor, heightWord(source.row.height, o.metric));
      // A row's grid names its cells in the order its w:tr holds them (projection/table-view.ts).
      if (withFaces && named !== undefined)
        b.grid.forEach((g, k) => {
          const tc = source.row.cells[k]?.at;
          const fill = tc === undefined ? "none" : cellFill(named, tc);
          if (fill !== "none") facts.cellFills.set(g.anchor, fill);
        });
    }
    if (!("text" in b) || source?.k !== "p") continue;
    const { para } = source;
    if (named !== undefined && holdsBookmark(named, para.at)) facts.bookmarked.add(b.anchor);
    const shapes = named === undefined ? [] : equationShapes(named, para);
    if (shapes.length > 0) facts.equations.set(b.anchor, shapes);
    const id = para.styleId ?? sheet.defaultParagraph;
    // A cell paragraph shows its own style, whose look styles.md shows as a body line's (styles.ts).
    const own = withFaces && b.inCell !== null ? ownCell(b, para, sheet) : null;
    if (own !== null) facts.cells.set(b.anchor, own);
    if (withFaces && b.kind === "list_item" && b.inCell === null) {
      facts.listIndents.set(b.anchor, indentWords(listIndent(wdoc, para, id)));
      if ((para.numPr?.numId ?? null) === null) facts.styleListed.add(b.anchor);
    }
    const style = b.inCell === null ? o.looks.get(b.style) : undefined;
    const face = withFaces ? faced(b, para, wdoc, markPending(named, para, o.author), o.scripts) : null;
    if (face !== null) {
      facts.inlines.set(b.anchor, face.inline);
      facts.faces.set(b.anchor, face.style);
      facts.markFaces.set(b.anchor, face.mark);
      ownLooksInto(facts.paraLooks, b.anchor, named, para, style ?? { cell: lookOf(sheet, id), shared: o.spaces[i] });
    }
    facts.styleMarks.set(b.anchor, styleMarksOf(sheet, para));
  }
  return facts;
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
  const facts = noFacts();
  const looks = new Map<string, StyleLook>();
  const ids = new Map<string, string | null>();
  const captions: AnchorId[] = [];
  const held = new Set<AnchorId>();
  const asItIs = new Set<AnchorId>();
  const places = heldPlaces(view.wdoc);
  yield;
  const standsOn = new Map<AnchorId, AnchorId>();
  const shared = new Map<WPara, SharedSpace>();
  const bodyPart = view.wdoc.stories.find((s) => s.scope === "body")?.named;
  const metric = bodyPart !== undefined && metricPage(bodyPart);
  const notes = [...view.wdoc.noteNumbers].join();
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
    yield;
    for (const [a, on] of standsOnOf(p.blocks, shown)) standsOn.set(a, on);
    for (const { source } of shown) if (source.k === "tbl") for (const [para, space] of spacesOf(source.table, [], () => sharedSpaces(source.table))) shared.set(para, space);
    yield;
    const spaces = shown.map(({ source }) => (source.k === "p" ? shared.get(source.para) : undefined));
    // Two styles of one name show the look of the first, wherever its line stands: then nothing is kept.
    let oneName: object | null = null;
    p.blocks.forEach((b, i) => {
      const source = shown[i]?.source;
      if (source?.k === "row" && b.kind === "row" && stands?.has(source.row.at) === true && source.row.cells.every((x) => x.vmerge === null)) asItIs.add(b.anchor);
      if (!("text" in b) || source?.k !== "p") return;
      const id = source.para.styleId ?? sheet.defaultParagraph;
      const name = b.inCell === null ? b.style : withFaces ? paragraphStyleName(sheet, source.para.styleId) : null;
      if (name !== null) {
        styleLook(looks, sheet, name, id, slots);
        if (ids.get(name) !== id && ids.has(name)) oneName = {};
        ids.set(name, id);
      }
      if (scope === "body" && places.has(source.para.at)) held.add(b.anchor);
      if (stands?.has(source.para.at) === true) asItIs.add(b.anchor);
      if (b.style.toLowerCase() !== "caption" || p.blocks[i + 1]?.kind !== "table") return;
      if (!(source.para.para.keepNext ?? styleParaProps(sheet, id).keepNext === true)) captions.push(b.anchor);
    });
    const read: Reading = { blocks: p.blocks, shown, spaces, named, scope, withFaces, metric, wdoc: view.wdoc, looks, scripts, author: stories[0]?.header.editAuthor };
    const by = [scope, withFaces, metric, sheet, view.wdoc.numbering, notes, slots.join(), read.author, oneName];
    for (const run of factsByRun(shown, [p.blocks, spaces], by, (from, to) => factsOf(read, from, to))) {
      gather(facts, run);
      yield;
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
  const forms = formFacts(view);
  yield;
  const changes = [...changeCount(doc).authors].map(([author, n]) => ({ author, n, yours: author === header.editAuthor }));
  yield;
  return {
    header,
    blocks: blocks.map((b) =>
      withChanges(
        withInline(facts.cells.get(b.anchor) ?? b, facts.inlines.get(b.anchor)),
        every.more.get(b.anchor),
      ),
    ),
    end: every.end,
    changes,
    styleMarks: facts.styleMarks,
    looks,
    tableBorders: facts.tableBorders,
    tableLooks: facts.tableLooks,
    rowKeeps: facts.rowKeeps,
    ...(facts.rowHeights.size === 0 ? {} : { rowHeights: facts.rowHeights }),
    placement: placementOf(doc),
    ownPages: ownPagesOf(doc),
    protection,
    captions,
    ...(facts.equations.size === 0 ? {} : { equations: facts.equations }),
    ...(withFaces
      ? {
          faces: facts.faces,
          markFaces: facts.markFaces,
          paraLooks: facts.paraLooks,
          cellFills: facts.cellFills,
          listIndents: facts.listIndents,
          styleListed: facts.styleListed,
          gaps: styleGaps(sheet),
          pointing,
          spans,
          copies,
          unused: unusedStyles(sheet, [...blocks, ...facts.cells.values()]),
          unseen: unseenLooks(sheet, [...blocks, ...facts.cells.values()], looks, slots),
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
    ...(facts.bookmarked.size === 0 ? {} : { bookmarked: facts.bookmarked, held }),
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
