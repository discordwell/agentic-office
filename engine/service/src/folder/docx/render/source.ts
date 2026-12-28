// What the Word folder renders: every story's projection read whole, and what the projection does not say. A
// paragraph style's own marks, which the folder leaves unprinted; the looks styles.md names; and the section and
// kind each header and footer serves. These come from the package, the projection's blocks matched to the document's
// view one for one, since both read the same draft.
import type {
  DocState,
  Mark,
  OpenDocument,
  PendingChange,
  ProjectedBlock,
  Projection,
  ProjectionHeader,
  RunLook,
  ViewContext,
} from "@agentic-office/contracts";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId, StoryScope } from "@agentic-office/types";
import type { FieldSpan, Marked, OwnPages, Pointing, StyleGap } from "@agentic-office/contracts/folder";
import type { EquationPart } from "@agentic-office/contracts/marks";
import {
  changeCount,
  contentsRebuilt,
  contentsShown,
  heldSteps,
  shownProperties,
  storedPages,
  project,
  protectionOf,
  SLOT_SCRIPT,
  metricPage,
  viewOf,
  viewSteps,
  type ContentsShown,
  type Protection,
  type ViewBlock,
} from "../../../core/index.ts";
import { bookmarkNames, formFacts, slotsInUse, type FormFacts } from "../../../core/constructs/index.ts";
import type { AuthorChanges } from "@agentic-office/contracts/view";
import { fieldCopies } from "../../../core/ops/field-copy.ts";
import { heldByTables } from "../../../core/ops/paragraph-move.ts";
import { heldPlaces } from "../../../core/ops/pointers.ts";
import { everyChange, type ShownStory } from "./changes.ts";
import type { MarkFace } from "./faces.ts";
import { joined, keptWith, sameAsBefore } from "../../../core/kept.ts";
import { ownPagesOf, placementOf } from "./placement.ts";
import { pointingOf, spansOf } from "./pointing.ts";
import { shownEditing } from "./protection.ts";
import { shownLanguages, shownMarks, type Properties } from "./properties.ts";
import { sectionLines, type SectionLines } from "./sections.ts";
import { readStretches, stylesShown, type Reading, type Stretch } from "./stretch.ts";
import { styleLook, type StyleLook } from "./style-look.ts";
import { styleGaps, unseenLooks, unusedStyles } from "./unused-styles.ts";

export interface FolderSource {
  readonly header: ProjectionHeader;
  /** Every block of every story, each story whole: the body, the headers and footers, the notes. */
  readonly blocks: readonly ProjectedBlock[];
  /** The same in stretches (stretch.ts). */
  readonly stretches: readonly Stretch[];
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
  readonly rowKeeps?: Marked;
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
  readonly styleListed?: Marked;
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
  readonly bookmarked?: Marked;
  readonly held?: ReadonlySet<AnchorId>;
  /** The body's paragraphs that a direct save can take elsewhere as they stand (core ops/paragraph-move.ts). */
  readonly asItIs?: Marked;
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

/** A story's blocks as the core views them but its tables' cells, which the projection lists in their rows. */
const shownBy = keptWith<readonly ViewBlock[]>();
/** Every stretch's map as one; undefined where it holds nothing. */
function someOf<V>(maps: readonly ReadonlyMap<AnchorId, V>[]): ReadonlyMap<AnchorId, V> | undefined {
  const all = joined(maps);
  return all.size === 0 ? undefined : all;
}

/**
 * The folder's source from each story read whole and the draft's package. Throws when a projection is not its
 * story whole, which is the caller's mistake, not the document's. `withFaces`: each text carries its own face.
 * `reader`: who is told the pending look of a mark that is theirs as the line's own; null for nobody.
 */
export function* folderSource(
  stories: readonly Projection[],
  doc: OpenDocument,
  withFaces = false,
  reader: string | null = stories[0]?.header.editAuthor ?? null,
): Steps<FolderSource> {
  const header = stories[0]?.header;
  if (header === undefined) throw new Error("a folder needs the body's projection");
  const view = yield* viewSteps(doc);
  yield;
  const { wdoc } = view;
  const { sheet } = wdoc;
  const slots = slotsInUse(view);
  yield;
  const looks = new Map<string, StyleLook>();
  const body = wdoc.stories.find((s) => s.scope === "body")?.named;
  const every = {
    withFaces,
    metric: body !== undefined && metricPage(body),
    wdoc,
    notes: [...wdoc.noteNumbers].join(),
    scripts: slots.map((s) => SLOT_SCRIPT[s]),
    author: reader,
  };
  const shownStories: ShownStory[] = [];
  const ids = new Map<string, string | null>();
  // Two styles of one name show the look of the first, wherever its line stands: then nothing is kept.
  let twice: object | null = null;
  const read: Stretch[] = [];
  let ofBody: Pick<FolderSource, "pointing" | "spans" | "copies" | "sections"> = {};
  let held: ReadonlySet<AnchorId> = new Set();
  let asItIs: FolderSource["asItIs"];
  for (const p of stories) {
    yield;
    const scope = p.blocks[0]?.scope;
    const seen = view.stories.find((s) => s.scope === scope)?.blocks ?? [];
    const shown = shownBy(seen, [], () => seen.filter((b) => b.kind !== "cell"));
    if (shown.length !== p.blocks.length || !p.footer.complete)
      throw new Error(`the ${scope ?? "empty"} projection is not its story whole`);
    const story = wdoc.stories.find((s) => s.scope === scope);
    const named = story?.named;
    if (story !== undefined) shownStories.push({ part: story.part, named: story.named, blocks: p.blocks, shown });
    const reading: Reading = { ...every, blocks: p.blocks, shown, named, scope };
    for (const [name, id] of stylesShown(reading)) {
      styleLook(looks, sheet, name, id, slots);
      if (ids.has(name) && ids.get(name) !== id) twice = {};
      ids.set(name, id);
    }
    const stretches = yield* readStretches(reading, looks, twice);
    read.push(...stretches);
    if (scope !== "body" || story === undefined || named === undefined) continue;
    const texts = joined(stretches.map((s) => s.texts));
    const anchorsAt = (tokens: ReadonlySet<number>): Set<AnchorId> => new Set([...tokens].flatMap((t) => texts.get(t) ?? []));
    held = anchorsAt(heldPlaces(wdoc));
    yield;
    const [whole, stay] = [joined(stretches.map((s) => s.whole)), anchorsAt(heldByTables(named))];
    asItIs = { has: (a) => whole.has(a) && !stay.has(a) };
    if (!withFaces) continue;
    const marks = shown.flatMap(({ source }, i) => (source.k === "sect" ? [[(p.blocks[i] as ProjectedBlock).anchor, source.para.sect] as const] : []));
    const sections = sectionLines(named, marks, view.stories);
    const pointing = yield* pointingOf(wdoc, named, p.blocks, shown);
    yield* heldSteps(doc);
    yield;
    const spans = spansOf(named, p.blocks, shown, contentsRebuilt(doc));
    yield;
    ofBody = {
      pointing,
      spans,
      copies: [...fieldCopies(story, wdoc).keys()],
      ...(sections === undefined ? {} : { sections }),
    };
  }
  yield;
  const listed = everyChange(shownStories, wdoc, header.editAuthor);
  yield;
  const stretches = read.map((s) => withChanges(s, listed.more));
  const mapOf = <V>(of: (s: Stretch) => ReadonlyMap<AnchorId, V>): ReadonlyMap<AnchorId, V> => joined(stretches.map(of));
  const language = shownLanguages(doc);
  const marked = language === undefined ? undefined : shownMarks(doc);
  const pageCount = storedPages(doc);
  const bookmarks = bookmarkNames(wdoc);
  const protection = protectionOf(doc);
  yield;
  const contents = withFaces ? { contents: contentsShown(doc) } : {};
  yield;
  const forms = formFacts(view);
  yield;
  const changes = [...changeCount(doc).authors].map(([author, n]) => ({ author, n, yours: author === header.editAuthor }));
  yield;
  const used = new Set(stretches.flatMap((s) => s.used));
  const [rowHeights, equations, bookmarked, standsOn] = [
    someOf(stretches.map((s) => s.rowHeights)),
    someOf(stretches.map((s) => s.equations)),
    someOf(stretches.map((s) => s.bookmarked)),
    someOf(stretches.map((s) => s.standsOn)),
  ];
  return {
    header,
    stretches,
    blocks: stretches.flatMap((s) => s.blocks),
    end: listed.end,
    changes,
    styleMarks: mapOf((s) => s.styleMarks),
    looks,
    tableBorders: mapOf((s) => s.tableBorders),
    tableLooks: mapOf((s) => s.tableLooks),
    rowKeeps: mapOf((s) => s.rowKeeps),
    ...(rowHeights === undefined ? {} : { rowHeights }),
    placement: placementOf(doc),
    ownPages: ownPagesOf(doc),
    protection,
    captions: captionsOf(read),
    ...(equations === undefined ? {} : { equations }),
    ...(withFaces
      ? {
          faces: mapOf((s) => s.faces),
          markFaces: mapOf((s) => s.markFaces),
          paraLooks: mapOf((s) => s.paraLooks),
          cellFills: mapOf((s) => s.cellFills),
          listIndents: mapOf((s) => s.listIndents),
          styleListed: mapOf((s) => s.styleListed),
          gaps: styleGaps(sheet),
          pointing: [],
          spans: [],
          copies: [],
          ...ofBody,
          unused: unusedStyles(sheet, used),
          unseen: unseenLooks(sheet, used, looks, slots),
          ...contents,
        }
      : {}),
    properties: {
      ...shownProperties(doc),
      ...(language === undefined ? {} : { language }),
      ...(marked === undefined ? {} : { marked }),
      ...(protection !== null || stretches.some((s) => s.forms) ? { editing: shownEditing(protection) } : {}),
    },
    forms,
    ...(pageCount === null ? {} : { pageCount }),
    ...(bookmarks.length === 0 ? {} : { bookmarks }),
    ...(bookmarked === undefined ? {} : { bookmarked, held }),
    ...(asItIs === undefined ? {} : { asItIs }),
    ...(standsOn === undefined ? {} : { standsOn }),
  };
}

/** The captions directly above a table that do not keep with it. */
const captionsOf = (stretches: readonly Stretch[]): AnchorId[] =>
  stretches.flatMap((s, k) => {
    const next = stretches[k + 1];
    const under = next?.scope === s.scope && next?.blocks[0]?.kind === "table";
    return s.captions.flatMap(([a, table]) => ((table ?? under) ? [a] : []));
  });

const listedOn = sameAsBefore<readonly (readonly PendingChange[] | null)[]>();
const changedBy = keptWith<Stretch>();
/** A stretch whose blocks have the changes their lines list beside the projection's own. */
function withChanges(s: Stretch, more: ReadonlyMap<AnchorId, readonly PendingChange[]>): Stretch {
  if (more.size === 0 || !s.blocks.some((b) => more.has(b.anchor))) return s;
  const each = listedOn(s, s.blocks.map((b) => (b.kind === "cell" ? null : (more.get(b.anchor) ?? null))));
  return changedBy(s, [each], () => ({
    ...s,
    blocks: s.blocks.map((b, k): ProjectedBlock => {
      const own = each[k] ?? null;
      return own === null || b.kind === "cell" ? b : { ...b, pending: [...(b.pending ?? []), ...own] };
    }),
  }));
}
