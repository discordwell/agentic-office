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
  ViewContext,
} from "@agentic-office/contracts";
import type { AnchorId, PartName, StoryScope, TabStop } from "@agentic-office/types";
import type { FieldSpan, OwnPages, Pointing } from "@agentic-office/contracts/folder";
import { paraLookWords } from "@agentic-office/contracts/marks";
import {
  attr,
  borderOf,
  bordersText,
  cellFill,
  child,
  children,
  effectiveProps,
  evenAndOddPages,
  firstPageSections,
  contentsShown,
  fileProperties,
  mainDocumentPart,
  marksOf,
  namedPart,
  present,
  project,
  readBorders,
  related,
  relationshipsOf,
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
import { alignOf, ownLookWords, type SpacingLook } from "./look-words.ts";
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
  /** Each text block's own indent and tab stops in look words, where faces show; one with none is absent. */
  readonly paraLooks?: ReadonlyMap<AnchorId, readonly string[]>;
  /** Each table cell's own fill, upper-case hex, by the cell's anchor, where faces show; one with none is absent. */
  readonly cellFills?: ReadonlyMap<AnchorId, string>;
  /** The body's lines that point at nothing, where faces show (pointing.ts). */
  readonly pointing?: readonly Pointing[];
  /** The body's fields over more than one paragraph, where faces show (pointing.ts). */
  readonly spans?: readonly FieldSpan[];
  /** The tokens of the body's fields a save can copy, where faces show (core/ops/field-copy.ts). */
  readonly copies?: readonly string[];
  /** The paragraph and table styles the file defines that no line uses, where faces show (unused-styles.ts). */
  readonly unused?: readonly string[];
  /** The date pickers a fill takes, with the format each shows its date in. */
  readonly dates?: readonly DateForm[];
  /** Each section's page setup, where faces show (sections.ts). */
  readonly sections?: SectionLines;
}

const pt = (twips: number | undefined): number | undefined =>
  twips === undefined ? undefined : twips / 20;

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
 * own spacing, alignment, border and fill words too.
 */
function ownLooksInto(
  into: Map<AnchorId, readonly string[]>,
  anchor: AnchorId,
  named: Named | undefined,
  para: WPara,
  style: StyleLook | undefined,
): void {
  const words = [
    ...(named === undefined ? [] : ownParaWords(named, para)),
    ...(style === undefined ? [] : ownLookWords(para.para, style)),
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
    align,
    border: borderOf(para),
    fill: para.fill ?? "none",
  };
}

const KINDS: Readonly<Record<string, string>> = {
  default: "",
  first: "first-page ",
  even: "even-page ",
};

const REFERENCES: Readonly<Record<string, "hdr" | "ftr">> = {
  "w:headerReference": "hdr",
  "w:footerReference": "ftr",
};

/** Each header and footer story's sections and kinds, as the section properties name its part. */
class Placement {
  private readonly order = { hdr: [] as PartName[], ftr: [] as PartName[] };
  private readonly uses = new Map<StoryScope, { sections: number[]; kinds: string[] }>();
  private readonly n: Named;
  private readonly byId: ReadonlyMap<string, PartName | null>;

  constructor(n: Named, byId: ReadonlyMap<string, PartName | null>) {
    this.n = n;
    this.byId = byId;
  }

  /** One reference of section `section` to a header or footer part. */
  reference(c: number, section: number): void {
    const kind = REFERENCES[this.n.name[c] ?? ""];
    const part =
      kind === undefined ? null : (this.byId.get(attr(this.n, c, "r", "id") ?? "") ?? null);
    if (kind === undefined || part === null) return;
    if (!this.order[kind].includes(part)) this.order[kind].push(part);
    const scope = `${kind}${this.order[kind].indexOf(part) + 1}` as StoryScope;
    const use = this.uses.get(scope) ?? { sections: [], kinds: [] };
    const type = KINDS[attr(this.n, c, "w", "type") ?? "default"] ?? "";
    const word = `${type}${kind === "hdr" ? "header" : "footer"}`;
    if (!use.sections.includes(section)) use.sections.push(section);
    if (!use.kinds.includes(word)) use.kinds.push(word);
    this.uses.set(scope, use);
  }

  /** The sections that show a story from the section before, which name no part of that kind themselves. */
  follows(scope: StoryScope, section: number): void {
    const use = this.uses.get(scope);
    if (use !== undefined && !use.sections.includes(section)) use.sections.push(section);
  }

  words(): Map<StoryScope, string> {
    const out = new Map<StoryScope, string>();
    for (const [scope, u] of this.uses) {
      const all = [...u.sections].sort((a, b) => a - b);
      const sections = `${all.length === 1 ? "section" : "sections"} ${all.join(", ")}`;
      out.set(scope, `${sections} · ${u.kinds.join(", ")}`);
    }
    return out;
  }
}

/**
 * The sections that show each header and footer part, and the kinds that name it, numbered as core/wml/stories.ts
 * numbers them: a section that shows the section before's (Word's Same as Previous) is among them, so the folder
 * shows which sections share it.
 */
function placementOf(doc: OpenDocument): Map<StoryScope, string> {
  const main = mainDocumentPart(doc);
  const n = namedPart(doc, main);
  if (n === null) return new Map();
  const placement = new Placement(
    n,
    new Map(relationshipsOf(doc, main).map((r) => [r.id, r.part])),
  );
  let section = 0;
  for (let i = 0; i < n.t.count; i++) {
    if (n.name[i] !== "w:sectPr" || n.name[n.t.parent[i] ?? -1] === "w:sectPrChange") continue;
    section++;
    for (const c of children(n, i)) placement.reference(c, section);
  }
  for (const s of viewOf(doc).stories)
    for (const p of s.shows ?? []) if (p.linked) placement.follows(s.scope, p.section);
  return placement.words();
}

/** The page kinds the document gives their own header and footer: each section's first page, and even pages. */
function ownPagesOf(doc: OpenDocument): OwnPages {
  const main = mainDocumentPart(doc);
  const n = namedPart(doc, main);
  const settings = namedPart(doc, related(relationshipsOf(doc, main), "settings"));
  return { first: n === null ? [] : firstPageSections(n), even: evenAndOddPages(settings) };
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
      const id = source.para.styleId ?? sheet.defaultParagraph;
      const style = b.inCell === null ? styleLook(looks, sheet, b.style, id) : undefined;
      const face = withFaces ? faced(b, source.para, view.wdoc) : null;
      if (face !== null) {
        inlines.set(b.anchor, face.inline);
        faces.set(b.anchor, face.style);
        ownLooksInto(paraLooks, b.anchor, named, source.para, style);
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
  return {
    header,
    blocks: inlines.size === 0 ? blocks : blocks.map((b) => withInline(b, inlines.get(b.anchor))),
    styleMarks,
    looks,
    tableBorders,
    tableLooks,
    placement: placementOf(doc),
    ownPages: ownPagesOf(doc),
    captions,
    ...(withFaces
      ? {
          faces,
          paraLooks,
          cellFills,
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
  };
}

const withInline = (
  b: ProjectedBlock,
  inline: readonly InlineToken[] | undefined,
): ProjectedBlock => (inline === undefined || !("text" in b) ? b : { ...b, inline });
