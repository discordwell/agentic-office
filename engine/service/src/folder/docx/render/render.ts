// renderFolder: the Word folder of a draft for the person shape, and the base the save compares with. A pure
// function of its source and switches, so the same draft renders the same bytes.
import { remembering } from "@agentic-office/contracts/marks";
import { digest } from "@agentic-office/crypto/keyless";
import type { ProjectedBlock, ViewContext } from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderBaseBlock,
  FolderFile,
  FolderSwitches,
  LineAt,
} from "@agentic-office/contracts/folder";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId, Sha256 } from "@agentic-office/types";
import { HEADER_FOOTER_FILE, NOTES_FILE } from "../parse/file.ts";
import { joined, keptSteps, keptWith } from "../../../core/kept.ts";
import { numberedComments } from "./attach.ts";
import { bodyUnits, nestedTables, type Unit } from "./body.ts";
import { censusOf, markerDefaults, type Census } from "./census.ts";
import { facesOf, type AllFaces } from "./faces.ts";
import { manyOf, pendingOf } from "./holds.ts";
import { factsOf, rowContent, type LineContext } from "./lines.ts";
import { drawnParts, isHeaderFooter, noteCounts, renderHeaderFooter, renderNotes } from "./notes.ts";
import type { Properties } from "./properties.ts";
import { renderReadme } from "./readme.ts";
import type { FolderSource } from "./source.ts";
import type { Stretch } from "./stretch.ts";
import { FILE_LINES, splitOf, type BodyFile, type Layout } from "./split.ts";
import { renderStyles, unseenRows } from "./styles.ts";

/** Why the agent may not change each read-only file: README.md's reason, the hook's and the restore's. */
export const READ_ONLY_WHY: Readonly<Record<string, string>> = {
  "README.md": "README.md describes the folder; it is not part of the document.",
  "styles.md":
    "styles.md describes the styles in use; a style changes only through a save, its spacing on its line.",
  "notes.md": "Notes are read only in this session.",
  "header-footer.md": "Headers and footers are protected in this document.",
  "pages.md":
    "pages.md describes the pages as drawn after the last save; it changes when the document does.",
};
const why = (path: string): string => READ_ONLY_WHY[path] ?? path;
/** The draft's pages as drawn: its text comes from the session, which alone can draw. */
const PAGES_FILE = "pages.md";
const pagesFile = (src: FolderSource): FolderFile[] =>
  src.pages === undefined ? [] : [file(PAGES_FILE, src.pages, why(PAGES_FILE))];

/** notes.md, editable where a note's words may change (FolderSwitches.notes). */
const notesFile = (notes: { readonly text: string } | null, sw: FolderSwitches): FolderFile[] =>
  notes === null
    ? []
    : [file(NOTES_FILE, notes.text, sw.notes === "edit" ? null : why(NOTES_FILE))];

const filesOf = remembering(() => new Map<string, FolderFile>());

/** A file of the folder: the one a rendering before made, where it reads the same, with what was read of it. */
function file(path: string, text: string, why: string | null): FolderFile {
  const files = filesOf(text);
  const had = files.get(`${path}\n${why}`);
  if (had !== undefined) return had;
  const sha256 = digest("sha256", new TextEncoder().encode(text)).slice("sha256:".length) as Sha256;
  const made = { path, editable: why === null, why, text, sha256 };
  files.set(`${path}\n${why}`, made);
  return made;
}

/**
 * The notes' and the headers' blocks in the base, at their lines. A header's row keeps its cells' anchors as a body
 * row does, or the save reads every cell as merged away (not written).
 */
function placeOthers(
  blocks: Map<AnchorId, FolderBaseBlock>,
  all: readonly ProjectedBlock[],
  ctx: LineContext,
  at: (anchor: AnchorId) => LineAt | undefined,
): void {
  for (const b of all) {
    const where = at(b.anchor);
    if (where !== undefined && !blocks.has(b.anchor))
      blocks.set(b.anchor, { at: where, block: b, cells: b.kind === "row" ? rowContent(b, ctx).cells : null });
  }
}

/**
 * header-footer.md of a file no section of which draws a header or footer: empty and editable where a save can give
 * a section one (diff/made.ts), as the session's policy protects neither (FolderSource.partsOpen) and the body takes
 * edits; else none.
 */
function noParts(
  src: FolderSource,
  sw: FolderSwitches,
): {
  readonly text: string;
  readonly at: ReadonlyMap<AnchorId, LineAt>;
  readonly editable: true;
} | null {
  const open =
    sw.expressible.has("set_section") &&
    src.partsOpen === true &&
    src.blocks.some((b) => b.scope === "body" && "text" in b && b.editable.edit);
  return open ? { text: "", at: new Map(), editable: true } : null;
}

/** The file's properties styles.md shows: where a save can set them and the file has a part to keep one. */
function propertiesShown(src: FolderSource, sw: FolderSwitches): { properties?: Properties } {
  const p = src.properties;
  return sw.expressible.has("set_properties") && p !== undefined && Object.keys(p).length > 0
    ? { properties: p }
    : {};
}

/** The source as its lines, before they are cut into files. */
interface Drawn {
  readonly src: FolderSource;
  readonly ctx: LineContext;
  readonly units: readonly Unit[];
  readonly counts: ReturnType<typeof noteCounts>;
  readonly notes: ReturnType<typeof renderNotes> | null;
  readonly parts: ReturnType<typeof renderHeaderFooter> | ReturnType<typeof noParts>;
}
const ALONE: readonly Stretch[] = [];
/** By the source's blocks, which are made with it. */
const drawnBy = keptSteps<Drawn>();

function* drawn(source: FolderSource, sw: FolderSwitches, among: readonly Stretch[]): Steps<Drawn> {
  const src = voiced(source, sw);
  const faces = src.faces === undefined ? null : yield* facesOf(src.stretches, among);
  yield;
  const ctx = contextOf(src, faces, among);
  const units = yield* bodyUnits(src.stretches.flatMap((stretch, k) => (stretch.scope === "body" ? [{ stretch, faces: faces?.each[k] ?? [] }] : [])), ctx);
  yield;
  const beside = src.stretches.flatMap((s) => (s.scope === "body" ? [] : s.blocks));
  const counts = noteCounts(beside);
  const hasNotes = counts.footnotes + counts.endnotes > 0;
  const hasParts = drawnParts(beside, src.placement).length > 0;
  return {
    src,
    ctx,
    units,
    counts,
    notes: hasNotes ? renderNotes(beside, ctx) : null,
    parts: hasParts ? renderHeaderFooter(beside, src.placement, ctx, sw.everyLine === true) : noParts(src, sw),
  };
}

/** The body's files as text, and where each block stands in the folder's. */
interface PlacedAt {
  readonly blocks: ReadonlyMap<AnchorId, FolderBaseBlock>;
  /** The body's alone. */
  readonly at: ReadonlyMap<AnchorId, LineAt>;
  readonly texts: readonly { readonly path: string; readonly text: string }[];
}
/** styles.md, by where each block stands. */
const stylesBy = keptWith<{ readonly styles: string; readonly unseen: ReturnType<typeof unseenRows> }>();
/** By the body's lines, for the same cut of them into files. */
const placedBy = keptWith<PlacedAt>();

/** A file of the body as text, and where each block stands in it. */
interface PlacedFile {
  readonly blocks: ReadonlyMap<AnchorId, FolderBaseBlock>;
  readonly at: ReadonlyMap<AnchorId, LineAt>;
  readonly text: string;
}
const fileBy = keptWith<PlacedFile>();

function placedFile({ path, units }: BodyFile): PlacedFile {
  const blocks = new Map<AnchorId, FolderBaseBlock>();
  const at = new Map<AnchorId, LineAt>();
  let line = 1;
  for (const u of units) {
    for (const p of u.placed) {
      const where = { file: path, line: line + p.offset };
      blocks.set(p.anchor, { at: where, block: p.block, cells: p.cells });
      at.set(p.anchor, where);
    }
    line += u.lines.length;
  }
  return { blocks, at, text: units.flatMap((u) => u.lines.map((l) => `${l}\n`)).join("") };
}

function placed(body: readonly BodyFile[], src: FolderSource, ctx: LineContext, notes: Drawn["notes"], parts: Drawn["parts"]): PlacedAt {
  const files = body.map((f) => fileBy(f.units[0] ?? f, [f.path, ...f.units], () => placedFile(f)));
  const beside = new Map<AnchorId, FolderBaseBlock>();
  placeOthers(beside, src.stretches.flatMap((s) => (s.scope === "body" ? [] : s.blocks)), ctx, (a) => notes?.at.get(a) ?? parts?.at.get(a));
  return {
    blocks: joined([...files.map((f) => f.blocks), beside]),
    at: joined(files.map((f) => f.at)),
    texts: body.map((f, k) => ({ path: f.path, text: files[k]?.text ?? "" })),
  };
}

/**
 * The folder's files in the order README.md names them, and the base: every block with the line that shows it. A
 * rendering later in a turn passes the turn's `layout`, so the body keeps its files (split.ts splitOf). `among`: the
 * stretches of a longer document that these blocks stand in; what most of its lines have goes without saying on theirs.
 */
export function* renderFolder(
  source: FolderSource,
  view: ViewContext,
  sw: FolderSwitches,
  layout?: Layout,
  among: readonly Stretch[] = ALONE,
): Steps<{ readonly files: readonly FolderFile[]; readonly base: FolderBase }> {
  const { src, ctx, units, counts, notes, parts } = yield* drawnBy(source.blocks, [sw.voice, sw.expressible, sw.notes, sw.everyLine, source.partsOpen, among], () => drawn(source, sw, among));
  const faced = ctx.faces !== undefined;
  const hasNotes = notes !== null;
  const body = splitOf(units, { chars: sw.fileChars, lines: FILE_LINES }, layout);
  const { blocks, at, texts } = placedBy(units, body.flatMap((f) => [f.path, f.units.length]), () => placed(body, src, ctx, notes, parts));
  yield;
  const props = propertiesShown(src, sw);
  const readme = sw.readme === false ? null : renderReadme({
    view,
    body,
    blocks: src.blocks,
    notes: hasNotes ? counts : null,
    notesEdited: sw.notes === "edit",
    headersProtected: parts === null ? null : !parts.editable,
    headerLines: parts === null ? 0 : parts.text.split("\n").length - 1,
    expressible: sw.expressible,
    pages: src.pages !== undefined,
    closing: sw.closing,
    voice: sw.voice,
    ...(sw.guide === undefined ? {} : { guide: sw.guide }),
    trackedBy: sw.trackedBy,
    changes: [...pendingOf([...blocks.values()].map((b) => b.block)), ...src.end],
    counted: src.changes,
    cites: sw.cites === true,
    protection: src.protection ?? null,
    ...(src.forms === undefined ? {} : { forms: src.forms }),
    sections: src.sections !== undefined,
    copies: (src.copies?.length ?? 0) > 0,
    properties: props.properties !== undefined,
    ...(src.contents === undefined ? {} : { contents: src.contents }),
    otherFormatting: src.blocks.some(
      (b) =>
        "text" in b &&
        b.inCell === null &&
        factsOf(b, ctx.styleMarks.get(b.anchor) ?? [], faced).includes("other formatting"),
    ),
    faces: faced ? { shown: facesShown(src.blocks, ctx) } : undefined,
  });
  yield;
  const stylesFacts = {
    stretches: src.stretches,
    at,
    // A marker only cells use gives their style, as a row line reads it (lines.ts cellForm).
    defaults: new Map([...(ctx.cellDefaults ?? []), ...ctx.defaults]),
    looks: src.looks,
    ...(sw.voice === undefined ? {} : { voice: sw.voice }),
    ...(src.unused === undefined ? {} : { unused: src.unused }),
    ...(src.unseen === undefined ? {} : { unseen: src.unseen }),
    faced,
    ...props,
  };
  const { styles, unseen } = stylesBy(at, [src, sw.voice, sw.expressible], () => ({ styles: renderStyles(stylesFacts), unseen: unseenRows(stylesFacts) }));
  yield;
  const files = [
    ...(readme === null ? [] : [file("README.md", readme, why("README.md"))]),
    ...texts.map((f) => file(f.path, f.text, null)),
    ...notesFile(notes, sw),
    ...(parts === null
      ? []
      : [file(HEADER_FOOTER_FILE, parts.text, parts.editable ? null : why(HEADER_FOOTER_FILE))]),
    {
      ...file("styles.md", styles, why("styles.md")),
      ...(sw.expressible.has("set_paragraph") ? { writable: true as const } : {}),
    },
    ...pagesFile(src),
  ];
  const base = {
    doc: view.file,
    draft: view.draft,
    shape: sw.shape,
    files,
    blocks,
    ...(src.end.length === 0 ? {} : { end: src.end }),
    ownPages: src.ownPages,
    styleMarks: src.styleMarks,
    ...(src.rowKeeps === undefined ? {} : { rowKeeps: src.rowKeeps }),
    ...(src.pageCount === undefined ? {} : { pageCount: src.pageCount }),
    ...(src.bookmarks === undefined ? {} : { bookmarks: src.bookmarks }),
    ...(src.bookmarked === undefined ? {} : { bookmarked: src.bookmarked }),
    ...(src.held === undefined ? {} : { held: src.held }),
    ...(src.asItIs === undefined ? {} : { asItIs: src.asItIs }),
    ...(src.standsOn === undefined ? {} : { standsOn: src.standsOn }),
  };
  const pointing = src.pointing === undefined ? {} : { pointing: src.pointing };
  const spans = src.spans === undefined || src.spans.length === 0 ? {} : { spans: src.spans };
  const copies = src.copies === undefined || src.copies.length === 0 ? {} : { copies: src.copies };
  const equations = src.equations === undefined ? {} : { equations: src.equations };
  const indents = src.listIndents === undefined ? {} : { listIndents: src.listIndents };
  const listed = src.styleListed === undefined ? {} : { styleListed: src.styleListed };
  const gaps = src.gaps === undefined ? {} : { gaps: src.gaps };
  const rows = unseen.size === 0 ? {} : { unseenRows: unseen };
  return {
    files,
    base: {
      ...base,
      ...captionsOf(src),
      ...facesOfBase(ctx),
      ...pointing,
      ...spans,
      ...copies,
      ...equations,
      ...indents,
      ...listed,
      ...gaps,
      ...rows,
    },
  };
}

const anchorsBy = keptWith<ReadonlyMap<AnchorId, ProjectedBlock>>();

/** The lines' context: each style's marks, the marker defaults, the tables' looks, and the faces where shown. */
function contextOf(src: FolderSource, faces: AllFaces | null, among: readonly Stretch[]): LineContext {
  const [own, whole] = [src.stretches, among].map((some) => censusOf(some.map((s) => s.blocks))) as [Census, Census];
  const usual = (cells: boolean): Map<string, string> => new Map([...markerDefaults(own, cells), ...markerDefaults(whole, cells)]);
  const ctx = {
    styleMarks: src.styleMarks,
    defaults: usual(false),
    byAnchor: joined(src.stretches.map(({ blocks }) => anchorsBy(blocks, [], () => new Map(blocks.map((b) => [b.anchor, b]))))),
    tableLooks: src.tableLooks,
    ...(src.rowHeights === undefined ? {} : { rowHeights: src.rowHeights }),
    nested: new Set(src.stretches.flatMap((s) => (s.scope !== undefined && isHeaderFooter(s.scope) ? [...nestedTables(s.blocks)] : []))),
    ...(src.sections === undefined ? {} : { sections: src.sections }),
    end: src.end,
    many: src.changes.filter(manyOf),
  };
  return faces === null
    ? ctx
    : {
        ...ctx,
        faces: faces.all,
        paraLooks: src.paraLooks ?? new Map(),
        cellFills: src.cellFills ?? new Map(),
        cellDefaults: usual(true),
      };
}

const facesOfBase = (ctx: LineContext): Pick<FolderBase, "faces"> =>
  ctx.faces === undefined ? {} : { faces: ctx.faces };

/** True when a line shows its own face or a word shows one in a span. */
function facesShown(blocks: readonly ProjectedBlock[], ctx: LineContext): boolean {
  const owns = [...(ctx.faces?.values() ?? [])].some((f) => Object.keys(f.own).length > 0);
  return (
    owns ||
    blocks.some(
      (b) =>
        "text" in b &&
        b.inline.some((t) => (t.t === "text" || t.t === "tab") && t.look !== undefined),
    )
  );
}

/** The source as the voice shows it: ao numbers the comments in reading order (attach.ts). */
function voiced(source: FolderSource, sw: FolderSwitches): FolderSource {
  if (sw.voice !== "ao") return source;
  const stretches = numberedComments(source.stretches);
  return { ...source, stretches, blocks: stretches.flatMap((s) => s.blocks) };
}

/** The captions a save keeps with their tables, when the source has any. */
const captionsOf = (src: FolderSource): Pick<FolderBase, "captions"> =>
  src.captions === undefined || src.captions.length === 0 ? {} : { captions: src.captions };
