// A PDF's folder on disk: README.md, fields.md, notes.md, page-order.md and pages/NN.md laid out from the projection,
// each written under a temporary name and renamed, the read-only ones with mode 0444, as a signed file's pages are.
// The layout is kept as the base in the state folder: the version it was laid out from, each field and note entry,
// and each file's text, so a save knows what the agent changed and an open after a person's change knows what to
// carry over.
import { join } from "node:path";
import type { PdfProjection } from "@agentic-office/contracts";
import type { GuideForm } from "@agentic-office/contracts/folder";
import { fileLine } from "@agentic-office/contracts/pdf-view";
import {
  fieldsFile,
  notesFile,
  pageOrderFile,
  pdfGuide,
  wordsEditable,
  type Brought,
  type FieldEntry,
  type LaidStamps,
  type NoteEntry,
  type PageEntry,
  type Ink,
} from "@agentic-office/service/ao/pdf";
import { NOTE_INKS, STAMP_PLACES } from "@agentic-office/types";
import { z } from "zod";
import { changedFiles, textIn, writeFiles } from "../laid.ts";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";

/** The files the agent may change, beside the pages' own. */
export const EDITABLE = ["fields.md", "notes.md", "page-order.md"] as const;

export interface PdfBase {
  readonly version: string;
  readonly fields: readonly FieldEntry[];
  readonly notes: readonly NoteEntry[];
  readonly stamps?: LaidStamps;
  /** page-order.md's lines; none for a folder laid out before it was. */
  readonly pages?: readonly PageEntry[];
  /** Each laid-out file's text, by path. */
  readonly files: Readonly<Record<string, string>>;
}

const FieldEntrySchema = z.strictObject({
  anchor: z.string(),
  fullName: z.string(),
  name: z.string(),
  tooltip: z.exactOptional(z.string()),
  page: z.number(),
  prefix: z.string(),
  value: z.string(),
  kind: z.enum(["text", "box", "one", "several", "fixed"]),
  expect: z.union([z.string(), z.boolean(), z.null()]),
  why: z.nullable(z.string()),
  place: z.exactOptional(z.strictObject({ note: z.nullable(z.string()), text: z.string() })),
});
const NoteEntrySchema = z.strictObject({
  anchor: z.string(),
  page: z.number(),
  prefix: z.string(),
  text: z.string(),
  mine: z.boolean(),
  ink: z.exactOptional(z.strictObject({ at: z.number(), ink: z.nullable(z.enum(NOTE_INKS)) })),
  author: z.exactOptional(z.string()),
  replyTo: z.exactOptional(z.string()),
});
const StampEntrySchema = z.strictObject({
  line: z.string(),
  pages: z.array(z.number()),
  at: z.enum(STAMP_PLACES),
  text: z.string(),
  numbered: z.boolean(),
  size: z.number(),
});
const BroughtSchema = z.strictObject({
  file: z.string(),
  page: z.number(),
  what: z.optional(z.string()),
});
const PageEntrySchema = z.strictObject({
  anchor: z.string(),
  page: z.number(),
  from: z.nullable(BroughtSchema),
  found: z.string(),
});
const BaseSchema = z.strictObject({
  schema: z.literal(1),
  version: z.string(),
  fields: z.array(FieldEntrySchema),
  notes: z.array(NoteEntrySchema),
  // A folder laid out before stamps were read has none.
  stamps: z.exactOptional(z.strictObject({ entries: z.array(StampEntrySchema), of: z.number() })),
  pages: z.exactOptional(z.array(PageEntrySchema)),
  files: z.record(z.string(), z.string()),
});

const basePath = (p: Paths): string => join(p.state, "pdf-base.json");

export function readBase(p: Paths): PdfBase | null {
  return readJson(basePath(p), BaseSchema);
}

/** The file of page `page` of `of`, in the folder. */
export const pageFile = (page: number, of: number): string =>
  `pages/${String(page).padStart(Math.max(2, String(of).length), "0")}.md`;

/**
 * One page's text blocks, one a line: a heading after `# `, the form's area as a pointer to fields.md, words a box
 * covers marked where they stand; after the head, each black box the page's own content draws.
 */
function pageText(
  name: string,
  page: PdfProjection["pages"][number],
  of: number,
  editable: boolean,
): string {
  // A page with no label of the file's is named by the number it prints, where its text has one; a sheet that prints
  // two pages side by side is named by each of theirs.
  const printed = [
    ...new Set(page.blocks.flatMap((b) => (b.kind === "page_number" ? [`"${b.text}"`] : []))),
  ];
  const named =
    page.label !== null
      ? ` (labelled ${page.label})`
      : printed.length === 0
        ? ""
        : `, printed ${printed.join(" and ")}`;
  const head = `# Page ${page.page} of ${of} of ${name}${named}${editable ? "" : ", read only"}`;
  const boxes = page.boxes.map(
    (b) => `{${b.anchor}} (a black box drawn in the page's content, not a note: ${b.words})`,
  );
  const blocks = page.blocks.map((b) =>
    b.kind === "form_area" ? `(the form's ${b.fields} fields here are in fields.md)` : fileLine(b),
  );
  const none =
    page.text === "scanned"
      ? ["(a scan: no text to read)"]
      : blocks.length === 0
        ? ["(no text)"]
        : [];
  return `${[head, ...boxes, ...blocks, ...none].join("\n")}\n`;
}

export interface Layout {
  readonly base: PdfBase;
  /** Path to text, and whether the agent may change it. */
  readonly files: ReadonlyMap<string, { readonly text: string; readonly editable: boolean }>;
}

/** What page-order.md says beyond the projection: each wordless page's ink, and where pages were brought from. */
export interface PageFacts {
  readonly ink: ReadonlyMap<number, Ink>;
  readonly from: readonly (Brought | null)[];
}

export function layoutOf(
  name: string,
  version: string,
  x: PdfProjection,
  facts: PageFacts,
  guide?: GuideForm,
): Layout {
  const fields = fieldsFile(name, x);
  const notes = notesFile(name, x, guide);
  const order = pageOrderFile(x, facts.ink, facts.from);
  const editable = wordsEditable(x);
  const files = new Map<string, { text: string; editable: boolean }>([
    ["README.md", { text: `${pdfGuide(x, guide)}\n`, editable: false }],
    ["fields.md", { text: fields.text, editable: true }],
    ["notes.md", { text: notes.text, editable: true }],
    ["page-order.md", { text: order.text, editable: true }],
    ...x.pages.map(
      (pg) =>
        [
          pageFile(pg.page, x.facts.pageCount),
          { text: pageText(name, pg, x.facts.pageCount, editable), editable },
        ] as const,
    ),
  ]);
  const texts = Object.fromEntries([...files].map(([path, f]) => [path, f.text]));
  const stamps = { entries: notes.stamps, of: x.facts.pageCount };
  const base = {
    version,
    fields: fields.entries,
    notes: notes.entries,
    stamps,
    pages: order.entries,
    files: texts,
  };
  return { base, files };
}

/**
 * The layout written: every file, but an editable one `keep` holds, which gets that text; a file no longer laid out
 * is removed, and one the last layout did not write, which is the agent's, stays. Then the base, the layout's own texts.
 */
export function writeLayout(
  p: Paths,
  layout: Layout,
  keep: ReadonlyMap<string, string> = new Map(),
): void {
  const was = readBase(p)?.files;
  writeFiles(p.folder, layout.files, keep, (path) => was !== undefined && !(path in was));
  writeJson(basePath(p), { schema: 1, ...layout.base });
}

export const isPage = (path: string): boolean => path.startsWith("pages/");

/** The files the agent changed, a page's of a signed file too, and those the layout did not write. */
export const unsavedOf = (p: Paths, base: PdfBase): string[] =>
  changedFiles(p.folder, base.files, (path) => isPage(path) || (EDITABLE as readonly string[]).includes(path));

/** The page files whose text is not the layout's: a save changes the words they change on their pages. */
export const editedPages = (p: Paths, base: PdfBase): string[] =>
  Object.keys(base.files).filter(
    (path) => isPage(path) && textIn(p.folder, path) !== base.files[path],
  );

/** An editable file as the agent left it; the base's text when it is gone. */
export const folderText = (p: Paths, base: PdfBase, path: string): string =>
  textIn(p.folder, path) ?? base.files[path] ?? "";

/** Where each page was brought from, as the base's page-order.md said; none for a folder laid out before it. */
export const broughtOf = (base: PdfBase): (Brought | null)[] =>
  (base.pages ?? []).map((e) => e.from);

/** The stamps the layout listed; none for a folder laid out before stamps were read. */
export const laidStamps = (base: PdfBase): LaidStamps => base.stamps ?? { entries: [], of: 0 };
