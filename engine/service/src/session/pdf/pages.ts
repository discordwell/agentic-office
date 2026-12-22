// pdf.pages under the turn kernel: the whole list of the file's pages after the write, each the file's own page, an
// attached file's or a blank one (blank-pages.ts), written whole by core/pdf/pages, read again cold and held to the list: that many pages in that
// order, each with its source's crop box and its turn. An attached Word file, workbook, deck or picture is drawn as PDF pages
// first (service/print, through the host's converter), once for each set of print settings, so the page writer
// joins PDFs only. A page list is its turn's only write: a turn's update is rebuilt from the turn's base, which a
// file written whole no longer extends.
import type { OfficeConverter } from "@agentic-office/contracts/render";
import type {
  ApplyContext,
  FormatApply,
  Parsed,
  PdfEffect,
  PdfEngine,
  PdfPagesInput,
  RefusalReason,
  SessionAttachments,
} from "@agentic-office/contracts";
import type {
  AskedPage,
  CallId,
  DraftRev,
  FileId,
  HandoutPaper,
  ListedPage,
  OpId,
  PageTurn,
} from "@agentic-office/types";
import { forbiddenFor } from "../../core/pdf/fill/plan.ts";
import { fitsKept } from "../../core/pdf/notes/index.ts";
import { openObjects } from "../../core/pdf/objects/index.ts";
import { writePages, type PagesRefusal, type PagesSource } from "../../core/pdf/pages/index.ts";
import { formOwnOf, pageTree, type PageNode, type PdfModel } from "../../core/pdf/read/index.ts";
import { drawPicture, drawSource, paperOfPages, printKind, printWords } from "../../print/index.ts";
import { blanksMade, type NodeOf } from "./blank-pages.ts";
import type { Paged, PdfCall, PdfDraft, PdfView, WriteFacts } from "./types.ts";

type Applied = FormatApply<PdfDraft, "pdf">;

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** Refused before any byte is written: the call holds the whole list or nothing. */
const refused = (reason: RefusalReason, index: number | null = null): Applied => ({
  ok: false,
  reason,
  index,
});

/** The reason another write of the turn gives, and a page list after one: each goes in a turn of its own. */
export const ONLY_WRITE: RefusalReason = issue(
  "pages",
  "a page list writes the file whole, so it is the only write of its turn",
  "pdf.pages in a turn with no other write, sent after the turn that writes the rest has ended",
);

/** pdf.pages's wire input as one pages op: each own page by its key, each attached file by its id. */
export function parsePages(
  raw: Readonly<Record<string, unknown>>,
  view: PdfView,
  attached: SessionAttachments,
): Parsed<PdfCall, "pdf"> {
  const input = raw as unknown as PdfPagesInput;
  const pages = view.state.model.pages;
  const listed: AskedPage[] = [];
  const seen = new Map<number, number>();
  for (const [i, item] of input.pages.entries()) {
    if ("blank" in item) {
      listed.push({ blank: item.blank });
      continue;
    }
    const turn: PageTurn = item.turn ?? 0;
    if (item.file === undefined) {
      const key = pages[item.page - 1]?.key;
      if (key === undefined)
        return {
          ok: false,
          reason: {
            code: "page_not_found",
            given: String(item.page),
            pages: pages.length,
            didYouMean: null,
          },
        };
      const first = seen.get(item.page);
      if (first !== undefined)
        return {
          ok: false,
          reason: issue(
            `pages[${i}]`,
            `page ${item.page} is listed at pages[${first}] too`,
            "each page of the file once",
          ),
        };
      seen.set(item.page, i);
      listed.push({ own: key, turn });
      continue;
    }
    const found = attached.find(item.file);
    if (!("file" in found))
      return {
        ok: false,
        reason: { code: "document_not_found", doc: item.file, candidates: found.nearest },
      };
    const kind = printKind(item.file);
    if ((item.drawn?.kind ?? null) !== kind)
      return {
        ok: false,
        reason: issue(
          `pages[${i}].drawn`,
          kind === null
            ? `${item.file} is a PDF, whose pages come as they are`
            : `${item.file} is drawn as pages with a ${kind}'s print settings`,
          kind === null ? "no drawn" : `drawn: { kind: "${kind}", ... }`,
        ),
      };
    listed.push({ file: found.file, page: item.page, turn, ...(item.drawn === undefined ? {} : { drawn: item.drawn }) });
  }
  const base = input.base as DraftRev;
  const note = input.note === undefined ? {} : { note: input.note };
  return {
    ok: true,
    batch: {
      tool: "pdf.pages",
      batch: { base, ops: [{ op: "pages", pages: listed }], ...note },
      revert: null,
      input: raw,
    },
    notes: [],
  };
}

/** The session's other files, and what draws a Word file, workbook or deck as pages; null where none is. */
export interface PageSources {
  readonly files: SessionAttachments;
  readonly converter: OfficeConverter | null;
  /** What reads the words of a drawing. */
  readonly engine: PdfEngine;
}

/** The list the page writer takes: each drawn file's pages named by the file and its print settings. */
interface Joined {
  readonly attached: ReadonlyMap<FileId, PagesSource>;
  readonly pages: readonly ListedPage[];
}

type FilePage = Extract<ListedPage, { readonly file: FileId }>;

/** A drawn file's id in the page writer's list: one for each set of print settings it is drawn with. */
const drawnId = (l: FilePage): FileId =>
  l.drawn === undefined ? l.file : (`${l.file}${printWords(l.drawn)}` as FileId);

/** A file's bytes as a PDF: a PDF as it is, any other drawn; or why it cannot give its pages. */
async function pdfOf(
  name: string,
  bytes: Uint8Array,
  l: FilePage,
  i: number,
  { converter, engine }: PageSources,
  paper: HandoutPaper | null,
): Promise<Uint8Array | RefusalReason> {
  if (l.drawn === undefined) return bytes;
  if (l.drawn.kind === "picture") {
    const p = drawPicture(bytes, l.drawn, paper);
    return p.ok ? p.drawn.pdf : issue(`pages[${i}].file`, `${name} ${p.why}`, "a JPEG, PNG or TIFF picture");
  }
  if (converter === null)
    return issue(`pages[${i}].drawn`, `nothing here draws ${name} as pages`, "a PDF of it, given as a file");
  const drawn = await drawSource({ name, bytes }, l.drawn, converter, DRAW_MS, engine);
  return drawn.ok
    ? drawn.drawn.pdf
    : issue(`pages[${i}].file`, `${name} was not drawn as pages: ${drawn.detail}`, "a file LibreOffice draws");
}

/** Within the socket's 25 s (kernel/tools TIMEOUTS), as doc.render's conversion of a draft. */
const DRAW_MS = 20_000;

/**
 * Each attached file the list names, read, drawn when asked and opened, or why it cannot give its pages; `paper` is
 * that of the file itself, `own`, which a picture that is no page's scan takes.
 */
async function attachedOf(
  listed: readonly AskedPage[],
  sources: PageSources,
  own: PdfModel,
  paper: HandoutPaper | null,
): Promise<Joined | Applied> {
  const out = new Map<FileId, PagesSource>();
  for (const [i, l] of listed.entries()) {
    if (!("file" in l) || out.has(drawnId(l))) continue;
    const read = await sources.files.read(l.file);
    if (read === null)
      return refused({ code: "document_not_found", doc: l.file, candidates: [] }, i);
    const { name } = read;
    const pdf = await pdfOf(name, read.bytes, l, i, sources, paper);
    if (!(pdf instanceof Uint8Array)) return refused(pdf, i);
    const opened = await openObjects(pdf);
    if (!opened.ok || opened.doc.encryption !== null)
      return refused(
        !opened.ok && opened.refusal.reason !== "encrypted"
          ? issue(`pages[${i}].file`, `${name} does not read as a PDF`, "a PDF file")
          : { code: "unsupported_in_v1", capability: "encrypted_pdf", anchor: null },
        i,
      );
    out.set(drawnId(l), { name, doc: opened.doc, form: await formOwnOf(opened.doc, null) });
  }
  const pages = listed.map((l) => ("file" in l ? { file: drawnId(l), page: l.page, turn: l.turn } : l));
  return { pages: await blanksMade(pages, out, nodesOf(own, out)), attached: out };
}

/** The page a listed one is taken from. */
function nodesOf(own: PdfModel, attached: ReadonlyMap<FileId, PagesSource>): NodeOf {
  const trees = new Map<FileId, PageNode[]>([...attached].map(([id, s]) => [id, pageTree(s.doc)]));
  return (l) => ("own" in l ? own.pages.find((p) => p.key === l.own) : trees.get(l.file)?.[l.page - 1]);
}

function whyRefused(r: PagesRefusal): RefusalReason {
  switch (r.why) {
    case "empty":
      return issue("pages", "the list is empty", "one page at least");
    case "no_file":
      return { code: "document_not_found", doc: r.file, candidates: [] };
    case "no_page":
      return {
        code: "page_not_found",
        given: r.file === null ? r.page : `${r.page} of ${r.file}`,
        pages: r.count,
        didYouMean: null,
      };
    case "twice":
      return issue(`pages[${r.at}]`, `the page is listed at pages[${r.first}] too`, "each page once");
  }
}

/** Each listed page as the cold read must find it: its source's crop box, and its turn on top of the one it has. */
function expected(listed: readonly ListedPage[], nodeOf: NodeOf): Paged["pages"] {
  return listed.map((l) => {
    const node = nodeOf(l);
    const rotate = (((node?.rotate ?? 0) + l.turn) % 360) as PageTurn;
    return { crop: node?.boxes.crop ?? [0, 0, 0, 0], rotate };
  });
}

/** A page list's receipt facts: no field, note or stamp of a fill, the file written whole. */
function factsOf(op: OpId, count: number, paged: Paged): WriteFacts {
  return {
    asked: [{ op, kind: "pages", target: `${count} ${count === 1 ? "page" : "pages"}` }],
    fill: {
      fields: [],
      computed: [],
      notComputed: [],
      secondLayer: { state: "none", fields: 0 },
      written: null,
      signatures: [],
      drawnIn: [],
      cut: [],
      resized: [],
      wrapped: [],
      widened: [],
      restored: [],
      belowPrinted: [],
      underPrint: [],
      overRules: [],
      withdrawn: null,
      replaced: [],
      folded: false,
      write: "compacted",
      surfaces: [],
    },
    notes: [],
    sentNotes: [],
    noted: [],
    moved: [],
    stamped: [],
    answered: [],
    pages: paged.facts,
  };
}

export async function applyPages(
  view: PdfView,
  call: PdfCall,
  ctx: ApplyContext,
  callId: CallId,
  sources: PageSources,
): Promise<Applied> {
  const op = call.batch.ops[0];
  if (op?.op !== "pages" || call.batch.ops.length !== 1) return refused(ONLY_WRITE);
  const s = view.state;
  if (s.live.length > 0 || s.notes.length > 0 || s.paged !== null) return refused(ONLY_WRITE);
  if (!s.model.writable.ok) return refused({ code: "file_read_only", why: s.model.writable.why });
  const forbidden = forbiddenFor(s.model, "pages");
  if (forbidden !== null) return refused(forbidden);
  const joined = await attachedOf(op.pages, sources, s.model, paperOfPages(s.doc));
  if (!("attached" in joined)) return joined;
  const { attached, pages } = joined;
  const r = writePages({ own: { name: view.name, doc: s.doc, form: s.model.formOwn }, attached, pages });
  if (!r.ok) return refused(whyRefused(r.refusal), "at" in r.refusal ? r.refusal.at : null);
  const reopened = await openObjects(r.bytes);
  if (!reopened.ok && reopened.refusal.reason === "too_large")
    return refused(
      issue(
        "pages",
        `the file with these pages would be too large: ${reopened.refusal.detail}`,
        "fewer pages brought in; `ao new \"<new>.pdf\" --from` joins whole files past that",
      ),
    );
  if (!reopened.ok)
    return refused({
      code: "core_fault",
      guard: "post_write_check",
      id: `the written bytes do not read: ${reopened.refusal.reason}`,
    });
  const doc = await fitsKept(reopened.doc, r.form);
  const written = pageTree(doc);
  const paged: Paged = { facts: r.facts, pages: expected(pages, nodesOf(s.model, attached)) };
  const effect: PdfEffect = {
    format: "pdf",
    prefixBytes: 0,
    objects: [],
    fields: [],
    nodes: [],
    notes: [],
    pageOrder: written.map((p) => p.key),
    rotations: written.map((p, i) => ({ page: p.key, rotate: paged.pages[i]?.rotate ?? 0 })),
  };
  const next: PdfDraft = {
    ...s,
    doc,
    origin: null,
    live: [],
    notes: [],
    effect: null,
    facts: factsOf(ctx.firstOp, written.length, paged),
    folded: null,
    paged,
  };
  const entry = {
    op: ctx.firstOp,
    call: callId,
    source: { pdf: op, base: call.batch.base },
    state: "live" as const,
  };
  return { ok: true, next, effect, notes: [], entries: [entry] };
}

/** Whether the cold read of a page list's file holds its pages in order, each with its crop box and its turn. */
export function pagesFault(paged: Paged, model: PdfModel, effect: PdfEffect): string | null {
  if (model.pages.length !== paged.pages.length)
    return `pages: the list has ${paged.pages.length}, the file read back has ${model.pages.length}`;
  for (const [i, page] of model.pages.entries()) {
    const want = paged.pages[i];
    if (want === undefined) continue;
    if (page.key !== effect.pageOrder[i])
      return `pages: page ${i + 1} reads back as ${page.key}, written as ${effect.pageOrder[i]}`;
    if (page.rotate !== want.rotate)
      return `pages: page ${i + 1} turns ${page.rotate}, the list asks ${want.rotate}`;
    if (page.boxes.crop.some((v, k) => Math.abs(v - (want.crop[k] ?? 0)) > 0.01))
      return `pages: page ${i + 1}'s crop box reads back as [${page.boxes.crop.join(" ")}], its source's is [${want.crop.join(" ")}]`;
  }
  return null;
}
