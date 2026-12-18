// A document's folder, rendered from its draft through the session's public doors: every story through doc.read,
// whole and with grids, the draft's package from drafts() for what a projection does not say (each style's own marks
// and look, where each header serves), and its pages through doc.render for pages.md. The folder opens no second
// door into the session.
import type {
  DocPolicy,
  DocSession,
  ProjectedBlock,
  Projection,
  ProjectionHeader,
  ReadInput,
  ReadOutput,
  Refused,
  SlotKind,
  ViewContext,
} from "@agentic-office/contracts";
import type { FolderBase, FolderFile, FolderSwitches } from "@agentic-office/contracts/folder";
import type { AnchorId, CallId, FileId, StoryScope } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, viewOf } from "../../core/index.ts";
import { isBody } from "../docx/diff/index.ts";
import { folderSource, renderFolder, type Layout } from "../docx/render/index.ts";
import { folderFile } from "./file.ts";
import { drawnPages } from "./pages.ts";

export interface Rendered {
  readonly files: readonly FolderFile[];
  readonly base: FolderBase;
  readonly header: ProjectionHeader;
  /** pages.md's layout notes this turn made; empty where no pages are drawn. */
  readonly fresh: readonly string[];
}

/** doc.read's most blocks a window holds (session/reads.ts). */
const PAGE = 200;
/** A person who commits between two pages moves the draft: read the folder again, this many times at most. */
const READS = 3;

const notRead = (): never => {
  throw new Error(
    "renderFolder reads no policy: the projection carries what the session's policy decided",
  );
};
/** renderFolder reads a view's file, name, draft, mode and viewer; the session keeps its policy to itself. */
const POLICY_NOT_READ: DocPolicy = {
  modeOf: notRead,
  protectedParts: notRead,
  docArm: notRead,
  sheetView: notRead,
  sheetArm: notRead,
  deckView: notRead,
  deckArm: notRead,
  pdfView: notRead,
  pdfArm: notRead,
  get maxOpsPerTurn(): number {
    return notRead();
  },
};

const refused = (x: ReadOutput | Refused): x is Refused => "outcome" in x;

/** One story read whole: each window from the footer's next call, joined as one projection. */
async function story(
  doc: DocSession,
  file: FileId,
  scope: StoryScope,
  call: () => CallId,
): Promise<Projection> {
  const pages: Projection[] = [];
  let next: ReadInput = { scope, limit: PAGE, grid: true };
  for (;;) {
    const out = await doc.read({ ...next, doc: file, limit: PAGE, grid: true }, call());
    if (refused(out)) throw new Error(`the folder could not read ${file}: ${out.reason.code}`);
    pages.push(out.projection);
    if (out.projection.footer.complete) break;
    next = out.projection.footer.next;
  }
  const first = pages[0];
  const last = pages.at(-1);
  if (first === undefined || last === undefined) throw new Error("a read returned no window");
  const blocks: ProjectedBlock[] = pages.flatMap((p) => p.blocks);
  const footer = {
    complete: true as const,
    first: first.footer.first,
    last: last.footer.last,
    total: last.footer.total,
  };
  return { header: last.header, blocks, footer, grid: true };
}

/** The turn's body files, and the file each block of the folder's base is in. */
function layoutOf(base: FolderBase): Layout {
  const fileOf = new Map<AnchorId, string>();
  for (const [a, b] of base.blocks) if (isBody(b.at.file)) fileOf.set(a, b.at.file);
  return { paths: base.files.filter((f) => isBody(f.path)).map((f) => f.path), fileOf };
}

/**
 * The rendering in the turn's files: the body keeps its files, and a file the turn had that the draft no longer
 * gives, as notes.md once a person deletes the last note, stays empty. The fence lists the turn's files, so a file
 * that moved or vanished would leave the agent a stale copy, or an edit no save reads.
 */
function inTurnFiles(
  r: Omit<Rendered, "header" | "fresh">,
  turn: FolderBase,
): Omit<Rendered, "header" | "fresh"> {
  const gone = turn.files.filter((f) => !r.files.some((x) => x.path === f.path));
  if (gone.length === 0) return r;
  const files = [...r.files, ...gone.map((f) => folderFile(f.path, "", f.why))];
  return { files, base: { ...r.base, files } };
}

async function readOnce(
  doc: DocSession,
  file: FileId,
  sw: FolderSwitches,
  call: () => CallId,
  turn: FolderBase | null,
  laidOut: Layout | null,
): Promise<Rendered | null> {
  const body = await story(doc, file, "body", call);
  const draft = doc.drafts().find((d) => d.file === file);
  if (draft === undefined) throw new Error(`a read of ${file} opened no draft`);
  const opened = openPackage(draft.save(), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(`the draft of ${file} does not open: ${opened.refusal.detail}`);
  const stories: Projection[] = [];
  for (const s of viewOf(opened.doc).stories)
    stories.push(s.scope === "body" ? body : await story(doc, file, s.scope, call));
  if (stories.some((p) => p.header.draft !== draft.draft)) return null;
  const had = turn?.files.some((f) => f.path === "pages.md") ?? false;
  const pages = sw.pages === true ? await drawnPages(doc, file, call(), had) : null;
  if (pages !== null && pages.draft !== null && pages.draft !== draft.draft) return null;
  const header = stories[0]?.header ?? body.header;
  const view: ViewContext = {
    file: header.file,
    name: header.doc,
    draft: header.draft,
    mode: header.mode,
    viewer: doc.actor,
    policy: POLICY_NOT_READ,
    changedSinceBase: header.changedSinceBase,
  };
  const bare = stories.every((p) => !/^(hdr|ftr)\d+$/u.test(p.blocks[0]?.scope ?? "body"));
  const open = bare && sw.expressible.has("set_section") && (await partsOpen(doc, file, call()));
  const src = {
    ...folderSource(stories, opened.doc, sw.voice === "ao"),
    ...(pages === null ? {} : { pages: pages.text }),
    ...(open ? { partsOpen: true } : {}),
  };
  const fresh = pages?.fresh ?? [];
  if (turn === null) return { ...renderFolder(src, view, sw, laidOut ?? undefined), header, fresh };
  return { ...inTurnFiles(renderFolder(src, view, sw, layoutOf(turn)), turn), header, fresh };
}

/** The parts a policy may protect that a new header or footer would be: none of them is, by doc.outline. */
const CLOSED: ReadonlySet<string> = new Set([
  "header",
  "footer",
  "letterhead",
  "section_properties",
]);
async function partsOpen(doc: DocSession, file: FileId, call: CallId): Promise<boolean> {
  const out = await doc.outline({ doc: file }, call);
  return "protectedParts" in out && !out.protectedParts.some((p) => CLOSED.has(p));
}

/** The slots a line shows as ⟦control "…"⟧. */
const INLINE: ReadonlySet<SlotKind> = new Set([
  "rich_text",
  "plain_text",
  "combo_box",
  "drop_down",
  "date",
]);

/** Each block's content controls by tag, from doc.outline, which lists the names doc.fill takes. */
async function slotsOf(
  doc: DocSession,
  file: FileId,
  call: CallId,
): Promise<ReadonlyMap<AnchorId, readonly string[]>> {
  const out = await doc.outline({ doc: file }, call);
  const slots = "slots" in out ? out.slots : [];
  const by = new Map<AnchorId, string[]>();
  for (const s of slots)
    if (INLINE.has(s.kind)) by.set(s.anchor, [...(by.get(s.anchor) ?? []), s.name]);
  return by;
}

/**
 * The folder of the document's draft as it is now; a read opens the draft and follows a person's newer version.
 * `turn`: the folder's base, whose files a rendering later in the turn keeps; null at the turn's start, which keeps
 * `laidOut`'s files when given (an earlier turn's).
 */
export async function renderDraft(
  doc: DocSession,
  file: FileId,
  sw: FolderSwitches,
  call: () => CallId,
  turn: FolderBase | null,
  laidOut: Layout | null = null,
): Promise<Rendered> {
  for (let i = 0; i < READS; i++) {
    const r = await readOnce(doc, file, sw, call, turn, laidOut);
    if (r === null) continue;
    if (!sw.expressible.has("fill_slot")) return r;
    return { ...r, base: { ...r.base, slots: await slotsOf(doc, file, call()) } };
  }
  throw new Error(`the draft of ${file} kept moving while the folder read it`);
}
