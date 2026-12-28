// A document's folder, rendered from its draft through the session's public doors: every story through doc.stories,
// whole and with grids, the draft's package from drafts() for what a projection does not say (each style's own marks
// and look, where each header serves), and its pages through doc.render for pages.md. The folder opens no second
// door into the session.
import type {
  DocPolicy,
  DocSession,
  DocState,
  ProjectionHeader,
  ViewContext,
} from "@agentic-office/contracts";
import type { FolderBase, FolderFile, FolderSwitches } from "@agentic-office/contracts/folder";
import { giveWay, inTurns, type Steps } from "@agentic-office/contracts/turns";
import type { AnchorId, CallId, FileId } from "@agentic-office/types";
import { DEFAULT_LIMITS, openSteps } from "../../core/index.ts";
import { isBody } from "../docx/diff/index.ts";
import { keptSteps } from "../../core/kept.ts";
import { folderSource, renderFolder, storiesOf, type FolderSource, type Layout, type Stretch } from "../docx/render/index.ts";
import { folderFile } from "./file.ts";
import { drawnPages } from "./pages.ts";

export interface Rendered {
  readonly files: readonly FolderFile[];
  readonly base: FolderBase;
  readonly header: ProjectionHeader;
  /** pages.md's layout notes this turn made; empty where no pages are drawn. */
  readonly fresh: readonly string[];
  /** What its lines were read of. */
  readonly stretches: readonly Stretch[];
}

/** A person who commits between two reads moves the draft: read the folder again, this many times at most. */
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

/** The turn's body files, and the file each block of the folder's base is in. */
const layoutOf = (base: FolderBase): Layout => ({
  paths: base.files.filter((f) => isBody(f.path)).map((f) => f.path),
  fileOf: { get: (a) => base.blocks.get(a)?.at.file },
});

/**
 * The rendering in the turn's files: the body keeps its files, and a file the turn had that the draft no longer
 * gives, as notes.md once a person deletes the last note, stays empty. The fence lists the turn's files, so a file
 * that moved or vanished would leave the agent a stale copy, or an edit no save reads.
 */
function inTurnFiles(
  r: Pick<Rendered, "files" | "base">,
  turn: FolderBase,
): Pick<Rendered, "files" | "base"> {
  const gone = turn.files.filter((f) => !r.files.some((x) => x.path === f.path));
  if (gone.length === 0) return r;
  const files = [...r.files, ...gone.map((f) => folderFile(f.path, "", f.why))];
  return { files, base: { ...r.base, files } };
}

/** By the draft's package, for the author who reads it: a second session on the same blocks lays out the same source. */
const sourceBy = keptSteps<FolderSource>();

async function readOnce(
  doc: DocSession,
  file: FileId,
  sw: FolderSwitches,
  call: () => CallId,
  turn: FolderBase | null,
  laidOut: Layout | null,
): Promise<Rendered | null> {
  const stories = await doc.stories(file);
  const draft = doc.drafts().find((d) => d.file === file);
  if (draft === undefined) throw new Error(`a read of ${file} opened no draft`);
  await giveWay();
  const opened = await inTurns(openSteps(draft.save(), DEFAULT_LIMITS));
  if (!opened.ok) throw new Error(`the draft of ${file} does not open: ${opened.refusal.detail}`);
  if (stories.some((p) => p.header.draft !== draft.draft)) return null;
  const had = turn?.files.some((f) => f.path === "pages.md") ?? false;
  const pages = sw.pages === true ? await drawnPages(doc, file, call(), had) : null;
  if (pages !== null && pages.draft !== null && pages.draft !== draft.draft) return null;
  const header = stories[0]?.header;
  if (header === undefined) throw new Error(`the draft of ${file} has no story`);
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
  const open = bare && sw.expressible.has("set_section") && partsOpen(doc, file);
  const faced = sw.voice === "ao";
  const reader = sw.sameForAll === true ? null : header.editAuthor;
  const src = {
    ...(await inTurns(sourceBy(opened.doc, [faced, header.editAuthor, reader, ...stories.map((p) => p.blocks)], () => folderSource(stories, opened.doc, faced, reader)))),
    header,
    ...(pages === null ? {} : { pages: pages.text }),
    ...(open ? { partsOpen: true } : {}),
  };
  const fresh = pages?.fresh ?? [];
  const made = await inTurns(renderFolder(src, view, sw, turn === null ? (laidOut ?? undefined) : layoutOf(turn)));
  return { ...(turn === null ? made : inTurnFiles(made, turn)), header, fresh, stretches: src.stretches };
}

/** The lines of a few blocks of a document, as they read among those of `whole`, which stand beside them there. */
export function* renderAmong(state: DocState, view: ViewContext, sw: FolderSwitches, whole: Rendered): Steps<Pick<Rendered, "files" | "base">> {
  const stories = storiesOf(state, view);
  const src = yield* folderSource(stories, state.doc, sw.voice === "ao", sw.sameForAll === true ? null : view.viewer.author);
  return yield* renderFolder(src, view, sw, undefined, whole.stretches);
}

/** The parts a policy may protect that a new header or footer would be: none of them is. */
const CLOSED: ReadonlySet<string> = new Set([
  "header",
  "footer",
  "letterhead",
  "section_properties",
]);
const partsOpen = (doc: DocSession, file: FileId): boolean => !doc.protectedParts(file).some((p) => CLOSED.has(p));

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
    if (r !== null) return r;
  }
  throw new Error(`the draft of ${file} kept moving while the folder read it`);
}
