// openFolderSession: a folder session composed over a DocSession's public doors. It renders every document of the
// session from its draft, writes each folder through the store and keeps the rendering as the base. It lays out Word
// files only: ao lays out workbooks, decks and PDFs with folders of its own.
import type {
  DocSession,
  OutlineOutput,
  PendingChange,
  ProjectionHeader,
  Refused,
  RowBlock,
} from "@agentic-office/contracts";
import type {
  EditSeen,
  FolderBaseBlock,
  FolderSession,
  FolderStore,
  FolderSwitches,
  SaveReport,
  SaveResult,
} from "@agentic-office/contracts/folder";
import type { AnchorId, CallId, CommentKey, FileId } from "@agentic-office/types";
import { listedUnder } from "../docx/render/attach.ts";
import type { Layout } from "../docx/render/index.ts";
import { renderSave, saveReport } from "../results/index.ts";
import { folderCheck } from "./check.ts";
import { FailedEdits } from "./ledger.ts";
import { renderDraft, type Rendered } from "./render.ts";
import { save } from "./save.ts";
import { syncAll } from "./sync.ts";
import { renderedAs } from "./turn.ts";
import type { DocFolder, SessionState } from "./types.ts";

/** A folder session, with the text of a save's result as the agent reads it. */
export interface OpenedFolderSession extends FolderSession {
  /** The text of the last save's result, under this budget. */
  text(result: SaveResult, budgetChars: number): string;
  /** The last save's report per document, before it is text: a host that words its own receipt reads these. */
  reports(): readonly SaveReport[];
  /** The pending changes the ↳ lines under a document's line list, in their order. */
  pendingUnder(anchor: AnchorId): readonly PendingChange[];
  /** A block of a document as its last save left it, where that put it too, and a row's cells' paragraphs; undefined where it is no more. */
  blockOf(anchor: AnchorId): FolderBaseBlock | undefined;
  /** The rows of a table as the document now has them, by the table's anchor when it was read. */
  rowsOf(table: AnchorId): readonly RowBlock[];
  /** The block that lists a comment, by its own key; undefined where the comment is no more. */
  listing(comment: CommentKey): AnchorId | undefined;
  /** The documents read anew, after a write through the document's session and not the folder's. */
  relaid(): Promise<void>;
}

const OTHER_FORMATS = /\.(xlsx|pptx|pdf)$/iu;

/** Each document's folder name: its file name without the extension, the extension in brackets on a clash. */
export function folderNames(names: readonly string[]): string[] {
  const stem = (n: string): string => n.replace(/\.[^.]+$/u, "");
  return names.map((n) => {
    const ext = /\.([^.]+)$/u.exec(n)?.[1] ?? "";
    const twins = names.filter((m) => stem(m) === stem(n)).length;
    return twins > 1 && ext !== "" ? `${stem(n)} (${ext})` : stem(n);
  });
}

/** The session's documents, as doc.outline lists them; with one, its outline names it. */
async function documents(doc: DocSession, call: CallId): Promise<{ file: FileId; name: string }[]> {
  const out: OutlineOutput | Refused = await doc.outline({}, call);
  if ("outcome" in out)
    throw new Error(`the folder could not list the documents: ${out.reason.code}`);
  if ("documents" in out) return out.documents.map((d) => ({ file: d.file, name: d.doc }));
  return [{ file: out.header.file, name: out.header.doc }];
}

function docFolder(
  file: FileId,
  name: string,
  folder: string,
  header: ProjectionHeader,
  kept: readonly AnchorId[],
): DocFolder {
  return {
    file,
    name,
    folder,
    base: { doc: file, draft: header.draft, shape: "person", files: [], blocks: new Map() },
    header,
    noted: header.changedSinceBase.length,
    displaced: [],
    displacedOps: [],
    start: new Map(),
    ops: new Map(),
    heldBy: new Map(),
    net: new Map(),
    inserted: [],
    moved: new Map(),
    tables: new Map(),
    threads: new Map(),
    commented: new Set(),
    styled: new Map(),
    kept: new Set(kept),
    keptNow: new Set(),
  };
}

/** An edit notice's file inside its document's folder: "Stormwater fee notice/body.md" is body.md there. */
function inFolder(st: SessionState, path: string): string {
  const d = st.docs.find((x) => path.startsWith(`${x.folder}/`));
  return d === undefined ? path : path.slice(d.folder.length + 1);
}

/**
 * `laidOut`: a document's body files from an earlier turn of the same session, kept by this turn's first rendering so
 * its base is the folder the agent edits and an undo renames no file it works in (after a save, see split.ts
 * splitOf); null lays the body out anew. `rendered`: the rendering of a document that a session on the same draft made.
 */
export async function openFolderSession(
  doc: DocSession,
  store: FolderStore,
  switches: FolderSwitches,
  laidOut: (file: FileId) => Layout | null = () => null,
  kept: (file: FileId) => readonly AnchorId[] = () => [],
  rendered: (file: FileId) => Rendered | null = () => null,
): Promise<OpenedFolderSession> {
  let n = 0;
  const st: SessionState = {
    doc,
    store,
    switches,
    docs: [],
    ledger: new FailedEdits(),
    stored: [],
    applied: new Set(),
    closed: false,
    saved: false,
    shown: [],
    unwritten: false,
    last: [],
    lastRefused: null,
    since: [],
    told: [],
    call: () => `folder:${doc.turn}:${++n}` as CallId,
  };
  // A sync from the hook may arrive while a save runs: the folder's steps run one at a time, as the kernel's calls do.
  let queue: Promise<unknown> = Promise.resolve();
  const serial = <T>(run: () => Promise<T>): Promise<T> => {
    const next = queue.then(run, run);
    queue = next.catch(() => undefined);
    return next;
  };
  const listed = await documents(doc, st.call());
  for (const d of listed) {
    if (OTHER_FORMATS.test(d.name))
      throw new Error(
        `${d.name}: this folder session lays out Word files; ao lays out this format`,
      );
  }
  const names = folderNames(listed.map((d) => d.name));
  for (const [i, d] of listed.entries()) {
    const r = rendered(d.file) ?? (await renderDraft(doc, d.file, switches, () => st.call(), null, laidOut(d.file)));
    const folder = docFolder(d.file, d.name, names[i] ?? d.name, r.header, kept(d.file));
    renderedAs(folder, r);
    await store.write(d.file, r.files);
    st.docs.push(folder);
  }
  return {
    save: (input, call) => serial(() => save(st, input, call)),
    sync: () => serial(() => syncAll(st)),
    editSeen: (e: EditSeen) => st.ledger.seen(e, inFolder(st, e.file)),
    turnCheck: () => serial(() => folderCheck(st)),
    // A save that was refused, or carried only a claim, changed nothing: like a read, its lost answer leaves nothing
    // for the core to resolve, and forwarding it would leave the kernel an UNKNOWN no later call can resolve.
    clientUnknown: (call, cause) =>
      serial(() => (st.applied.has(call) ? doc.clientUnknown(call, cause) : Promise.resolve())),
    reports: () => st.last.map(saveReport),
    pendingUnder: (anchor) =>
      st.docs.flatMap(({ base }) => {
        const block = base.blocks.get(anchor)?.block;
        return block === undefined ? [] : listedUnder(base)(block);
      }),
    blockOf: (anchor) => st.docs.map(({ base, moved }) => base.blocks.get(moved.get(anchor) ?? anchor)).find((b) => b !== undefined),
    rowsOf: (table) =>
      st.docs.flatMap(({ base, moved }) => [...base.blocks.values()].flatMap(({ block: b }) => (b.kind === "row" && b.table === (moved.get(table) ?? table) ? [b] : []))),
    relaid: () =>
      serial(async () => {
        for (const d of st.docs) renderedAs(d, await renderDraft(doc, d.file, switches, () => st.call(), d.base));
      }),
    listing: (comment) => {
      const lists = ({ block: b }: FolderBaseBlock): boolean => "comments" in b && b.comments?.some((c) => (c.own ?? c.key) === comment) === true;
      return st.docs.flatMap(({ base }) => [...base.blocks.values()]).find(lists)?.block.anchor;
    },
    text: (_result, budget) => {
      const [first = "", ...rest] = st.last
        .map((f) => renderSave(f, budget))
        .join("\n")
        .split("\n");
      return [first, ...st.told, ...rest].join("\n");
    },
  };
}
