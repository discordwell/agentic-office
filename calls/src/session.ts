// One call's session over a file's bytes: Word's session and the folder session over it, opened as a command's turn
// opens them (host/session.ts), on a door, a side store and a folder that live in memory and end with the call. It
// begins with the file's rendering as a folder, which every call on the same bytes shares and none changes.
import {
  NO_CALCULATOR,
  NO_FONTS,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  type DocSession,
  type DocPolicy,
  type OpenDocument,
  type SessionAttachments,
} from "@agentic-office/contracts";
import type { FolderFile, FolderStore, FolderSwitches } from "@agentic-office/contracts/folder";
import { inTurns, type Steps } from "@agentic-office/contracts/turns";
import type { FileId } from "@agentic-office/files";
import { policyOf, SWITCHES } from "@agentic-office/host/session";
import { newId, type Clock, type ToolActor } from "@agentic-office/ids";
import { SideStore } from "@agentic-office/runtime/ao";
import { anchorSteps, attributeValues, DEFAULT_LIMITS, packageParts, revisionsIn, showingOnly, viewOf, viewSteps, type MadeLike, type ViewBlock } from "@agentic-office/service/core";
import { folderFile, openFolderSession, renderAmong, renderDraft, type OpenedFolderSession, type Rendered } from "@agentic-office/service/folder";
import { openDocSession } from "@agentic-office/service/session";
import { regexRunner } from "@agentic-office/tools/regex";
import type { AnchorId, AnchorMap, CallId, TurnId } from "@agentic-office/types";
import { MemoryDoor } from "./door.ts";
import { ENTROPY, type WordFile } from "./file.ts";
import { layoutOf, type Layout } from "./layout.ts";

/** What the folder session calls the file: a name of its format. */
const NAME = "file.docx";

/** The files an edit brings, as a picture's, each by the name an operation has for it. */
class Brought implements SessionAttachments {
  readonly #files = new Map<FileId, Uint8Array>();

  add(bytes: Uint8Array): FileId {
    const file = newId<"file">({ now: () => new Date(0) }, ENTROPY);
    this.#files.set(file, bytes);
    return file;
  }

  list(): ReturnType<SessionAttachments["list"]> {
    return [...this.#files.keys()].map((file) => ({ name: file, file }));
  }

  find(name: string): ReturnType<SessionAttachments["find"]> {
    return this.list().find((x) => x.name === name) ?? { nearest: [] };
  }

  read(file: FileId): ReturnType<SessionAttachments["read"]> {
    const bytes = this.#files.get(file);
    return Promise.resolve(bytes === undefined ? null : { name: file, bytes });
  }
}

/** The folder's files as the session wrote them, each with the text `over` gives in its place. */
export class MemoryFolder implements FolderStore {
  #files: readonly FolderFile[] = [];
  over: ReadonlyMap<string, string> = new Map();

  files(): readonly FolderFile[] {
    return this.#files;
  }

  read(): Promise<readonly FolderFile[]> {
    return Promise.resolve(
      this.#files.map((f) => {
        const text = this.over.get(f.path);
        if (text === undefined) return f;
        return { ...folderFile(f.path, text, f.why), ...(f.writable === true ? { writable: true as const } : {}) };
      }),
    );
  }

  write(_doc: FileId, files: readonly FolderFile[]): Promise<void> {
    this.#files = files;
    return Promise.resolve();
  }
}

/** How a call writes: under whose name, tracked or not, and the date its tracked changes carry. */
export interface Writing {
  readonly author: string;
  readonly tracked: boolean;
  readonly now: Date;
  /** Nothing is written beside the edits but what they make untrue (FolderSwitches.onlyAsked). */
  readonly onlyAsked: boolean;
  /** The file it was made like: its lists and the look of its tables are the new ones'. */
  readonly like?: Pick<MadeLike, "lists" | "table">;
}

export interface Session {
  readonly file: FileId;
  readonly doc: DocSession;
  readonly folder: OpenedFolderSession;
  readonly store: MemoryFolder;
  /** The lines the edits moved, which a save goes by (FolderSwitches.went). */
  readonly went: Set<AnchorId>;
  /** Keeps a file for the session's operations to name. */
  bring(bytes: Uint8Array): FileId;
  /** The file as it stands: the bytes given until a save has written others. */
  bytes(): Uint8Array;
  /** The anchors of the file as it stands. */
  anchors(): Promise<AnchorMap>;
}

interface Turn {
  readonly doc: DocSession;
  readonly door: MemoryDoor;
  readonly sidecar: SideStore;
  readonly brought: Brought;
}

const policyFor = (writing: Omit<Writing, "onlyAsked"> & Partial<Writing>): DocPolicy => ({
  ...policyOf(writing.tracked ? "tracked" : "direct", writing.like?.lists ?? [], writing.like?.table ?? null, false, writing.author),
  ...(writing.onlyAsked === true ? { stylesAsDefined: true as const } : {}),
  // Of what the close says a call reads its outcome alone.
  unstated: true,
});
const actorOf = (author: string): ToolActor => ({ principal: "local", kind: "person", author });

/** Word's session over the file: the one turn of a call. */
function openTurn(file: WordFile, writing: Omit<Writing, "onlyAsked"> & Partial<Writing>): Turn {
  const clock: Clock = { now: () => writing.now };
  const door = new MemoryDoor(file, NAME);
  const sidecar = new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, writing.now);
  const brought = new Brought();
  const doc = openDocSession(
    {
      door,
      sidecar,
      entropy: ENTROPY,
      clock,
      policy: policyFor(writing),
      limits: DEFAULT_LIMITS,
      regex: regexRunner,
      calculator: NO_CALCULATOR,
      fonts: NO_FONTS,
      renderer: NO_RENDERER,
      attachments: brought,
      pdfium: NO_PDFIUM,
      pdfjs: NO_PDFJS,
    },
    newId<"session">(clock, ENTROPY),
    "turn-1" as TurnId,
    actorOf(writing.author),
  );
  return { doc, door, sidecar, brought };
}

async function anchorsOf({ door, sidecar }: Turn): Promise<AnchorMap> {
  const map = await sidecar.anchorMap(door.now().version);
  if (map === undefined) throw new Error("no anchors are kept of the file as it stands");
  return map as AnchorMap;
}

/** One file for the body, however long, and none that tells how to use them: nobody reads them as files. */
const LAID_OUT: FolderSwitches = { ...SWITCHES, fileChars: Number.POSITIVE_INFINITY, everyLine: true, sameForAll: true, readme: false };

/** The file as a folder, with its blocks' names. */
interface Start {
  readonly rendered: Rendered;
  readonly anchors: AnchorMap;
}

/** Whoever has a tracked change in the file, "" for one of nobody's: the folder says "your" of their own to each. */
const authorsOf = ({ open, doc }: WordFile): ReadonlySet<string> =>
  open.held("word authors", () => {
    const named = packageParts(doc).flatMap((p) => (p.xml === null ? [] : attributeValues(p.xml.text, "author")));
    const oneLine = named.map((x) => x.split(/[\n\r]+/u).join(" ").trim());
    return new Set([...oneLine, ...revisionsIn(viewOf(doc).wdoc).entries.map((e) => e.author ?? "")]);
  });

function startOf(file: WordFile, author: string): Promise<Start> {
  const own = authorsOf(file).has(author) ? ` of ${author}` : "";
  return file.open.held(`word folder${own}`, async () => {
    const turn = openTurn(file, { author, tracked: false, now: new Date(0) });
    const rendered = await renderDraft(turn.doc, file.id, LAID_OUT, () => "folder" as CallId, null);
    return { rendered, anchors: await anchorsOf(turn) };
  });
}

/** For whom the lines of a file were laid out last. */
const ASKED = new WeakMap<WordFile, string>();
/** What the lines of a file were laid out from. */
const LAID = new WeakMap<Layout, { readonly file: WordFile; readonly rendered: Rendered }>();

/** The file's lines, which are the same whoever asks. `author`: whose folder they are read from, where a session needs that. */
export function linesOf(file: WordFile, author = ""): Promise<Layout> {
  return file.open.held("word lines", async () => {
    ASKED.set(file, author);
    const { rendered, anchors } = await startOf(file, author);
    const layout = await inTurns(layoutOf(rendered.files, rendered.base, file.doc, anchors));
    LAID.set(layout, { file, rendered });
    return layout;
  });
}

/**
 * Lays out the lines that a read of `file` tells, where somebody has those of `was`, which it was made of: under the name
 * those were laid out for, as what was made for a name serves it again.
 */
export async function linesOnFrom(was: WordFile, file: WordFile): Promise<void> {
  const author = ASKED.get(was);
  if (author !== undefined) await linesOf(file, author);
}

/** The author of no name reads a file as nobody's own. */
const NOBODY: Writing = { author: "", tracked: false, now: new Date(0), onlyAsked: false };

/**
 * The lines of some blocks of `doc`, which is the file of `layout` with more lines standing, by the names they have among
 * all of its lines: those are not laid out.
 */
export function* linesAmong(layout: Layout, doc: OpenDocument, isShown: (b: ViewBlock) => boolean): Steps<Layout> {
  const laid = LAID.get(layout);
  if (laid === undefined) throw new Error("these lines are not a file's");
  const { file, rendered } = laid;
  yield* viewSteps(doc);
  const anchors = yield* anchorSteps(doc);
  yield;
  const some = showingOnly(doc, isShown);
  const { header } = rendered;
  const view = { file: file.id, name: header.doc, draft: header.draft, mode: header.mode, viewer: actorOf(NOBODY.author), policy: policyFor(NOBODY), changedSinceBase: [] };
  const { files, base } = yield* renderAmong({ doc: some, anchors }, view, LAID_OUT, rendered);
  return yield* layoutOf(files, base, some, anchors, doc);
}

export async function openSession(file: WordFile, writing: Writing): Promise<Session> {
  const start = await startOf(file, writing.author);
  const turn = openTurn(file, writing);
  await turn.sidecar.putAnchorMap(turn.door.now().version, start.anchors);
  const store = new MemoryFolder();
  const went = new Set<AnchorId>();
  const mode = writing.tracked ? ("tracked" as const) : ("direct" as const);
  const folder = await openFolderSession(
    turn.doc,
    store,
    { ...LAID_OUT, went, ...(writing.onlyAsked ? { onlyAsked: true as const } : {}) },
    undefined,
    undefined,
    () => ({ ...start.rendered, header: { ...start.rendered.header, mode, editAuthor: writing.author } }),
  );
  // The first read opens the draft, which every write is made on.
  await turn.doc.stories(file.id);
  return { file: file.id, doc: turn.doc, folder, store, went, bring: (bytes) => turn.brought.add(bytes), bytes: () => turn.door.now().bytes, anchors: () => anchorsOf(turn) };
}
