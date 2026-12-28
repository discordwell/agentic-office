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
  type SessionAttachments,
} from "@agentic-office/contracts";
import type { FolderFile, FolderStore, FolderSwitches } from "@agentic-office/contracts/folder";
import { digest } from "@agentic-office/crypto/keyless";
import type { ContentHash, FileId, FileVersionDoor, VersionId } from "@agentic-office/files";
import { policyOf, SWITCHES } from "@agentic-office/host/session";
import { newId, type Clock, type ToolActor } from "@agentic-office/ids";
import { aoVersionOf, SideStore } from "@agentic-office/runtime/ao";
import { attributeValues, DEFAULT_LIMITS, packageParts, revisionsIn, unreadPart, viewOf, type UnreadPart } from "@agentic-office/service/core";
import { folderFile, openFolderSession, renderDraft, type OpenedFolderSession, type Rendered } from "@agentic-office/service/folder";
import { openDocSession } from "@agentic-office/service/session";
import { regexRunner } from "@agentic-office/tools/regex";
import type { AnchorId, AnchorMap, CallId, TurnId } from "@agentic-office/types";
import { ENTROPY, type WordFile } from "./file.ts";
import { layoutOf, type Layout } from "./layout.ts";

/** What the folder session calls the file: a name of its format. */
const NAME = "file.docx";

interface Version {
  readonly version: VersionId;
  readonly bytes: Uint8Array;
  readonly hash: ContentHash;
}

function versionOf(bytes: Uint8Array): Version {
  const hash = digest("sha256", bytes).slice("sha256:".length) as ContentHash;
  return { version: aoVersionOf(hash), bytes, hash };
}

/** A save whose file no program would open whole: a fault of ao's, and nothing is given back. */
export class PartNotRead extends Error {
  constructor({ part, detail }: UnreadPart) {
    super(`the change would leave ${part} so that no program opens it whole (${detail})`);
  }
}

/** The file given and the versions the call's saves write, the last of which is its head. */
class MemoryDoor implements FileVersionDoor {
  readonly #file: FileId;
  readonly #versions: Version[];

  constructor({ id, open }: WordFile) {
    this.#file = id;
    this.#versions = [{ version: aoVersionOf(open.hash), bytes: open.bytes, hash: open.hash }];
  }

  now(): Version {
    return this.#versions.at(-1) as Version;
  }

  list(): ReturnType<FileVersionDoor["list"]> {
    return Promise.resolve([{ file: this.#file, name: NAME, head: this.now().version }]);
  }

  head(): ReturnType<FileVersionDoor["head"]> {
    const via = this.#versions.length === 1 ? "seed" : "tool";
    return Promise.resolve({ version: this.now().version, via, actor: null });
  }

  read(_file: FileId, version?: VersionId): Promise<Version> {
    const v = version === undefined ? this.now() : this.#versions.find((x) => x.version === version);
    return v === undefined ? Promise.reject(new Error(`no version ${version}`)) : Promise.resolve(v);
  }

  commitWrite(input: Parameters<FileVersionDoor["commitWrite"]>[0]): ReturnType<FileVersionDoor["commitWrite"]> {
    const head = this.now();
    if (head.version !== input.baseVersion) return Promise.resolve({ staleBase: head.version });
    const unread = unreadPart(head.bytes, input.bytes);
    if (unread !== null) return Promise.reject(new PartNotRead(unread));
    const next = versionOf(input.bytes);
    this.#versions.push(next);
    return Promise.resolve({ committed: next.version });
  }
}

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

/** Word's session over the file: the one turn of a call. */
function openTurn(file: WordFile, writing: Omit<Writing, "onlyAsked"> & Partial<Writing>): Turn {
  const clock: Clock = { now: () => writing.now };
  const door = new MemoryDoor(file);
  const sidecar = new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, writing.now);
  const actor: ToolActor = { principal: "local", kind: "person", author: writing.author };
  const brought = new Brought();
  const doc = openDocSession(
    {
      door,
      sidecar,
      entropy: ENTROPY,
      clock,
      policy: { ...policyOf(writing.tracked ? "tracked" : "direct", [], null, false, writing.author), ...(writing.onlyAsked === true ? { stylesAsDefined: true as const } : {}) },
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
    actor,
  );
  return { doc, door, sidecar, brought };
}

async function anchorsOf({ door, sidecar }: Turn): Promise<AnchorMap> {
  const map = await sidecar.anchorMap(door.now().version);
  if (map === undefined) throw new Error("no anchors are kept of the file as it stands");
  return map as AnchorMap;
}

/** One file for the body, however long: nobody reads it as a file. */
const LAID_OUT: FolderSwitches = { ...SWITCHES, fileChars: Number.POSITIVE_INFINITY, everyLine: true };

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

/** The file's lines, which are the same whoever asks. */
export function linesOf(file: WordFile, author = ""): Promise<Layout> {
  return file.open.held("word lines", async () => {
    const { rendered, anchors } = await startOf(file, author);
    return layoutOf(rendered.files, rendered.base, file.doc, anchors);
  });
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
  return { file: file.id, doc: turn.doc, folder, store, went, bring: (bytes) => turn.brought.add(bytes), bytes: () => turn.door.now().bytes, anchors: () => anchorsOf(turn) };
}
