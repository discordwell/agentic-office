// One call's session over a file's bytes: Word's session and the folder session over it, opened as a command's turn
// opens them (host/session.ts), on a door, a side store and a folder that live in memory and end with the call. Calls
// share nothing, so any number run at once in one process.
import { randomBytes } from "node:crypto";
import {
  NO_CALCULATOR,
  NO_FONTS,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  type DocSession,
  type SessionAttachments,
} from "@agentic-office/contracts";
import type { FolderFile, FolderStore } from "@agentic-office/contracts/folder";
import { digest } from "@agentic-office/crypto/keyless";
import type { ContentHash, FileId, FileVersionDoor, VersionId } from "@agentic-office/files";
import { policyOf, SWITCHES } from "@agentic-office/host/session";
import { newId, type Clock, type Entropy, type ToolActor } from "@agentic-office/ids";
import { aoVersionOf, SideStore } from "@agentic-office/runtime/ao";
import { DEFAULT_LIMITS, unreadPart, type UnreadPart } from "@agentic-office/service/core";
import { folderFile, openFolderSession, type OpenedFolderSession } from "@agentic-office/service/folder";
import { openDocSession } from "@agentic-office/service/session";
import { regexRunner } from "@agentic-office/tools/regex";
import type { AnchorMap, TurnId } from "@agentic-office/types";

/** What the folder session calls the file: a name of its format. */
const NAME = "file.docx";
const ENTROPY: Entropy = { bytes: (n) => new Uint8Array(randomBytes(n)) };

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

  constructor(file: FileId, bytes: Uint8Array) {
    this.#file = file;
    this.#versions = [versionOf(bytes)];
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
  /** Keeps a file for the session's operations to name. */
  bring(bytes: Uint8Array): FileId;
  /** The file as it stands: the bytes given until a save has written others. */
  bytes(): Uint8Array;
  /** The anchors of the file as it stands. */
  anchors(): Promise<AnchorMap>;
}

/** How a file is opened that is only read. */
export const READING: Writing = { author: "", tracked: false, now: new Date(0), onlyAsked: true };

export async function openSession(bytes: Uint8Array, writing: Writing): Promise<Session> {
  const clock: Clock = { now: () => writing.now };
  const file = newId<"file">(clock, ENTROPY);
  const door = new MemoryDoor(file, bytes);
  const sidecar = new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, writing.now);
  const actor: ToolActor = { principal: "local", kind: "person", author: writing.author };
  const brought = new Brought();
  const doc = openDocSession(
    {
      door,
      sidecar,
      entropy: ENTROPY,
      clock,
      policy: policyOf(writing.tracked ? "tracked" : "direct", [], null, false, writing.author),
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
  const store = new MemoryFolder();
  // One file for the body, however long: nobody reads it as a file.
  const folder = await openFolderSession(doc, store, {
    ...SWITCHES,
    fileChars: Number.POSITIVE_INFINITY,
    everyLine: true,
    ...(writing.onlyAsked ? { onlyAsked: true as const } : {}),
  });
  return {
    file,
    doc,
    folder,
    store,
    bring: (bytes) => brought.add(bytes),
    bytes: () => door.now().bytes,
    anchors: async () => {
      const map = await sidecar.anchorMap(door.now().version);
      if (map === undefined) throw new Error("no anchors are kept of the file as it stands");
      return map as AnchorMap;
    },
  };
}
