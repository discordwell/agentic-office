// One call's session over a file's bytes: Word's session and the folder session over it, opened as a command's turn
// opens them (host/session.ts), on a door, a side store and a folder that live in memory and end with the call. Calls
// share nothing, so any number run at once in one process.
import { randomBytes } from "node:crypto";
import {
  NO_ATTACHMENTS,
  NO_CALCULATOR,
  NO_FONTS,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  type DocSession,
} from "@agentic-office/contracts";
import type { FolderFile, FolderStore } from "@agentic-office/contracts/folder";
import type { FileId } from "@agentic-office/files";
import { policyOf, SWITCHES } from "@agentic-office/host/session";
import { newId, type Clock, type Entropy, type ToolActor } from "@agentic-office/ids";
import { SideStore } from "@agentic-office/runtime/ao";
import { DEFAULT_LIMITS } from "@agentic-office/service/core";
import { folderFile, openFolderSession, type OpenedFolderSession } from "@agentic-office/service/folder";
import { openDocSession } from "@agentic-office/service/session";
import { regexRunner } from "@agentic-office/tools/regex";
import type { AnchorMap, TurnId } from "@agentic-office/types";
import { MemoryDoor } from "./door.ts";

/** What the folder session calls the file: a name of its format. */
const NAME = "file.docx";
const ENTROPY: Entropy = { bytes: (n) => new Uint8Array(randomBytes(n)) };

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
  const door = new MemoryDoor(file, NAME, bytes);
  const sidecar = new SideStore({ load: () => Promise.resolve(null), save: () => Promise.resolve() }, writing.now);
  const actor: ToolActor = { principal: "local", kind: "person", author: writing.author };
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
      attachments: NO_ATTACHMENTS,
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
    ...(writing.onlyAsked ? { onlyAsked: true as const } : {}),
  });
  return {
    file,
    doc,
    folder,
    store,
    bytes: () => door.now().bytes,
    anchors: async () => {
      const map = await sidecar.anchorMap(door.now().version);
      if (map === undefined) throw new Error("no anchors are kept of the file as it stands");
      return map as AnchorMap;
    },
  };
}
