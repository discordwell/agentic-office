// A file and the versions a call's saves write of it, in memory: they end with the call.
import { digest } from "@agentic-office/crypto/keyless";
import type { ContentHash, FileId, FileVersionDoor, VersionId } from "@agentic-office/files";
import { aoVersionOf } from "@agentic-office/runtime/ao";
import { unreadPart, type UnreadPart } from "@agentic-office/service/core";
import type { OpenFile } from "./open.ts";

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
export class MemoryDoor implements FileVersionDoor {
  readonly #file: FileId;
  readonly #name: string;
  readonly #versions: Version[];

  /** `name`: what the session calls the file, a name of its format. */
  constructor({ id, open }: { readonly id: FileId; readonly open: Pick<OpenFile, "bytes" | "hash"> }, name: string) {
    this.#file = id;
    this.#name = name;
    this.#versions = [{ version: aoVersionOf(open.hash), bytes: open.bytes, hash: open.hash }];
  }

  now(): Version {
    return this.#versions.at(-1) as Version;
  }

  list(): ReturnType<FileVersionDoor["list"]> {
    return Promise.resolve([{ file: this.#file, name: this.#name, head: this.now().version }]);
  }

  head(): ReturnType<FileVersionDoor["head"]> {
    const via = this.#versions.length === 1 ? "seed" : "tool";
    return Promise.resolve({ version: this.now().version, via, actor: null });
  }

  read(_file: FileId, version?: VersionId): Promise<Version> {
    const v = version === undefined ? this.now() : this.#versions.find((x) => x.version === version);
    return v === undefined ? Promise.reject(new Error(`no version ${version}`)) : Promise.resolve(v);
  }

  /** The file is again what it was at `version`; a later one stays known, as what was kept of it names it. */
  putBack(version: VersionId): void {
    const was = this.#versions.find((v) => v.version === version);
    if (was === undefined) throw new Error(`no version ${version}`);
    this.#versions.push(was);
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
