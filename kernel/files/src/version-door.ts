// The version door seam: where a host keeps a file's versions. host/src/door.ts keeps them on disk.
import type { Brand, Id, ToolActor, SessionId, TurnId } from "@agentic-office/ids";

export type FileId = Id<"file">;
export type VersionId = Brand<string, "VersionId">;
/** The sha256 of a version's bytes, in hex. */
export type ContentHash = Brand<string, "ContentHash">;

export interface WriteProvenance {
  readonly session: SessionId;
  readonly turn: TurnId;
  readonly ref: string;
}

export interface FileVersionDoor {
  list(): Promise<
    readonly { readonly file: FileId; readonly name: string; readonly head: VersionId }[]
  >;
  head(file: FileId): Promise<{
    readonly version: VersionId;
    readonly via: "seed" | "tool" | "person";
    readonly actor: ToolActor | null;
  }>;
  read(
    file: FileId,
    version?: VersionId,
  ): Promise<{
    readonly version: VersionId;
    readonly bytes: Uint8Array;
    readonly hash: ContentHash;
  }>;
  /** staleBase: the head the given base was behind. Nothing is written then. */
  commitWrite(input: {
    readonly file: FileId;
    readonly baseVersion: VersionId;
    readonly bytes: Uint8Array;
    readonly via: "tool" | "person";
    readonly actor: ToolActor;
    readonly provenance: WriteProvenance | null;
  }): Promise<{ readonly committed: VersionId } | { readonly staleBase: VersionId }>;
}
