// What the agentic office (`ao`) runs over beside the folder on disk: the store a working copy stands for, the
// side store, the converter, the author, and what each command reports.
import type { DocSidecarStore } from "@agentic-office/contracts";
import type { AoCiteAsk, AoCited } from "@agentic-office/contracts/ao";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import type { ConvertTransport } from "@agentic-office/service/engine";
import type { VersionId } from "@agentic-office/files";
import type { ToolActor } from "@agentic-office/ids";

/**
 * Every version id here is the store's. A commit names the person and the Run's agent session, which the link
 * holds.
 */
export interface AoStoreLink {
  /** The store's head: its version and its bytes. */
  head(): Promise<{ readonly version: VersionId; readonly bytes: Uint8Array }>;
  /**
   * A new version on `base`; staleBase: the store's head moved past `base`; refused: the store took nothing, for the
   * reason given in words ao prints (a read-only file, or the open file's editor answering busy).
   */
  commit(
    base: VersionId,
    bytes: Uint8Array,
  ): Promise<
    | { readonly committed: VersionId }
    | { readonly staleBase: VersionId }
    | { readonly refused: string }
  >;
}

/** One document's side store, which also drops what it holds for the versions no longer kept. */
export interface AoSideStore extends DocSidecarStore {
  keepOnly(versions: ReadonlySet<VersionId>): Promise<void>;
}

export type AoFormat = "docx" | "pptx" | "pdf" | "xlsx" | "other";

/** A command that answered, as the host measures it. */
export interface AoCommand {
  readonly verb: string;
  readonly format: AoFormat;
  readonly exit: 0 | 1 | 2;
  readonly ms: number;
}

/** The milliseconds a call has left: ao's limit. */
export interface AoLimit {
  left(): number;
}

export type AoEnv = Readonly<Record<string, string | undefined>>;

/** A program a person opens a file in, which draws the file as that person sees it there. */
export type AoProgram = {
  readonly name: string;
} & (
  | {
      /** The file as the PDF the program writes of it; a refusal's detail is what became of it there, in words ao prints. */
      readonly converter: OfficeConverter;
    }
  | {
      /** A PDF's pages, each drawn to its PNG file until `ms`: the numbers of those drawn, or why none can be. */
      readonly pages: (
        pdf: string,
        pages: readonly { readonly page: number; readonly png: string }[],
        longSidePx: number,
        ms: number,
      ) => Promise<readonly number[] | string>;
    }
);

export interface AoCitations {
  cite(asks: readonly AoCiteAsk[]): Promise<readonly AoCited[]>;
}

export interface AoHost {
  /** Learns what each absolute path stands for, before a command reads it: store() and sidecar() answer from it. */
  ready(paths: readonly string[]): Promise<void>;
  /**
   * A file `ao new` made at the absolute `path`: the host makes it the store's too when the path stands for a free name
   * in it. Null when it did, or when the file is ao's own; else the refusal ao answers, with nothing kept.
   */
  made(path: string, bytes: Uint8Array): Promise<string | null>;
  /** Why ao look draws nothing when converter() is null. */
  noConverter(): string;
  /** Who the agent's edits name. `asked`: the author the command gave, else ao's own. */
  actor(asked: string): ToolActor;
  /** The store file behind the working copy at `path`, an absolute path; null: the file on disk is its own head. */
  store(path: string): AoStoreLink | null;
  /** The side store of the document at `path`, an absolute path. */
  sidecar(path: string): AoSideStore;
  /** The converter a call reaches, or null when there is none. */
  converter(env: AoEnv, limit: AoLimit | null): ConvertTransport | null;
  /** The program a person at this machine opens the file at `path` in, or why none draws it; absent: nobody is at it. */
  program?(path: string, env: AoEnv): AoProgram | string;
  /**
   * The OOXML twin of the legacy or OpenDocument file at `path`, an absolute path, found or made beside it by the
   * store within the limit: its absolute path, or the refusal ao prints. Null where the file is not the store's.
   */
  twin(
    path: string,
    limit: AoLimit | null,
  ): Promise<
    { readonly path: string; readonly made: boolean } | { readonly refused: string } | null
  >;
  /** Who turns a save's citation markers into carriers; null: a marker stays the text it is (the command line). */
  citations(): AoCitations | null;
  /** Measures a command that answered; the command's answer waits for it. */
  done(command: AoCommand): Promise<void> | void;
  /** Where the agent's scripts and scratch files go, as the host allows; absent: a folder of ao's own, in the system's temporary one. */
  scratch?(path: string): string;
}
