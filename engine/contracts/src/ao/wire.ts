// A line is at most 1 MiB, so bytes go in chunks of CHUNK_BYTES. Each op's input and answer is parsed where it
// arrives.
import type { AnchorId, DocOp } from "@agentic-office/types";
import type { FileId, VersionId } from "@agentic-office/files";
import type { ToolActor } from "@agentic-office/ids";
import { ToolActorSchema, type Schema } from "@agentic-office/tools";
import { z } from "zod";
import { DocOpSchema } from "../ops.ts";
import { AnchorIdSchema, FileIdSchema, opt, VersionIdSchema } from "../schemas.ts";

export const AO_OPS: {
  readonly hello: "documents.ao.hello";
  readonly read: "documents.ao.read";
  readonly put: "documents.ao.put";
  readonly commit: "documents.ao.commit";
  readonly create: "documents.ao.create";
  readonly side: "documents.ao.side";
  readonly cite: "documents.ao.cite";
  readonly done: "documents.ao.done";
  readonly convert: "documents.ao.convert";
  readonly converted: "documents.ao.converted";
  readonly twin: "documents.ao.twin";
} = {
  hello: "documents.ao.hello",
  read: "documents.ao.read",
  put: "documents.ao.put",
  commit: "documents.ao.commit",
  create: "documents.ao.create",
  side: "documents.ao.side",
  cite: "documents.ao.cite",
  done: "documents.ao.done",
  convert: "documents.ao.convert",
  converted: "documents.ao.converted",
  twin: "documents.ao.twin",
};

export type AoOp = (typeof AO_OPS)[keyof typeof AO_OPS];

export const isAoOp = (tool: string): tool is AoOp => Object.values<string>(AO_OPS).includes(tool);

export const AO_STORE_ENV: { readonly name: "AO_STORE"; readonly value: "ao" } = {
  name: "AO_STORE",
  value: "ao",
};
/** The session folder an agent's paths are relative to, where a host runs the agent outside /workspace. */
export const AO_WORKSPACE_ENV = "AO_WORKSPACE";

/** The raw bytes one read or put carries: base64 of it, with the line's JSON, stays under the line's 1 MiB. */
export const CHUNK_BYTES: number = 512 * 1024;
export const AO_UPLOAD_MAX: number = 64 * 1024 * 1024;
/** The most paths one hello asks about. */
export const AO_PATHS_MAX = 8;
/** The most citations one cite asks for: their ops, quotes included, stay under the line's 1 MiB. */
export const AO_CITES_MAX = 16;
/** The longest one conversion asks the host to wait: the converter's own deadline. */
export const AO_CONVERT_DEADLINE_MAX = 120_000;

/**
 * One citation marker of a save: the handles it names, in its order, its pin quote, and the cited words in their block,
 * as replace_text names them.
 */
export interface AoCiteAsk {
  readonly handles: readonly string[];
  readonly pinQuote: string | null;
  readonly span: {
    readonly anchor: AnchorId;
    readonly expect: string;
    readonly occurrence?: number;
  };
}

export type AoCited =
  | { readonly bindingId: string; readonly ops: readonly DocOp[] }
  | { readonly unknown: readonly string[] };

export type AoLink =
  | {
      readonly kind: "store";
      readonly file: FileId;
      readonly name: string;
      readonly writable: boolean;
    }
  | { readonly kind: "absent" }
  | { readonly kind: "local" };

const LinkSchema: Schema<AoLink> = z.discriminatedUnion("kind", [
  z.strictObject({
    kind: z.literal("store"),
    file: FileIdSchema,
    name: z.string(),
    writable: z.boolean(),
  }),
  z.strictObject({ kind: z.literal("absent") }),
  z.strictObject({ kind: z.literal("local") }),
]);

/** What each op takes. */
export interface AoInputs {
  readonly "documents.ao.hello": { readonly paths: readonly string[] };
  /** version null: the head, whose version the answer names; then that version's later chunks. */
  readonly "documents.ao.read": {
    readonly file: FileId;
    readonly version: VersionId | null;
    readonly offset: number;
  };
  readonly "documents.ao.put": {
    readonly upload: string;
    readonly offset: number;
    readonly bytes: string;
  };
  readonly "documents.ao.commit": {
    readonly file: FileId;
    readonly base: VersionId;
    readonly upload: string;
    readonly size: number;
    readonly sha256: string;
  };
  readonly "documents.ao.create": {
    readonly path: string;
    readonly upload: string;
    readonly size: number;
    readonly sha256: string;
  };
  /** state absent: load the row; present: save it (ao's SideKept, parsed by the side store's own schema). */
  readonly "documents.ao.side": { readonly file: FileId; readonly state?: unknown };
  readonly "documents.ao.cite": { readonly asks: readonly AoCiteAsk[] };
  readonly "documents.ao.done": {
    readonly verb: string;
    readonly format: "docx" | "pptx" | "pdf" | "xlsx" | "other";
    readonly exit: 0 | 1 | 2;
    readonly ms: number;
  };
  /** One request of the host's converter: the file put first, then the form's text fields. */
  readonly "documents.ao.convert": {
    readonly path: string;
    readonly file: {
      readonly field: string;
      readonly name: string;
      readonly upload: string;
      readonly size: number;
      readonly sha256: string;
    };
    readonly fields: readonly { readonly name: string; readonly value: string }[];
    readonly deadlineMs: number;
  };
  /** The next chunk of a conversion's answer. */
  readonly "documents.ao.converted": { readonly result: string; readonly offset: number };
  /** A file in the host's store of a legacy or OpenDocument format: its OOXML twin beside it, found or made. */
  readonly "documents.ao.twin": { readonly path: string; readonly deadlineMs: number };
}

export type AoInput<O extends AoOp> = AoInputs[O];

const pathField = z.string().min(1).max(1024);
const base64 = z.string().regex(/^[A-Za-z0-9+/]*={0,2}$/u);
const sha256 = z.string().regex(/^[0-9a-f]{64}$/u);
const upload = z.string().regex(/^[A-Za-z0-9_-]{8,64}$/u);
const size = z.int().min(0).max(AO_UPLOAD_MAX);

export const AO_INPUTS: { readonly [O in AoOp]: Schema<AoInputs[O]> } = {
  "documents.ao.hello": z.strictObject({ paths: z.array(pathField).max(AO_PATHS_MAX) }),
  "documents.ao.read": z.strictObject({
    file: FileIdSchema,
    version: z.nullable(VersionIdSchema),
    offset: z.int().min(0),
  }),
  "documents.ao.put": z.strictObject({ upload, offset: z.int().min(0), bytes: base64 }),
  "documents.ao.commit": z.strictObject({
    file: FileIdSchema,
    base: VersionIdSchema,
    upload,
    size,
    sha256,
  }),
  "documents.ao.create": z.strictObject({ path: pathField, upload, size, sha256 }),
  "documents.ao.side": z.strictObject({ file: FileIdSchema, state: z.optional(z.json()) }),
  "documents.ao.cite": z.strictObject({
    asks: z
      .array(
        z.strictObject({
          handles: z
            .array(z.string().regex(/^S[1-9][0-9]{0,8}$/u))
            .min(1)
            .max(16),
          pinQuote: z.nullable(z.string().max(4096)),
          span: z.strictObject({
            anchor: AnchorIdSchema,
            expect: z.string().min(1).max(20_000),
            occurrence: opt(z.int().min(1)),
          }),
        }),
      )
      .max(AO_CITES_MAX),
  }),
  "documents.ao.done": z.strictObject({
    verb: z.string().max(16),
    format: z.enum(["docx", "pptx", "pdf", "xlsx", "other"]),
    exit: z.union([z.literal(0), z.literal(1), z.literal(2)]),
    ms: z.int().min(0),
  }),
  "documents.ao.convert": z.strictObject({
    path: z.string().regex(/^\/convert\/(?:pdf|docx|xlsx|pptx)$/u),
    file: z.strictObject({
      field: z.string().min(1).max(64),
      name: z.string().min(1).max(256),
      upload,
      size,
      sha256,
    }),
    fields: z
      .array(z.strictObject({ name: z.string().min(1).max(64), value: z.string().max(8192) }))
      .max(8),
    deadlineMs: z.int().min(1).max(AO_CONVERT_DEADLINE_MAX),
  }),
  "documents.ao.converted": z.strictObject({ result: upload, offset: z.int().min(0) }),
  "documents.ao.twin": z.strictObject({
    path: pathField,
    deadlineMs: z.int().min(1).max(AO_CONVERT_DEADLINE_MAX),
  }),
};

/** A save or a make the host did not take: the words ao prints, which say what to do next. */
export interface AoRefusal {
  readonly refused: string;
}

export interface AoHello {
  readonly actor: ToolActor;
  readonly links: readonly AoLink[];
  /** Why ao look draws nothing in this sandbox (a host with no converter); null where it converts. */
  readonly noConverter: string | null;
}

/** A conversion's answer: its status, type and size, and the name its bytes are read by in chunks; or none came. */
export type AoConverted =
  | {
      readonly status: number;
      readonly contentType: string | null;
      readonly size: number;
      readonly result: string;
    }
  | { readonly timedOut: true }
  | { readonly unreachable: true };

/** The twin's session path, and whether this request made it; or why it does not open. */
export type AoTwin = { readonly path: string; readonly made: boolean } | AoRefusal;

export interface AoRead {
  readonly version: VersionId;
  readonly size: number;
  readonly bytes: string;
}

export type AoCommitted =
  | { readonly committed: VersionId }
  | { readonly staleBase: VersionId }
  /** The open file's editor did not answer within its limit: nothing was written, try again. */
  | { readonly busy: string }
  | AoRefusal;

export type AoCreated = { readonly committed: VersionId; readonly file: FileId } | AoRefusal;

/** What each op answers. */
export interface AoAnswers {
  readonly "documents.ao.hello": AoHello;
  readonly "documents.ao.read": AoRead;
  readonly "documents.ao.put": { readonly size: number };
  readonly "documents.ao.commit": AoCommitted;
  readonly "documents.ao.create": AoCreated;
  readonly "documents.ao.side": { readonly state: unknown };
  readonly "documents.ao.cite": { readonly cited: readonly AoCited[] };
  readonly "documents.ao.done": Record<string, never>;
  readonly "documents.ao.convert": AoConverted;
  readonly "documents.ao.converted": { readonly bytes: string };
  readonly "documents.ao.twin": AoTwin;
}

const refusal = z.strictObject({ refused: z.string() });

export const AO_ANSWERS: { readonly [O in AoOp]: Schema<AoAnswers[O]> } = {
  "documents.ao.hello": z.strictObject({
    actor: ToolActorSchema,
    links: z.array(LinkSchema),
    noConverter: z.nullable(z.string()),
  }),
  "documents.ao.read": z.strictObject({
    version: VersionIdSchema,
    size: z.int().min(0),
    bytes: base64,
  }),
  "documents.ao.put": z.strictObject({ size: z.int().min(0) }),
  "documents.ao.commit": z.union([
    z.strictObject({ committed: VersionIdSchema }),
    z.strictObject({ staleBase: VersionIdSchema }),
    z.strictObject({ busy: z.string() }),
    refusal,
  ]),
  "documents.ao.create": z.union([
    z.strictObject({ committed: VersionIdSchema, file: FileIdSchema }),
    refusal,
  ]),
  "documents.ao.side": z.strictObject({ state: z.json() }) as Schema<{ readonly state: unknown }>,
  "documents.ao.cite": z.strictObject({
    cited: z.array(
      z.union([
        z.strictObject({ bindingId: z.string().min(1), ops: z.array(DocOpSchema).min(1) }),
        z.strictObject({ unknown: z.array(z.string()).min(1) }),
      ]),
    ),
  }),
  "documents.ao.done": z.strictObject({}) as Schema<Record<string, never>>,
  "documents.ao.convert": z.union([
    z.strictObject({
      status: z.int().min(100).max(599),
      contentType: z.nullable(z.string()),
      size: z.int().min(0),
      result: upload,
    }),
    z.strictObject({ timedOut: z.literal(true) }),
    z.strictObject({ unreachable: z.literal(true) }),
  ]),
  "documents.ao.converted": z.strictObject({ bytes: base64 }),
  "documents.ao.twin": z.union([z.strictObject({ path: pathField, made: z.boolean() }), refusal]),
};
