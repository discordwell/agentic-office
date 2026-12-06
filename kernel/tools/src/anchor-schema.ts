// The schemas of SourceAnchor's members, each checked by the compiler against its type in anchor.ts, and the
// rule check a fixture or a conformance suite runs on a value that claims to be an anchor.
import type { SessionId } from "@agentic-office/ids";
import { z } from "zod";
import {
  ANCHOR_KINDS,
  type AnchorDisplay,
  type AnchorKind,
  type BlobRef,
  type ChatAnchor,
  type ConnectorItemAnchor,
  type CorpusAnchor,
  type DocumentAnchor,
  type FileAnchor,
  type SourceAnchor,
  type TableAnchor,
  type ToolOutputAnchor,
  type WebAnchor,
} from "./anchor.ts";
import type { Schema } from "./manifest.ts";

const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;
const isoDate = z.string().regex(ISO_DATE);
const ref = z.string().regex(/^\/\S+$/);
const range = z.strictObject({ start: z.number().int().min(0), end: z.number().int().min(0) });
const lines: Schema<readonly [number, number]> = z
  .tuple([z.number().int().min(1), z.number().int().min(1)])
  .readonly();

export const BlobRefSchema: Schema<BlobRef> = z.strictObject({
  hash: z.string().min(1),
  bytes: z.number().int().min(0),
});

export const AnchorDisplaySchema: Schema<AnchorDisplay> = z.strictObject({
  title: z.string(),
  cite: z.string().min(1).nullable(),
  headingPath: z.array(z.string()).readonly(),
  officialUrl: z.string().nullable(),
  pointInTimeUrl: z.string().nullable(),
});

const shared = {
  sourceId: z.string().min(1),
  version: z.string().min(1),
  quote: z.string(),
  quoteHash: z.string().min(1),
  quoteRange: z.exactOptional(range),
  display: AnchorDisplaySchema,
};

export const FileAnchorSchema: Schema<FileAnchor> = z.strictObject({
  ...shared,
  sourceType: z.literal("file"),
  locator: z.strictObject({
    page: z.exactOptional(z.number().int().min(1)),
    blockId: z.exactOptional(z.string().min(1)),
    lines: z.exactOptional(lines),
    sheet: z.exactOptional(z.string()),
    range: z.exactOptional(z.string()),
  }),
});

export const TableAnchorSchema: Schema<TableAnchor> = z.strictObject({
  ...shared,
  sourceType: z.literal("table"),
  locator: z.strictObject({
    tableId: z.string().min(1),
    rowKey: z.string().min(1),
    fieldId: z.exactOptional(z.string().min(1)),
  }),
});

export const WebAnchorSchema: Schema<WebAnchor> = z.strictObject({
  ...shared,
  sourceType: z.literal("web"),
  locator: z.strictObject({
    url: z.string().min(1),
    fetchedAt: z.string().min(1),
    snapshot: BlobRefSchema,
  }),
});

export const ConnectorItemAnchorSchema: Schema<ConnectorItemAnchor> = z.strictObject({
  ...shared,
  sourceType: z.literal("connector_item"),
  locator: z.strictObject({
    connectionId: z.string().min(1),
    itemId: z.string().min(1),
    part: z.exactOptional(z.enum(["subject", "body", "attachment"])),
    attachment: z.exactOptional(z.string()),
    timestamp: z.exactOptional(z.string()),
    page: z.exactOptional(z.number().int().min(1)),
    blockId: z.exactOptional(z.string().min(1)),
    lines: z.exactOptional(lines),
    connectorSourceId: z.exactOptional(z.string().min(1)),
  }),
});

export const ToolOutputAnchorSchema: Schema<ToolOutputAnchor> = z.strictObject({
  ...shared,
  sourceType: z.literal("tool_output"),
  locator: z.strictObject({ toolCallId: z.string().min(1), snapshot: BlobRefSchema }),
});

export const ChatAnchorSchema: Schema<ChatAnchor> = z
  .strictObject({
    ...shared,
    sourceType: z.literal("chat"),
    locator: z.strictObject({
      sessionId: z
        .string()
        .min(1)
        .transform((s) => s as SessionId),
      seq: z.number().int().min(0),
    }),
  })
  .refine((a) => a.version === String(a.locator.seq), {
    message: "a chat anchor's version is its sequence number",
    path: ["version"],
  });

const statuses = [
  "in_force",
  "not_yet_effective",
  "repealed",
  "superseded",
  "vacated",
  "partly_vacated",
  "stayed",
  "unknown",
] as const;

export const CorpusAnchorSchema: Schema<CorpusAnchor> = z.strictObject({
  ...shared,
  sourceType: z.literal("corpus"),
  sourceId: z.templateLiteral(["corpus:", ref]),
  version: z.templateLiteral(["sha256:", z.string().min(1)]),
  quoteRange: range,
  display: z.strictObject({
    title: z.string(),
    cite: z.string().min(1),
    headingPath: z.array(z.string()).readonly(),
    officialUrl: z.string().nullable(),
    pointInTimeUrl: z.string().nullable(),
  }),
  ref,
  jurisdiction: z.string().min(1),
  sourceKind: z.enum([
    "constitution",
    "statute",
    "session_law",
    "regulation",
    "rule_document",
    "case",
    "bill",
    "guidance",
    "secondary",
  ]),
  asOf: isoDate,
  validFrom: isoDate.nullable(),
  validTo: isoDate.nullable(),
  dateKind: z.enum(["effective", "published", "snapshot", "unknown"]),
  sourceIssue: isoDate.nullable(),
  authority: z.enum(["binding_primary", "persuasive_primary", "secondary", "unknown"]),
  officialStatus: z.enum(["official", "authenticated", "unofficial_compilation", "unknown"]),
  status: z.strictObject({
    value: z.enum(statuses),
    basis: z.array(z.templateLiteral([ref, "@", isoDate])).readonly(),
    checkedAt: z.string().min(1),
    confidence: z.enum(["source_states", "inferred", "needs_review", "unknown"]),
  }),
  provenance: z.strictObject({
    providerId: z.string().min(1),
    providerVersion: z.string().min(1),
    providerVersionId: z.string().min(1),
    sourcePackage: z.string().min(1),
    sourceUrl: z.string().nullable(),
    method: z.string().min(1),
    retrievedAt: z.string().min(1),
    traceId: z.string(),
  }),
  access: z.strictObject({ kind: z.literal("public") }),
});

export const DocumentAnchorSchema: Schema<DocumentAnchor> = z.strictObject({
  type: z.literal("document"),
  file: z.string(),
  version: z.string(),
  anchor: z.string(),
});

const MEMBER_SCHEMAS: Readonly<Record<AnchorKind, Schema<SourceAnchor>>> = {
  document: DocumentAnchorSchema,
  file: FileAnchorSchema,
  table: TableAnchorSchema,
  web: WebAnchorSchema,
  connector_item: ConnectorItemAnchorSchema,
  tool_output: ToolOutputAnchorSchema,
  chat: ChatAnchorSchema,
  corpus: CorpusAnchorSchema,
};

export const SourceAnchorSchema: Schema<SourceAnchor> = z.union([
  DocumentAnchorSchema,
  FileAnchorSchema,
  TableAnchorSchema,
  WebAnchorSchema,
  ConnectorItemAnchorSchema,
  ToolOutputAnchorSchema,
  ChatAnchorSchema,
  CorpusAnchorSchema,
]);

/** The kind an anchor-shaped value claims, by its `sourceType` or, for a document anchor, its `type`. */
export function claimedKind(value: unknown): AnchorKind | null {
  if (typeof value !== "object" || value === null) return null;
  const record = value as Record<string, unknown>;
  const kind =
    "sourceType" in record
      ? record["sourceType"]
      : record["type"] === "document"
        ? "document"
        : null;
  return ANCHOR_KINDS.find((k) => k === kind) ?? null;
}

/**
 * What is wrong with a value that claims to be an anchor, in words, or nothing. A corpus anchor without `ref`,
 * `asOf`, and both ends of its version interval is wrong: `validFrom: null` states an unknown, and a missing
 * `validFrom` states nothing.
 */
export function anchorFindings(value: unknown): readonly string[] {
  const kind = claimedKind(value);
  if (kind === null) return ["not an anchor: no sourceType of a known kind"];
  const parsed = z.safeParse(MEMBER_SCHEMAS[kind], value);
  if (parsed.success) return [];
  return parsed.error.issues.map((issue) => {
    const where =
      issue.path.length === 0 ? kind : `${kind} anchor ${issue.path.map(String).join(".")}`;
    return `${where}: ${issue.message}`;
  });
}
