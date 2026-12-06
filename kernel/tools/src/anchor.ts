// SourceAnchor: the source a claim rests on. A tool returns anchors in its output. A host that records the result
// may give each one an anchorId and a handle, which makes it a RecordedAnchor.
import type { IsoDate, SessionId } from "@agentic-office/ids";
import type { SourceAnchorId } from "./contract.ts";

export interface BlobRef {
  readonly hash: string;
  readonly bytes: number;
}

/** One shape for every source, so a chip renders after its source is renamed, moved out of reach, or purged. */
export interface AnchorDisplay {
  /** File name, table and row label, mail subject, page title, or a section's heading. */
  readonly title: string;
  /** The short cite: "Admin. Code § 64-310.4(b)". Required on a corpus anchor. */
  readonly cite: string | null;
  /** The breadcrumb: folders, or the law's parent headings. */
  readonly headingPath: readonly string[];
  readonly officialUrl: string | null;
  readonly pointInTimeUrl: string | null;
}

export interface AnchorShared {
  readonly sourceId: string;
  /** The file version, row version, corpus revision, or snapshot hash that was read. */
  readonly version: string;
  /** The exact span the claim rests on, and its hash. */
  readonly quote: string;
  readonly quoteHash: string;
  /** Offsets of the quote in that version. */
  readonly quoteRange?: { readonly start: number; readonly end: number };
  readonly display: AnchorDisplay;
}

export interface FileAnchor extends AnchorShared {
  readonly sourceType: "file";
  readonly locator: {
    readonly page?: number;
    readonly blockId?: string;
    readonly lines?: readonly [number, number];
    readonly sheet?: string;
    readonly range?: string;
  };
}

export interface TableAnchor extends AnchorShared {
  readonly sourceType: "table";
  readonly locator: {
    readonly tableId: string;
    readonly rowKey: string;
    readonly fieldId?: string;
  };
}

export interface WebAnchor extends AnchorShared {
  readonly sourceType: "web";
  readonly locator: {
    readonly url: string;
    readonly fetchedAt: string;
    readonly snapshot: BlobRef;
  };
}

export interface ConnectorItemAnchor extends AnchorShared {
  readonly sourceType: "connector_item";
  readonly locator: {
    readonly connectionId: string;
    readonly itemId: string;
    readonly part?: "subject" | "body" | "attachment";
    readonly attachment?: string;
    readonly timestamp?: string;
    readonly page?: number;
    readonly blockId?: string;
    readonly lines?: readonly [number, number];
    readonly connectorSourceId?: string;
  };
}

/** A computed result, cited as a snapshot of the tool's own output and never as a primary source. */
export interface ToolOutputAnchor extends AnchorShared {
  readonly sourceType: "tool_output";
  readonly locator: { readonly toolCallId: string; readonly snapshot: BlobRef };
}

/** A message of a chat. Its version is its sequence number, written as text. */
export interface ChatAnchor extends AnchorShared {
  readonly sourceType: "chat";
  readonly locator: { readonly sessionId: SessionId; readonly seq: number };
}

/** A canonical node path in USLM grammar, with no date: "/us/cfr/t45/s164.502/a/5/iii". */
export type Ref = string;
export type { IsoDate } from "@agentic-office/ids";
/** USLM's temporal form: "/us/usc/t42/s1320d-2@2026-11-17". */
export type DatedRef = `${Ref}@${IsoDate}`;
/** "us", "us-dc", "us-ca" */
export type Jurisdiction = string;
export type SourceKind =
  | "constitution"
  | "statute"
  | "session_law"
  | "regulation"
  | "rule_document"
  | "case"
  | "bill"
  | "guidance"
  | "secondary";
export type Authority = "binding_primary" | "persuasive_primary" | "secondary" | "unknown";
export type OfficialStatus = "official" | "authenticated" | "unofficial_compilation" | "unknown";
export type DateKind = "effective" | "published" | "snapshot" | "unknown";
export type LawStatus =
  | "in_force"
  | "not_yet_effective"
  | "repealed"
  | "superseded"
  | "vacated"
  | "partly_vacated"
  | "stayed"
  | "unknown";

export interface CorpusAnchor extends AnchorShared {
  readonly sourceType: "corpus";
  readonly sourceId: `corpus:${Ref}`;
  /** The hash of the node version's canonical text. */
  readonly version: `sha256:${string}`;
  readonly quoteRange: { readonly start: number; readonly end: number };
  readonly display: AnchorDisplay & { readonly cite: string };
  /** The deepest node that holds the quote. */
  readonly ref: Ref;
  readonly jurisdiction: Jurisdiction;
  readonly sourceKind: SourceKind;
  /** The date the claim is about, after clamping. */
  readonly asOf: IsoDate;
  /** Null: unknown, a stated unknown and not a missing field. */
  readonly validFrom: IsoDate | null;
  /** Null: still current. */
  readonly validTo: IsoDate | null;
  readonly dateKind: DateKind;
  readonly sourceIssue: IsoDate | null;
  readonly authority: Authority;
  readonly officialStatus: OfficialStatus;
  readonly status: {
    readonly value: LawStatus;
    readonly basis: readonly DatedRef[];
    readonly checkedAt: string;
    readonly confidence: "source_states" | "inferred" | "needs_review" | "unknown";
  };
  readonly provenance: {
    readonly providerId: string;
    readonly providerVersion: string;
    readonly providerVersionId: string;
    readonly sourcePackage: string;
    readonly sourceUrl: string | null;
    readonly method: string;
    readonly retrievedAt: string;
    readonly traceId: string;
  };
  readonly access: { readonly kind: "public" };
}

/** A block of an open document, by its block anchor. It has `type` where the other members have `sourceType`. */
export interface DocumentAnchor {
  readonly type: "document";
  readonly file: string;
  readonly version: string;
  readonly anchor: string;
}

export type SourceAnchor =
  | DocumentAnchor
  | FileAnchor
  | TableAnchor
  | WebAnchor
  | ConnectorItemAnchor
  | ToolOutputAnchor
  | ChatAnchor
  | CorpusAnchor;

export type AnchorKind = SourceAnchor extends infer A
  ? A extends { readonly sourceType: infer K }
    ? K
    : A extends { readonly type: infer K }
      ? K
      : never
  : never;

export const ANCHOR_KINDS: readonly AnchorKind[] = [
  "document",
  "file",
  "table",
  "web",
  "connector_item",
  "tool_output",
  "chat",
  "corpus",
];

export function anchorKind(anchor: SourceAnchor): AnchorKind {
  return "type" in anchor ? anchor.type : anchor.sourceType;
}

/**
 * An anchor as a host records it: with the id and the handle the host gave it. The handle's type is
 * @agentic-office/tools-citations' Handle, written out because this package does not depend on that one.
 */
export type RecordedAnchor = SourceAnchor & {
  readonly anchorId: SourceAnchorId;
  readonly handle: `S${number}`;
};
