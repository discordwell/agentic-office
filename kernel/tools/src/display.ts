// ToolDisplay and ArtifactRef.
import { z } from "zod";
import type { FeatureId, Schema } from "./manifest.ts";
import type { JsonPointer } from "./contract.ts";

/** Named by the tool's owner in its own namespace, such as "doc.edit". */
export type ToolFamily = string;
/** An icon's name in the host's icon set. */
export type IconId = string;

export type DisplayValue =
  | {
      readonly from: "input" | "output";
      readonly path: JsonPointer;
      readonly as:
        | "text"
        | "file"
        | "table"
        | "corpus_ref"
        | "url"
        | "person"
        | "count"
        | "diffstat"
        | "exit_code"
        | "rows"
        | "bytes";
    }
  | { readonly literal: string };

export interface ToolDisplay {
  readonly family: ToolFamily;
  readonly icon: IconId;
  /** "Searching", "Searched", "Search": while running, when it ran, and when it did not run. */
  readonly verb: { readonly running: string; readonly done: string; readonly base: string };
  readonly object?: DisplayValue;
  readonly qualifier?: DisplayValue;
  /** The fold line's phrase: "searched the corpus", and "searched the corpus {n}×". */
  readonly phrase?: { readonly one: string; readonly many: string };
  readonly groupKey?: "family" | { readonly by: JsonPointer };
  readonly body: "results" | "terminal" | "diff" | "markdown" | "json" | "none";
  /** Where ArtifactRef[] sit in the output. */
  readonly artifacts?: JsonPointer;
  readonly hiddenArgs?: readonly JsonPointer[];
  readonly card?: true | JsonPointer;
}

/** The one type for what a tool made, at the pointer display.artifacts names, and for run.succeeded's artifacts. */
export interface ArtifactRef {
  readonly kind:
    | "file"
    | "document"
    | "table"
    | "chart"
    | "app"
    | "automation"
    | "repo_commit"
    | "review"
    | "review_pass"
    | "review_pilot"
    | "connect"
    | "group_chat_notice";
  readonly id: string;
  /** The version this turn produced, so the card opens what the turn made. */
  readonly version: string;
  /** Absent when the producer knows only the id. The card's line shows this, never `version`. */
  readonly versionNumber?: number;
  readonly title: string;
  /** The feature whose work-panel view and card body open it. */
  readonly owner: FeatureId;
  readonly change?: { readonly summary: string };
}

const pointer: Schema<JsonPointer> = z.union([z.literal(""), z.templateLiteral(["/", z.string()])]);

const DisplayValueSchema: Schema<DisplayValue> = z.union([
  z.strictObject({
    from: z.enum(["input", "output"]),
    path: pointer,
    as: z.enum([
      "text",
      "file",
      "table",
      "corpus_ref",
      "url",
      "person",
      "count",
      "diffstat",
      "exit_code",
      "rows",
      "bytes",
    ]),
  }),
  z.strictObject({ literal: z.string() }),
]);

export const ToolDisplaySchema: Schema<ToolDisplay> = z.strictObject({
  family: z.string().min(1),
  icon: z.string().min(1),
  verb: z.strictObject({
    running: z.string().min(1),
    done: z.string().min(1),
    base: z.string().min(1),
  }),
  object: z.exactOptional(DisplayValueSchema),
  qualifier: z.exactOptional(DisplayValueSchema),
  phrase: z.exactOptional(z.strictObject({ one: z.string().min(1), many: z.string().min(1) })),
  groupKey: z.exactOptional(z.union([z.literal("family"), z.strictObject({ by: pointer })])),
  body: z.enum(["results", "terminal", "diff", "markdown", "json", "none"]),
  artifacts: z.exactOptional(pointer),
  hiddenArgs: z.exactOptional(z.array(pointer).readonly()),
  card: z.exactOptional(z.union([z.literal(true), pointer])),
});

export const ArtifactRefSchema: Schema<ArtifactRef> = z.strictObject({
  kind: z.enum([
    "file",
    "document",
    "table",
    "chart",
    "app",
    "automation",
    "repo_commit",
    "review",
    "review_pass",
    "review_pilot",
    "connect",
    "group_chat_notice",
  ]),
  id: z.string().min(1),
  version: z.string().min(1),
  versionNumber: z.exactOptional(z.int().min(1)),
  title: z.string(),
  owner: z.string(),
  change: z.exactOptional(z.strictObject({ summary: z.string() })),
});
