// What the checks say about the construct writes, apart from checks.ts, which holds the rest: a note id used twice and
// a new part no relationship or content type registers (package), and a link, control or entry no live op declared, or
// one declared and missing (honesty). The card counts each kind of construct write.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { AnchorId, PartName } from "@agentic-office/types";
import { AnchorIdSchema, PartNameSchema } from "./schemas.ts";

const KINDS = ["link", "control", "bookmark", "entry", "note", "fill", "property"] as const;
/** The kinds of construct write the checks take as declared (DeclaredConstruct). */
export type ConstructKind = (typeof KINDS)[number];

export type ConstructStatement =
  | { readonly kind: "package.duplicate_note_id"; readonly note: "fn" | "en"; readonly id: string }
  | {
      readonly kind: "package.part_unregistered";
      readonly part: PartName;
      readonly missing: "relationship" | "content_type";
    }
  | {
      readonly kind: "honesty.construct_undeclared";
      readonly anchor: AnchorId;
      readonly what: "link" | "control";
    }
  | {
      /** A declared link, control or entry the draft does not show. `key`: an entry's namespace and key. */
      readonly kind: "honesty.construct_missing";
      readonly anchor: AnchorId | null;
      readonly what: ConstructKind;
      readonly key: string;
    }
  | {
      /** A custom XML part that differs from the base's beyond the turn's entries. `key` "": not an entries part. */
      readonly kind: "honesty.entry_undeclared";
      readonly namespace: string;
      readonly key: string;
    };

/** The construct writes a card counts: new notes, links set or changed, controls set or changed, fills, entries. */
export interface ConstructCounts {
  readonly notes: number;
  readonly links: number;
  readonly controls: number;
  readonly fills: number;
  readonly entries: number;
}

export const ConstructStatementSchema: Schema<ConstructStatement> = z.union([
  z.strictObject({
    kind: z.literal("package.duplicate_note_id"),
    note: z.enum(["fn", "en"]),
    id: z.string(),
  }),
  z.strictObject({
    kind: z.literal("package.part_unregistered"),
    part: PartNameSchema,
    missing: z.enum(["relationship", "content_type"]),
  }),
  z.strictObject({
    kind: z.literal("honesty.construct_undeclared"),
    anchor: AnchorIdSchema,
    what: z.enum(["link", "control"]),
  }),
  z.strictObject({
    kind: z.literal("honesty.construct_missing"),
    anchor: z.nullable(AnchorIdSchema),
    what: z.enum(KINDS),
    key: z.string(),
  }),
  z.strictObject({
    kind: z.literal("honesty.entry_undeclared"),
    namespace: z.string(),
    key: z.string(),
  }),
]);

const count = z.number().int().min(0);
export const ConstructCountsSchema: Schema<ConstructCounts> = z.strictObject({
  notes: count,
  links: count,
  controls: count,
  fills: count,
  entries: count,
});

/** Every construct statement kind: a kind added to ConstructStatement and left out here is a type error. */
const STATEMENT_KINDS: Readonly<Record<ConstructStatement["kind"], true>> = {
  "package.duplicate_note_id": true,
  "package.part_unregistered": true,
  "honesty.construct_undeclared": true,
  "honesty.construct_missing": true,
  "honesty.entry_undeclared": true,
};

export const isConstructStatement = (s: { readonly kind: string }): s is ConstructStatement =>
  Object.hasOwn(STATEMENT_KINDS, s.kind);

/** What a construct statement says. */
export function constructStatementText(s: ConstructStatement): string {
  switch (s.kind) {
    case "package.duplicate_note_id":
      return `${s.note === "fn" ? "footnote" : "endnote"} id ${s.id} is used twice`;
    case "package.part_unregistered":
      return `${s.part} is new and has no ${s.missing === "relationship" ? "relationship that reaches it" : "content type"}`;
    case "honesty.construct_undeclared":
      return `{${s.anchor}}: a ${s.what} changed and no result of yours declared it`;
    case "honesty.construct_missing":
      return s.what === "entry"
        ? `your results declared the entry ${s.key}, and the draft does not hold it`
        : `your results declared a ${s.what} on {${s.anchor ?? "?"}}, and the draft does not show it`;
    case "honesty.entry_undeclared":
      return s.key === ""
        ? `the custom XML part in ${s.namespace} changed and no result of yours declared it`
        : `the entry ${s.key} in ${s.namespace} changed and no result of yours declared it`;
  }
}
