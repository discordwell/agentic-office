// doc_find, the folder arm's search: the folder's lines as Read shows them, each hit by file and line. It writes
// nothing.
import { z } from "zod";
import { defineTool, type Schema, type ToolManifest } from "@agentic-office/tools";
import { opt } from "../schemas.ts";
import { plural } from "../view/lines.ts";

export interface FindInput {
  /** Plain text, letter case ignored. */
  readonly query?: string;
  /** A JavaScript regular expression. */
  readonly regex?: string;
  readonly ignoreCase?: boolean;
  /** One file of the folder, as body.md or README.md; else every file, the body's first. */
  readonly file?: string;
  readonly limit?: number;
}
export interface FindHit {
  /** The file inside its folder; with several documents, the folder's name first. */
  readonly file: string;
  /** From 1, as Read numbers it. */
  readonly line: number;
  /** The line, its anchor first; a long one around its first match. */
  readonly text: string;
}
export type FindResult =
  | {
      readonly outcome: "found";
      /** The search as it was read. */
      readonly input: FindInput;
      readonly hits: readonly FindHit[];
      /** Every line that matched; hits holds the first `limit`. */
      readonly total: number;
      readonly files: number;
    }
  | { readonly outcome: "refused"; readonly said: string };

/** At most this many hits by default, and at most FIND_MAX when asked. */
export const FIND_LIMIT = 50;
export const FIND_MAX = 100;

export const FindInputSchema: Schema<FindInput> = z.strictObject({
  query: opt(z.string().min(1)),
  regex: opt(z.string().min(1)),
  ignoreCase: opt(z.boolean()),
  file: opt(z.string().min(1)),
  limit: opt(z.number().int().min(1).max(FIND_MAX)),
});
export const FindResultSchema: Schema<FindResult> = z.union([
  z.strictObject({
    outcome: z.literal("found"),
    input: FindInputSchema,
    hits: z.array(z.strictObject({ file: z.string(), line: z.number().int(), text: z.string() })),
    total: z.number().int(),
    files: z.number().int(),
  }),
  z.strictObject({ outcome: z.literal("refused"), said: z.string() }),
]);

export const docFind: ToolManifest<FindInput, FindResult> = defineTool<FindInput, FindResult>({
  name: "doc.find",
  wireName: "doc_find",
  cli: { group: "doc", command: "find" },
  description: "",
  input: FindInputSchema,
  output: FindResultSchema,
  risk: "read",
  egress: "none",
  returnsFacts: false,
  owner: "office",
  test: "",
  evalFixture: "",
  realValueArgs: [],
});

/** The result as the agent reads it: the count on the first line, one line per hit, and the END line. */
export function renderFind(r: FindResult): string {
  if (r.outcome === "refused")
    return [
      `REFUSED doc_find · ${r.said}`,
      "END refused · fix the input and call doc_find again",
    ].join("\n");
  const q = r.input;
  const what =
    q.regex === undefined
      ? `"${q.query ?? ""}"`
      : `regex /${q.regex}/${q.ignoreCase === true ? "i" : ""}`;
  const found = r.total === 0 ? "no line" : plural(r.total, "line");
  const more =
    r.total > r.hits.length
      ? ` · the first ${r.hits.length} shown; narrow it with file or a longer query`
      : " · complete";
  return [
    `FIND doc_find ${what} · ${found} in ${plural(r.files, "file")}`,
    ...r.hits.map((h) => `${h.file}:${h.line}: ${h.text}`),
    `END find · ${plural(r.total, "line")}${more}`,
  ].join("\n");
}
