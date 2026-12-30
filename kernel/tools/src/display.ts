// How a host shows a call of a tool.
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
  /** Where the artifacts sit in the output. */
  readonly artifacts?: JsonPointer;
  readonly hiddenArgs?: readonly JsonPointer[];
  readonly card?: true | JsonPointer;
}

