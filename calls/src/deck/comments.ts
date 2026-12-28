// What a call asks of a deck's comments, written onto the file its other edits gave.
import { DEFAULT_LIMITS, openPackage, savePackage } from "@agentic-office/service/core";
import { writeDeckComment } from "@agentic-office/service/core/deck-comments";
import { readDeck } from "@agentic-office/service/core/pml";
import { faultSaid } from "../said.ts";
import type { ChangeOptions, Refusal } from "../types.ts";
import type { Written } from "./edits.ts";

export type Remarked =
  /** `remarks`: each comment and answer that an edit made or changed, by its id. */
  | { readonly ok: true; readonly bytes: Uint8Array; readonly remarks: ReadonlyMap<string, number> }
  | { readonly ok: false; readonly refused: readonly Refusal[] };

export function commentsMade(bytes: Uint8Array, { comments }: Written, { author, now = new Date() }: ChangeOptions): Remarked {
  const remarks = new Map<string, number>();
  if (comments.length === 0) return { ok: true, bytes, remarks };
  const failed = (edit: number | null, code: string, said: string): Remarked => ({ ok: false, refused: [{ edit, code, said }] });
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || deck?.ok !== true) return failed(null, "check_failed", faultSaid("the deck does not read back"));
  let { doc } = opened;
  for (const { edit, op } of comments) {
    const made = writeDeckComment(doc, deck.model, op, { author, now });
    if (!made.ok)
      return made.why === "older_kind"
        ? failed(edit, "comment_kind", "The deck's comments are of the kind that PowerPoint wrote before 2021, which has no settled one: `answer` it, or take it out with `uncomment`.")
        : failed(edit, "check_failed", faultSaid(made.detail));
    doc = made.doc;
    remarks.set(made.id ?? (op.op === "comment" ? "" : op.id), edit);
  }
  return { ok: true, bytes: savePackage(doc), remarks };
}
