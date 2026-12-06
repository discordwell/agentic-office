// doc.review in the session: a list reads the draft's registry; an accept or a reject is a
// review_revisions batch through the one write path (write.ts), so replay, idempotency, revert and rebase cover it.
import {
  ReviewInputSchema,
  type Applied,
  type Refused,
  type RevisionEntry,
  type RevisionList,
} from "@agentic-office/contracts";
import type { CallId } from "@agentic-office/types";
import { byAnchor, shownStories } from "../core/checks/index.ts";
import { registryOf } from "../core/revisions/registry/index.ts";
import { isRefused, openFor } from "./reads.ts";
import type { WordKernel } from "./docx/types.ts";
import { ledgerOf } from "./kernel/state.ts";

/** The registry's entries a list's filters keep: keys, an author, an author's turn by date. */
function kept(e: RevisionEntry, keys: readonly string[], author?: string, date?: string): boolean {
  if (keys.length > 0 && ![e.key, ...e.also].some((k) => keys.includes(k))) return false;
  if (author !== undefined && e.author !== author) return false;
  return date === undefined || e.date === date;
}

export async function reviewOf(
  s: WordKernel,
  raw: unknown,
  call: CallId,
  write: (raw: unknown) => Promise<Applied | Refused>,
): Promise<RevisionList | Applied | Refused> {
  const action =
    typeof raw === "object" && raw !== null
      ? (raw as Readonly<Record<string, unknown>>)["action"]
      : undefined;
  if (action !== "list") return write(raw);
  const o = await openFor(s, "doc.review", ReviewInputSchema, raw, call);
  if (isRefused(o)) return o;
  const v = o.value;
  const revisions = registryOf(o.doc.state.doc).entries.filter((e) =>
    kept(e, v.keys ?? [], v.author, v.date),
  );
  const shown = byAnchor(shownStories(o.doc.state.doc) ?? []);
  const blocks = [
    ...new Set(revisions.flatMap((e) => (e.anchor === null ? [] : [e.anchor]))),
  ].flatMap((anchor) => {
    const b = shown.get(anchor);
    return b === undefined ? [] : [{ anchor, place: b.place, text: b.text }];
  });
  return { doc: o.doc.name, draft: o.doc.draft, revisions, blocks, turn: ledgerOf(s, o.doc) };
}
