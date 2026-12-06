// The PDF's base rule: a field's anchor never moves and no op moves a page, so a fill sent at an older base
// applies when the fields it names have not changed since, or only the turn's own writes changed them and each `expect`
// still matches the value now, with v1's older_base_accepted note. A field another writer changed since (the person, or
// an op of the turn the fill did not read) is stale_target with the value now and who wrote it; its corrected call, at
// the current base, comes from retryFor when `expect` still matches.
import type {
  FieldModel,
  Parsed,
  PdfNote,
  PdfViewSwitches,
  RefusalReason,
} from "@agentic-office/contracts";
import type { DraftRev } from "@agentic-office/types";
import { expectMatches, shownNow, storedOf } from "../../core/pdf/fill/index.ts";
import type { PdfCall, PdfView } from "./types.ts";

const badBase = (base: DraftRev, now: DraftRev): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: "base",
      problem: `draft ${base} does not exist yet`,
      expected: `the draft number from your latest result, at most ${now}`,
      didYouMean: String(now),
    },
  ],
});

/** Whether a fill's expect reads the field as it is now; a fill sent with none read it empty. */
function readsNow(
  view: PdfView,
  f: FieldModel,
  expect: string | boolean | null,
  arm: PdfViewSwitches,
): boolean {
  const now = storedOf(f);
  return expect === null
    ? expectMatches(f, now, "", view.state.model, arm)
    : expectMatches(f, now, expect, view.state.model, arm);
}

export function resolvePdf(
  view: PdfView,
  call: PdfCall,
  arm: PdfViewSwitches,
): Parsed<PdfCall, "pdf"> {
  const { base } = call.batch;
  if (base > view.draft) return { ok: false, reason: badBase(base, view.draft) };
  if (base === view.draft || call.revert !== null) return { ok: true, batch: call, notes: [] };
  const fields = new Map((view.state.model.form?.fields ?? []).map((f) => [f.anchor, f]));
  let own = false;
  for (const op of call.batch.ops) {
    if (op.op !== "fill") continue;
    const changes = view.history
      .filter((h) => h.draft > base)
      .flatMap((h) => h.changed.filter((c) => c.target === op.field));
    const last = changes.at(-1);
    const f = fields.get(op.field);
    if (last === undefined || f === undefined) continue;
    const holds = readsNow(view, f, op.expect, arm);
    if (changes.every((c) => c.by.kind === "your_op") && holds) {
      own = true;
      continue;
    }
    return {
      ok: false,
      reason: {
        code: "stale_target",
        anchor: op.field,
        base,
        current: view.draft,
        textNow: shownNow(f, storedOf(f), view.state.model, arm),
        by: last.by,
      },
    };
  }
  const note: PdfNote = {
    note: "older_base_accepted",
    given: base,
    current: view.draft,
    ...(own ? { own: true } : {}),
  };
  return { ok: true, batch: call, notes: [note] };
}
