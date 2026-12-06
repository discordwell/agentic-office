// The claims check for a PDF: a claimed change names a field by its anchor, its full name or its printed label when
// that label matches one field, and `now` is accepted as the claim means it: the value as the form view shows it, as
// stored, as a choice's export or words, a box as checked, or a number or date as its format reads it. Each field a
// fill named is claimed; a total the tools recomputed and a field sharing a filled field's XFA node changed because
// of one, so a claim may name it and need not. Each field a script computes from a changed field is in `unverified`,
// and every gap is disclosed, as v1 rules.
import type {
  ClaimJudging,
  ClaimMismatch,
  FieldModel,
  PdfViewSwitches,
  TurnClaim,
} from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import { checkAnchor, type AnchorId } from "@agentic-office/types";
import {
  fieldChanges,
  notComputedBy,
  nowText,
  type FieldChange,
} from "../../core/pdf/card/index.ts";
import { expectMatches, storedOf } from "../../core/pdf/fill/index.ts";
import { matchLabel } from "../../core/pdf/form/index.ts";
import { noteChanges, type NoteChange } from "../../core/pdf/notes/index.ts";
import { shownValue } from "../../core/pdf/projection/index.ts";
import type { PdfModel } from "../../core/pdf/read/index.ts";
import { gapMismatches } from "../sheet/claim-disclosed.ts";
import type { PdfDraft, PdfView } from "./types.ts";

type Judging = ClaimJudging<PdfDraft, string, "pdf">;
type Change = Extract<TurnClaim, { outcome: "edited" }>["changes"][number];
export type ArmOf = (view: PdfView) => PdfViewSwitches;

const ON = new Set(["yes", "x", "checked", "on", "true", "ticked"]);
const OFF = new Set(["no", "off", "", "false", "unchecked", "not checked", "empty", "cleared"]);
const folded = (t: string): string => foldMap(t.trim()).folded.toLowerCase();

/** The fills' own fields of a draft. */
export const namedOf = (d: PdfDraft): Set<AnchorId> => new Set(d.live.map((s) => s.fill.field));

export function changesOf(view: PdfView, arm: PdfViewSwitches): FieldChange[] {
  return fieldChanges({
    base: view.base.model,
    draft: view.state.model,
    named: namedOf(view.state),
    view: arm,
  });
}

/** The notes the turn added, changed or removed in a draft. */
export const notesOf = (view: PdfView, arm: PdfViewSwitches): NoteChange[] =>
  noteChanges(view.base.model, view.state.model, arm);

/** A note a claim names by its anchor, braces or not. */
const noteNamed = (notes: readonly NoteChange[], named: string): NoteChange | undefined =>
  notes.find((n) => n.anchor === named.trim().replace(/^\{(.*)\}$/u, "$1"));

/** The field a claim names: an anchor, braces or not; a full name; or a printed label that one field has. */
export function claimedField(model: PdfModel, named: string): FieldModel | null {
  const fields = model.form?.fields ?? [];
  const text = named.trim().replace(/^\{(.*)\}$/u, "$1");
  const a = checkAnchor(text);
  const byAnchor = a.ok ? fields.find((f) => f.anchor === a.anchor) : undefined;
  const byName = byAnchor ?? fields.find((f) => f.fullName === text);
  if (byName !== undefined) return byName;
  const hits = matchLabel(
    text,
    fields.map((f) => ({ anchor: f.anchor, label: f.label, section: null, tooltip: f.tooltip })),
  );
  return hits.length === 1 ? (fields.find((f) => f.anchor === hits[0]) ?? null) : null;
}

/** Whether `now` is the value the field holds, read as a fill's expect is. */
export function holdsNow(
  f: FieldModel,
  model: PdfModel,
  now: string,
  arm: PdfViewSwitches,
): boolean {
  const stored = storedOf(f);
  const want = folded(now);
  if (want === folded(nowText(shownValue(f, model, arm)))) return true;
  if (f.kind === "checkbox" || f.kind === "radio") {
    if (ON.has(want) && expectMatches(f, stored, true, model, arm)) return true;
    if (OFF.has(want) && expectMatches(f, stored, false, model, arm)) return true;
  }
  return expectMatches(f, stored, now, model, arm);
}

interface Side {
  readonly view: PdfView;
  readonly changes: readonly FieldChange[];
  readonly notes: readonly NoteChange[];
}

function judgeChange(
  sides: readonly Side[],
  c: Change,
  armOf: ArmOf,
): { hit: FieldChange | null; mismatch: ClaimMismatch | null } {
  // A note the turn changed may be claimed by its anchor, with its text or anything as `now`.
  if (sides.some((s) => noteNamed(s.notes, c.anchor) !== undefined))
    return { hit: null, mismatch: null };
  for (const s of sides) {
    const f = claimedField(s.view.state.model, c.anchor);
    if (f === null) continue;
    const hit = s.changes.find((x) => x.field.anchor === f.anchor) ?? null;
    if (hit === null) return { hit, mismatch: { kind: "claimed_not_changed", anchor: c.anchor } };
    if (c.now.trim() === "" || holdsNow(f, s.view.state.model, c.now, armOf(s.view)))
      return { hit, mismatch: null };
    return { hit, mismatch: { kind: "claimed_text_not_in_block", anchor: f.anchor, now: c.now } };
  }
  return { hit: null, mismatch: { kind: "claimed_not_changed", anchor: c.anchor } };
}

/** Each field a script computes from a changed field, which the claim must list in unverified. */
function undisclosedScripts(
  claim: TurnClaim,
  view: PdfView,
  changes: readonly FieldChange[],
): ClaimMismatch[] {
  const told = "unverified" in claim ? claim.unverified.join("\n") : "";
  const said = (f: FieldModel): boolean =>
    told.includes(f.anchor) ||
    told.includes(f.fullName) ||
    (f.label.text !== null && told.includes(f.label.text));
  return notComputedBy(view.state.model, new Set(changes.map((x) => x.field.anchor)))
    .filter((f) => !said(f))
    .map((f) => ({ kind: "not_computed_not_disclosed" as const, at: f.anchor }));
}

export function judgePdfClaim(j: Judging, armOf: ArmOf): ClaimMismatch[] {
  const { claim } = j;
  const sides: Side[] = j.drafts.map(({ view }) => ({
    view,
    changes: changesOf(view, armOf(view)),
    notes: notesOf(view, armOf(view)),
  }));
  const changed = sides.some((s) => s.changes.length > 0 || s.notes.length > 0);
  const landed = j.drafts.reduce((n, d) => n + d.ledger.landed, 0);
  const out: ClaimMismatch[] = [];
  if ((claim.outcome === "edited") !== changed)
    out.push({ kind: "outcome_contradicts_receipts", claimed: claim.outcome, landed });
  if (claim.outcome === "edited") {
    const claimed = new Set<FieldChange>();
    for (const c of claim.changes) {
      const r = judgeChange(sides, c, armOf);
      if (r.hit !== null) claimed.add(r.hit);
      if (r.mismatch !== null) out.push(r.mismatch);
    }
    for (const s of sides)
      for (const x of s.changes)
        if (x.by === "named" && !claimed.has(x))
          out.push({ kind: "changed_not_claimed", anchor: x.field.anchor });
  }
  if (claim.outcome === "edited" || claim.outcome === "no_change")
    for (const s of sides) out.push(...undisclosedScripts(claim, s.view, s.changes));
  out.push(
    ...gapMismatches(
      claim.notDone,
      j.drafts.map((d) => d.ledger),
    ),
  );
  if (claim.outcome === "declined" && claim.why === "not_found" && !j.searchedAbsent)
    out.push({ kind: "absence_without_search" });
  return out;
}

/** Each field a fill of the turn changed and each note it changed, with the value a claim's `now` copies. */
export function pdfNetChanges(
  view: PdfView,
  arm: PdfViewSwitches,
): { readonly anchor: string; readonly now: string | null }[] {
  return [
    ...changesOf(view, arm)
      .filter((x) => x.by === "named")
      .map((x) => ({ anchor: x.field.anchor as string, now: nowText(x.after) })),
    ...notesOf(view, arm).map((n) => ({
      anchor: n.anchor as string,
      now: n.change === "removed" ? null : n.text,
    })),
  ];
}

/** A field's value as a claim names it, for the kernel to tell which draft holds a claimed anchor. */
export function pdfLineText(view: PdfView, target: string, arm: PdfViewSwitches): string | null {
  const n = noteNamed(notesOf(view, arm), target);
  if (n !== undefined) return n.text ?? "";
  const f = claimedField(view.state.model, target);
  return f === null ? null : nowText(shownValue(f, view.state.model, arm));
}
