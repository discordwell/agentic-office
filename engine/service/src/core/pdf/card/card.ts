// The PDF's change card and turn-statement changes: computed from the base and the draft, never from the claim. It
// counts what a person counts: the fields filled and the boxes ticked or unticked by their names, the totals the tools
// recomputed, the fields a script computes that were not, the revision added, each signature intact before and after,
// the second layer, and what the readers showed. It says nothing about what was not checked unless a check could not
// run.
import type {
  NotDone,
  PdfCard,
  PdfChangedUnit,
  PdfViewSwitches,
  TurnLedger,
} from "@agentic-office/contracts";
import type { AnchorId, DraftRev, ToolActor } from "@agentic-office/types";
import type { PdfModel } from "../read/index.ts";
import { fieldChanges, notComputedBy, type FieldChange } from "./changes.ts";
import { noteChanges } from "../notes/index.ts";

/** Why a script's field is not computed, in the card's words. */
export const SCRIPT_NOT_RUN = "a script Acrobat runs when the form opens";

export interface CardInput {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly base: PdfModel;
  readonly now: PdfModel;
  readonly named: ReadonlySet<AnchorId>;
  /** The update holds a write: the saved file gains one revision. */
  readonly updated: boolean;
  readonly actor: ToolActor;
  readonly ledger: TurnLedger;
  readonly view: PdfViewSwitches;
  /** Both readers' read-back of the draft's update, as its last check measured it. */
  readonly shownBy: PdfCard["shownBy"];
  /** Checks that should have run and could not. */
  readonly notChecked: readonly string[];
}

function notDone(ledger: TurnLedger): NotDone[] {
  return [
    ...ledger.openRefusals.map((refusal): NotDone => ({ kind: "refused", refusal })),
    ...ledger.displaced.map((op): NotDone => ({ kind: "displaced", op })),
    ...ledger.unknownCalls.map((call): NotDone => ({ kind: "unknown", call })),
  ];
}

const labelOf = (c: FieldChange, view: PdfViewSwitches): string | null =>
  view.view === "plain" ? null : c.field.label.text;

/** The signatures intact at open and still intact in the draft: only those read "kept". */
function keptSignatures(c: CardInput): PdfCard["signatures"] {
  const intactAtOpen = new Set(
    c.base.signatures.filter((s) => s.digest === "intact").map((s) => s.key),
  );
  return c.now.signatures
    .filter((s) => s.digest === "intact" && intactAtOpen.has(s.key))
    .map((s) => ({ sig: s.key, signer: s.signer, state: "kept" as const, stampRemoved: false }));
}

export function pdfCard(c: CardInput): PdfCard {
  const changes = fieldChanges({ base: c.base, draft: c.now, named: c.named, view: c.view });
  const named = changes.filter((x) => x.by === "named");
  const boxes = named.filter((x) => x.field.kind === "checkbox");
  const computed = changes.filter(
    (x) => x.by === "consequence" && x.field.calc !== null && x.field.calc.kind !== "script",
  );
  const touched = new Set(changes.map((x) => x.field.anchor));
  const notes = noteChanges(c.base, c.now, c.view);
  const x = c.now.form?.xfa;
  return {
    format: "pdf",
    doc: c.doc,
    draft: c.draft,
    filled: named
      .filter((f) => f.field.kind !== "checkbox")
      .map((f) => ({
        anchor: f.field.anchor,
        label: labelOf(f, c.view),
        fullName: f.field.fullName,
        after: f.after,
        actor: c.actor,
      })),
    ticked: boxes.map((f) => ({
      anchor: f.field.anchor,
      label: labelOf(f, c.view),
      fullName: f.field.fullName,
      checked: f.field.value.v === "state" && f.field.value.on,
      actor: c.actor,
    })),
    computed: computed.map((f) => ({
      anchor: f.field.anchor,
      label: labelOf(f, c.view),
      after: f.after,
    })),
    notComputed: notComputedBy(c.now, touched).map((f) => ({
      anchor: f.anchor,
      label: c.view.view === "plain" ? null : f.label.text,
      why: SCRIPT_NOT_RUN,
    })),
    notes: notes.map(
      (n) => `note ${n.change} on page ${n.page}${n.on === null ? "" : `, on ${n.on}`}`,
    ),
    pages: [],
    marksWaiting: 0,
    revisionsAdded: c.updated && changes.length + notes.length > 0 ? 1 : 0,
    write: "appended",
    signatures: keptSignatures(c),
    secondLayer: x?.kind === "hybrid" && changes.length > 0 ? "in_step" : "none",
    shownBy: c.shownBy,
    notDone: notDone(c.ledger),
    notChecked: c.notChecked,
  };
}

/** The turn statement's changes: each field the turn changed, the fills' own and the totals with them. */
export function pdfChanges(
  c: Pick<CardInput, "base" | "now" | "named" | "view" | "actor">,
): PdfChangedUnit[] {
  return fieldChanges({ base: c.base, draft: c.now, named: c.named, view: c.view }).map((f) => ({
    change: "field",
    anchor: f.field.anchor,
    before: f.before,
    after: f.after,
    actor: c.actor,
  }));
}
