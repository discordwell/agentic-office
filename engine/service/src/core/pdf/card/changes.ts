// What a PDF turn changed, read from the base and the draft and never from a claim: each field whose stored value
// differs, as the form view shows it before and after. A field a fill named is the turn's own change; a total the
// tools recomputed and a field that shares a filled field's XFA node changed because of one, so a claim may name it
// and need not.
import type { FieldModel, PdfViewSwitches } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { storedOf, storedText } from "../fill/index.ts";
import { shownValue } from "../projection/index.ts";
import type { PdfModel } from "../read/index.ts";

export interface FieldChange {
  /** As the draft holds it. */
  readonly field: FieldModel;
  readonly before: string;
  readonly after: string;
  /** "named": a fill of the turn names it; "consequence": a total or an XFA sharer. */
  readonly by: "named" | "consequence";
}

export interface TurnSides {
  readonly base: PdfModel;
  readonly draft: PdfModel;
  /** The fields the turn's live fills name. */
  readonly named: ReadonlySet<AnchorId>;
  readonly view: PdfViewSwitches;
}

/** Every field whose stored value the turn changed, in the form's order. */
export function fieldChanges(t: TurnSides): FieldChange[] {
  const was = new Map((t.base.form?.fields ?? []).map((f) => [f.anchor, f]));
  return (t.draft.form?.fields ?? []).flatMap((f) => {
    const old = was.get(f.anchor);
    if (old === undefined || storedText(storedOf(old)) === storedText(storedOf(f))) return [];
    return [
      {
        field: f,
        before: shownValue(old, t.base, t.view),
        after: shownValue(f, t.draft, t.view),
        by: t.named.has(f.anchor) ? ("named" as const) : ("consequence" as const),
      },
    ];
  });
}

/** A shown value as a claim's `now` copies it: a typed text without its quotes. */
export const nowText = (shown: string): string =>
  /^".*"$/su.test(shown) ? shown.slice(1, -1) : shown;

/** The script fields that read a changed field: the tools never run them, so a claim lists them as unverified. */
export function notComputedBy(draft: PdfModel, changed: ReadonlySet<AnchorId>): FieldModel[] {
  return (draft.form?.fields ?? []).filter(
    (f) => f.calc?.kind === "script" && f.calc.mentions.some((m) => changed.has(m)),
  );
}
