// pdf.fill's items as the core's fill ops: a field named by its anchor, by its full name (field_by_name), or in arm
// pdf-label by its printed label through the one label matcher, which must hit exactly one field; a checkbox's words
// read as on or off (checkbox_word); a number as its text; a list as the choices named. Every input the types allow
// either resolves or is a typed refusal naming the item.
import type {
  FieldModel,
  PdfArmSwitches,
  PdfFillInput,
  PdfFillItem,
  PdfReceiptNote,
  PdfViewSwitches,
  RefusalReason,
} from "@agentic-office/contracts";
import { PDF_MAX_OPS } from "@agentic-office/contracts";
import {
  checkAnchor,
  nearestIssued,
  type AnchorId,
  type FillValue,
} from "@agentic-office/types";
import { matchLabel, wordsOf } from "../form/index.ts";
import { isBox, viewName } from "../projection/index.ts";
import type { PdfModel } from "../read/index.ts";
import { fold } from "./values.ts";
import { refused, type FillOp, type FillRefused } from "./types.ts";

export interface Resolved {
  readonly ok: true;
  readonly ops: readonly FillOp[];
  readonly notes: readonly PdfReceiptNote[];
}

const ON_WORDS = new Set(["yes", "x", "checked", "on", "true"]);
const OFF_WORDS = new Set(["no", "off", "", "false", "unchecked"]);

const issue = (i: number, key: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    { path: `fields[${i}]${key === "" ? "" : `.${key}`}`, problem, expected, didYouMean: null },
  ],
});

function closest(
  fields: readonly FieldModel[],
  given: string,
  view: PdfViewSwitches,
): RefusalReason {
  const want = fold(given);
  const scored = fields
    .map((f) => {
      const name = fold(f.fullName);
      const label = fold(f.label.text ?? "");
      const score = name.includes(want) || (label !== "" && label.includes(want)) ? 2 : 0;
      return {
        f,
        score: score + (fold(f.fullName.split(".").at(-1) ?? "").includes(want) ? 1 : 0),
      };
    })
    .filter((x) => x.score > 0)
    .sort((a, b) => b.score - a.score)
    .slice(0, 3);
  return {
    code: "field_not_found",
    given,
    closest: scored.map(({ f }) => ({
      anchor: f.anchor,
      label: view.view === "plain" ? null : f.label.text,
      name: f.fullName,
    })),
  };
}

/** A field named by anchor or full name. */
export function byField(
  fields: readonly FieldModel[],
  given: string,
  view: PdfViewSwitches,
): { field: FieldModel; note: PdfReceiptNote | null } | RefusalReason {
  const parsed = checkAnchor(given);
  const named = fields.find((f) => f.fullName === given.trim());
  if (parsed.ok) {
    const hit = fields.find((f) => f.anchor === parsed.anchor);
    if (hit !== undefined) return { field: hit, note: null };
  }
  if (named !== undefined)
    return {
      field: named,
      note: {
        note: "pdf_repaired",
        target: named.anchor,
        sent: given,
        stored: named.anchor,
        rule: "field_by_name",
      },
    };
  if (!parsed.ok && parsed.reason !== "bad_length") {
    const byAnchor = new Map(fields.map((f) => [f.anchor, f]));
    return {
      code: "anchor_malformed",
      given,
      why: parsed.reason,
      didYouMean: nearestIssued(given, new Set(byAnchor.keys()), 3).flatMap((anchor) => {
        const f = byAnchor.get(anchor);
        return f === undefined ? [] : [{ anchor, text: viewName(f, view), why: "typo" as const }];
      }),
    };
  }
  return closest(fields, given, view);
}

function sectionOf(model: PdfModel, a: AnchorId): string | null {
  return model.form?.sections.find((s) => s.fields.includes(a))?.title ?? null;
}

function pageOf(model: PdfModel, f: FieldModel): number {
  const key = f.widgets[0]?.page;
  return model.pages.findIndex((p) => p.key === key) + 1;
}

/** A field named by its printed label: exactly one hit. */
function byLabel(
  model: PdfModel,
  fields: readonly FieldModel[],
  label: string,
): FieldModel | RefusalReason {
  const hits = matchLabel(
    label,
    fields.map((f) => ({
      anchor: f.anchor,
      label: f.label,
      section: sectionOf(model, f.anchor),
      tooltip: f.tooltip,
    })),
  );
  const found = hits.flatMap((a) => fields.filter((f) => f.anchor === a));
  if (found.length === 1 && found[0] !== undefined) return found[0];
  if (found.length > 1)
    return {
      code: "field_label_ambiguous",
      label,
      matches: found.map((f) => ({
        anchor: f.anchor,
        label: f.label.text ?? f.fullName,
        section: sectionOf(model, f.anchor),
        page: pageOf(model, f),
      })),
    };
  const want = new Set(wordsOf(label));
  const near = fields
    .map((f) => ({ f, n: wordsOf(f.label.text ?? "").filter((w) => want.has(w)).length }))
    .filter((x) => x.n > 0)
    .sort((a, b) => b.n - a.n)
    .slice(0, 3);
  return {
    code: "field_label_not_found",
    label,
    closest: near.map(({ f }) => ({ anchor: f.anchor, label: f.label.text ?? f.fullName })),
  };
}

/** The value as the core's fill takes it, and the checkbox_word repair it made. */
function valueOf(f: FieldModel, item: PdfFillItem): { value: FillValue; word: boolean } {
  const v = item.value;
  if (v === null) return { value: { t: "clear" }, word: false };
  if (typeof v === "boolean") return { value: { t: "check", on: v }, word: false };
  if (typeof v === "number") return { value: { t: "text", text: String(v) }, word: false };
  if (typeof v !== "string") return { value: { t: "choose", exports: [...v] }, word: false };
  // Boxes of one field that turn on under different names take a choice by its words ("Yes", "No"), as a radio does.
  if (f.kind !== "checkbox" || !isBox(f)) return { value: { t: "text", text: v }, word: false };
  const w = fold(v);
  const states = f.widgets.flatMap((x) => (x.onState === null ? [] : [fold(x.onState.slice(1))]));
  if (ON_WORDS.has(w) || states.includes(w)) return { value: { t: "check", on: true }, word: true };
  if (OFF_WORDS.has(w)) return { value: { t: "check", on: false }, word: true };
  return { value: { t: "text", text: v }, word: false };
}

const expectOf = (e: PdfFillItem["expect"]): string | boolean | null =>
  e === undefined ? null : typeof e === "number" ? String(e) : e;

/** The target of one item, or why it names none. */
function target(
  model: PdfModel,
  fields: readonly FieldModel[],
  item: PdfFillItem,
  i: number,
  arm: { readonly view: PdfViewSwitches; readonly targets: PdfArmSwitches["targets"] },
): { field: FieldModel; note: PdfReceiptNote | null } | RefusalReason {
  const field = typeof item.field === "string" ? item.field : null;
  const label = typeof item.label === "string" ? item.label : null;
  if ((field === null) === (label === null))
    return issue(
      i,
      "",
      "give exactly one of `field` and `label`",
      "`field`, an {anchor} or full name",
    );
  if (label !== null && arm.targets !== "anchor_or_label")
    return issue(
      i,
      "label",
      "this arm names fields by anchor",
      "`field`, an {anchor} from pdf_read",
    );
  if (label !== null) {
    const hit = byLabel(model, fields, label);
    return "code" in hit ? hit : { field: hit, note: null };
  }
  return byField(fields, field ?? "", arm.view);
}

/** Every item of a pdf.fill call as a fill op, or the first that cannot be one; a batch holds 1 to PDF_MAX_OPS. */
export function resolveFill(
  model: PdfModel,
  input: PdfFillInput,
  arm: { readonly view: PdfViewSwitches; readonly targets: PdfArmSwitches["targets"] },
): Resolved | FillRefused {
  if (input.fields.length > PDF_MAX_OPS)
    return refused({
      code: "limit_exceeded",
      limit: "ops_per_call",
      max: PDF_MAX_OPS,
      got: input.fields.length,
    });
  const fields = model.form?.fields ?? [];
  const ops: FillOp[] = [];
  const notes: PdfReceiptNote[] = [];
  for (const [i, item] of input.fields.entries()) {
    const t = target(model, fields, item, i, arm);
    if ("code" in t) return refused(t, i);
    if (t.note !== null) notes.push(t.note);
    const { value, word } = valueOf(t.field, item);
    if (word && value.t === "check")
      notes.push({
        note: "pdf_repaired",
        target: t.field.anchor,
        sent: String(item.value),
        stored: value.on ? "checked" : "not checked",
        rule: "checkbox_word",
      });
    ops.push({ op: "fill", field: t.field.anchor, value, expect: expectOf(item.expect) });
  }
  return { ok: true, ops, notes };
}
