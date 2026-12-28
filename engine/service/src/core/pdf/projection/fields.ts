// A field as both views print it: its kind, the facts a fill needs (hidden, read-only, locked, length, format or
// calculation, required), its choices and its value. fb names a calculation's sources by their labels' item
// numbers, plain by anchor; plain holds no printed word at all, so no renderer can print one: no label, no button
// words, no tooltip.
import type {
  CalcExpr,
  FieldFormat,
  FieldLabel,
  FieldLine,
  FieldModel,
  PdfViewSwitches,
} from "@agentic-office/contracts";
import { ONE_LAYER, plural } from "@agentic-office/contracts/pdf-view";
import type { AnchorId } from "@agentic-office/types";
import { NO_TEMPLATE_FIELD } from "../form/index.ts";
import type { PdfModel } from "../read/index.ts";
import { isBox, shownValue } from "./shown.ts";

/**
 * How every result names a field in the arm's view: its printed label in fb, else its full name; always its full name
 * in plain. The core fills a refusal's label slot and a render mark's name with it.
 */
export const viewName = (f: FieldModel, arm: PdfViewSwitches): string =>
  arm.view === "plain" ? f.fullName : (f.label.text ?? f.fullName);

/** The label plain holds in place of the printed one. */
export const NO_LABEL: FieldLabel = {
  text: null,
  source: "name",
  sure: true,
  alsoTooltip: null,
  hint: null,
};

/** A multiline box's lines at its /DA size times 1.15, less 4 pt of border (inferred). */
function textKind(f: FieldModel): string {
  if (f.flags.password) return "text, hidden as typed";
  if (f.flags.fileSelect) return "a file's path";
  if (f.flags.richText) return "rich text";
  if (f.flags.comb && f.maxLen !== null) return `text in ${f.maxLen} boxes`;
  if (!f.flags.multiline) return "text";
  const w = f.widgets[0];
  const size = w?.look.size ?? 0;
  if (w === undefined || size <= 0) return "text, several lines";
  const n = Math.floor((w.rect.bottom - w.rect.top - 4) / (size * 1.15));
  return n >= 3 ? "text, several lines" : n === 2 ? "text, 2 lines" : "text, wraps";
}

export function kindOf(f: FieldModel): string {
  if (isBox(f)) return "checkbox";
  switch (f.kind) {
    case "text":
      return textKind(f);
    case "radio":
      return "one of (buttons)";
    case "combo":
      return f.flags.editable ? "one of (drop-down, or type)" : "one of (drop-down)";
    case "list":
      return f.flags.multiSelect ? "several of (list)" : "one of (list)";
    case "signature":
      return "signature";
    case "push_button":
      return "button";
    case "checkbox":
      return "one of (boxes)";
  }
}

const SPECIAL = {
  zip: "99999",
  zip4: "99999-9999",
  phone: "(999) 999-9999",
  ssn: "999-99-9999",
} as const;

export function formatText(f: FieldFormat): string {
  switch (f.f) {
    case "number":
      return f.currency === null
        ? `number with ${f.decimals} decimals`
        : `${f.currency} with ${f.decimals} decimals`;
    case "percent":
      return `percent with ${f.decimals} decimals`;
    case "date":
    case "time":
      return `format ${f.pattern}`;
    case "mask":
      return `format ${f.mask}`;
    case "script":
      return "format by a script, not checked here";
    case "zip":
    case "zip4":
    case "phone":
    case "ssn":
      return `format ${SPECIAL[f.f]}`;
  }
}

const FN_WORDS = {
  SUM: "sum",
  PRD: "product",
  AVG: "average",
  MIN: "smallest",
  MAX: "largest",
} as const;
/** A label's item number: "7a" of "7a. Wages". */
const ITEM = /^(\(?\d{1,3}[a-z]{0,2}\)?|[A-Z]\b)[.:)]?\s/u;

function andList(xs: readonly string[]): string {
  return xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;
}

/** A field's name as a source: its label's item number, else its label; null without a label. */
const wordOf = (f: FieldModel): string | null => {
  const text = f.label.text;
  return text === null ? null : (ITEM.exec(text)?.[1] ?? `"${text}"`);
};

/**
 * Each source's name: its label's item number, else its label; its anchor in plain, without a label, or when another
 * field of the form would read alike, so each name is one field's.
 */
function sourceNames(
  of: readonly AnchorId[],
  byAnchor: ReadonlyMap<AnchorId, FieldModel>,
  arm: PdfViewSwitches,
): ReadonlyMap<AnchorId, string> {
  const fields = [...byAnchor.values()];
  const shared = (w: string): boolean => fields.filter((f) => wordOf(f) === w).length > 1;
  return new Map(
    of.map((a) => {
      const f = byAnchor.get(a);
      const w = arm.view === "plain" || f === undefined ? null : wordOf(f);
      return [a, w === null || shared(w) ? `{${a}}` : w] as const;
    }),
  );
}

const OPS = { "+": "+", "-": "−", "*": "×", "/": "÷" } as const;

/** An expression in words: a sum of fields alone as "sum of", else the arithmetic with the sources' names. */
function expressionWords(e: CalcExpr, names: ReadonlyMap<AnchorId, string>): string {
  const terms = (x: CalcExpr): AnchorId[] | null =>
    x.t === "ref" ? [x.a] : x.t === "op" && x.op === "+" ? both(terms(x.l), terms(x.r)) : null;
  const both = (l: AnchorId[] | null, r: AnchorId[] | null): AnchorId[] | null =>
    l === null || r === null ? null : [...l, ...r];
  const summed = terms(e);
  if (summed !== null && summed.length > 1)
    return `sum of ${andList(summed.map((a) => names.get(a) ?? `{${a}}`))}`;
  const say = (x: CalcExpr, inner: boolean): string => {
    if (x.t === "num") return String(x.v);
    if (x.t === "ref") return names.get(x.a) ?? `{${x.a}}`;
    if (x.t === "neg") return `−${say(x.e, true)}`;
    const text = `${say(x.l, true)} ${OPS[x.op]} ${say(x.r, true)}`;
    return inner ? `(${text})` : text;
  };
  return say(e, false);
}

function calcText(
  f: FieldModel,
  byAnchor: ReadonlyMap<AnchorId, FieldModel>,
  arm: PdfViewSwitches,
): string | null {
  const c = f.calc;
  if (c === null) return null;
  if (c.kind === "script") return "computed by a script this tool does not run";
  const names = sourceNames(c.of, byAnchor, arm);
  if (c.kind === "expression") return `${expressionWords(c.expr, names)}, computed by the tools`;
  const of = andList(c.of.map((a) => names.get(a) ?? `{${a}}`));
  return `${FN_WORDS[c.fn]} of ${of}, computed by the tools`;
}

/**
 * A hybrid form's field bound to no data, by design or since no template field names it: its value reaches no viewer
 * that draws from XFA. A field whose node the rules cannot find is not filled.
 */
function xfaFacts(f: FieldModel, hybrid: boolean): string[] {
  const n = f.xfaNode;
  if (n.kind === "unresolved" && n.why !== NO_TEMPLATE_FIELD)
    return ["not fillable here: its node in the XFA data is not found"];
  const placeless = (hybrid && n.kind === "none") || n.kind === "unresolved";
  const written =
    f.kind !== "push_button" && f.kind !== "signature" && !f.flags.readOnly && f.calc === null;
  return placeless && written ? [ONE_LAYER] : [];
}

/** A text field that holds the form's own default (/DV), as a box exported with its prompt as its value: it prints. */
const holdsDefault = (f: FieldModel): boolean =>
  f.kind === "text" &&
  f.value.v === "text" &&
  f.value.text.trim() !== "" &&
  f.defaultValue?.v === "text" &&
  f.defaultValue.text === f.value.text;

function factsOf(
  f: FieldModel,
  byAnchor: ReadonlyMap<AnchorId, FieldModel>,
  arm: PdfViewSwitches,
  hybrid: boolean,
): string[] {
  const calc = calcText(f, byAnchor, arm);
  const limit =
    f.kind === "text" && !f.flags.comb && f.maxLen !== null
      ? [`at most ${plural(f.maxLen, "character")}`]
      : [];
  const unbound = xfaFacts(f, hybrid);
  return [
    ...(f.widgets.length === 0 ? ["hidden: no widget on any page"] : []),
    ...(f.widgets.some((w) => w.visible !== "yes") ? ["hidden"] : []),
    ...(f.flags.readOnly ? ["read-only"] : []),
    ...(f.lockedBy.length > 0 ? ["locked by a signature"] : []),
    ...limit,
    ...(calc !== null ? [calc] : f.format === null ? [] : [formatText(f.format)]),
    ...(f.flags.required ? ["required"] : []),
    ...(holdsDefault(f) ? ["prints the form's default text"] : []),
    ...unbound,
  ];
}

/** The page number of a field's first widget, 1-based; a field with no widget on a page is listed on page 1. */
export function pageOf(f: FieldModel, model: PdfModel): number {
  const key = f.widgets[0]?.page;
  return Math.max(1, model.pages.findIndex((p) => p.key === key) + 1);
}

export function fieldLine(
  f: FieldModel,
  model: PdfModel,
  byAnchor: ReadonlyMap<AnchorId, FieldModel>,
  arm: PdfViewSwitches,
): FieldLine {
  const plain = arm.view === "plain";
  const buttons = f.kind === "radio" || f.kind === "checkbox";
  // A radio's buttons, and a checkbox field's boxes that turn on under different names, are chosen by state.
  const states = f.kind === "radio" || (f.kind === "checkbox" && !isBox(f));
  return {
    anchor: f.anchor,
    fullName: f.fullName,
    label: plain ? NO_LABEL : f.label,
    kind: kindOf(f),
    facts: factsOf(f, byAnchor, arm, model.form?.xfa.kind === "hybrid"),
    choices: plain && buttons ? [] : f.choices,
    shown: shownValue(f, model, arm),
    ...(f.kind === "text" && f.value.v === "text" && (f.flags.multiline ? /[\r\n]|\\n/u : /[\r\n]/u).test(f.value.text) ? { text: f.value.text } : {}),
    states: states ? f.choices.map((c) => c.export) : [],
    page: pageOf(f, model),
    rect: f.widgets.length === 1 ? (f.widgets[0]?.rect ?? null) : null,
  };
}
