// What a fill stores and draws, by kind: text through its format, its line rule, its comb or /MaxLen; a checkbox's
// on-state or Off; a radio's chosen state; a choice's exports, or an editable drop-down's own text. Each refusal
// names what the field takes. A value is never stored that the field's own keystroke would refuse, and a value with
// two readings is refused with both.
import type {
  ChoiceOption,
  FieldFormat,
  FieldModel,
  PdfRepairRule,
  RefusalReason,
} from "@agentic-office/contracts";
import { foldLookalikes } from "@agentic-office/contracts/fold";
import type { FillValue } from "@agentic-office/types";
import { drawnValue } from "../projection/index.ts";
import type { Drawing } from "./appearance.ts";
import { digitsOnly, formatValue } from "./formats.ts";
import { marksOf, printedDigits, unambiguous } from "./numbers.ts";
import { sameStored, type Stored } from "./types.ts";

/** A corrected call, as value_format carries its readings. */
export type Reading = Extract<RefusalReason, { readonly code: "value_format" }>["readings"][number];
export interface Valued {
  readonly ok: true;
  readonly stored: Stored;
  readonly drawing: Drawing | null;
  readonly repaired: { readonly rule: PdfRepairRule; readonly sent: string } | null;
}
export type ValueRead = Valued | { readonly ok: false; readonly reason: RefusalReason };

/** How a refusal names a field, and how a reading becomes a corrected call. */
export interface ValueContext {
  readonly label: string | null;
  readonly reading: (value: string) => Reading;
  readonly asGiven?: true;
}

export const fold = (s: string): string => foldLookalikes(s.trim()).folded.toLowerCase();
const bare = (state: string): string => state.replace(/^\//u, "");

/** A text's words, folded, in order of their letters: a caption read in a wrong order holds the same. */
const wordSet = (s: string): string =>
  fold(s)
    .split(/\s+/u)
    .filter((w) => w !== "")
    .sort()
    .join(" ");

/**
 * The choice a sent text names, by its shown text or its export value, folded, else by the shown text's words in any
 * order; null when none or several do.
 */
export function choiceNamed(choices: readonly ChoiceOption[], sent: string): ChoiceOption | null {
  const want = fold(sent);
  const one = (hits: readonly ChoiceOption[]): ChoiceOption | null =>
    new Set(hits.map((c) => c.export)).size === 1 ? (hits[0] ?? null) : null;
  const hits = choices.filter((c) => fold(c.shown) === want || fold(bare(c.export)) === want);
  if (hits.length > 0) return one(hits);
  const words = wordSet(sent);
  return one(
    choices.filter((c) => wordSet(c.shown) === words || wordSet(bare(c.export)) === words),
  );
}

const exact = (choices: readonly ChoiceOption[], sent: string): ChoiceOption | null =>
  choices.find((c) => c.export === sent) ?? choiceNamed(choices, sent);

const notAChoice = (f: FieldModel, cx: ValueContext, sent: string): ValueRead => ({
  ok: false,
  reason: {
    code: "value_not_a_choice",
    field: f.anchor,
    label: cx.label,
    sent,
    choices: f.choices,
  },
});

export const sentText = (v: FillValue): string => {
  if (v.t === "text") return v.text;
  if (v.t === "number") return String(v.value);
  if (v.t === "check") return v.on ? "checked" : "unchecked";
  return v.t === "choose" ? v.exports.join(", ") : "null";
};

const done = (stored: Stored, drawing: Drawing | null): Valued => ({
  ok: true,
  stored,
  drawing,
  repaired: null,
});

function formatRefusal(
  f: FieldModel,
  cx: ValueContext,
  sent: string,
  r: { format: string; readings: readonly string[]; example: string },
): ValueRead {
  return {
    ok: false,
    reason: {
      code: "value_format",
      field: f.anchor,
      label: cx.label,
      format: r.format,
      sent,
      readings: r.readings.map(cx.reading),
      example: r.example,
    },
  };
}

/** A line break in a one-line field: its one reading is the lines joined by a space. */
function lineRule(f: FieldModel, cx: ValueContext, text: string): ValueRead | null {
  if (f.flags.multiline || !/[\r\n]/u.test(text)) return null;
  const one = text
    .split(/\r\n|\r|\n/u)
    .map((s) => s.trim())
    .filter((s) => s !== "")
    .join(" ");
  return formatRefusal(f, cx, text, { format: "one line", readings: [one], example: one });
}

/**
 * Spaces and dashes taken out of a digits-only value too long for its comb, or for the /MaxLen of a field whose format
 * is digits (comb_stripped). A field with no format and no comb keeps what was sent.
 */
function combStripped(f: FieldModel, text: string): string | null {
  if (f.maxLen === null || Array.from(text).length <= f.maxLen) return null;
  if (!digitsOnly(f.format) && !(f.format === null && f.flags.comb)) return null;
  if (!/^[\d\s-]+$/u.test(text)) return null;
  const digits = text.replace(/[\s-]/gu, "");
  return digits.length <= f.maxLen ? digits : null;
}

/** The formats that store a number's digits: AFNumber, AFPercent and AFSpecial's, a mask of digits among them. */
const NUMBER_FORMATS: ReadonlySet<FieldFormat["f"]> = new Set([
  "number",
  "percent",
  "zip",
  "zip4",
  "phone",
  "ssn",
]);
const WORD = /\p{L}[\p{L}.'’-]*/gu;
/** A currency sign that stands for the unit of an answer, not one inside an amount the label quotes ("£500"). */
const UNIT = /\p{Sc}(?!\s*\d)/u;

/** What a field asks for when it asks for a number: its format's words, or the currency its own words show. */
function numberAsked(f: FieldModel, sent: string): { format: string; example: string } | null {
  const format = f.format;
  if (format === null) {
    const sign = UNIT.exec([f.label.text, f.label.hint, f.tooltip].join(" "))?.[0];
    return sign === undefined
      ? null
      : { format: `an amount in ${sign}, as its label shows`, example: "1240" };
  }
  if (!NUMBER_FORMATS.has(format.f) && !(format.f === "mask" && digitsOnly(format))) return null;
  const read = formatValue(sent, format, f.maxLen);
  return read.ok ? { format: "a number", example: "1240" } : read;
}

/**
 * Words sent with a number to a field whose format stores a number, or whose label, hint or tooltip shows a currency
 * sign: refused, with the number alone as the example and the words named. A qualifier such as "about" goes in words,
 * in a text field of the form or in the reply; a field that asks for an amount holds the plain number.
 */
function wordsInNumber(f: FieldModel, cx: ValueContext, sent: string): ValueRead | null {
  const words = sent.match(WORD);
  const asked = words === null ? null : numberAsked(f, sent);
  if (words === null || asked === null) return null;
  const bare = sent
    .replace(WORD, " ")
    .replace(/\(\s*\)/gu, " ")
    .replace(/\s+/gu, " ")
    .trim();
  const plain = f.format === null ? null : formatValue(bare, f.format, f.maxLen);
  const number = plain === null ? (/\d/u.test(bare) ? bare : null) : plain.ok ? plain.stored : null;
  return {
    ok: false,
    reason: {
      code: "value_format",
      field: f.anchor,
      label: cx.label,
      format: asked.format,
      sent,
      readings: [],
      example: number ?? asked.example,
      words: words.join(" "),
    },
  };
}

/**
 * Letters as they are drawn: each with its accent as one letter, as typefaces hold them, and every kind of blank as the
 * plain one, which every typeface has.
 */
const drawnLetters = (text: string): string => text.normalize("NFC").replace(/[\t\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]/gu, " ");

/** A number as a person writes it in the field, so that it reads one way there. */
function numberText(f: FieldModel, value: number): string {
  const text = value.toLocaleString("en-US", { useGrouping: false, maximumFractionDigits: 20 });
  const n = printedDigits(text);
  return n === null || f.format?.f !== "number" ? text : unambiguous(n, marksOf(f.format.separators).point);
}

/** Whether a new value is the one the field has: a number is, however many noughts end it. */
export function sameValue(f: FieldModel, a: Stored, b: Stored): boolean {
  if (sameStored(a, b)) return true;
  if (f.format?.f !== "number" || a.k !== "text" || b.k !== "text") return false;
  const { point } = marksOf(f.format.separators);
  const plain = (t: string): string => (t.includes(point) ? t.replace(/0+$/u, "").replace(/[.,]$/u, "") : t);
  return a.text !== "" && plain(a.text) === plain(b.text);
}

/** A stored text as its widgets draw it: as its format shows it, in red where the format shows a negative so. */
export function textDrawing(stored: string, format: FieldFormat | null): Drawing {
  const { text, red } = drawnValue(stored, format);
  return { kind: "text", text: drawnLetters(text), ...(red ? { red } : {}) };
}

export function textValue(f: FieldModel, cx: ValueContext, sent: string): ValueRead {
  const line = lineRule(f, cx, sent);
  if (line !== null) return line;
  const words = cx.asGiven === true && f.format === null ? null : wordsInNumber(f, cx, sent);
  if (words !== null) return words;
  let text = sent;
  let rule: PdfRepairRule | null = null;
  const stripped = combStripped(f, text);
  if (stripped !== null) [text, rule] = [stripped, "comb_stripped"];
  if (f.format !== null && text !== "") {
    const read = formatValue(text, f.format, f.maxLen);
    if (!read.ok) return formatRefusal(f, cx, sent, read);
    if (read.rule !== null) [text, rule] = [read.stored, read.rule];
  }
  const got = Array.from(text).length;
  if (f.maxLen !== null && got > f.maxLen)
    return {
      ok: false,
      reason: { code: "value_too_long", field: f.anchor, label: cx.label, max: f.maxLen, got },
    };
  return {
    ok: true,
    stored: { k: "text", text },
    drawing: textDrawing(text, f.format),
    repaired: rule === null ? null : { rule, sent },
  };
}

function checkboxValue(f: FieldModel, cx: ValueContext, v: FillValue): ValueRead {
  // Boxes of one field that turn on under different names are one choice among them, chosen as a radio's is.
  if (new Set(f.widgets.flatMap((w) => w.onState ?? [])).size > 1) return radioValue(f, cx, v);
  // A box with no look for its states turns on as /Yes, the name ISO 32000-1 12.7.4.2.3 asks for; the save draws it.
  const on = f.widgets.map((w) => w.onState).find((s) => s !== null) ?? "/Yes";
  if (v.t === "clear" || (v.t === "check" && !v.on))
    return done({ k: "state", state: "/Off" }, null);
  if (v.t !== "check") return notAChoice(f, cx, sentText(v));
  return done({ k: "state", state: on }, null);
}

function radioValue(f: FieldModel, cx: ValueContext, v: FillValue): ValueRead {
  if (v.t === "clear")
    return f.flags.noToggleToOff
      ? notAChoice(f, cx, "null")
      : done({ k: "state", state: "/Off" }, null);
  const one = v.t === "choose" && v.exports.length === 1 ? (v.exports[0] ?? null) : null;
  const sent = v.t === "text" || v.t === "number" ? sentText(v) : one;
  const choice = sent === null ? null : exact(f.choices, sent);
  if (choice === null || sent === null) return notAChoice(f, cx, sentText(v));
  const repaired = sent === choice.export ? null : { rule: "choice_folded" as const, sent };
  return { ok: true, stored: { k: "state", state: choice.export }, drawing: null, repaired };
}

/** What a choice draws: a list its rows, with the chosen ones marked, and a drop-down the words of its choice. */
export function drawingOf(f: FieldModel, exports: readonly string[]): Drawing {
  if (f.kind !== "list")
    return {
      kind: "text",
      text: drawnLetters(f.choices.find((c) => c.export === exports[0])?.shown ?? exports[0] ?? ""),
    };
  const chosen = exports.flatMap((e) => {
    const i = f.choices.findIndex((c) => c.export === e);
    return i < 0 ? [] : [i];
  });
  return { kind: "rows", rows: f.choices.map((c) => drawnLetters(c.shown)), chosen };
}

/** Each sent item named one choice. */
function chosen(f: FieldModel, sent: readonly string[], picked: readonly ChoiceOption[]): Valued {
  const exports = picked.map((c) => c.export);
  const folded = sent.some((s, i) => s !== exports[i]);
  return {
    ok: true,
    stored: { k: "chosen", exports },
    drawing: drawingOf(f, exports),
    repaired: folded ? { rule: "choice_folded", sent: sent.join(", ") } : null,
  };
}

/** An editable drop-down's own text, through its format. */
function typed(f: FieldModel, cx: ValueContext, text: string): ValueRead {
  const read = textValue(f, cx, text);
  if (!read.ok || read.stored.k !== "text") return read;
  return { ...read, stored: { k: "chosen", exports: [read.stored.text] } };
}

function choiceValue(f: FieldModel, cx: ValueContext, v: FillValue): ValueRead {
  if (v.t === "clear") return done({ k: "chosen", exports: [] }, drawingOf(f, []));
  const sent = v.t === "choose" ? v.exports : v.t === "text" || v.t === "number" ? [sentText(v)] : [];
  if (sent.length === 0) return notAChoice(f, cx, sentText(v));
  const several = f.kind === "list" && f.flags.multiSelect;
  if (sent.length > 1 && !several) return notAChoice(f, cx, sent.join(", "));
  const picked = sent.map((s) => exact(f.choices, s));
  if (picked.every((c): c is ChoiceOption => c !== null)) return chosen(f, sent, picked);
  if (f.kind === "combo" && f.flags.editable && sent.length === 1)
    return typed(f, cx, sent[0] ?? "");
  return notAChoice(f, cx, sent.join(", "));
}

/** The field's kind refuses every value: a calculated field first, since its sources are the next step. */
export function unfillable(f: FieldModel, label: string | null): RefusalReason | null {
  const ro = (
    why: "flag" | "signature" | "button" | "password" | "file_select",
  ): RefusalReason => ({
    code: "read_only_field",
    field: f.anchor,
    label,
    why,
  });
  if (f.calc !== null)
    return {
      code: "calculated_field",
      field: f.anchor,
      label,
      from: f.calc.kind === "script" ? "script" : f.calc.of,
    };
  if (f.kind === "signature") return ro("signature");
  if (f.kind === "push_button") return ro("button");
  if (f.flags.readOnly) return ro("flag");
  if (f.flags.password) return ro("password");
  if (f.flags.fileSelect) return ro("file_select");
  if (f.flags.richText)
    return { code: "unsupported_in_v1", capability: "rich_text_fill", anchor: f.anchor };
  return null;
}

/** The value a fill stores in `f`, what its widgets draw, and the repair made, or why it is refused. */
export function valueFor(f: FieldModel, cx: ValueContext, v: FillValue): ValueRead {
  const refused = unfillable(f, cx.label);
  if (refused !== null) return { ok: false, reason: refused };
  switch (f.kind) {
    case "text":
      if (v.t === "clear") return done({ k: "text", text: "" }, { kind: "text", text: "" });
      return v.t === "text" || v.t === "number"
        ? textValue(f, cx, v.t === "number" ? numberText(f, v.value) : v.text)
        : formatRefusal(f, cx, sentText(v), { format: "text", readings: [], example: "text" });
    case "checkbox":
      return checkboxValue(f, cx, v);
    case "radio":
      return radioValue(f, cx, v);
    case "combo":
    case "list":
    case "signature":
    case "push_button":
      return choiceValue(f, cx, v);
  }
}
