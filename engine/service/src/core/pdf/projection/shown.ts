// A field's value as the form shows it: a number under its AFNumber_Format, a phone or ZIP code under its
// AFSpecial_Format, a checkbox as checked or not, a choice by its shown text with its export value in brackets when
// they differ. Text is quoted, so its edges are plain; a value the tools compute is not. One function serves the
// form view, a find hit and a receipt's before and after, so the three print a value alike.
import type { FieldFormat, FieldModel, PdfViewSwitches } from "@agentic-office/contracts";
import { choiceText, choiceWord } from "@agentic-office/contracts/pdf-view";
import type { PdfModel } from "../read/index.ts";

const GROUPS: Readonly<
  Record<0 | 1 | 2 | 3 | 4, { readonly group: string; readonly point: string }>
> = {
  0: { group: ",", point: "." },
  1: { group: "", point: "." },
  2: { group: ".", point: "," },
  3: { group: "", point: "," },
  4: { group: "'", point: "." },
};

/** The number a stored value holds under a separator style, or null when it holds none. */
export function numberOf(stored: string, separators: 0 | 1 | 2 | 3 | 4): number | null {
  const bare = stored.replace(/[\s$€£¥%']/gu, "");
  if (bare === "") return null;
  const as = [
    bare,
    separators === 2 || separators === 3
      ? bare.replaceAll(".", "").replace(",", ".")
      : bare.replaceAll(",", ""),
  ].map(Number);
  return as.find((n) => Number.isFinite(n)) ?? null;
}

function grouped(n: number, decimals: number, separators: 0 | 1 | 2 | 3 | 4): string {
  const { group, point } = GROUPS[separators];
  const [whole = "0", part] = Math.abs(n).toFixed(decimals).split(".");
  const withGroups = group === "" ? whole : whole.replace(/\B(?=(\d{3})+(?!\d))/gu, group);
  return part === undefined ? withGroups : `${withGroups}${point}${part}`;
}

/** "12345678" under "99-999-999" as the mask would show it, or the value as stored when the digits do not fit. */
function special(stored: string, f: "zip" | "zip4" | "phone" | "ssn"): string {
  const d = stored.replace(/\D/gu, "");
  if (f === "zip4" && d.length === 9) return `${d.slice(0, 5)}-${d.slice(5)}`;
  if (f === "phone" && d.length === 10) return `(${d.slice(0, 3)}) ${d.slice(3, 6)}-${d.slice(6)}`;
  if (f === "phone" && d.length === 7) return `${d.slice(0, 3)}-${d.slice(3)}`;
  if (f === "ssn" && d.length === 9) return `${d.slice(0, 3)}-${d.slice(3, 5)}-${d.slice(5)}`;
  return stored;
}

/**
 * A stored text as its format shows it, as Acrobat's AF scripts write it: the currency before or after the number, a
 * negative in parentheses or with a minus, which in words stands for the red of a red style (drawnValue draws that);
 * a format that is a script, a date or a mask shows the text as stored, which a fill stores in the pattern or mask.
 */
export function formatted(stored: string, format: FieldFormat | null): string {
  if (format === null) return stored;
  switch (format.f) {
    case "number": {
      const n = numberOf(stored, format.separators);
      if (n === null) return stored;
      const body = grouped(n, format.decimals, format.separators);
      const sign = format.currency ?? "";
      const digits = format.currencyAfter === true ? `${body}${sign}` : `${sign}${body}`;
      if (n >= 0) return digits;
      const parens = format.negative === "parens" || format.negative === "red_parens";
      return parens ? `(${digits})` : `-${digits}`;
    }
    case "percent": {
      const n = numberOf(stored, 0);
      if (n === null) return stored;
      const body = grouped(n * 100, format.decimals, format.separators ?? 1);
      return `${n < 0 ? "-" : ""}${body}%`;
    }
    case "zip":
    case "zip4":
    case "phone":
    case "ssn":
      return special(stored, format.f);
    case "date":
    case "time":
    case "mask":
    case "script":
      return stored;
  }
}

/**
 * A stored text as a widget draws it: as formatted gives it, but a negative under a red style drawn red, with no minus
 * where the style is red alone, as Acrobat draws it.
 */
export function drawnValue(
  stored: string,
  format: FieldFormat | null,
): { readonly text: string; readonly red: boolean } {
  const text = formatted(stored, format);
  if (format?.f !== "number" || (numberOf(stored, format.separators) ?? 0) >= 0)
    return { text, red: false };
  if (format.negative === "red") return { text: text.replace(/^-/u, ""), red: true };
  return { text, red: format.negative === "red_parens" };
}

const lines = (s: string): string => s.replace(/\r\n?|\n/gu, " / ");

function chosenText(f: FieldModel, exports: readonly string[]): string {
  return exports
    .map((e) => choiceText(f.choices.find((x) => x.export === e)?.shown ?? e, e))
    .join(", ");
}

/**
 * A one-button radio field is the box a person sees. A checkbox field whose boxes turn on under different names is
 * one choice among them, as "is" and "is not attached" printed as two boxes of one field.
 */
export const isBox = (f: FieldModel): boolean =>
  (f.kind === "checkbox" && new Set(f.widgets.flatMap((w) => w.onState ?? [])).size <= 1) ||
  (f.kind === "radio" && f.widgets.length === 1);

function signedText(f: FieldModel, model: PdfModel): string {
  const v = f.value;
  if (v.v !== "signed") return "not signed";
  const signer = model.signatures.find((s) => s.key === v.by)?.signer ?? null;
  return signer === null ? "signed" : `signed by "${signer}"`;
}

function radioText(f: FieldModel, arm: PdfViewSwitches): string {
  const v = f.value;
  if (v.v !== "state" || !v.on) return "none chosen";
  if (arm.view === "plain") return v.state;
  return choiceWord(f.choices.find((c) => c.export === v.state)?.shown ?? v.state);
}

/** A text, a combo's typed text or a choice: quoted when typed, as a choice when it is one, bare when computed. */
function valueText(f: FieldModel): string {
  const v = f.value;
  if (v.v === "chosen") return v.exports.length === 0 ? "none chosen" : chosenText(f, v.exports);
  if (v.v !== "text" || v.text === "") return f.kind === "list" ? "none chosen" : "empty";
  if (f.kind === "combo" && f.choices.some((c) => c.export === v.text))
    return chosenText(f, [v.text]);
  const shown = lines(formatted(v.text, f.format));
  return f.calc === null ? `"${shown}"` : shown;
}

/** The value as the form view prints it, in the arm's view: plain prints a button's state, never its printed words. */
export function shownValue(f: FieldModel, model: PdfModel, arm: PdfViewSwitches): string {
  if (f.kind === "signature") return signedText(f, model);
  if (f.kind === "push_button") return "a button, which holds no value";
  if (isBox(f)) return f.value.v === "state" && f.value.on ? "checked" : "not checked";
  return f.kind === "radio" || f.kind === "checkbox" ? radioText(f, arm) : valueText(f);
}
