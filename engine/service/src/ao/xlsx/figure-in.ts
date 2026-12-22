// What a text in a cell would be had it been typed in Excel: a number, a day or a time that a script wrote as its signs,
// which a sum leaves out and a sort puts after every figure. Codes that hold digits, 007 or a phone number, are words.
import { formatKind } from "../../core/sml/index.ts";
import { moneyMeant } from "./money.ts";
import { typedPlain } from "./text.ts";
import { timeMeant } from "./typed-forms.ts";
import { numberMeant } from "./typed-number.ts";

export type Figure = "number" | "date" | "time";

/** 03/04/2026, 3.4.26, 3 April 2026 and April 3, 2026, which a save asks to have written another way. */
const DAY = /^(?:\d{1,2}([./-])\d{1,2}\1(?:\d{4}|\d{2})|\d{1,2}\.? \p{L}{3,9}\.?,? \d{4}|\p{L}{3,9}\.? \d{1,2},? \d{4})$/u;

export function figureIn(text: string): Figure | null {
  const t = text.trim();
  if (DAY.test(t)) return "date";
  const typed = typedPlain(t);
  if (typed.kind === "value") {
    const { value } = typed;
    if (typeof value === "number") return "number";
    if (typeof value !== "object" || value === null) return null;
    if ("date" in value) return "date";
    return "number" in value ? (formatKind(value.format) === "time" ? "time" : "number") : null;
  }
  if (timeMeant(t) !== null) return "time";
  return (numberMeant(t) ?? moneyMeant(t)) === null ? null : "number";
}
