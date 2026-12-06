// What a fill read: `expect` on a field that holds a value matches the value as the form view shows it ($1), as
// stored, a choice's export value or shown text, or true and false for a box; text after look-alike folding, numbers
// and dates after parsing by the field's format. A field that holds a value takes no write without it, since whether
// to overwrite what a person typed is the agent's choice to make knowingly.
import type { FieldModel, FieldValue, PdfViewSwitches } from "@agentic-office/contracts";
import { isBox, shownValue } from "../projection/shown.ts";
import type { PdfModel } from "../read/index.ts";
import { readDate } from "./dates.ts";
import { marksOf, readNumber, storedNumber } from "./numbers.ts";
import { isBlank, type Stored } from "./types.ts";
import { fold } from "./values.ts";

/** A stored value as the model's FieldValue, so the one printer of values prints it. */
export function fieldValue(s: Stored): FieldValue {
  if (s.k === "text") return s.text === "" ? { v: "empty" } : { v: "text", text: s.text };
  if (s.k === "chosen") return { v: "chosen", exports: s.exports };
  return { v: "state", on: s.state !== "/Off", state: s.state };
}

/** A field's value now as the model reads it, as stored. */
export function storedOf(f: FieldModel): Stored {
  const v = f.value;
  switch (v.v) {
    case "text":
      return { k: "text", text: v.text };
    case "state":
      return { k: "state", state: v.on ? v.state : "/Off" };
    case "chosen":
      return { k: "chosen", exports: v.exports };
    case "empty":
    case "signed":
      return f.kind === "checkbox" || f.kind === "radio"
        ? { k: "state", state: "/Off" }
        : f.kind === "combo" || f.kind === "list"
          ? { k: "chosen", exports: [] }
          : { k: "text", text: "" };
  }
}

/** The value as the form view prints it, quotes taken off a typed text. */
export function shownNow(f: FieldModel, s: Stored, model: PdfModel, view: PdfViewSwitches): string {
  const shown = shownValue({ ...f, value: fieldValue(s) }, model, view);
  return /^".*"$/su.test(shown) ? shown.slice(1, -1) : shown;
}

function sameNumber(f: FieldModel, text: string, expect: string): boolean {
  const format = f.format;
  if (format?.f !== "number" && format?.f !== "percent") return false;
  const sep = format.f === "number" ? format.separators : 0;
  const currency = format.f === "number" ? format.currency : null;
  const a = readNumber(text, sep, currency);
  const b = readNumber(expect.replace(/%$/u, ""), sep, currency);
  if (!a.ok || !b.ok) return false;
  const point = marksOf(sep).point;
  return (
    Number(storedNumber(a.n, 6, point).replace(",", ".")) ===
    Number(storedNumber(b.n, 6, point).replace(",", "."))
  );
}

function sameDate(f: FieldModel, text: string, expect: string): boolean {
  if (f.format?.f !== "date") return false;
  const a = readDate(text, f.format.pattern);
  const b = readDate(expect, f.format.pattern);
  return a.ok && b.ok && a.date.y === b.date.y && a.date.m === b.date.m && a.date.d === b.date.d;
}

/** True when `expect` names the value the field holds now. */
export function expectMatches(
  f: FieldModel,
  now: Stored,
  expect: string | boolean,
  model: PdfModel,
  view: PdfViewSwitches,
): boolean {
  if (typeof expect === "boolean")
    return isBox(f) ? (now.k === "state" && now.state !== "/Off") === expect : false;
  const want = fold(expect);
  if (isBlank(now) && (want === "" || want === "empty" || want === "none chosen")) return true;
  const shown = shownNow(f, now, model, view);
  if (fold(shown) === want) return true;
  if (now.k === "text")
    return (
      fold(now.text) === want || sameNumber(f, now.text, expect) || sameDate(f, now.text, expect)
    );
  if (now.k === "chosen")
    return now.exports.some(
      (e) => fold(e) === want || fold(f.choices.find((c) => c.export === e)?.shown ?? "") === want,
    );
  const on = now.state !== "/Off";
  const words = on
    ? ["true", "checked", "yes", "on", now.state.slice(1)]
    : ["false", "not checked", "no", "off"];
  const choice = f.choices.find((c) => c.export === now.state)?.shown ?? null;
  return words.includes(want) || (choice !== null && fold(choice) === want);
}
