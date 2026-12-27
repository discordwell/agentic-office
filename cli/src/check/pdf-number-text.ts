// Amounts of a PDF's form stored as they show, "$1,250.00", in fields that its own sums read. Such a sum takes plain
// digits: at the next entry in the form a viewer works the totals out anew, and "$1,250.00" counts for nothing there.
import { cut, fieldBefore, fieldName, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import { formatValue } from "@agentic-office/service/core/pdf/fill";
import type { PdfLook } from "./parts.ts";

type Field = NonNullable<PdfRead["model"]["form"]>["fields"][number];

/** Digits with one point or comma, but "1,250", whose comma stands for the thousands and is read as a point. */
const PLAIN = /^[-+]?\d*(?:\.\d*|,(?!\d{3}$)\d*)?$/u;
const textOf = ({ value }: Field): string => (value.v === "text" ? value.text.trim() : "");

/** The amount as its field is to store it; null where it does so, or where nobody can tell which number it is. */
function plainOf(f: Field): string | null {
  const text = textOf(f);
  if (PLAIN.test(text) || (f.format?.f !== "number" && f.format?.f !== "percent")) return null;
  const read = formatValue(text, f.format, f.maxLen);
  return read.ok && read.stored !== text ? read.stored : null;
}

export function numbersAsText({ was, now }: PdfLook): Finding[] {
  const fields = now.model.form?.fields ?? [];
  const summed = new Set(fields.flatMap(({ calc }) => (calc === null ? [] : calc.kind === "script" ? calc.mentions : calc.of)));
  const before = fieldBefore(was, now);
  const bad = fields.flatMap((f) => {
    const old = before(f);
    const plain = summed.has(f.anchor) && (old === undefined || textOf(old) !== textOf(f)) ? plainOf(f) : null;
    return plain === null ? [] : [{ f, plain }];
  });
  const [first] = bad;
  if (first === undefined) return [];
  const [one, name, holds] = [bad.length === 1, `"${cut(fieldName(first.f), 32)}"`, `"${cut(textOf(first.f), 32)}"`];
  return [
    {
      key: `answers as text ${bad.map(({ f }) => f.fullName).join("|")}`,
      at: "the form",
      seen: `${one ? `${name} stores ${holds}` : `${bad.length} fields store their amount as it shows (${some(bad.map(({ f }) => `"${cut(fieldName(f), 32)}"`))}): ${name} stores ${holds}`}, which the form's own sums do not read as that number: the next entry in the form sets its totals wrong`,
      fix: `Store the plain number, ${first.plain} there, as the value (/V), and leave what ${one ? "the field shows" : "the fields show"} (/AP) as it is (pymupdf, after \`w.update()\`: \`doc.xref_set_key(w.xref, "V", "(${first.plain})")\`)`,
      rank: 1,
    },
  ];
}
