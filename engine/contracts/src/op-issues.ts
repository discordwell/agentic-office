// What an operation holds that its schema does not take, as a refusal's issues in a document's words: "a line spacing
// of 0.02", "0.06 or more". The journal is read back by the same schema, so an operation refused here is one a save
// would have written and then found its own record unreadable.
import { z } from "zod";
import type { DocOp } from "@agentic-office/types";
import { bookmarkNameFault } from "./bookmark-name.ts";
import { DocOpSchema } from "./ops.ts";
import type { InputIssue } from "./refusal-fields.ts";

type Issue = z.core.$ZodIssue;

/** A field's value as a line writes it, "#" for the value, by the last named step of its path, and its unit. */
const FIELDS: Readonly<Record<string, readonly [said: string, unit: string]>> = {
  lineSpacing: ["line #", ""],
  spaceBefore: ["# before", " pt"],
  spaceAfter: ["# after", " pt"],
  cellSpaceBefore: ["cells # before", " pt"],
  cellSpaceAfter: ["cells # after", " pt"],
  size: ["a font size of #", " pt"],
  indent: ["an indent of #", " pt"],
  tabs: ["a tab stop at #", " pt"],
  widths: ["a column # wide", " pt"],
  points: ["width #", " pt"],
  percent: ["width #", "%"],
  gutter: ["gutter #", " pt"],
  rowHeight: ["a row # high", " pt"],
  heights: ["a row # high", " pt"],
  paper: ["a page side of #", " pt"],
  margins: ["a margin of #", " pt"],
  columns: ["# columns", ""],
  pageNumbersFrom: ["page numbers from #", ""],
  level: ["list level #", ""],
};
/** What a list or a text too long or too short counts, by its field. */
const COUNTED: Readonly<Record<string, string>> = {
  widths: "column widths",
  tabs: "tab stops",
  font: "letters in a font's name",
  outline: "numbers in a heading's label",
  numbers: "letters in a list's number",
  form: "letters in a list's number",
};

/** What a value spelled as no file spells it is told, by its field. */
const SPELLED: Readonly<Record<string, string>> = {
  color: 'six hex digits, as "C00000", or "auto"',
  fill: 'six hex digits, as "FFF2CC", or "none"',
  fills: 'six hex digits, as "FFF2CC", or "none"',
  shade: 'six hex digits, as "FFF2CC", or "none"',
  language: 'a language tag, as "en-GB"',
};

/** The issues of the operation's own schema: a union's member whose `op`, or whose fields, are the value's. */
function own(issue: Issue): Issue[] {
  if (issue.code !== "invalid_union") return [issue];
  const missed = (i: Issue): boolean => i.path[0] === "op" || i.code === "unrecognized_keys";
  const member = issue.errors.find((all) => !all.some(missed)) ?? [];
  return member.flatMap(own).map((i) => ({ ...i, path: [...issue.path, ...i.path] }));
}

/** The value a path names in the operation. */
const valueAt = (op: DocOp, path: readonly PropertyKey[]): unknown =>
  path.reduce<unknown>((v, k) => (v as Record<PropertyKey, unknown> | undefined)?.[k], op);

/** "0.06 or more", "less than 5 pt": the bound a value is past, in `unit`. */
function boundOf(i: Extract<Issue, { code: "too_small" | "too_big" }>, unit: string): string {
  const least = i.code === "too_small";
  const bound = `${String(least ? i.minimum : i.maximum)}${unit}`;
  if (i.inclusive === false) return `${least ? "more" : "less"} than ${bound}`;
  return `${bound} or ${least ? "more" : "less"}`;
}

/** A value that is no number or length past a bound: what it is, and what its field takes. */
function misspelled(op: DocOp, i: Issue, field: string, value: unknown): Omit<InputIssue, "path"> {
  const name = op.op === "add_bookmark" && field === "name" ? bookmarkNameFault(String(value)) : null;
  if (name !== null) return name;
  const problem = typeof value === "string" ? `"${value}" as a ${field}` : `a ${field} no file holds`;
  const expected =
    i.code === "invalid_value"
      ? `one of ${i.values.map(String).join(", ")}`
      : ((i.code === "invalid_format" ? SPELLED[field] : undefined) ?? "one a file can hold");
  return { problem, expected, didYouMean: null };
}

function said(op: DocOp, i: Issue): Omit<InputIssue, "path"> {
  const named = i.path.filter((k): k is string => typeof k === "string");
  const field = named.toReversed().find((k) => FIELDS[k] !== undefined || COUNTED[k] !== undefined);
  const value = valueAt(op, i.path);
  if (i.code !== "too_small" && i.code !== "too_big")
    return misspelled(op, i, named.at(-1) ?? "value", value);
  if (typeof value === "number") {
    const [words, unit] = FIELDS[field ?? ""] ?? [`a ${named.at(-1) ?? "value"} of #`, ""];
    const problem = words.replace("#", `${value}${unit}`);
    return { problem, expected: boundOf(i, unit), didYouMean: null };
  }
  const count = typeof value === "string" || Array.isArray(value) ? value.length : 0;
  const problem = `${count} ${COUNTED[field ?? ""] ?? named.at(-1)}`;
  return { problem, expected: boundOf(i, ""), didYouMean: null };
}

/** What of operation `index` its schema does not take, each once; none for one the journal reads back. */
export function opIssues(op: DocOp, index: number): InputIssue[] {
  const read = z.safeParse(DocOpSchema, op);
  if (read.success) return [];
  const all = read.error.issues.flatMap(own).map((i) => ({
    path: [index, ...i.path].reduce<string>(
      (at, k) => (typeof k === "number" ? `${at}[${k}]` : `${at}.${String(k)}`),
      "ops",
    ),
    ...said(op, i),
  }));
  return all.filter((x, k) => all.findIndex((y) => y.problem === x.problem) === k);
}
