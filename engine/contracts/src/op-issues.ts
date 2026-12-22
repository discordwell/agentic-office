// What an operation holds that its schema does not take, as a refusal's issues in a document's words: "a line spacing
// of 0.02", "0.06 or more". The journal is read back by the same schema, so an operation refused here is one a save
// would have written and then found its own record unreadable.
import { z } from "zod";
import type { DocOp } from "@agentic-office/types";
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

function said(op: DocOp, i: Issue): Pick<InputIssue, "problem" | "expected"> {
  const named = i.path.filter((k): k is string => typeof k === "string");
  const field = named.toReversed().find((k) => FIELDS[k] !== undefined || COUNTED[k] !== undefined);
  const value = valueAt(op, i.path);
  if (i.code !== "too_small" && i.code !== "too_big")
    return { problem: `a ${named.at(-1) ?? "value"} no file holds`, expected: "one a file can hold" };
  if (typeof value === "number") {
    const [words, unit] = FIELDS[field ?? ""] ?? [`a ${named.at(-1) ?? "value"} of #`, ""];
    return { problem: words.replace("#", `${value}${unit}`), expected: boundOf(i, unit) };
  }
  const count = typeof value === "string" || Array.isArray(value) ? value.length : 0;
  return { problem: `${count} ${COUNTED[field ?? ""] ?? named.at(-1)}`, expected: boundOf(i, "") };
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
    didYouMean: null,
  }));
  return all.filter((x, k) => all.findIndex((y) => y.problem === x.problem) === k);
}
