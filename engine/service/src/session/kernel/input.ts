// Tool input as the client sent it: a defect with exactly one right repair is repaired and noted, then the input
// is parsed with the tool's wire schema. Anything else is invalid_input, with didYouMean.
import { issueWords, type InputIssue, type ReceiptNote } from "@agentic-office/contracts";

type Fields = Record<string, unknown>;
type Rule = Extract<ReceiptNote, { note: "input_repaired" }>["rule"];
/** A wire schema as Standard Schema sees it: zod's schemas are one, and parse synchronously. */
export interface WireSchema<T> {
  readonly "~standard": {
    validate(value: unknown): StandardResult<T> | Promise<StandardResult<T>>;
  };
}
type StandardResult<T> =
  | { readonly value: T; readonly issues?: undefined }
  | {
      readonly issues: readonly {
        readonly message: string;
        readonly path?: readonly unknown[] | undefined;
      }[];
    };
export type Parsed<T> =
  | { readonly ok: true; readonly value: T; readonly notes: readonly ReceiptNote[] }
  | { readonly ok: false; readonly issues: readonly InputIssue[] };

const SHEET_WRITE = ["doc", "base", "sheet", "note"];
/** The workbook tools' fields, for the same near-miss repair. */
const SHEET_FIELDS: Readonly<Record<string, Readonly<Record<string, readonly string[]>>>> = {
  "sheet.read": { "": ["doc", "sheet", "rows", "cells", "cols"] },
  "sheet.find": {
    "": ["doc", "query", "sheet", "column", "limit"],
    query: [
      "text",
      "anyText",
      "number",
      "formula",
      "error",
      "departures",
      "dependents",
      "precedents",
      "matchCase",
    ],
  },
  "sheet.set": {
    "": [...SHEET_WRITE, "cells"],
    "cells[]": ["at", "value", "values", "expect", "departure", "row", "column"],
  },
  "sheet.fill": {
    "": [...SHEET_WRITE, "fills"],
    "fills[]": ["range", "formula", "like", "expect", "overwrites"],
  },
  "sheet.insert": {
    "": ["doc", "base", "sheet", "rows", "columns", "note"],
    rows: ["after", "before", "count", "values"],
    columns: ["after", "before", "count", "header", "formula", "numberFormat"],
  },
  "sheet.delete": {
    "": ["doc", "base", "sheet", "rows", "columns", "note"],
    "rows[]": ["at", "expect"],
    "columns[]": ["at", "expect"],
  },
  "sheet.format": {
    "": [...SHEET_WRITE, "targets", "freeze", "print", "notes"],
    "targets[]": [
      "range",
      "like",
      "style",
      "numberFormat",
      "bold",
      "italic",
      "fill",
      "color",
      "align",
      "wrap",
      "width",
      "table",
    ],
    "notes[]": ["at", "text", "expect"],
    print: ["repeatRows", "repeatCols", "fitWidth", "landscape", "page"],
  },
  "sheet.tabs": {
    "": ["doc", "base", "ops", "note"],
    "ops[]": ["add", "rename", "move", "delete", "hide", "unhide", "after", "to", "expect"],
  },
};

/** Each tool's objects' known fields, by path pattern ("" is the root, "edits[]" an item of edits). */
export type FieldTable = Readonly<Record<string, Readonly<Record<string, readonly string[]>>>>;
export const KNOWN: FieldTable = {
  "doc.outline": { "": ["doc", "depth", "from"] },
  "doc.read": { "": ["doc", "section", "from", "scope", "limit", "grid"] },
  "doc.search": {
    "": ["doc", "query", "within", "limit"],
    query: ["text", "regex", "style", "exact", "ignoreCase"],
  },
  "doc.edit": {
    "": ["doc", "base", "edits", "note"],
    "edits[]": ["anchor", "expect", "replace", "occurrence", "exact"],
  },
  "doc.insert": {
    "": ["doc", "base", "where", "anchor", "blocks", "note"],
    "blocks[]": ["text", "cells", "rows", "like"],
  },
  "doc.delete": { "": ["doc", "base", "targets", "note"], "targets[]": ["anchor", "expect"] },
  "doc.revert": { "": ["doc", "base", "ops"] },
  "doc.review": { "": ["doc", "base", "action", "keys", "author", "date", "all", "note"] },
  "doc.format": {
    "": ["doc", "base", "formats", "note"],
    "formats[]": [
      "action",
      "anchor",
      "style",
      "clear",
      "like",
      "level",
      "remove",
      "expect",
      "occurrence",
      "exact",
      "bold",
      "italic",
      "underline",
      "strike",
      "script",
      "characterStyle",
      "spaceBefore",
      "spaceAfter",
      "lineSpacing",
      "keepWithNext",
      "align",
      "toStyle",
      "font",
      "size",
      "border",
      "borderColor",
      "shade",
      "tableStyle",
      "borders",
    ],
  },
  "doc.check": { "": ["doc"] },
  "doc.render": { "": ["doc", "pages", "anchors"] },
  "doc.create": { "": ["format", "name", "theme"] },
  ...SHEET_FIELDS,
  "doc.finish": {
    "": ["outcome", "changes", "notDone", "unverified", "why", "question", "text"],
    "changes[]": ["doc", "anchor", "now", "summary"],
    "notDone[]": ["what", "why", "on"],
  },
};
const LISTS = new Set([
  "edits",
  "formats",
  "targets",
  "blocks",
  "ops",
  "changes",
  "notDone",
  "unverified",
  "keys",
  "anchors",
]);
const ANCHOR_FIELDS = new Set(["anchor", "section", "from", "within", "like"]);
const ALIASES: Readonly<Record<string, string>> = {
  old_str: "expect",
  old_string: "expect",
  old_text: "expect",
  oldText: "expect",
  old: "expect",
  find: "expect",
  new_str: "replace",
  new_string: "replace",
  new_text: "replace",
  newText: "replace",
  replacement: "replace",
  replace_with: "replace",
  anchor_id: "anchor",
  anchorId: "anchor",
  block: "anchor",
  block_id: "anchor",
  document: "doc",
  file: "doc",
  filename: "doc",
  draft: "base",
  base_draft: "base",
  baseDraft: "base",
  operations: "ops",
  op_ids: "ops",
  pattern: "regex",
  regexp: "regex",
  position: "where",
  address: "at",
  cell: "at",
  ref: "at",
};

function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0] ?? 0;
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const was = row[j] ?? 0;
      row[j] = Math.min(was + 1, (row[j - 1] ?? 0) + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = was;
    }
  }
  return row[b.length] ?? 0;
}

/** The one known field a near miss means, or null when none or more than one is near. */
export function nearestField(key: string, known: readonly string[]): string | null {
  const alias = ALIASES[key];
  if (alias !== undefined && known.includes(alias)) return alias;
  const near = known.filter(
    (k) => distance(key.toLowerCase(), k.toLowerCase()) <= (k.length > 4 ? 2 : 1),
  );
  return near.length === 1 ? (near[0] ?? null) : null;
}

const isObject = (v: unknown): v is Fields =>
  typeof v === "object" && v !== null && !Array.isArray(v);

function repairAnchor(value: string, field: string, notes: ReceiptNote[]): string {
  const trimmed = value.trim();
  const bare = trimmed.replace(/^\{(.*)\}$/u, "$1");
  const note = (to: string, rule: Rule): void => {
    notes.push({ note: "input_repaired", field, from: value, to, rule });
  };
  if (bare !== trimmed) note(bare, "anchor_braces");
  else if (trimmed !== value) note(trimmed, "trailing_whitespace");
  return bare;
}

function repairObject(
  obj: Fields,
  tool: string,
  pattern: string,
  path: string,
  notes: ReceiptNote[],
  table: FieldTable,
): Fields {
  const known = table[tool]?.[pattern] ?? [];
  const out: Fields = {};
  for (const [key, value] of Object.entries(obj)) {
    const to = known.includes(key) ? key : nearestField(key, known);
    const name = to !== null && !(to in obj) ? to : key;
    const field = `${path}${name}`;
    if (name !== key)
      notes.push({ note: "input_repaired", field, from: key, to: name, rule: "field_alias" });
    out[name] = repairValue(
      value,
      tool,
      pattern === "" ? name : `${pattern}.${name}`,
      field,
      notes,
      table,
    );
  }
  return out;
}

function repairValue(
  value: unknown,
  tool: string,
  pattern: string,
  field: string,
  notes: ReceiptNote[],
  table: FieldTable,
): unknown {
  const name = pattern.split(".").at(-1) ?? pattern;
  let v = value;
  if (LISTS.has(name) && v !== undefined && !Array.isArray(v)) {
    notes.push({
      note: "input_repaired",
      field,
      from: "one value",
      to: "a list of one",
      rule: "single_for_array",
    });
    v = [v];
  }
  if (Array.isArray(v))
    return v.map((x, i) =>
      isObject(x) ? repairObject(x, tool, `${name}[]`, `${field}[${i}].`, notes, table) : x,
    );
  if (isObject(v)) return repairObject(v, tool, name, `${field}.`, notes, table);
  if (typeof v === "string" && ANCHOR_FIELDS.has(name)) return repairAnchor(v, field, notes);
  if (typeof v === "string" && name === "doc" && v.trim() !== v) {
    notes.push({
      note: "input_repaired",
      field,
      from: v,
      to: v.trim(),
      rule: "trailing_whitespace",
    });
    return v.trim();
  }
  return v;
}

function issuesOf(
  raw: readonly { readonly message: string; readonly path?: readonly unknown[] | undefined }[],
  tool: string,
  table: FieldTable,
): InputIssue[] {
  return raw.map((i) => {
    const path = (i.path ?? [])
      .map((p) => (typeof p === "object" && p !== null && "key" in p ? p.key : p))
      .map((p) => (typeof p === "number" ? `[${p}]` : `.${String(p)}`))
      .join("")
      .replace(/^\./u, "");
    const unknown = /Unrecognized keys?: "([^"]+)"/u.exec(i.message)?.[1];
    const pattern =
      path
        .replace(/\[\d+\]/gu, "[]")
        .split(".")
        .at(-1) ?? "";
    const known = table[tool]?.[unknown === undefined ? "" : pattern === path ? "" : pattern] ?? [];
    const near = unknown === undefined ? null : nearestFieldLoose(unknown, known);
    return {
      path,
      problem: issueWords(i.message, path),
      expected:
        unknown === undefined
          ? "the field as the tool's description gives it"
          : `one of ${known.join(", ")}`,
      didYouMean: near,
    };
  });
}

function nearestFieldLoose(key: string, known: readonly string[]): string | null {
  let best: string | null = null;
  let bestD = Infinity;
  for (const k of known) {
    const d = distance(key.toLowerCase(), k.toLowerCase());
    if (d < bestD) [best, bestD] = [k, d];
  }
  return bestD <= Math.max(2, Math.floor(key.length / 2)) ? best : null;
}

/** Repairs the raw input, then parses it with the tool's wire schema; a deck's tools name their fields in `table`. */
export function parseInput<T>(
  tool: string,
  schema: WireSchema<T>,
  raw: unknown,
  table: FieldTable = KNOWN,
): Parsed<T> {
  if (!isObject(raw))
    return {
      ok: false,
      issues: [
        {
          path: "",
          problem: "the input is not a JSON object",
          expected: "one JSON object",
          didYouMean: null,
        },
      ],
    };
  const notes: ReceiptNote[] = [];
  const repaired = repairObject(raw, tool, "", "", notes, table);
  const r = schema["~standard"].validate(repaired);
  if (r instanceof Promise) throw new TypeError(`the ${tool} schema is not synchronous`);
  if (r.issues !== undefined) return { ok: false, issues: issuesOf(r.issues, tool, table) };
  return { ok: true, value: r.value, notes };
}
