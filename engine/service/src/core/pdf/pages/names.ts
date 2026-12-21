// The field names an action holds, written as the result names those fields: a script's in the forms ao reads
// (AFSimple_Calculate's list, getField("..."), and the simplified field notation Acrobat keeps in a comment beside the
// script it makes of it, BVCALC ... EVCALC), a /Hide action's and a /ResetForm or /SubmitForm action's or a signature
// lock's list. JavaScript is never run: a script that may name a field any other way is said to be unsure. The forms
// are from the Acrobat JavaScript reference, from memory.
import {
  arrayOf,
  dictOf,
  nameOf,
  pdfArray,
  pdfStr,
  type ObjectDoc,
  type PdfDict,
  type PdfValue,
} from "../objects/index.ts";
import { textBytes } from "../fill/text-bytes.ts";
import { scriptOf } from "../form/actions.ts";
import { resolve, textString } from "../read/index.ts";

/** A file's root fields whose names the result changes, each to its name there. */
export type Renames = ReadonlyMap<string, string>;

/** The root of `roots` that `name` is, or is a field under; null when it is none's. */
export function rootIn(name: string, roots: Iterable<string>): string | null {
  let found: string | null = null;
  for (const r of roots)
    if ((name === r || name.startsWith(`${r}.`)) && r.length > (found?.length ?? -1)) found = r;
  return found;
}

/** A field's full name as the result has it. */
export function nameNow(name: string, renames: Renames): string {
  const root = rootIn(name, renames.keys());
  return root === null ? name : `${renames.get(root) ?? root}${name.slice(root.length)}`;
}

const STR = `"(?:[^"\\\\]|\\\\[\\s\\S])*"|'(?:[^'\\\\]|\\\\[\\s\\S])*'`;
const COMMENT = "/\\*[\\s\\S]*?\\*/|//[^\\n\\r]*";
const STRINGS = new RegExp(`${COMMENT}|(?<text>${STR})`, "gu");
const LIST = `\\s*(?:(?:${STR})\\s*(?:,\\s*(?:${STR})\\s*)*)?`;
/** What a script is read as: a calculation's call, a field looked up by its name, a comment, a string, a call left. */
const PARTS = new RegExp(
  [
    `(?<calc>\\bAFSimple_Calculate\\s*\\(\\s*(?:${STR})\\s*,)(?<list>\\s*(?:new\\s+Array\\s*\\(${LIST}\\)|\\[${LIST}\\]|${STR})\\s*\\))`,
    `(?<get>\\bgetField\\s*\\(\\s*)(?<name>${STR})(?=\\s*\\))`,
    `(?<comment>${COMMENT})`,
    `(?<text>${STR})`,
    `(?<call>\\bgetField\\b|\\bAFSimple_Calculate\\b)`,
  ].join("|"),
  "gu",
);

const unquoted = (literal: string): string =>
  literal
    .slice(1, -1)
    .replace(/\\u([0-9a-f]{4})|\\x([0-9a-f]{2})|\\([\s\S])/giu, (_, u?: string, x?: string, c?: string) =>
      c === undefined ? String.fromCharCode(Number.parseInt(u ?? x ?? "0", 16)) : c,
    );

/** A string literal with each name in it changed, in its own quotes; as it was when none is. `list`: names by commas. */
function requoted(literal: string, renames: Renames, list = false): string {
  const was = unquoted(literal);
  const one = (n: string): string => n.replace(n.trim(), () => nameNow(n.trim(), renames));
  const now = list ? was.split(",").map(one).join(",") : nameNow(was, renames);
  const quote = literal[0] ?? '"';
  return now === was
    ? literal
    : `${quote}${now.replace(/[\\"']/gu, (c) => (c === "\\" || c === quote ? `\\${c}` : c))}${quote}`;
}

/** The simplified field notation of a comment, its names changed: a name's blanks and signs stand after a backslash. */
const notation = (comment: string, renames: Renames): string =>
  comment.replace(/(?<=\bBVCALC\b)[\s\S]*?(?=\bEVCALC\b)/gu, (sum) =>
    sum.replace(/(?:[\w.\u0080-\uffff]|\\.)+/gu, (word) => {
      const was = word.replace(/\\(.)/gu, "$1");
      const now = nameNow(was, renames);
      return now === was ? word : now.replace(/[^\w.\u0080-\uffff]/gu, "\\$&");
    }),
  );

/** Whether a string outside the forms ao reads may name a renamed field: its name, a list of names, or "Line" of "Line 1". */
const mayName = (text: string, renames: Renames): boolean =>
  text.includes("getField") ||
  text.split(",").some((t) => nameNow(t.trim(), renames) !== t.trim()) ||
  (text !== "" && [...renames.keys()].some((r) => r.startsWith(text) && /^[\s\d._#-]/u.test(r.slice(text.length))));

/** A script with the renamed fields' names changed; `sure` when it names no field in a way ao does not read. */
export function scriptNow(js: string, renames: Renames): { readonly js: string; readonly sure: boolean } {
  if (renames.size === 0) return { js, sure: true };
  let sure = true;
  const out = js.replace(PARTS, (part: string, ...rest: unknown[]) => {
    const g = rest.at(-1) as Readonly<Record<string, string | undefined>>;
    if (g["calc"] !== undefined) {
      const names = g["list"] ?? "";
      const list = /^\s*["']/u.test(names);
      return `${g["calc"]}${names.replace(new RegExp(STR, "gu"), (s) => requoted(s, renames, list))}`;
    }
    if (g["get"] !== undefined) return `${g["get"]}${requoted(g["name"] ?? "", renames)}`;
    if (g["comment"] !== undefined) return notation(part, renames);
    if (g["call"] !== undefined || mayName(unquoted(part), renames)) sure = false;
    return part;
  });
  return { js: out, sure };
}

/** The names a script's strings may hold: each string, and each part of one between commas. */
export const namesIn = (js: string): string[] =>
  [...js.matchAll(STRINGS)].flatMap((m) => {
    const text = m.groups?.["text"];
    return text === undefined ? [] : [unquoted(text), ...unquoted(text).split(",")].map((n) => n.trim());
  });

/** What a script that does not decode reads as: one that may name any field. */
const UNREAD = "getField";

/** The scripts a field, an annotation or a page runs: its action's and its additional actions', each with what follows. */
export function scriptsOn(doc: ObjectDoc, owner: PdfDict): string[] {
  const chain = (action: PdfValue | null | undefined, depth: number): string[] => {
    const a = resolve(doc, action);
    const list = arrayOf(a);
    if (list !== null) return list.flatMap((x) => chain(x, depth + 1));
    const d = dictOf(a);
    if (d === null || depth > 16) return [];
    const own = nameOf(resolve(doc, d.get("S"))) === "JavaScript" ? [scriptOf(doc, a) ?? UNREAD] : [];
    return [...own, ...chain(d.get("Next"), depth + 1)];
  };
  const more = dictOf(resolve(doc, owner.get("AA"))) ?? new Map<string, PdfValue>();
  return [owner.get("A"), ...more.values()].flatMap((a) => chain(a, 0));
}

/** An entry that is a field's name or a list of them, renamed; its references to fields stay. */
function namesNow(doc: ObjectDoc, v: PdfValue, renames: Renames): PdfValue {
  const r = resolve(doc, v);
  if (r?.t === "array") return pdfArray(r.v.map((x) => namesNow(doc, x, renames)));
  if (r?.t !== "str") return v;
  const was = textString(r.v);
  const now = nameNow(was, renames);
  return now === was ? v : pdfStr(textBytes(now));
}

/** A dictionary as the result writes it: an action, or a signature's lock, with the renamed fields' names in it. */
export function entriesNow(doc: ObjectDoc, d: PdfDict, renames: Renames): PdfDict {
  if (renames.size === 0) return d;
  const names = d.has("Fields") ? "Fields" : nameOf(resolve(doc, d.get("S"))) === "Hide" ? "T" : null;
  const named = names === null ? undefined : d.get(names);
  if (names !== null && named !== undefined) return new Map(d).set(names, namesNow(doc, named, renames));
  const js = d.has("JS") ? scriptOf(doc, { t: "dict", v: d }) : null;
  if (js === null) return d;
  const now = scriptNow(js, renames).js;
  return now === js ? d : new Map(d).set("JS", pdfStr(textBytes(now)));
}
