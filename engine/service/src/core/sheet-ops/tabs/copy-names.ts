// The defined names a copied sheet has of its own: those of the first sheet alone, its print area and its filter's
// among them, now over the copy; and, as Excel makes them, one for each name of the workbook that reads the first
// sheet and that the copy's formulas use, so the copy reads its own cells by the same name.
import { attrAt, childNamed, childrenNamed, textOf } from "../../refs/sheet-xml.ts";
import {
  attributesOf,
  escapeText,
  tagName,
  type XmlSplice,
  type XmlTokens,
} from "../../xml/index.ts";
import { refsOf } from "./copy-text.ts";

interface Named {
  readonly el: number;
  readonly name: string;
  /** The position of the sheet it is for; null: the workbook's. */
  readonly local: number | null;
  readonly text: string;
}

function namedIn(t: XmlTokens): Named[] {
  const list = childNamed(t, t.root, "definedNames");
  if (list === undefined) return [];
  return childrenNamed(t, list, "definedName").map((el) => {
    const local = attrAt(t, el, "localSheetId")?.value;
    return {
      el,
      name: attrAt(t, el, "name")?.value ?? "",
      local: local === undefined ? null : Number(local),
      text: textOf(t, el)?.text ?? "",
    };
  });
}

/** The names a formula reads, in lower case. */
const readsNames = (formula: string): string[] =>
  refsOf(formula).flatMap((k) => (k.target.kind === "name" ? [k.target.name.toLowerCase()] : []));

export interface NamesCopied {
  /** The names of the workbook the copy has one of its own for. */
  readonly own: readonly string[];
  readonly splices: readonly XmlSplice[];
}

/**
 * The names the copy at position `to` takes. `was`: the workbook part before the copy, its first sheet at `from`;
 * `named`: the same part with every reference to the first sheet naming the copy; `now`: the part with the copy's
 * <sheet> in it, which the names are written to; `formulas`: those of the copy's parts.
 */
export function copiedNames(
  parts: { readonly was: XmlTokens; readonly named: XmlTokens; readonly now: XmlTokens },
  from: number,
  to: number,
  formulas: Iterable<string>,
): NamesCopied {
  const { was, named, now } = parts;
  const before = namedIn(was);
  const after = namedIn(named);
  const locals = new Set(before.flatMap((n) => (n.local === from ? [n.name.toLowerCase()] : [])));
  const books = new Map(before.flatMap((n, k) => (n.local === null ? [[n.name.toLowerCase(), k] as const] : [])));
  const used = new Set<string>();
  const queue = [...formulas].flatMap(readsNames);
  for (const n of queue) {
    const k = books.get(n);
    if (used.has(n) || k === undefined || locals.has(n)) continue;
    used.add(n);
    queue.push(...readsNames(before[k]?.text ?? ""));
  }
  // A name reads the first sheet by its own text, or through one that does.
  const reads = (n: string, seen: ReadonlySet<string> = new Set()): boolean => {
    const k = books.get(n);
    if (k === undefined || seen.has(n)) return false;
    const text = before[k]?.text ?? "";
    return after[k]?.text !== text || readsNames(text).some((x) => reads(x, new Set([...seen, n])));
  };
  const own = before.filter((n) => n.local === null && used.has(n.name.toLowerCase()) && reads(n.name.toLowerCase()));
  const made = before.flatMap((n, k) => (n.local === from || own.includes(n) ? [{ ...n, text: after[k]?.text ?? n.text }] : []));
  const list = childNamed(now, now.root, "definedNames");
  if (made.length === 0 || list === undefined) return { own: [], splices: [] };
  const end = now.start[now.pair[list] ?? list] ?? 0;
  const text = made
    .map((n) => {
      const tag = tagName(was, n.el);
      const attrs = attributesOf(was, n.el)
        .filter((a) => a.name !== "localSheetId")
        .map((a) => ` ${a.name}="${a.raw.replaceAll('"', "&quot;")}"`)
        .join("");
      return `<${tag}${attrs} localSheetId="${to}">${escapeText(n.text)}</${tag}>`;
    })
    .join("");
  return { own: own.map((n) => n.name), splices: [{ from: end, to: end, text }] };
}
