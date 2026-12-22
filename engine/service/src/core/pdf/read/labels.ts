// Page labels as a viewer prints them (ISO 32000-2 12.4.2): the catalog's /PageLabels number tree gives each range a
// style, a prefix and a first number. A page before the first range, or a file with no tree, has none.
import { dictOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { catalogOf, nameAt, numAt, resolve, textAt } from "./values.ts";

interface Range {
  readonly from: number;
  readonly style: string | null;
  readonly prefix: string;
  readonly start: number;
}

/** A number tree's leaves, in key order. */
export function numberTree(
  doc: ObjectDoc,
  root: PdfValue | null,
): { key: number; value: PdfValue | null }[] {
  const out: { key: number; value: PdfValue | null }[] = [];
  const seen = new Set<PdfDict>();
  const walk = (node: PdfDict | null, depth: number): void => {
    if (node === null || seen.has(node) || depth > 32) return;
    seen.add(node);
    const nums = resolve(doc, node.get("Nums"));
    const items = nums?.t === "array" ? nums.v : [];
    for (let i = 0; i + 1 < items.length; i += 2) {
      const key = resolve(doc, items[i]);
      if (key?.t === "num") out.push({ key: key.v, value: items[i + 1] ?? null });
    }
    const kids = resolve(doc, node.get("Kids"));
    for (const kid of kids?.t === "array" ? kids.v : []) walk(dictOf(resolve(doc, kid)), depth + 1);
  };
  walk(dictOf(resolve(doc, root)), 0);
  return out.sort((a, b) => a.key - b.key);
}

const ROMAN: readonly [number, string][] = [
  [1000, "m"],
  [900, "cm"],
  [500, "d"],
  [400, "cd"],
  [100, "c"],
  [90, "xc"],
  [50, "l"],
  [40, "xl"],
  [10, "x"],
  [9, "ix"],
  [5, "v"],
  [4, "iv"],
  [1, "i"],
];

export function roman(n: number): string {
  let out = "";
  let left = n;
  for (const [value, text] of ROMAN) {
    while (left >= value) {
      out += text;
      left -= value;
    }
  }
  return out;
}

/** 1 to 26 are a to z, 27 is aa, 28 bb (Table 161). */
export const letters = (n: number): string =>
  String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);

function numbered(style: string | null, n: number): string {
  if (style === null) return "";
  switch (style) {
    case "D":
      return String(n);
    case "R":
      return roman(n).toUpperCase();
    case "r":
      return roman(n);
    case "A":
      return letters(n).toUpperCase();
    case "a":
      return letters(n);
    default:
      return "";
  }
}

/** Each page's label, by 0-based page index; null where no range applies. */
export function pageLabels(doc: ObjectDoc, pageCount: number): (string | null)[] {
  const tree = numberTree(doc, resolve(doc, dictOf(catalogOf(doc))?.get("PageLabels")));
  const ranges: Range[] = tree.map(({ key, value }) => ({
    from: key,
    style: nameAt(doc, value, "S"),
    prefix: textAt(doc, value, "P") ?? "",
    start: Math.max(1, numAt(doc, value, "St") ?? 1),
  }));
  return Array.from({ length: pageCount }, (_, page) => {
    const range = ranges.findLast((r) => r.from <= page);
    return range === undefined
      ? null
      : range.prefix + numbered(range.style, range.start + page - range.from);
  });
}
