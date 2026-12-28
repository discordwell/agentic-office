// The lists that a small file knew and that none of its lines is in now, defined there as they were: a line that comes back
// is in its own list again, since two files' lists are one where they are defined alike.
import type { OpenDocument } from "@agentic-office/contracts";
import { replaceParts, savePackage } from "../opc/index.ts";
import { styleNumbering } from "../styles/index.ts";
import { attr, child, children, readDocument, wVal, type Named } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { servingPart } from "./carry.ts";

const byId = (n: Named, name: string, id: string): Map<string, number> =>
  new Map(children(n, n.t.root).flatMap((c) => (n.name[c] === name ? [[attr(n, c, "w", id) ?? "", c] as const] : [])));
const textOf = (n: Named, el: number): string => {
  const { from, to } = elementRange(n.t, el);
  return n.t.source.slice(from, to);
};

/** The lists that lines of a file are in, by their own markup or by their styles. */
function inUse(doc: OpenDocument): ReadonlySet<string> {
  const { stories, sheet } = readDocument(doc);
  const out = new Set<string>();
  for (const { named: n } of stories)
    n.name.forEach((name, i) => {
      if (name === "w:numId") out.add(wVal(n, i) ?? "");
      if (name !== "w:p") return;
      const list = styleNumbering(sheet, wVal(n, child(n, child(n, i, "w:pPr"), "w:pStyle")) ?? sheet.defaultParagraph)?.numId;
      if (list != null) out.add(`${list}`);
    });
  return out;
}

/** `now`, a small file, with the lists of `was`, another of the same lines, that none of its own lines is in. Gives those lists by their numbers. */
export function withLists(now: OpenDocument, was: OpenDocument): { readonly bytes: Uint8Array; readonly lists: readonly number[] } | null {
  const [there, had] = [servingPart(now, "numbering"), servingPart(was, "numbering")];
  if (there === null || had === null) return null;
  const { n } = there;
  const [nums, abstracts] = [byId(n, "w:num", "numId"), byId(n, "w:abstractNum", "abstractNumId")];
  const definitions = byId(had.n, "w:abstractNum", "abstractNumId");
  const of = (x: Named, num: number): string => wVal(x, child(x, num, "w:abstractNumId")) ?? "";
  const used = inUse(now);
  const kept = new Set([...nums].flatMap(([id, el]) => (used.has(id) ? [of(n, el)] : [])));
  const kids = children(n, n.t.root);
  const end = n.t.start[n.t.pair[n.t.root] ?? n.t.root] ?? 0;
  const at = (names: readonly string[]): number => n.t.start[kids.find((c) => names.includes(n.name[c] ?? "")) ?? -1] ?? end;
  const splices: XmlSplice[] = [];
  const lists: number[] = [];
  const written = new Set<string>();
  const write = (own: number | undefined, text: string, before: readonly string[]): void => {
    if (own === undefined) splices.push({ from: at(before), to: at(before), text });
    else if (textOf(n, own) !== text) splices.push({ ...elementRange(n.t, own), text });
  };
  for (const [id, el] of byId(had.n, "w:num", "numId")) {
    const abstract = of(had.n, el);
    const definition = definitions.get(abstract);
    if (used.has(id) || kept.has(abstract) || definition === undefined) continue;
    if (!written.has(abstract)) write(abstracts.get(abstract), textOf(had.n, definition), ["w:num", "w:numIdMacAtCleanup"]);
    written.add(abstract);
    write(nums.get(id), textOf(had.n, el), ["w:numIdMacAtCleanup"]);
    lists.push(Number(id));
  }
  if (splices.length === 0) return null;
  const made = replaceParts(now, [{ part: there.part, text: spliceXml(n.t.source, splices) }]);
  return made.ok ? { bytes: savePackage(made.doc), lists } : null;
}
