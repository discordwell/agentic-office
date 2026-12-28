// The bookmarks of a joined file, and the ranges that somebody may edit in a protected one, each with its beginning and its end: one of the two can have come or gone with a line
// that the other is not on.
import type { OpenDocument } from "@agentic-office/contracts";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { attr, readDocument, type Named } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";

interface Halves {
  readonly starts: ReadonlyMap<string, number>;
  readonly ends: ReadonlyMap<string, number>;
}
const halvesIn = (n: Named, kind: "bookmark" | "perm"): Halves => {
  const of = (name: string): Map<string, number> => new Map(n.name.flatMap((x, i) => (x === name ? [[attr(n, i, "w", "id") ?? "", i] as const] : [])));
  return { starts: of(`w:${kind}Start`), ends: of(`w:${kind}End`) };
};
/** The ids of those with one half alone. */
const alone = ({ starts, ends }: Halves): Set<string> => new Set([...starts.keys(), ...ends.keys()].filter((id) => !starts.has(id) || !ends.has(id)));

/**
 * `now`: what stood alone there is as it was. An end alone goes, and what only begins ends with its paragraph; but half a
 * range that somebody may edit in a protected file goes, as nobody gets more leave than there was.
 */
export function wholeBookmarks(now: OpenDocument, doc: OpenDocument): OpenDocument | string {
  const was = new Map(readDocument(now).stories.map((s) => [s.part, s.named] as const));
  const edits = readDocument(doc).stories.flatMap(({ part, named: n }): PartEdit[] => {
    if (!/<w:(?:bookmark|perm)/u.test(n.t.source) || n.t.source === was.get(part)?.t.source) return [];
    const old = was.get(part);
    const [half, had] = [halvesIn(n, "bookmark"), old === undefined ? new Set<string>() : alone(halvesIn(old, "bookmark"))];
    const [leave, hadLeave] = [halvesIn(n, "perm"), old === undefined ? new Set<string>() : alone(halvesIn(old, "perm"))];
    const lost = [...alone(leave)].flatMap((id): XmlSplice[] => {
      const el = leave.starts.get(id) ?? leave.ends.get(id);
      return hadLeave.has(id) || el === undefined ? [] : [{ ...elementRange(n.t, el), text: "" }];
    });
    const splices = [...alone(half)].flatMap((id): XmlSplice[] => {
      const [start, end] = [half.starts.get(id), half.ends.get(id)];
      if (had.has(id)) return [];
      if (start === undefined) return end === undefined ? [] : [{ ...elementRange(n.t, end), text: "" }];
      let p = start;
      while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
      const at = p < 0 ? elementRange(n.t, start).to : (n.t.start[n.t.pair[p] ?? p] ?? 0);
      return [{ from: at, to: at, text: `<w:bookmarkEnd w:id="${id}"/>` }];
    });
    return splices.length + lost.length === 0 ? [] : [{ part, text: spliceXml(n.t.source, [...splices, ...lost].sort((x, y) => x.from - y.from)) }];
  });
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  return r.ok ? r.doc : r.refusal.detail;
}
