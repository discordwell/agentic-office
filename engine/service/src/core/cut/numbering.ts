// The numbering part of a cut: the lists its lines and styles reach, the levels of their definitions started where their
// items go on, and a new list with a definition of its own for the items after a gap (lists.ts).
import { markupAt } from "../constructs/xml.ts";
import { ListIds } from "../join/lists.ts";
import { first, Source } from "../join/source.ts";
import { goneAt } from "../join/theme.ts";
import { child, children, intAttr, wVal, type Named } from "../wml/names.ts";
import { attributesOf, localName, spliceXml, type XmlSplice } from "../xml/index.ts";
import type { CutLists, Starts } from "./lists.ts";
import { goneSplices, type Reached } from "./reached.ts";

/** What a definition says of itself, which a copy of it does not. */
const ITS_OWN: ReadonlySet<string> = new Set(["w:pStyle", "w:styleLink", "w:numStyleLink", "w:name"]);

export function numberingText(n: Named, lists: CutLists, reached: Reached): string {
  const source = new Source(n);
  const ids = new ListIds();
  ids.hold(n);
  const m = markupAt(n, n.t.root);
  /** A level's markup that starts at a number. */
  const startSplices = (lvl: number, start: number | undefined): XmlSplice[] => {
    if (start === undefined || lvl < 0) return [];
    const own = child(n, lvl, "w:start");
    const xml = m.tag("start", [["w:val", `${start}`]], true);
    return [own < 0 ? first(n, lvl, xml) : { ...goneAt(n, own), text: xml }];
  };
  const definitionSplices = (el: number, starts: Starts | undefined): XmlSplice[] =>
    children(n, el).flatMap((c) => (n.name[c] === "w:lvl" ? startSplices(c, starts?.get(intAttr(n, c, "w", "ilvl") ?? -1)) : []));
  /** The levels that a list sets over its definition's, with these starts. `fresh`: its definition says where they start. */
  const levels = (num: number, starts: Starts, fresh: boolean): string =>
    Array.from({ length: 9 }, (_, ilvl) => {
      const own = children(n, num).find((c) => n.name[c] === "w:lvlOverride" && intAttr(n, c, "w", "ilvl") === ilvl) ?? -1;
      const lvl = child(n, own, "w:lvl");
      const start = starts.get(ilvl) ?? (fresh ? null : intOf(n, child(n, own, "w:startOverride")));
      if (start === null && lvl < 0) return "";
      const says = start === null ? "" : m.tag("startOverride", [["w:val", `${start}`]], true);
      return `${m.tag("lvlOverride", [["w:ilvl", `${ilvl}`]])}${says}${lvl < 0 ? "" : source.element(lvl, startSplices(lvl, starts.get(ilvl)))}</${m.w.el("lvlOverride")}>`;
    }).join("");
  const list = (num: number, abstract: string, starts: Starts, open: string, fresh: boolean): string =>
    `${open}${m.tag("abstractNumId", [["w:val", abstract]], true)}${levels(num, starts, fresh)}</${m.w.el("num")}>`;

  const splices: XmlSplice[] = [];
  const added = new Set(lists.more.map((x) => x.numId));
  for (const [numId, starts] of lists.starts) {
    const num = reached.numAt(numId);
    if (added.has(numId) || num < 0) continue;
    const { t } = n;
    const [from, to] = [t.start[num] ?? 0, t.start[(t.pair[num] ?? num) + 1] ?? t.source.length];
    const open = t.source.slice(from, t.start[num + 1]);
    splices.push({ from, to, text: list(num, wVal(n, child(n, num, "w:abstractNumId")) ?? "", starts, open, false) });
  }
  const copies = new Set(lists.more.map((x) => x.abstract));
  for (const [id, starts] of lists.definitions) if (!copies.has(id) && reached.abstractAt(id) >= 0) splices.push(...definitionSplices(reached.abstractAt(id), starts));
  const abstracts = lists.more.map(({ abstract, copyOf }) => {
    const el = reached.abstractAt(copyOf);
    const id = attributesOf(n.t, el).find((a) => localName(a.name) === "abstractNumId");
    const nsid = child(n, el, "w:nsid");
    const gone: XmlSplice[] = [];
    for (let i = el + 1; i < (n.t.pair[el] ?? el); i++) if (ITS_OWN.has(n.name[i] ?? "")) gone.push(goneAt(n, i));
    return source.element(el, [
      ...gone,
      ...definitionSplices(el, lists.definitions.get(abstract)),
      ...(id === undefined ? [] : [{ from: id.valueStart, to: id.valueEnd, text: abstract }]),
      // Word takes two definitions of one w:nsid for one list.
      ...(nsid < 0 ? [] : [{ ...goneAt(n, nsid), text: m.tag("nsid", [["w:val", ids.nsid(`${abstract} ${wVal(n, nsid) ?? ""}`)]], true) }]),
    ]);
  });
  const nums = lists.more.map(({ numId, from, abstract }) => list(reached.numAt(from), abstract, lists.starts.get(numId) ?? new Map(), m.tag("num", [["w:numId", `${numId}`]]), true));
  const kids = children(n, n.t.root);
  const end = n.t.start[n.t.pair[n.t.root] ?? n.t.root] ?? 0;
  const before = (names: readonly string[], xml: readonly string[]): XmlSplice[] => {
    const next = kids.find((c) => names.includes(n.name[c] ?? ""));
    const at = next === undefined ? end : (n.t.start[next] ?? end);
    return xml.length === 0 ? [] : [{ from: at, to: at, text: xml.join("") }];
  };
  const gone = goneSplices(n, reached.listsGone()).filter((g) => !splices.some((s) => s.from >= g.from && s.to <= g.to));
  return spliceXml(n.t.source, [...before(["w:num", "w:numIdMacAtCleanup"], abstracts), ...before(["w:numIdMacAtCleanup"], nums), ...splices, ...gone]);
}

const intOf = (n: Named, el: number): number | null => (el < 0 ? null : intAttr(n, el, "w", "val"));
