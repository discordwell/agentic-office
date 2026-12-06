// Rows and a container's last paragraph since an earlier version, as Word records them on the later version: a new
// row's w:trPr, runs and marks marked inserted; a row the later version lost written back where it stood, marked
// deleted (revisions/write/tables.ts, rowDeletion); a paragraph added after a container's last one as the mark before
// it and its runs marked inserted, since the container's own last mark is never tracked. A row inside another table's
// cell, one that holds a table, and one whose copy would need markup the later version lacks stay as they are,
// untracked.
import type { AnchorId, PartName } from "@agentic-office/types";
import { insertedRuns, markSplice } from "../revisions/write/blocks.ts";
import { rowDeletion } from "../revisions/write/tables.ts";
import { markRevision, wAt } from "../revisions/write/xml.ts";
import { child, children, type Named, type WDoc } from "../wml/index.ts";
import { elementRange, spliceXml, TOKEN, type XmlSplice } from "../xml/index.ts";
import { samePrefix, sourceOf, type Pass } from "./since-pass.ts";
import type { Item } from "./sides.ts";
import type { StoryCompare } from "./steps.ts";

/** Markup a row copied back may not hold: it points into parts, ids or ranges the later version may not have. */
const NOT_COPIED =
  /<(?:\w+:)?(?:tbl|drawing|pict|object|fldSimple|fldChar|commentRangeStart|commentReference|bookmarkStart|footnoteReference|endnoteReference|sdt|ins|del|moveFrom|moveTo|rPrChange|pPrChange|trPrChange|tcPrChange|cellIns|cellDel)\b|\br:(?:id|embed|link)=/u;
/** A table inside a row: its own rows would be marked twice. */
const NESTED = /<(?:\w+:)?tbl\b/u;

const rowOf = (x: Item): number => (x.block.source.k === "row" ? x.block.source.row.at : -1);
const paraOf = (x: Item): number => (x.block.source.k === "p" ? x.block.source.para.at : -1);
const startsWith = (path: readonly number[], prefix: readonly number[]): boolean =>
  path.length >= prefix.length && prefix.every((x, i) => path[i] === x);

/** The anchors of a block and of every block inside it. */
const within = (items: readonly Item[], x: Item): AnchorId[] =>
  items.flatMap((y) =>
    y.anchor !== null && startsWith(y.block.path, x.block.path) ? [y.anchor] : [],
  );

/** True when paragraph `p`'s mark already holds an insertion or a deletion. */
const marked = (n: Named, p: number): boolean => {
  const rPr = child(n, child(n, p, "w:pPr"), "w:rPr");
  return rPr >= 0 && (child(n, rPr, "w:ins") >= 0 || child(n, rPr, "w:del") >= 0);
};

/** Row `tr`'s w:trPr marked inserted, made when the row has none (after its w:tblPrEx). */
function rowMark(n: Named, tr: number, p: Pass): XmlSplice {
  const w = wAt(n.t, tr);
  const mark = markRevision(w, "ins", p.ids, p.stamp);
  const kids = children(n, tr);
  const trPr = kids.find((c) => n.name[c] === "w:trPr");
  const whole = `<${w.el("trPr")}>${mark}</${w.el("trPr")}>`;
  if (trPr === undefined) {
    const ex = kids.find((c) => n.name[c] === "w:tblPrEx");
    const at = ex === undefined ? (n.t.start[tr + 1] ?? 0) : elementRange(n.t, ex).to;
    return { from: at, to: at, text: whole };
  }
  if (n.t.kind[trPr] === TOKEN.empty) return { ...elementRange(n.t, trPr), text: whole };
  const change = children(n, trPr).find((c) => n.name[c] === "w:trPrChange");
  const at = n.t.start[change ?? n.t.pair[trPr] ?? trPr] ?? 0;
  return { from: at, to: at, text: mark };
}

/** A row only the later version has, marked inserted with all it holds; false when it cannot be. */
function inserted(p: Pass, n: Named, tr: number, part: PartName): boolean {
  const trPr = children(n, tr).find((c) => n.name[c] === "w:trPr") ?? -1;
  if (NESTED.test(sourceOf(n, tr)) || child(n, trPr, "w:ins") >= 0 || child(n, trPr, "w:del") >= 0)
    return false;
  const splices = [rowMark(n, tr, p)];
  for (let i = tr + 1; i < (n.t.pair[tr] ?? tr); i++) {
    if (n.name[i] !== "w:p" || n.t.kind[i] === TOKEN.end) continue;
    splices.push(...insertedRuns(n, i, p.ids, p.stamp));
    if (!marked(n, i)) splices.push(markSplice(n, i, ["ins"], p.ids, p.stamp));
  }
  p.add(part, ...splices);
  return true;
}

/** True when copied markup names a style or a list the later version's definitions lack. */
function missing(xml: string, wdoc: WDoc): boolean {
  for (const m of xml.matchAll(
    /<(?:\w+:)?(pStyle|rStyle|tblStyle|numId)\b[^>]*?\bw:val="([^"]*)"/gu,
  )) {
    const [, kind, value = ""] = m;
    const has =
      kind === "numId"
        ? value === "0" || wdoc.numbering.nums.has(Number(value))
        : wdoc.sheet.byId.has(value);
    if (!has) return true;
  }
  return false;
}

/** Where a row only the earlier version has goes: beside the later version's partner of its nearest paired sibling. */
function placeOf(c: StoryCompare, n: Named, k: number, y: Item): number | null {
  const sibling = (s: StoryCompare["steps"][number] | undefined): number =>
    s?.k === "pair" && s.b.cls === "row" && s.b.parent === y.parent ? rowOf(s.a) : -1;
  for (let i = k - 1; i >= 0; i--) {
    const tr = sibling(c.steps[i]);
    if (tr >= 0) return elementRange(n.t, tr).to;
  }
  for (let i = k + 1; i < c.steps.length; i++) {
    const tr = sibling(c.steps[i]);
    if (tr >= 0) return n.t.start[tr] ?? null;
  }
  return null;
}

/** The rows of one story inserted or deleted since the earlier version, written; the anchors written go in `p`. */
export function rowsSince(p: Pass, c: StoryCompare, wdoc: WDoc): void {
  const t = c.a;
  const a = c.b;
  if (t === null || a === null) return;
  const nt = t.story.named;
  const na = a.story.named;
  const back = new Map<number, string[]>();
  c.steps.forEach((s, k) => {
    if (s.k === "del" && s.a.cls === "row" && s.a.row < 0) {
      if (inserted(p, nt, rowOf(s.a), t.story.part))
        for (const x of within(t.items, s.a)) p.written.add(x);
      return;
    }
    if (s.k !== "ins" || s.b.cls !== "row" || s.b.row >= 0) return;
    const tr = rowOf(s.b);
    const at = placeOf(c, nt, k, s.b);
    const xml = tr < 0 ? "" : sourceOf(na, tr);
    if (at === null || tr < 0 || NOT_COPIED.test(xml) || missing(xml, wdoc)) return;
    if (!samePrefix(na, tr, nt, nt.t.root)) return;
    const from = elementRange(na.t, tr).from;
    const deleted = rowDeletion(na, tr, p.ids, p.stamp).map((x) => ({
      ...x,
      from: x.from - from,
      to: x.to - from,
    }));
    back.set(at, [...(back.get(at) ?? []), spliceXml(xml, deleted)]);
    for (const x of within(a.items, s.b)) p.written.add(x);
  });
  for (const [at, rows] of back) p.add(t.story.part, { from: at, to: at, text: rows.join("") });
  for (const s of c.steps) {
    if (s.k !== "del" || s.a.cls !== "table" || s.a.nested || s.a.anchor === null) continue;
    const table = s.a.anchor;
    if (within(t.items, s.a).every((x) => x === table || p.written.has(x))) p.written.add(table);
  }
}

/**
 * A paragraph only the later version has that ends its container, which the redline leaves (container_edge): the
 * mark of the nearest paragraph before it that both versions hold, and its own runs, marked inserted. The new
 * paragraphs between them must be marked inserted already.
 */
export function lastSince(p: Pass, c: StoryCompare, edges: ReadonlySet<AnchorId>): void {
  const t = c.a;
  if (t === null) return;
  const n = t.story.named;
  const only = new Set(c.steps.flatMap((s) => (s.k === "del" ? [paraOf(s.a)] : [])));
  for (const s of c.steps) {
    if (s.k !== "del" || s.a.anchor === null || !edges.has(s.a.anchor)) continue;
    const para = paraOf(s.a);
    if (para < 0) continue;
    let kept = -1;
    let between = true;
    for (const x of children(n, n.t.parent[para] ?? -1)
      .filter((y) => y < para)
      .reverse()) {
      if (n.name[x] === "w:tbl" || n.name[x] === "w:sdt") break;
      if (n.name[x] !== "w:p") continue;
      if (!only.has(x)) {
        kept = x;
        break;
      }
      between &&= marked(n, x);
    }
    if (kept < 0 || !between || marked(n, kept)) continue;
    p.add(
      t.story.part,
      markSplice(n, kept, ["ins"], p.ids, p.stamp),
      ...insertedRuns(n, para, p.ids, p.stamp),
    );
    p.written.add(s.a.anchor);
  }
}
