// A paragraph split as Word writes Enter under tracking: the paragraph ends at the break, every half
// but the last is a new paragraph whose mark is marked inserted and copies the paragraph's properties, and the last
// half keeps the paragraph's own start tag, properties and mark. Rejecting the inserted marks joins the halves back,
// the last keeping its properties (merges.ts), so the paragraph is as it was.
import { ownStamp, type TurnStamp } from "@agentic-office/types";
import type { NewRun, Region } from "../../ops/diff.ts";
import { PARAGRAPH_BREAK } from "../../ops/diff.ts";
import { child, children, type Named } from "../../wml/index.ts";
import { elementRange, tagName, TOKEN, tokenText, type XmlSplice } from "../../xml/index.ts";
import { readRevision } from "../read/shape.ts";
import type { RevisionIds } from "./ids.ts";
import { markRevision, openRevision, type W } from "./xml.ts";

const NOT_COPIED = new Set(["w:rPr", "w:sectPr", "w:pPrChange"]);
const MARK_REVISIONS = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]);

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** A new half's start: `<w:p>` and the paragraph's properties and mark properties, its mark marked inserted. */
function newHalf(n: Named, p: number, w: W, ids: RevisionIds, stamp: TurnStamp): string {
  const pPr = child(n, p, "w:pPr");
  const kept = children(n, pPr).filter((c) => !NOT_COPIED.has(n.name[c] ?? ""));
  const rPr = child(n, pPr, "w:rPr");
  const mark = children(n, rPr).filter((c) => !MARK_REVISIONS.has(n.name[c] ?? ""));
  const rPrXml = `<${w.el("rPr")}>${markRevision(w, "ins", ids, stamp)}${mark.map((c) => source(n, c)).join("")}</${w.el("rPr")}>`;
  return `<${w.el("p")}><${w.el("pPr")}>${kept.map((c) => source(n, c)).join("")}${rPrXml}</${w.el("pPr")}>`;
}

/** The splice that makes paragraph p's start the first half's: a new start tag and properties in place of its own. */
export function firstHalf(
  n: Named,
  p: number,
  w: W,
  ids: RevisionIds,
  stamp: TurnStamp,
): XmlSplice {
  const pPr = child(n, p, "w:pPr");
  const to = pPr >= 0 ? elementRange(n.t, pPr).to : (n.t.start[p + 1] ?? 0);
  return { from: n.t.start[p] ?? 0, to, text: newHalf(n, p, w, ids, stamp) };
}

/**
 * The markup at a break: the elements open there closed up to the paragraph, the paragraph ended, the next half's
 * start, and the elements reopened. `last`: the next half is the last, which takes the paragraph's own start and
 * properties. The turn's own insertion reopens under a new id, since one id may not name two paragraphs' revisions.
 */
export function breakMarkup(
  n: Named,
  p: number,
  inner: number,
  last: boolean,
  w: W,
  ids: RevisionIds,
  stamp: TurnStamp,
): string {
  const t = n.t;
  const chain: number[] = [];
  for (let a = inner; a !== -1 && a !== p; a = t.parent[a] ?? -1) chain.push(a);
  const close = chain.map((a) => `</${tagName(t, a)}>`).join("");
  const reopen = [...chain]
    .reverse()
    .map((a) => {
      const r = n.name[a] === "w:ins" ? readRevision(n, a, "ins") : null;
      return r !== null && ownStamp(stamp, r.author, r.date)
        ? openRevision(w, "ins", ids, stamp)
        : tokenText(t, a);
    })
    .join("");
  const pPr = child(n, p, "w:pPr");
  const next = last
    ? `${tokenText(t, p)}${pPr >= 0 ? source(n, pPr) : ""}`
    : newHalf(n, p, w, ids, stamp);
  return `${close}</${w.el("p")}>${next}${reopen}`;
}

/** The element a source offset inside paragraph p lies directly in. */
export function parentAt(n: Named, p: number, offset: number): number {
  const t = n.t;
  for (let k = p + 1; k <= (t.pair[p] ?? p); k++) {
    if (t.start[k] !== offset) continue;
    return t.kind[k] === TOKEN.end ? (t.pair[k] ?? p) : (t.parent[k] ?? p);
  }
  return p;
}

/** A region's new text cut at its paragraph breaks: one region per half, each with the pieces the agent marked in it. */
export function halvesOf(r: Region): Region[] {
  const texts = r.text.split(PARAGRAPH_BREAK);
  if (r.runs === undefined) return texts.map((text) => ({ ...r, text }));
  const runs: NewRun[][] = [[]];
  for (const piece of r.runs) {
    const cut = piece.text.split(PARAGRAPH_BREAK);
    cut.forEach((text, k) => {
      if (k > 0) runs.push([]);
      if (text !== "") runs.at(-1)?.push({ ...piece, text });
    });
  }
  return texts.map((text, k) => ({ ...r, text, runs: runs[k] ?? [] }));
}
