// A move as one tracked revision: the moved paragraphs' runs and marks inside w:moveFrom at the source and their copies
// inside w:moveTo at the destination, each half bracketed by a move range whose shared w:name links the two; the ranges
// sit between blocks, so each moved paragraph's mark lies inside them. Accepting keeps the destination, rejecting the
// source (decide.ts). No DocOp calls it yet. Only paragraphs that hold runs alone move, so no bookmark or comment id
// is copied.
import type { TurnStamp } from "@agentic-office/types";
import type { Named } from "../../wml/index.ts";
import { child, children } from "../../wml/index.ts";
import { elementRange, type XmlSplice } from "../../xml/index.ts";
import { markSplice, propsOf } from "./blocks.ts";
import type { RevisionIds } from "./ids.ts";
import { closeRevision, markRevision, openRevision, wAt, type W } from "./xml.ts";

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

function range(
  w: W,
  side: "From" | "To",
  edge: "Start" | "End",
  id: number,
  name: string,
  stamp: TurnStamp,
): string {
  const tag = w.el(`move${side}Range${edge}`);
  if (edge === "End") return `<${tag} ${w.el("id")}="${id}"/>`;
  const attrs = w.revision(id, stamp);
  return `<${tag}${attrs} ${w.el("name")}="${name}"/>`;
}

/** The paragraph's content children, or null when it holds anything but properties and runs. */
function runsOf(n: Named, p: number): number[] | null {
  const kids = children(n, p).filter((c) => n.name[c] !== "w:pPr");
  return kids.every((c) => n.name[c] === "w:r") ? kids : null;
}

/**
 * Paragraphs `paras` (consecutive w:p of one container) moved before paragraph `before`, under move name `name`.
 * Returns the splices in document order, or null when a paragraph holds more than runs.
 */
export function moveParagraphs(
  n: Named,
  paras: readonly number[],
  before: number,
  name: string,
  ids: RevisionIds,
  stamp: TurnStamp,
): XmlSplice[] | null {
  const runs = paras.map((p) => runsOf(n, p));
  if (runs.some((r) => r === null) || paras.length === 0) return null;
  const w = wAt(n.t, paras[0] ?? 0);
  const fromId = ids.next();
  const toId = ids.next();
  const out: XmlSplice[] = [];
  const copies: string[] = [];
  paras.forEach((p, k) => {
    const kids = runs[k] ?? [];
    const first = k === 0;
    const last = k === paras.length - 1;
    out.push(markSplice(n, p, ["moveFrom"], ids, stamp));
    const content = kids.map((c) => source(n, c)).join("");
    const span =
      kids.length === 0
        ? null
        : { from: n.t.start[kids[0] ?? 0] ?? 0, to: elementRange(n.t, kids.at(-1) ?? 0).to };
    const at = span ?? {
      from: elementRange(n.t, child(n, p, "w:pPr")).to,
      to: elementRange(n.t, child(n, p, "w:pPr")).to,
    };
    const wrapped =
      content === ""
        ? ""
        : `${openRevision(w, "moveFrom", ids, stamp)}${content}${closeRevision(w, "moveFrom")}`;
    out.push({ ...at, text: wrapped });
    if (first) {
      const start = n.t.start[p] ?? 0;
      out.push({ from: start, to: start, text: range(w, "From", "Start", fromId, name, stamp) });
    }
    if (last) {
      const end = elementRange(n.t, p).to;
      out.push({ from: end, to: end, text: range(w, "From", "End", fromId, name, stamp) });
    }
    const [pPr] = propsOf(n, p).split("|");
    const moved =
      content === ""
        ? ""
        : `${openRevision(w, "moveTo", ids, stamp)}${content}${closeRevision(w, "moveTo")}`;
    const markProps = `<${w.el("rPr")}>${markRevision(w, "moveTo", ids, stamp)}</${w.el("rPr")}>`;
    copies.push(
      `${first ? range(w, "To", "Start", toId, name, stamp) : ""}<${w.el("p")}><${w.el("pPr")}>${pPr ?? ""}${markProps}</${w.el("pPr")}>${moved}</${w.el("p")}>${last ? range(w, "To", "End", toId, name, stamp) : ""}`,
    );
  });
  const at = n.t.start[before] ?? 0;
  out.push({ from: at, to: at, text: copies.join("") });
  // A range marker at a paragraph's start goes before that paragraph's own splices at the same offset.
  return out.sort((a, b) => a.from - b.from || (a.text.includes("RangeStart") ? -1 : 0));
}
