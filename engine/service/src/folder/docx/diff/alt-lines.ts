// A floating picture's line, ⟦floating picture "Map" · alt text "The two quays"⟧: the words in the quotes are its alt
// text, and other words there are written (set_alt, core constructs/alt.ts), in the body, a header or footer and a
// table's cell. A picture that stands in a line's text has its token there (atom-writes.ts).
import { altAsked, altOf } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { pairedObjects, tokenOf, type CellParts } from "./box-lines.ts";
import type { Collect } from "./collect.ts";
import type { Seq } from "./seq.ts";

const altOps = (anchor: AnchorId, was: string, now: string): DocOp[] => {
  const text = altAsked(was, now);
  return typeof text === "string" ? [{ op: "set_alt", anchor, picture: 1, text }] : [];
};

/** The changes of a file's floating pictures' lines that kinds.ts let pass. */
export function altLines(seq: Seq, out: Collect): void {
  for (const e of seq.entries) {
    if (e.refused || e.base === null || e.line.kind !== "fixed" || e.base.line.kind !== "fixed") continue;
    if (e.line.raw === e.base.line.raw) continue;
    const { anchor } = e.base;
    const ops = altOps(anchor, e.base.line.raw, e.line.raw);
    if (ops.length > 0) out.change(out.key(e.line.at), { c: "format", anchor, at: e.line.at, ops });
  }
}

/** A cell's paragraphs with each floating picture whose alt text changed as the base has it, its change written. */
export function cellAlts<P extends CellParts>(p: P, key: number, out: Collect): P {
  const now = [...p.now];
  for (const { b, n, anchor } of pairedObjects(p, (token) => altOf(token) !== null)) {
    const [was, typed] = [tokenOf(p.base[b]), tokenOf(p.now[n])];
    if (p.view.base.blocks.get(anchor)?.block.kind !== "opaque" || altAsked(was, typed) === undefined) continue;
    now[n] = p.base[b] ?? [];
    const ops = altOps(anchor, was, typed);
    if (ops.length > 0) out.change(key, { c: "format", anchor, at: p.at, ops });
  }
  return { ...p, now };
}
