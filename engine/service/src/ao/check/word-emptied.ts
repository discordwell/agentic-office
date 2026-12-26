// Paragraphs and rows whose every word a tracked change strikes out, or puts in, while the paragraph or the row itself is
// no part of that change: once it is accepted, or turned down, an empty one stays, in a list one with a number and no
// words. Word marks the end of the paragraph for it (w:del or w:ins in the w:rPr of its w:pPr), and the row (in w:trPr).
import type { OpenDocument } from "@agentic-office/contracts";
import type { Piece, Revision, WBlock, WPara, WRow } from "../../core/index.ts";
import { wordRead, type WordRead } from "./word-read.ts";
import { bodyOf } from "./word-refused.ts";

export type Settled = "accepted" | "turned down";
export interface Emptied {
  readonly what: "paragraph" | "item" | "row";
  readonly settled: Settled;
  /** The words that go. */
  readonly words: string;
}

/** The changes whose words go when all are accepted, and when all are turned down. */
const GOES: Record<Settled, readonly Revision["kind"][]> = { accepted: ["del", "moveFrom"], "turned down": ["ins", "moveTo"] };

interface Left {
  /** Whether something of it stays, and the words of it that go. */
  readonly stays: boolean;
  readonly gone: string;
}
const join = (parts: readonly Left[]): Left => ({ stays: parts.some((p) => p.stays), gone: parts.map((p) => p.gone).join("") });

function leftOf(pieces: readonly Piece[], goes: (r: Revision) => boolean, round = false): Left {
  return join(
    pieces.map((p): Left => {
      if (p.k === "mark") return { stays: false, gone: "" };
      if (p.k === "link") return leftOf(p.children, goes, round);
      const out = round || p.revs.some(goes);
      if (p.k === "control") return p.props.placeholder ? { stays: false, gone: "" } : leftOf(p.children, goes, out);
      if (p.k === "field") return out ? leftOf(p.result, goes, true) : { stays: true, gone: "" };
      if (p.k === "tab" || p.k === "break") return { stays: false, gone: out ? " " : "" };
      if (p.k === "text") return { stays: !out && p.text.trim() !== "", gone: out ? p.text : "" };
      return { stays: !out, gone: "" };
    }),
  );
}

interface Empty {
  readonly at: WPara | WRow;
  /** The words that went from it; "" for one that was empty without the change. */
  readonly gone: string;
}

/** What is empty in these blocks once the changes are settled, but for the last paragraph, which a cell and a body keep. */
function emptyIn(blocks: readonly WBlock[], goes: (r: Revision) => boolean): Empty[] {
  const out: Empty[] = [];
  // The paragraphs whose ends go run into the next that stays. An end that one person put in and another struck is known
  // by one of the two, so any that is marked may go.
  let open: { readonly para: WPara; readonly left: Left }[] = [];
  blocks.forEach((b, k) => {
    if (b.k !== "p") {
      open = [];
      if (b.k === "sdt") out.push(...emptyIn(b.blocks, goes));
      else for (const row of b.rows) if (row.mark === null) out.push(...emptyRow(row, goes));
      return;
    }
    open.push({ para: b, left: leftOf(b.pieces, goes) });
    if (b.mark !== null) return;
    const { stays, gone } = join(open.map((o) => o.left));
    if (!stays && k < blocks.length - 1 && b.sect < 0) out.push({ at: open.find((o) => o.left.gone.trim() !== "")?.para ?? b, gone: gone.replace(/\s+/gu, " ").trim() });
    open = [];
  });
  return out;
}

function emptyRow(row: WRow, goes: (r: Revision) => boolean): Empty[] {
  const cells = row.cells.map((c) => join(c.blocks.map((b) => (b.k === "p" ? leftOf(b.pieces, goes) : { stays: true, gone: "" }))));
  if (cells.some((c) => c.stays)) return row.cells.flatMap((c) => (c.mark !== null ? [] : emptyIn(c.blocks, goes)));
  return row.cells.some((c) => c.mark !== null || c.vmerge === "continue") ? [] : [{ at: row, gone: cells.map((c) => c.gone.replace(/\s+/gu, " ").trim()).filter((w) => w !== "").join(" | ") }];
}

/** Those that the change left so: of what is put in, only where more stay empty than the file had to be filled in. */
export function emptied(was: OpenDocument, now: OpenDocument): Emptied[] {
  const [before, after] = [wordRead(was), wordRead(now)];
  return (["accepted", "turned down"] as const).flatMap((settled) => {
    const goes = (r: Revision): boolean => GOES[settled].includes(r.kind);
    const all = (r: WordRead): Empty[] => emptyIn(bodyOf(r), goes);
    const here = all(after);
    if (here.every((e) => e.gone === "")) return [];
    const had = all(before);
    const old = new Set(had.map((e) => e.gone));
    const found = here.filter((e) => e.gone !== "" && !old.has(e.gone));
    if (settled === "turned down" && here.length - had.length < found.length) return [];
    return found.map(({ at, gone }): Emptied => ({ what: "k" in at ? (after.at.get(at.at)?.label == null ? "paragraph" : "item") : "row", settled, words: gone }));
  });
}
