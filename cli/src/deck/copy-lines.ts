// The paragraphs of each piece a save copied, as the file read back gives them, against the lines that asked for them.
// The copy's words are written before its paragraphs have anchors, by edits that name the piece (shape-copy.ts), so a
// paragraph may end otherwise than its line: its bold on the copied paragraph's words, say. Each that differs is laid
// onto the copy's own line for it, `{anchor} words`, in the folder, and the save's next pass writes it there as any
// paragraph's line, or names it. What a line adds is asked, words, marks, a bullet or a deeper level; a bullet or
// level it leaves out stays as copied, since a copy takes that piece's look.
import { allPieces, parseSlide, type Known, type ParaNode, type PieceNode } from "@agentic-office/service/ao/deck";
import { BULLET } from "./diff-paras.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";
import { inLook, sameWords } from "./held.ts";
import type { Sent } from "./send.ts";

export interface CopyLines {
  /** Each slide file of the folder that has a paragraph laid onto its line. */
  readonly texts: ReadonlyMap<string, string>;
  /** Those with one named by no refusal yet, which the save goes on to write. */
  readonly again: ReadonlySet<string>;
}

const MARK = `${BULLET} `;

/** A paragraph as the agent's lines ask it: its words with the bullet they start with, and its level. */
interface Asked {
  readonly words: string;
  readonly level: number;
}

/** The paragraphs of a piece the agent wrote in `text`: words after its line's `: `, then the lines under it. */
const askedOf = (p: PieceNode, text: readonly string[]): Asked[] => [
  ...(p.text === null || p.text === "" ? [] : [{ words: p.text, level: 1 }]),
  ...p.paras.map((x) => ({ words: (text[x.line - 1] ?? "").trim(), level: x.level })),
];

/** The copy's line `raw` of its paragraph `d` as `x` asks it; `raw` itself where the paragraph is so. */
function laid(raw: string, d: ParaNode, x: Asked, same: (a: string, b: string, at: string | null) => boolean): string {
  const [, indent = "", anchor = "", now = ""] = /^(\s*)(\{[a-z0-9]+\} )(.*)$/u.exec(raw) ?? [];
  const words = now.startsWith(MARK) && !x.words.startsWith(MARK) ? MARK + x.words : x.words;
  if (x.level <= d.level && same(words, now, d.anchor)) return raw;
  return `${indent}${"  ".repeat(Math.max(0, x.level - d.level))}${anchor}${words}`;
}

/** `files`: the folder's files the save keeps lines of; any other is the layout's own. */
export function copyLines(
  agent: ReadonlyMap<string, string>,
  base: DeckBase,
  layout: Layout,
  sent: Sent,
  files: ReadonlyMap<string, string>,
): CopyLines {
  const texts = new Map<string, string>();
  const again = new Set<string>();
  const known = knownOf(base);
  const made = [...sent.pieces.values()].map((m) => m.anchor);
  const mine = { ...known, pieces: new Set([...known.pieces, ...made]) };
  const equal = sameWords(base, layout);
  const pieceIn = (text: string, k: Known, a: string): PieceNode | undefined =>
    allPieces(parseSlide(text, k, base.layouts).pieces).find((p) => p.anchor === a);
  for (const c of sent.written) {
    const a = c.makes === undefined || !("copy" in c.op) ? undefined : sent.pieces.get(c.makes)?.anchor;
    const file = layout.base.slides.find((s) => s.anchor === c.slide)?.file ?? "";
    const [fresh, wrote] = [layout.files.get(file)?.text, agent.get(c.at.file)];
    // A piece copied whole is laid whole (whole-lines.ts).
    if (c.whole !== undefined || a === undefined || fresh === undefined || wrote === undefined) continue;
    const [want, has] = [pieceIn(wrote, mine, a), pieceIn(fresh, knownOf(layout.base), a)];
    const asks = want === undefined ? [] : askedOf(want, wrote.split("\n"));
    // A copy of another count of paragraphs is not held (held.ts); one paragraph is on the piece's own line.
    if (has === undefined || has.paras.length !== asks.length) continue;
    // A new member's words typed plain stay in the look of the member it copies, as every piece of its row has it.
    const same = (x: string, y: string, at: string | null): boolean => equal(x, y, at) || (c.op.member === true && inLook(x, y));
    const refused = sent.refused.filter((r) => r.change.after === c.makes).map((r) => r.change.copied?.paragraph);
    const lines = (texts.get(file) ?? files.get(file) ?? fresh).split("\n");
    has.paras.forEach((d, i) => {
      const at = lines.findIndex((l) => l.trimStart().startsWith(`{${d.anchor ?? ""}} `));
      const [raw, x] = [lines[at], asks[i]];
      const to = raw === undefined || x === undefined ? raw : laid(raw, d, x, same);
      if (to === undefined || to === raw) return;
      lines[at] = to;
      texts.set(file, lines.join("\n"));
      if (!refused.includes(i)) again.add(file);
    });
  }
  return { texts, again };
}
