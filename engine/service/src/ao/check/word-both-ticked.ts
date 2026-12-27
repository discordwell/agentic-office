// A question of a Word form with both its boxes ticked, "☒ Yes ☒ No", as a script leaves it that puts the same sign for
// each box of the line. Nobody can tell which was meant.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, type Finding } from "./things.ts";
import { wordRead } from "./word-read.ts";
import { tableRows } from "./word-tokens.ts";

const BOX = "([☐☑☒✓✔⊠□]|\\[[xX ]?\\])";
const TICKED = /^(?:[☑☒✓✔⊠]|\[[xX]\])$/u;
const alone = (words: string): string => `(?<![\\p{L}\\p{N}])(?:${words})(?![\\p{L}\\p{N}])`;
const [YES, NO] = [alone("yes|ja|oui|sí|sì|sim|tak"), alone("no|nein|non|nee|nej|nei|não|nie")];
/** Both boxes before their words, or both after them, with nothing else between the two answers. */
const PAIRS = [new RegExp(`${BOX}\\s*${YES}[\\s/|,.;]*${BOX}\\s*${NO}`, "giu"), new RegExp(`${YES}\\s*:?\\s*${BOX}[\\s/|,.;]*${NO}\\s*:?\\s*${BOX}`, "giu")];
const isBoth = (text: string): boolean => PAIRS.some((p) => [...text.matchAll(p)].some((m) => TICKED.test(m[1] ?? "") && TICKED.test(m[2] ?? "")));

export function bothTicked(doc: OpenDocument): Finding[] {
  const rows = tableRows(doc).flatMap((t) => t.map((cells) => cells.map((c) => c.trim()).filter((c) => c !== "").join(" | ")));
  const lines = new Set([...wordRead(doc).paras.flatMap((p) => (p.cell ? [] : [p.said])), ...rows].filter(isBoth));
  return [...lines].map((said) => ({
    key: `both ticked ${said}`,
    at: `the line "${cut(said)}"`,
    seen: "Yes and No are both ticked",
    fix: "Leave the tick at the one that is meant; where nothing says which, take both off and ask in your reply",
    rank: 1,
  }));
}
