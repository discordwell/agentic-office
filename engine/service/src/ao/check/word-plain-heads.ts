// The heading row of a Word file's table that was bold and is plain now, its words as they were: a script that writes the
// words of each cell anew, as one that turns numbers in brackets into footnotes does, leaves out how they were set.
import { outermost, type WPara, type WTable } from "../../core/index.ts";
import { cut, some, type Finding } from "./things.ts";
import { everyTable, fills, parasIn } from "./word-dress.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";
import { wordsOf } from "./word-words.ts";

const bodyOf = (read: WordRead) => read.view.wdoc.stories.find((s) => s.scope === "body");
const isBold = (p: TextPara): boolean => wordsOf(p).every((w) => w.look.bold);
const isPlain = (p: TextPara): boolean => wordsOf(p).every((w) => !w.look.bold && w.look.colour === "" && w.look.highlight === "");

/** The paragraphs with words of a row of the table, or of all from it on. */
const spokenIn = (read: WordRead, t: WTable, from: number, to?: number): TextPara[] =>
  t.rows.slice(from, to).flatMap((r) => r.cells.flatMap(parasIn)).flatMap((p: WPara) => read.at.get(p.at) ?? []).filter((p) => p.words !== "");

export function plainHeads(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const body = bodyOf(now);
  const heads = everyTable(bodyOf(was)?.blocks ?? []).flatMap((t): TextPara[][] => {
    const [head, rest] = [spokenIn(was, t, 0, 1), spokenIn(was, t, 1)];
    if (head.length < 2 || !head.every(isBold) || rest.filter(isBold).length * 2 >= rest.length) return [];
    const those = head.flatMap((p) => pairs.to.get(p) ?? []);
    return those.length === head.length && those.every((p, k) => p.words === head[k]?.words && isPlain(p)) ? [those] : [];
  });
  if (heads.length === 0 || body === undefined) return [];
  const first = new Map(everyTable(body.blocks).flatMap((t) => spokenIn(now, t, 0, 1).map((p) => [p, t] as const)));
  // A ground of its own tells a heading as well.
  const lost = heads.filter((ps) => {
    const [t, ...others] = new Set(ps.map((p) => first.get(p)));
    return t !== undefined && others.length === 0 && !outermost(body.named, t.rows[0]?.at ?? -1, "w:shd").some((x) => fills(body.named, x));
  });
  if (lost.length === 0) return [];
  const one = lost.length === 1;
  return [
    {
      key: `plain heads ${lost.map((ps) => ps.map((p) => p.words.slice(0, 20)).join(" ")).join("|")}`,
      at: "the text",
      seen: `the heading row of ${one ? "a table was" : `${lost.length} tables was`} bold and is plain now, its words as they were: ${some(lost.map((ps) => `"${cut(ps.map((p) => p.said).join(" | "), 48)}"`))}`,
      fix: "Set it bold again",
      rank: 2,
    },
  ];
}
