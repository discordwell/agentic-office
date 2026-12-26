// A line in the middle of a block that has its own place on the page, a notice at its foot, without the frame that the
// block's other lines share. Word joins neighbours whose w:framePr are the same (ECMA-376 17.3.1.11), so a paragraph
// that a script puts among them parts the block, and stands in the running text itself. Sure only against the old file,
// where the lines on both sides of it were in one block.
import { frameWords, type Named } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";

interface Tear {
  readonly above: TextPara;
  readonly lines: readonly TextPara[];
  readonly below: TextPara;
}

const namedOf = (read: WordRead): Named | undefined => read.view.wdoc.stories.find((s) => s.scope === "body")?.named;
/** Each paragraph's frame as words, "" for none. */
function framesOf(read: WordRead): ReadonlyMap<TextPara, string> {
  const n = namedOf(read);
  return new Map(read.paras.map((p) => [p, n === undefined ? "" : frameWords(n, p.para.at)] as const));
}

/** The lines without a frame between two that share one. */
function tearsIn({ paras }: WordRead, frames: ReadonlyMap<TextPara, string>): Tear[] {
  const framed = paras.filter((p) => frames.get(p) !== "");
  return framed.flatMap((above, k): Tear[] => {
    const below = framed[k + 1];
    if (below === undefined || below.index === above.index + 1 || frames.get(above) !== frames.get(below)) return [];
    return [{ above, lines: paras.slice(above.index + 1, below.index), below }];
  });
}

export function partedFrames(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const tears = tearsIn(now, framesOf(now));
  if (tears.length === 0) return [];
  const before = framesOf(was);
  const from = new Map([...pairs.to].map(([o, n]) => [n, o] as const));
  const wasOne = ({ above, below }: Tear): boolean => {
    const [a, b] = [from.get(above), from.get(below)];
    if (a === undefined || b === undefined || b.index <= a.index) return false;
    return was.paras.slice(a.index, b.index + 1).every((p) => before.get(p) !== "" && before.get(p) === before.get(a));
  };
  return tears.filter(wasOne).map(({ above, lines, below }): Finding => {
    const [first] = lines.filter((p) => p.said !== "");
    const one = lines.length === 1;
    return {
      key: `parted frame ${above.said}|${below.said}`,
      at: `${first === undefined ? `the empty paragraph after "${cut(above.said)}"` : `the paragraph "${cut(first.said)}"`}${one ? "" : ` and ${lines.length - 1} more beside it`}`,
      seen: `${one ? "stands" : "stand"} between two lines of a block that has its own place on the page, without that block's frame, so the block is in two parts now and ${one ? "this line is" : "these lines are"} in the running text`,
      fix: `Copy the w:framePr of the line above into ${one ? "its" : "each one's"} w:pPr, after w:pStyle`,
      rank: 1,
    };
  });
}
