// Headings of a Word file that began on a new page and follow on now: one of several that all did, or each that did,
// where a script took the empty paragraphs out. A page break mostly stands in a paragraph of its own, which has no words.
import { mergePara, styleParaProps } from "../../core/index.ts";
import { cut, some, type Finding } from "./things.ts";
import { marksOf } from "./word-empty-pages.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";

/** The fewest other headings of a level that show that each begins a page, and the fewest empty paragraphs that went for them to have been swept out. */
const [OTHERS, SWEPT] = [2, 2];

interface Starts {
  /** The paragraphs with words that the file's own breaks put at the top of a page. */
  readonly on: ReadonlySet<TextPara>;
  /** How many paragraphs of no words, and no break, it has. */
  readonly empty: number;
}
function startsIn(read: WordRead): Starts {
  const on = new Set<TextPara>();
  let [open, empty] = [false, 0];
  for (const b of read.view.stories.find((s) => s.scope === "body")?.blocks ?? []) {
    const marks = marksOf(b);
    if (marks.length === 1 && marks[0] === "empty") empty++;
    const p = b.source.k === "p" ? read.at.get(b.source.para.at) : undefined;
    if (p !== undefined && mergePara(styleParaProps(read.view.wdoc.sheet, p.para.styleId), p.para.para).pageBreak === true) open = true;
    for (const mark of marks) {
      if (mark === "words") {
        if (open && p !== undefined) on.add(p);
        open = false;
      } else if (mark !== "empty") open = true;
    }
  }
  return { on, empty };
}

export function lostBreaks(was: WordRead, now: WordRead, { to }: ParaPairs): Finding[] {
  const had = startsIn(was);
  if (had.on.size === 0) return [];
  const has = startsIn(now);
  const lost = [...had.on].flatMap((o): TextPara[] => {
    const p = to.get(o);
    return p === undefined || p.index === 0 || o.heading === null || p.heading !== o.heading || has.on.has(p) ? [] : [p];
  });
  if (lost.length === 0) return [];
  const swept = had.empty >= SWEPT && has.empty === 0;
  /** Whether each other heading of the level begins a page, but for the first, which may stand on the file's first page. */
  const isRule = (read: WordRead, { on }: Starts, level: number | null, but: (x: TextPara) => boolean): boolean => {
    const later = read.paras.filter((x) => x.heading === level && x.words !== "" && !but(x)).filter((x, k) => k > 0 || on.has(x));
    return later.length >= OTHERS && later.every((x) => on.has(x));
  };
  const isOdd = (p: TextPara): boolean => isRule(was, had, p.heading, () => false) && isRule(now, has, p.heading, (x) => lost.includes(x));
  const named = swept ? lost : lost.filter(isOdd);
  if (named.length === 0) return [];
  const one = named.length === 1;
  const which = some(named.map((p) => `"${cut(p.said, 40)}"`));
  return [
    {
      key: `page break lost ${named.map((p) => p.words.slice(0, 20)).join("|")}`,
      at: "the text",
      seen: `${which} began on ${one ? "a new page" : "new pages"} and ${one ? "follows" : "follow"} on now: ${swept ? `the page ${one ? "break" : "breaks"} before ${one ? "it" : "them"} went with the empty paragraphs` : "each other heading of its level still begins a page"}`,
      fix: `Let ${one ? "it" : "each"} begin a page again (python-docx: p.paragraph_format.page_break_before = True)`,
      rank: 2,
    },
  ];
}
