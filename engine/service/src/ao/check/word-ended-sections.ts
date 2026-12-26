// Pages of a Word file that took over the set-up of the section after them. What a section's pages are like stands in its
// last paragraph, mostly one of no words: a script that takes the empty paragraphs out takes the section's end along,
// and its pages lie on their side as the plan's after them do, or show that section's header.
import { sectionProps, setupOf } from "../../core/index.ts";
import { sectionsOf } from "./word-bare-pages.ts";
import { cut, listed, type Finding } from "./things.ts";
import { headsShown, type ParaPairs, type TextPara, type WordRead } from "./word-read.ts";

/** The share of a section's paragraphs that stand on, for it to be the same text. */
const STAYS = 0.5;

interface Section {
  readonly lies: boolean;
  readonly columns: number;
  /** What its pages but the first show at their head and foot, by place. */
  readonly heads: ReadonlyMap<string, string>;
  readonly paras: readonly TextPara[];
}

function sectionsIn(read: WordRead): Section[] {
  const n = read.view.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return [];
  const [of, heads] = [sectionsOf(read), headsShown(read)];
  return sectionProps(n).map((at, k) => {
    const { width, height, columns } = setupOf(n, at);
    const shown = heads.filter((h) => h.section === k + 1 && h.pages !== "first").map((h) => [`${h.at} ${h.pages}`, h.lines.filter((l) => l !== "").join(" / ")] as const);
    return { lies: width > height, columns, heads: new Map(shown), paras: read.paras.filter((p) => p.words !== "" && of.get(p) === k) };
  });
}

/** The lines, and what else they tell of: the words that stood at the pages' head and foot, and how many sections stood on their side. */
export interface Ended {
  readonly findings: readonly Finding[];
  readonly heads: ReadonlySet<string>;
  readonly upright: number;
  /** How many that ran in columns run in one. */
  readonly single: number;
}

export const NONE_ENDED: Ended = { findings: [], heads: new Set(), upright: 0, single: 0 };

export function endedSections(was: WordRead, now: WordRead, { to }: ParaPairs): Ended {
  const [had, has] = [sectionsIn(was), sectionsIn(now)];
  if (had.length < 2 || has.length >= had.length) return NONE_ENDED;
  const of = sectionsOf(now);
  /** The section of the new file where most of an old one's text stands; -1 for one that went. */
  const homes = had.map(({ paras }) => {
    const ks = paras.flatMap((p) => { const q = to.get(p); return q === undefined ? [] : [of.get(q) ?? -1]; });
    const [k = -1, all = []] = [...Map.groupBy(ks, (x) => x)].toSorted((a, b) => b[1].length - a[1].length)[0] ?? [];
    return all.length > 0 && all.length >= paras.length * STAYS ? k : -1;
  });
  const isLike = (a: Section, b: Section): boolean => a.lies === b.lies && a.columns === b.columns && [...a.heads].every(([at, words]) => (b.heads.get(at) ?? "") === words);
  const all = had.flatMap((s, i) => {
    const home = has[homes[i] ?? -1];
    if (home === undefined || isLike(s, home)) return [];
    /** The old section whose end the new one has. */
    const taker = had.findLastIndex((o, k) => k > i && (homes[k] === homes[i] || homes[k] === -1) && isLike(o, home));
    if (taker < 0) return [];
    const stands = s.paras.flatMap((p) => { const q = to.get(p); return q !== undefined && of.get(q) === homes[i] ? [q] : []; });
    const [first, last] = [stands[0], stands.at(-1)];
    if (first === undefined || last === undefined) return [];
    const others = [...home.heads].filter(([at, words]) => words !== "" && s.heads.get(at) !== words);
    const shows = [...new Set(others.map(([at, words]) => {
      const old = s.heads.get(at) ?? "";
      return `the ${at.split(" ")[0] ?? ""} "${cut(words, 50)}"${old === "" ? "" : ` in place of "${cut(old, 50)}"`}`;
    }))];
    if (s.lies === home.lies && s.columns === home.columns && shows.length === 0) return [];
    // Lines of a page that run in columns are no pages.
    const isText = s.lies === home.lies && shows.length === 0;
    const one = isText || first === last;
    const say = (many: string, single: string): string => (one ? single : many);
    const what = listed([
      ...(s.lies === home.lies ? [] : [home.lies ? say("lie on their side", "lies on its side") : say("stand upright", "stands upright")]),
      ...(s.columns === home.columns ? [] : [`${say("run", "runs")} in ${home.columns === 1 ? "one column" : `${home.columns} columns`}`]),
      ...(shows.length === 0 ? [] : [`${say("show", "shows")} ${listed(shows)}`]),
    ]);
    const after = had[taker]?.paras.map((p) => to.get(p)).find((p) => p !== undefined);
    const of1 = first === last ? `${isText ? "" : "of "}"${cut(first.said, 40)}"` : `from "${cut(first.said, 40)}" to "${cut(last.said, 40)}"`;
    const finding: Finding = {
      key: `ended section ${first.words}`,
      at: "the text",
      seen: `the ${isText ? "text" : say("pages", "page")} ${of1} ${what} now${after === undefined ? "" : `, as ${isText ? "that" : "those"} from "${cut(after.said, 40)}" on ${isText ? "does" : "do"}`}: the paragraph that ended ${say("their", "its")} section is gone, and the set-up of a later one holds for ${say("them", "it")}`,
      fix: `Put a paragraph after "${cut(last.said, 40)}" whose w:pPr holds the w:sectPr that the old file has there`,
      rank: 1,
    };
    return [{ finding, section: s, upright: s.lies && !home.lies, single: s.columns > 1 && home.columns === 1 }];
  });
  return { findings: all.map((a) => a.finding), heads: new Set(all.flatMap((a) => [...a.section.heads.values()])), upright: all.filter((a) => a.upright).length, single: all.filter((a) => a.single).length };
}
