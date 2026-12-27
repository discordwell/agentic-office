// The charts of a file whose series are drawn as something else now: a line over columns, which a program that writes
// the chart's data anew draws as one more column. A chart drawn all as another kind was asked for.
import type { OpenDocument } from "@agentic-office/contracts";
import { namedPart, packageParts } from "../../core/index.ts";
import { readChart, type ChartRead } from "../../core/charts/index.ts";
import { cut, some, type Finding } from "./things.ts";

const CHART_PART = /\/charts\/[^/]+\.xml$/iu;

interface Drawn {
  readonly title: string;
  /** Each series' name with the kind it is drawn as, "clustered column", "line". */
  readonly series: ReadonlyMap<string, string>;
}

function drawnAs(c: ChartRead): Drawn {
  const kinds = c.series.map((s, k) => [s.name?.text.trim() ?? `series ${k + 1}`, c.plots[s.plot]?.words ?? ""] as const);
  return { title: c.title?.text.replace(/\s+/gu, " ").trim() ?? "", series: new Map(kinds) };
}

const chartsOf = (doc: OpenDocument): Drawn[] =>
  packageParts(doc).flatMap((p) => {
    const held = CHART_PART.test(p.name) ? namedPart(doc, p.name) : null;
    const read = held === null ? null : readChart(held.t);
    return read === null || read.ex || read.series.length === 0 ? [] : [drawnAs(read)];
  });

const kindsOf = (d: Drawn): Set<string> => new Set([...d.series.values()].map(plain));
/** "clustered column" and "stacked column" are one kind: what a reader tells apart is columns from a line. */
const plain = (kind: string): string => kind.split(" ").at(-1) ?? kind;

/** The chart of the new file that shows most of an old one's series, by their names; null for none. */
function sameChart(old: Drawn, all: readonly Drawn[]): Drawn | null {
  const shared = (d: Drawn): number => [...old.series.keys()].filter((n) => d.series.has(n)).length + (d.title !== "" && d.title === old.title ? 1 : 0);
  const best = all.toSorted((a, b) => shared(b) - shared(a))[0];
  return best === undefined || shared(best) * 2 < old.series.size ? null : best;
}

export function chartFindings(was: OpenDocument, now: OpenDocument): Finding[] {
  const news = chartsOf(now);
  return chartsOf(was).flatMap((old): Finding[] => {
    const is = kindsOf(old).size < 2 ? null : sameChart(old, news);
    if (is === null) return [];
    const other = [...old.series].flatMap(([name, kind]) => {
      const drawn = is.series.get(name);
      return drawn === undefined || plain(drawn) === plain(kind) ? [] : [{ name, from: plain(kind), to: plain(drawn) }];
    });
    const [first] = other;
    // Every series changed, or two kinds still: somebody drew it another way.
    if (first === undefined || other.length === old.series.size || kindsOf(is).size > 1) return [];
    const names = some(other.map((o) => `"${cut(o.name, 32)}"`));
    return [
      {
        key: `chart kind ${old.title} ${other.map((o) => o.name).join("|")}`,
        at: `the chart${is.title === "" ? "" : ` "${cut(is.title)}"`}`,
        seen: `${names} ${other.length === 1 ? "was" : "were"} drawn as ${first.from === "area" ? "an area" : `a ${first.from}`} over the others and ${other.length === 1 ? "is" : "are"} drawn as ${first.to === "area" ? "an area" : `a ${first.to}`} like them now`,
        fix: `Draw ${other.length === 1 ? "it" : "them"} as a ${first.from}, in a plot of ${other.length === 1 ? "its" : "their"} own on the same axes, unless ${first.to === "area" ? "an area was" : `${first.to}s were`} asked for`,
        rank: 1,
      },
    ];
  });
}
