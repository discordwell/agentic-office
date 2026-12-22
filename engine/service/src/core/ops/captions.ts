// The numbers of captions kept in step, as Word counts its SEQ fields: "Figure 3" put in before another Figure 3 makes
// that one Figure 4, written as a tracked replacement of its result, and the references to it follow (refs.ts). A
// series, of figures or of tables, is counted where the file's own numbers were as Word counts them before the write;
// one with a field in a text box or a header, or with a switch this does not count by, is left as it is.
import type { DocState } from "@agentic-office/contracts";
import type { PartName, TurnStamp } from "@agentic-office/types";
import type { ViewBlock } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import type { RevisionIds } from "../revisions/write/index.ts";
import { formatNumber, headingLevel } from "../styles/index.ts";
import type { WBlock, WPara } from "../wml/index.ts";
import type { XmlSplice } from "../xml/index.ts";
import { countsIn, seriesIn, seriesOf } from "../contents/captions.ts";
import { resultSplices, shown, type Field } from "./ref-written.ts";

/** What a SEQ field's code asks for. */
interface Code {
  /** The series it counts, in small letters. */
  readonly of: string;
  readonly fmt: string;
  /** \r: it counts on from this number. */
  readonly reset: number | null;
  /** \s: the series starts again under each heading down to this level. */
  readonly under: number | null;
  /** \c: it shows the number before it again. */
  readonly again: boolean;
  /** \h: it counts and shows nothing. */
  readonly hidden: boolean;
}

const FORMATS: Readonly<Record<string, string>> = {
  arabic: "decimal",
  roman: "lowerRoman",
  ROMAN: "upperRoman",
  alphabetic: "lowerLetter",
  ALPHABETIC: "upperLetter",
};

/** The format a \* switch names: its letters' case is that of the numbers, but for Arabic ones; null for another. */
const formatOf = (name: string): string | null =>
  FORMATS[name] ?? (/^arabic$/iu.test(name) ? "decimal" : /^Roman$/u.test(name) ? "upperRoman" : null);

/** A SEQ field's code read; null where it holds a switch or a bookmark this does not count by. */
function codeOf(instr: string): Code | null {
  const words = instr.replace(/(\\[*rs])(?=[^\s])/giu, "$1 ").match(/"[^"]*"|\S+/gu) ?? [];
  const bare = (w: string | undefined): string => (w ?? "").replace(/^"|"$/gu, "");
  const of = seriesOf(instr);
  if (of === "") return null;
  let [fmt, reset, under, again, hidden] = ["decimal", null as number | null, null as number | null, false, false];
  for (let k = 2; k < words.length; k++) {
    const w = words[k]?.toLowerCase();
    if (w === "\\n") continue;
    if (w === "\\c") again = true;
    else if (w === "\\h") hidden = true;
    else if (w === "\\*") {
      const name = bare(words[++k]);
      if (/^(?:mergeformat|charformat)$/iu.test(name)) continue;
      const named = formatOf(name);
      if (named === null) return null;
      fmt = named;
    } else if (w === "\\r" || w === "\\s") {
      const n = Number(bare(words[++k]));
      if (!Number.isInteger(n) || n < 0) return null;
      if (w === "\\r") reset = n;
      else under = n;
    } else return null;
  }
  return { of, fmt, reset, under, again, hidden };
}

/** One SEQ field of the body with the number Word gives it. */
interface Numbered {
  readonly f: Field;
  readonly source: ViewBlock["source"];
  readonly want: string;
}

/** The paragraphs of a view block: its own, or those of the control it stands for. */
export function parasIn(source: ViewBlock["source"]): readonly WPara[] {
  if (source.k === "p") return [source.para];
  const inside = (blocks: readonly WBlock[]): WPara[] =>
    blocks.flatMap((b) => (b.k === "p" ? [b] : b.k === "sdt" ? inside(b.blocks) : []));
  return source.k === "sdt" ? inside(source.sdt.blocks) : [];
}

/** Each series of the body, its fields in reading order; none for one this cannot count. */
function bodySeries(state: DocState): ReadonlyMap<string, readonly Numbered[]> {
  const view = viewOf(state.doc);
  const story = view.wdoc.stories.find((s) => s.scope === "body");
  const out = new Map<string, Numbered[]>();
  if (story === undefined) return out;
  const last = new Map<string, number>();
  const under = new Map<string, number>();
  const off = new Set<string>();
  for (const { source } of view.stories.find((s) => s.scope === "body")?.blocks ?? [])
    for (const p of parasIn(source)) {
      const level = headingLevel(view.wdoc.sheet, p.styleId, p.outlineLvl);
      if (level !== null) for (const [of, to] of under) if (level <= to) last.set(of, 0);
      for (const f of countsIn(p)) {
        const code = codeOf(f.instr);
        if (code === null) {
          off.add(seriesOf(f.instr));
          continue;
        }
        const { of, under: to, again, reset, hidden } = code;
        if (to !== null && !under.has(of)) under.set(of, to);
        const count = reset ?? (last.get(of) ?? 0) + (again ? 0 : 1);
        last.set(of, count);
        const want = hidden ? "" : formatNumber(code.fmt, count, null);
        if (want === null) off.add(of);
        else out.set(of, [...(out.get(of) ?? []), { f, source, want }]);
      }
    }
  const held = seriesIn(story.named);
  for (const [of, all] of out) if (off.has(of) || held.get(of) !== all.length) out.delete(of);
  return out;
}

const isRight = (x: Numbered): boolean => x.want === "" || shown(x.f.result).trim() === x.want;

export interface Recounted {
  /** What the view blocks whose fields now show new numbers were read from. */
  readonly sources: ReadonlySet<ViewBlock["source"]>;
  readonly splices: ReadonlyMap<PartName, readonly XmlSplice[]>;
}

/** The splices that give each caption of the draft the number its place gives it, where the base's had theirs. */
export function recounted(
  base: DocState,
  draft: DocState,
  ids: RevisionIds,
  stamp: TurnStamp,
): Recounted {
  const sources = new Set<ViewBlock["source"]>();
  const wrong = [...bodySeries(draft)].flatMap(([of, all]) => (all.every(isRight) ? [] : [{ of, all }]));
  const story = viewOf(draft.doc).wdoc.stories.find((s) => s.scope === "body");
  if (wrong.length === 0 || story === undefined) return { sources, splices: new Map() };
  const before = bodySeries(base);
  const held = seriesIn(viewOf(base.doc).wdoc.stories.find((s) => s.scope === "body")?.named ?? story.named);
  const splices: XmlSplice[] = [];
  for (const { of, all } of wrong) {
    const was = before.get(of);
    if (was === undefined ? held.has(of) : !was.every(isRight)) continue;
    for (const x of all) {
      const put = isRight(x) ? [] : resultSplices(story.named, x.f, x.want, ids, stamp);
      if (put.length === 0) continue;
      splices.push(...put);
      sources.add(x.source);
    }
  }
  return { sources, splices: splices.length === 0 ? new Map() : new Map([[story.part, splices]]) };
}
