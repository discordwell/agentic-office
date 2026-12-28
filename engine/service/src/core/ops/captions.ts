// The numbers of captions kept in step, as Word counts its SEQ fields: "Figure 3" put in before another Figure 3 makes
// that one Figure 4, written as a tracked replacement of its result, and the references to it follow (refs.ts). A
// series, of figures or of tables, is counted where the file's own numbers were as Word counts them before the write;
// one with a field in a text box or a header, or with a switch this does not count by, is left as it is. The chapter's
// number in "Figure 2-1", a STYLEREF field's, is that of the last heading of its style before it, and is kept so too.
import type { ApplyContext, DocState } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import type { ViewBlock } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import type { RevisionIds } from "../revisions/write/index.ts";
import { formatNumber, headingLevel, paragraphStyleName, type StyleSheet } from "../styles/index.ts";
import { attr, placesAmong, type Named, type WBlock, type WPara } from "../wml/index.ts";
import { textContent, type XmlSplice } from "../xml/index.ts";
import { chaptersIn, countsIn, seriesIn, seriesOf } from "../contents/captions.ts";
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

/** The name, in small letters, of the style whose last paragraph's number a STYLEREF field shows; null for one that shows more. */
function chapterOf(instr: string): string | null {
  const code = /^\s*STYLEREF\s+(?:"([^"]+)"|([^\s"\\]+))\s*\\s(?:\s*\\\*\s*(?:MERGEFORMAT|CHARFORMAT))?\s*$/iu.exec(instr);
  const name = (code?.[1] ?? code?.[2] ?? "").toLowerCase();
  return name === "" ? null : /^[1-9]$/u.test(name) ? `heading ${name}` : name;
}

/** A label's number without its words and the stop at its end, "2" of "Chapter 2."; null for none. */
const bareNumber = (label: string | null): string | null =>
  /(?:^|\s)((?:\d+|\p{Lu})(?:[.-]\d+)*)[.):]*$/u.exec((label ?? "").trim())?.[1] ?? null;

/** One SEQ or STYLEREF field of the body with the number Word gives it. */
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

/** What the numbers of chapters stand under among the series, whose names are never empty. */
const CHAPTERS = "";

/** Reads the body a paragraph after another: the STYLEREF fields of each, with the number of the chapter it stands in. */
function chapterReader(sheet: StyleSheet): (b: ViewBlock, p: WPara) => Numbered[] {
  const last = new Map<string, string | null>();
  return ({ source, body }, p) => {
    if (body.k === "text" && body.text.trim() !== "")
      last.set(paragraphStyleName(sheet, p.styleId).toLowerCase(), bareNumber(body.list?.label ?? null));
    return chaptersIn(p).flatMap((f) => {
      const want = last.get(chapterOf(f.instr) ?? "") ?? null;
      return want === null ? [] : [{ f, source, want }];
    });
  };
}

/** Whether a part may hold a field that counts captions or shows a chapter, by its fields' codes. */
const countsAny = (n: Named): boolean => {
  const codes = placesAmong(n, ["w:instrText", "w:fldSimple"]).map((i) => (n.name[i] === "w:fldSimple" ? (attr(n, i, "w", "instr") ?? "") : textContent(n.t, i)));
  return /seq|styleref/iu.test(codes.join(""));
};

/** Each series of the body and its captions' chapters, the fields in reading order; none for a series this cannot count. */
function bodySeries(state: DocState): ReadonlyMap<string, readonly Numbered[]> {
  const view = viewOf(state.doc);
  const story = view.wdoc.stories.find((s) => s.scope === "body");
  const out = new Map<string, Numbered[]>();
  if (story === undefined || !countsAny(story.named)) return out;
  const last = new Map<string, number>();
  const under = new Map<string, number>();
  const off = new Set<string>();
  const chapters = chapterReader(view.wdoc.sheet);
  const add = (of: string, x: Numbered): unknown => out.set(of, [...(out.get(of) ?? []), x]);
  for (const block of view.stories.find((s) => s.scope === "body")?.blocks ?? [])
    for (const p of parasIn(block.source)) {
      const { source } = block;
      const level = headingLevel(view.wdoc.sheet, p.styleId, p.outlineLvl);
      if (level !== null) for (const [of, to] of under) if (level <= to) last.set(of, 0);
      for (const x of chapters(block, p)) add(CHAPTERS, x);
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
        else add(of, { f, source, want });
      }
    }
  const held = seriesIn(story.named);
  for (const [of, all] of out)
    if (of !== CHAPTERS && (off.has(of) || held.get(of) !== all.length)) out.delete(of);
  return out;
}

/** Whether each caption of a series, in small letters, shows the number that its place gives it; false for a series that is not counted here. */
export const isInStep = (state: DocState, series: string): boolean => bodySeries(state).get(series)?.every(isRight) ?? false;

const isRight = (x: Numbered): boolean => x.want === "" || shown(x.f.result).trim() === x.want;

export interface Recounted {
  /** What the view blocks whose fields now show new numbers were read from. */
  readonly sources: ReadonlySet<ViewBlock["source"]>;
  readonly splices: ReadonlyMap<PartName, readonly XmlSplice[]>;
}

/** The splices that give each caption of the draft the number its place gives it, where those of a state before it had theirs. */
export function recounted(
  before: readonly DocState[],
  draft: DocState,
  ids: RevisionIds,
  { mode, stamp }: Pick<ApplyContext, "mode" | "stamp">,
): Recounted {
  const sources = new Set<ViewBlock["source"]>();
  const wrong = [...bodySeries(draft)].flatMap(([of, all]) => (all.every(isRight) ? [] : [{ of, all }]));
  const story = viewOf(draft.doc).wdoc.stories.find((s) => s.scope === "body");
  if (wrong.length === 0 || story === undefined) return { sources, splices: new Map() };
  const had = before.map((state) => ({
    series: bodySeries(state),
    held: seriesIn(viewOf(state.doc).wdoc.stories.find((s) => s.scope === "body")?.named ?? story.named),
  }));
  const wasRight = (of: string): boolean =>
    had.some(({ series, held }) => series.get(of)?.every(isRight) ?? !held.has(of));
  const splices: XmlSplice[] = [];
  for (const { of, all } of wrong) {
    if (!wasRight(of)) continue;
    for (const x of all) {
      const put = isRight(x) ? [] : resultSplices(story.named, x.f, x.want, ids, stamp, mode === "direct");
      if (put.length === 0) continue;
      splices.push(...put);
      sources.add(x.source);
    }
  }
  return { sources, splices: splices.length === 0 ? new Map() : new Map([[story.part, splices]]) };
}
