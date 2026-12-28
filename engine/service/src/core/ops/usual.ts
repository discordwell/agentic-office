// The look a new paragraph of a style takes: the direct spacing, indent and alignment, and the first text run's
// font, colour and size, of the paragraphs beside it where two of them look alike, else that most of the story's
// paragraphs of that style with words carry where it goes (in a table cell or not); on a tie the look of the nearest
// such paragraph above. In a cell that has words it is the look of the paragraph over it there. One whose words the batch replaces (rewritten.ts) counts among the most, not as the nearest or
// as one beside, and a new one beside it takes no guidance's colour. A paragraph with no words gives none. A plain
// paragraph takes no look of a numbered one, whose hanging indent holds its number, nor a paragraph with a number typed
// in it that of a plain one, where the style has its own kind; nor one of words alone that of a label's line, as a
// memo's "Subject:", a tab and its words, whose hanging indent holds the label. A line that holds a tab takes tab stops
// and its tabs' look from the nearest tabbed line of its style (tabLook). A contents list, the line over it and what
// stands out of the text by hand give none, and under the first heading a cover gives its font alone, where the text
// has no such line, and a line over that heading no spacing, indent or alignment that no other line has (unlike.ts).
import type { PartName } from "@agentic-office/types";
import {
  attr,
  child,
  children,
  type Named,
  type WBlock,
  type WDoc,
  type WPara,
} from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import { isGuidanceInk, textInk, type Inked } from "../styles/guidance.ts";
import { styleHeadingLevel } from "../styles/styles.ts";
import { clauseNumber, typedNumbers } from "../styles/typed-numbers.ts";
import { unlike } from "./unlike.ts";

/** A paragraph's direct look as markup in its part's prefix, in schema order, and in words. */
export interface UsualLook {
  /** w:pPr children after w:pStyle: spacing, ind, jc; and w:tabs before them for a line that holds a tab. */
  readonly pPr: string;
  /** w:rPr children of the runs and the mark: rFonts, color, sz, szCs, lang. */
  readonly run: readonly { readonly name: string; readonly xml: string }[];
  readonly words: readonly string[];
  /** A tab's own run look, as the nearest tabbed line of the style shows its tabs (tabLook). */
  readonly tab?: readonly { readonly name: string; readonly xml: string }[];
}

const PARA = ["w:spacing", "w:ind", "w:jc"];
const RUN = ["w:rFonts", "w:color", "w:sz", "w:szCs"];

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** Element `el`'s children of these names, in that order. */
const picked = (n: Named, el: number, names: readonly string[]): number[] =>
  el < 0 ? [] : names.map((name) => child(n, el, name)).filter((c) => c >= 0);

/** A paragraph's first run that holds text, inside an insertion, a link or a smart tag too; -1 when none. */
export function firstRun(n: Named, p: number): number {
  for (const c of children(n, p)) {
    const name = n.name[c] ?? "";
    if (name === "w:r" && children(n, c).some((x) => n.name[x] === "w:t")) return c;
    const inner = ["w:ins", "w:hyperlink", "w:smartTag"].includes(name) ? firstRun(n, c) : -1;
    if (inner >= 0) return inner;
  }
  return -1;
}

/**
 * Whether words start with a number typed as a clause's: one a tab follows, or with `hangs`, a hanging indent, one with
 * its dot or bracket a space follows. "\t" is a tab.
 */
export function typedNumber(words: string, hangs: boolean): boolean {
  const tabbed = /^\s*([^\t]{1,20})\t/u.exec(words)?.[1];
  const label = tabbed ?? (hangs ? /^\s*(\S+[.)]) /u.exec(words)?.[1] : undefined) ?? "";
  return typedNumbers(label) !== null || clauseNumber(label) !== null;
}

/** What a paragraph's hanging indent holds: its number, in a list or typed, its label, or nothing. */
export type LineKind = "numbered" | "labelled" | "plain";

/** The kind of a line of these words; `hangs`: it has a hanging indent, or may take one. "\t" is a tab. */
export const lineKind = (words: string, hangs: boolean): LineKind =>
  typedNumber(words, hangs) ? "numbered" : hangs && /^\s*[^\t]{1,40}\t+[^\t]/u.test(words) ? "labelled" : "plain";

function kindOf(b: WPara): LineKind {
  if (b.numPr !== null && b.numPr.numId !== 0) return "numbered";
  const words = b.pieces.map((x) => (x.k === "text" ? x.text : x.k === "tab" ? "\t" : "")).join("");
  return lineKind(words, (b.para.first ?? 0) < 0);
}

/** One paragraph of the style: where it is, and its look's elements. */
interface Sample {
  readonly at: number;
  readonly kind: LineKind;
  readonly para: readonly number[];
  /** The first text run's look, and its language, which is another matter: words of one look may be in two. */
  readonly run: readonly number[];
  readonly lang: readonly number[];
}

/** Whether a paragraph shows no words but spaces: one that only holds room between two others. */
const blank = (b: WPara): boolean =>
  b.pieces.every((x) => x.k === "mark" || (x.k === "text" && x.text.trim() === ""));

function samplesOf(
  n: Named,
  blocks: readonly WBlock[],
  keep: (style: string | null, cell: boolean) => boolean,
): Sample[] {
  const out: Sample[] = [];
  const walk = (bs: readonly WBlock[], cell: boolean): void => {
    for (const b of bs) {
      if (b.k === "sdt") walk(b.blocks, cell);
      else if (b.k === "tbl") for (const r of b.rows) for (const c of r.cells) walk(c.blocks, true);
      else if (keep(b.styleId, cell) && b.mark?.kind !== "del" && b.mark?.kind !== "moveFrom") {
        const run = firstRun(n, b.at);
        if (run < 0 || blank(b)) continue;
        out.push({
          at: b.at,
          kind: kindOf(b),
          para: picked(n, child(n, b.at, "w:pPr"), PARA),
          run: picked(n, child(n, run, "w:rPr"), RUN),
          lang: picked(n, child(n, run, "w:rPr"), ["w:lang"]),
        });
      }
    }
  };
  walk(blocks, false);
  return out;
}

/**
 * The look of the paragraphs beside a new one at `at` that look alike: those above and below it, else the two above;
 * null where they differ or one is no sample.
 */
function beside(
  n: Named,
  blocks: readonly WBlock[],
  samples: readonly Sample[],
  spot: Pick<NewSpot, "at" | "after" | "rewritten">,
): Sample | null {
  const k = blocks.findIndex((b) => b.at === spot.at);
  if (k < 0) return null;
  const at = (j: number): Sample | undefined => 
    samples.find((s) => s.at === blocks[j]?.at && spot.rewritten?.has(s.at) !== true);
  const key = (s: Sample): string => [...s.para, ...s.run].map((el) => source(n, el)).join("");
  const top = spot.after ? k : k - 1;
  const [above, below, over] = [at(top), at(top + 1), at(top - 1)];
  if (above === undefined) return null;
  return [below, over].some((s) => s !== undefined && key(s) === key(above)) ? above : null;
}

/** The paragraph over a new one in its cell, else the one under it: Enter at its end gives its look in Word. */
function inOwnCell(n: Named, samples: readonly Sample[], spot: Pick<NewSpot, "at" | "after" | "rewritten">): Sample | null {
  const cellOf = (el: number): number => {
    let tc = n.t.parent[el] ?? -1;
    while (tc >= 0 && n.name[tc] !== "w:tc") tc = n.t.parent[tc] ?? -1;
    return tc;
  };
  const cell = cellOf(spot.at);
  const own = samples.filter((s) => cellOf(s.at) === cell && spot.rewritten?.has(s.at) !== true);
  return own.findLast((s) => s.at < spot.at || (spot.after && s.at === spot.at)) ?? own[0] ?? null;
}

/**
 * The sample whose look is the most common, the nearest above `at` on a tie (below when none is above), one of
 * `rewritten` only where no other ties.
 */
function usual(
  n: Named,
  samples: readonly { readonly at: number; readonly els: readonly number[] }[],
  at: number,
  rewritten: NewSpot["rewritten"],
): readonly number[] {
  const key = (els: readonly number[]): string => els.map((el) => source(n, el)).join("");
  const count = new Map<string, number>();
  for (const s of samples) count.set(key(s.els), (count.get(key(s.els)) ?? 0) + 1);
  const most = Math.max(0, ...count.values());
  const equal = samples.filter((s) => count.get(key(s.els)) === most);
  const standing = equal.filter((s) => rewritten?.has(s.at) !== true);
  const tied = standing.length > 0 ? standing : equal;
  const above = tied.filter((s) => s.at < at).sort((a, b) => b.at - a.at)[0];
  return (above ?? [...tied].sort((a, b) => a.at - b.at)[0])?.els ?? [];
}

/** The outline level a heading states on its own paragraph, which no style gives a copy, as markup; "" for none. */
export function ownLevel(wdoc: WDoc, part: PartName, para: WPara): string {
  const n = wdoc.stories.find((s) => s.part === part)?.named;
  if (n === undefined || para.outlineLvl === null) return "";
  return picked(n, child(n, para.at, "w:pPr"), ["w:outlineLvl"])
    .map((el) => source(n, el))
    .join("");
}

const pt = (twips: string): string => `${Math.round(Number(twips) / 2) / 10} pt`;
const ALIGN: Readonly<Record<string, string>> = {
  center: "centered",
  right: "right-aligned",
  end: "right-aligned",
  both: "justified",
  left: "left-aligned",
  start: "left-aligned",
};

/** Each attribute of an element that is set, in words. */
const said = (
  a: (local: string) => string | undefined,
  parts: readonly (readonly [string, (v: string) => string])[],
): string[] =>
  parts.flatMap(([local, word]) => {
    const v = a(local);
    return v === undefined ? [] : [word(v)];
  });

const WORDS: Readonly<Record<string, (a: (local: string) => string | undefined) => string[]>> = {
  "w:rFonts": (a) => said(a, [["ascii", (v) => v]]),
  "w:sz": (a) => said(a, [["val", (v) => `${Number(v) / 2} pt`]]),
  "w:color": (a) => (a("val") === "auto" ? [] : said(a, [["val", (v) => `colour ${v}`]])),
  "w:jc": (a) => said(a, [["val", (v) => ALIGN[v] ?? v]]),
  "w:ind": (a) =>
    said(a, [
      ["left", (v) => `left indent ${pt(v)}`],
      ["start", (v) => `left indent ${pt(v)}`],
      ["right", (v) => `right indent ${pt(v)}`],
      ["firstLine", (v) => `first line ${pt(v)}`],
      ["hanging", (v) => `hanging ${pt(v)}`],
    ]),
  "w:spacing": (a) =>
    said(a, [
      ["before", (v) => `${pt(v)} before`],
      ["after", (v) => `${pt(v)} after`],
      [
        "line",
        (v) => ((a("lineRule") ?? "auto") === "auto" ? `line ${Number(v) / 240}` : `line ${pt(v)}`),
      ],
    ]),
};

/** The first run of paragraph p that holds a tab, inside an insertion, a link or a smart tag too; -1 when none. */
function tabRun(n: Named, p: number): number {
  for (const c of children(n, p)) {
    const name = n.name[c] ?? "";
    if (name === "w:r" && children(n, c).some((x) => n.name[x] === "w:tab")) return c;
    const inner = ["w:ins", "w:hyperlink", "w:smartTag"].includes(name) ? tabRun(n, c) : -1;
    if (inner >= 0) return inner;
  }
  return -1;
}

const NOT_TAB = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]);

/** A run's own look, less its revision records. */
function runLookOf(n: Named, run: number): UsualLook["run"] {
  const rPr = child(n, run, "w:rPr");
  return (rPr < 0 ? [] : children(n, rPr))
    .filter((c) => !NOT_TAB.has(n.name[c] ?? ""))
    .map((c) => ({ name: n.name[c] ?? "", xml: source(n, c) }));
}

/**
 * The own run look of each tab of element p's runs in order, inside an insertion, a link or a smart tag too: what a
 * copy of paragraph p gives its tabs.
 */
export function tabRunLooks(n: Named, p: number): UsualLook["run"][] {
  return children(n, p).flatMap((c) => {
    const name = n.name[c] ?? "";
    if (name === "w:r")
      return children(n, c)
        .filter((x) => n.name[x] === "w:tab")
        .map(() => runLookOf(n, c));
    return ["w:ins", "w:hyperlink", "w:smartTag"].includes(name) ? tabRunLooks(n, c) : [];
  });
}

/**
 * What a new line that holds a tab takes from the nearest line of its style that sets tab stops and holds a tab, above
 * it, else below (a form's write-on lines: the new line's tab ran to a default stop with no underline): its tab stops,
 * and its first tab's run look, which a line cannot write. Null when the story has no such line.
 */
export function tabLook(
  wdoc: WDoc,
  part: PartName,
  style: string | null,
  inCell: boolean,
  at: number,
): { readonly tabs: string; readonly run: UsualLook["run"] } | null {
  const story = wdoc.stories.find((s) => s.part === part);
  if (story === undefined) return null;
  const n = story.named;
  const def = wdoc.sheet.defaultParagraph;
  const { contents } = unlike(wdoc, story, { at, after: true });
  const found = samplesOf(n, story.blocks, (id, cell) => cell === inCell && (id ?? def) === style)
    .filter((s) => !contents.has(s.at))
    .map((s) => {
      const pPr = child(n, s.at, "w:pPr");
      return { at: s.at, tabs: pPr < 0 ? -1 : child(n, pPr, "w:tabs"), run: tabRun(n, s.at) };
    })
    .filter((s) => s.tabs >= 0 && s.run >= 0);
  const pick =
    found.filter((s) => s.at < at).sort((a, b) => b.at - a.at)[0] ??
    found.sort((a, b) => a.at - b.at)[0];
  if (pick === undefined) return null;
  return { tabs: source(n, pick.tabs), run: runLookOf(n, pick.run) };
}

/** The words of paragraphs `bs` and of their tables' cells, by the colour they show, headings aside. */
function inked(wdoc: WDoc, bs: readonly WBlock[]): Inked[] {
  return bs.flatMap((b): Inked[] => {
    if (b.k === "sdt") return inked(wdoc, b.blocks);
    if (b.k === "tbl") return b.rows.flatMap((r) => r.cells.flatMap((c) => inked(wdoc, c.blocks)));
    if (styleHeadingLevel(wdoc.sheet, b.styleId) !== null) return [];
    return b.pieces.flatMap((x) =>
      x.k === "text" ? [{ color: x.props.color ?? "auto", n: x.text.length }] : [],
    );
  });
}

/** Where a new paragraph goes: beside the block at token `at` of its part, after it or before it; and its kind. */
export interface NewSpot {
  readonly at: number;
  readonly after: boolean;
  readonly kind: LineKind;
  /** The part's paragraphs whose words the batch replaces (rewritten.ts), by element. */
  readonly rewritten?: ReadonlySet<number>;
}

/**
 * The usual look of style `style`'s paragraphs in part `part`, in a table cell or not as `inCell`, for a new paragraph
 * at `spot`: none when the story has no paragraph of that style, or most of them carry none.
 */
export function usualLook(
  wdoc: WDoc,
  part: PartName,
  style: string | null,
  inCell: boolean,
  spot: NewSpot,
): UsualLook {
  const story = wdoc.stories.find((s) => s.part === part);
  if (story === undefined) return { pPr: "", run: [], words: [] };
  const n = story.named;
  const def = wdoc.sheet.defaultParagraph;
  const { contents, outstanding, front, cover } = unlike(wdoc, story, spot);
  const all = samplesOf(
    n,
    story.blocks,
    (id, cell) => cell === inCell && (id ?? def) === style,
  ).filter((s) => !contents.has(s.at));
  // Where no line of the style is of its kind, a plain one takes the look of the numbered ones less the indent that
  // holds the number, and of a label's line its letters alone: a memo's head is spaced as a head.
  const bare = (s: Sample): Sample => ({
    ...s,
    para: s.kind === "labelled" ? [] : s.para.filter((el) => n.name[el] !== "w:ind"),
  });
  const ofKind = (from: readonly Sample[]): readonly Sample[] => {
    // A label's line, whose tab may stand in a form as well, goes by the plain ones too.
    const kind = from.filter((s) =>
      spot.kind === "labelled" ? s.kind !== "numbered" : s.kind === spot.kind,
    );
    if (kind.length > 0) return kind;
    const others = from.filter((s) => s.kind !== "labelled");
    return spot.kind === "numbered" ? from : (others.length > 0 ? others : from).map(bare);
  };
  const near = inCell ? inOwnCell(n, ofKind(all), spot) : beside(n, story.blocks, ofKind(all), spot);
  const found = ofKind(all.filter((s) => !outstanding.has(s.at)));
  // After the block at `at`, that block is the nearest above.
  const at = spot.after ? spot.at + 1 : spot.at;
  const most = (
    from: readonly Sample[],
    els: (s: Sample) => readonly number[],
  ): readonly number[] =>
    usual(
      n,
      (near === null ? from : [near]).map((s) => ({ at: s.at, els: els(s) })),
      at,
      spot.rewritten,
    );
  const look = (s: Sample): string => s.para.map((el) => source(n, el)).join("");
  const shared = (s: Sample): boolean => found.some((x) => x !== s && look(x) === look(s));
  const text = found.filter((s) => !cover.has(s.at));
  const para = most(text.filter((s) => !front.has(s.at) || shared(s)), (s) => s.para);
  // Beside words that take the place of a form's guidance, which most cells may still hold, the text's own colour.
  const ink = spot.rewritten?.has(spot.at) === true ? textInk(inked(wdoc, story.blocks)) : null;
  const guidance = (el: number): boolean =>
    ink !== null &&
    n.name[el] === "w:color" &&
    isGuidanceInk(attr(n, el, "w", "val") ?? "auto", ink);
  const run = (
    text.length > 0
      ? most(text, (s) => s.run)
      : most(found, (s) => s.run.filter((el) => n.name[el] === "w:rFonts"))
  ).filter((el) => !guidance(el));
  const lang = most(text.length > 0 ? text : found, (s) => s.lang);
  const words = (els: readonly number[]): string[] =>
    els.flatMap((el) => WORDS[n.name[el] ?? ""]?.((local) => attr(n, el, "w", local)) ?? []);
  return {
    pPr: para.map((el) => source(n, el)).join(""),
    run: [...run, ...lang].map((el) => ({ name: n.name[el] ?? "", xml: source(n, el) })),
    words: [...words(run), ...words(para)],
  };
}
