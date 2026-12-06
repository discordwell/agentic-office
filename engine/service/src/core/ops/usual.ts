// The look a new paragraph of a style takes: the direct spacing, indent and alignment, and the first text run's
// font, colour and size, that most of the story's paragraphs of that style with words carry where it goes (in a table
// cell or not); on a tie the look of the nearest such paragraph above. An empty paragraph gives none. A line that
// holds a tab takes tab stops and its tabs' look from the nearest tabbed line of its style (tabLook).
import type { PartName } from "@agentic-office/types";
import { attr, child, children, type Named, type WBlock, type WDoc } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";

/** A paragraph's direct look as markup in its part's prefix, in schema order, and in words. */
export interface UsualLook {
  /** w:pPr children after w:pStyle: spacing, ind, jc; and w:tabs before them for a line that holds a tab. */
  readonly pPr: string;
  /** w:rPr children of the runs and the mark: rFonts, color, sz, szCs. */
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

/** One paragraph of the style: where it is, and its look's elements. */
interface Sample {
  readonly at: number;
  readonly para: readonly number[];
  /** The first text run's look. */
  readonly run: readonly number[];
}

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
        // An empty paragraph gives no look.
        if (run < 0) continue;
        out.push({
          at: b.at,
          para: picked(n, child(n, b.at, "w:pPr"), PARA),
          run: picked(n, child(n, run, "w:rPr"), RUN),
        });
      }
    }
  };
  walk(blocks, false);
  return out;
}

/** The sample whose look is the most common, the nearest above `at` on a tie (below when none is above). */
function usual(
  n: Named,
  samples: readonly { readonly at: number; readonly els: readonly number[] }[],
  at: number,
): readonly number[] {
  const key = (els: readonly number[]): string => els.map((el) => source(n, el)).join("");
  const count = new Map<string, number>();
  for (const s of samples) count.set(key(s.els), (count.get(key(s.els)) ?? 0) + 1);
  const most = Math.max(0, ...count.values());
  const tied = samples.filter((s) => count.get(key(s.els)) === most);
  const above = tied.filter((s) => s.at < at).sort((a, b) => b.at - a.at)[0];
  return (above ?? [...tied].sort((a, b) => a.at - b.at)[0])?.els ?? [];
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
  const found = samplesOf(n, story.blocks, (id, cell) => cell === inCell && (id ?? def) === style)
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

/**
 * The usual look of style `style`'s paragraphs in part `part`, in a table cell or not as `inCell`, for a new paragraph
 * at token `at`: none when the story has no paragraph of that style, or most of them carry none.
 */
export function usualLook(
  wdoc: WDoc,
  part: PartName,
  style: string | null,
  inCell: boolean,
  at: number,
): UsualLook {
  const story = wdoc.stories.find((s) => s.part === part);
  if (story === undefined) return { pPr: "", run: [], words: [] };
  const n = story.named;
  const def = wdoc.sheet.defaultParagraph;
  const found = samplesOf(n, story.blocks, (id, cell) => cell === inCell && (id ?? def) === style);
  const para = usual(
    n,
    found.map((s) => ({ at: s.at, els: s.para })),
    at,
  );
  const run = usual(
    n,
    found.map((s) => ({ at: s.at, els: s.run })),
    at,
  );
  const words = (els: readonly number[]): string[] =>
    els.flatMap((el) => WORDS[n.name[el] ?? ""]?.((local) => attr(n, el, "w", local)) ?? []);
  return {
    pPr: para.map((el) => source(n, el)).join(""),
    run: run.map((el) => ({ name: n.name[el] ?? "", xml: source(n, el) })),
    words: [...words(run), ...words(para)],
  };
}
