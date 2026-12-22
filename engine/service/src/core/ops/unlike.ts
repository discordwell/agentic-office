// The paragraphs a new one takes no look of, though they share its style: a contents list's lines and the line over
// them, which a file often sets by hand in the body's own style ("Contents", 14 pt); and, for a line that goes into the
// text, below the first heading or numbered line, what stands out of the text by hand: a title or cover line above it,
// set larger or centred, and a larger line within it. The size most of the text's letters have is its own. Below the
// first heading, the lines over it give little: those of a cover, which a new page parts from it, their font alone.
import { tocFields } from "../contents/fields.ts";
import {
  paragraphStyleName,
  styleHeadingLevel,
  styleNumbering,
  styleParaProps,
} from "../styles/index.ts";
import { isContentsStyle } from "../styles/place-styles.ts";
import type { Named, Piece, Story, WBlock, WDoc, WPara } from "../wml/index.ts";
import { sectionProps, setupOf } from "../wml/page-setup.ts";

export interface Unlike {
  /** The contents lists' lines and the lines over them, by element. */
  readonly contents: ReadonlySet<number>;
  /** The lines that stand out of the text by hand, by element: only two of them beside a new line say it is one. */
  readonly outstanding: ReadonlySet<number>;
  /** The lines over the story's first heading, by element, for a line under it; none for one among them. */
  readonly front: ReadonlySet<number>;
  /** Those of `front` that a new page parts from that heading: a cover's. */
  readonly cover: ReadonlySet<number>;
}

type Text = Extract<Piece, { k: "text" }>;

/** The story's paragraphs in reading order, its controls' included and its tables' not. */
const flat = (blocks: readonly WBlock[]): WPara[] =>
  blocks.flatMap((b) => (b.k === "p" ? [b] : b.k === "sdt" ? flat(b.blocks) : []));

const texts = (p: WPara): Text[] =>
  p.pieces.filter((x): x is Text => x.k === "text" && x.text.trim() !== "");

/** A run's size in half points; Word's own is 10 pt. */
const sizeOf = (x: Text): number => Number(x.props.sz ?? 20);

/** The size most letters of these paragraphs have. */
function textSize(paras: readonly WPara[]): number {
  const count = new Map<number, number>();
  for (const x of paras.flatMap(texts))
    count.set(sizeOf(x), (count.get(sizeOf(x)) ?? 0) + x.text.length);
  return [...count].reduce((a, b) => (b[1] > a[1] ? b : a), [0, 0])[0];
}

/** The lines of the story's contents lists, and each nearest line with words over one that is no heading. */
function contentsLines(wdoc: WDoc, story: Story, paras: readonly WPara[]): Set<number> {
  const { sheet } = wdoc;
  const name = (p: WPara): string => paragraphStyleName(sheet, p.styleId);
  const out = new Set(
    tocFields(story.named, story.blocks, name).flatMap((f) => f.paras.map((p) => p.at)),
  );
  for (const p of paras) if (isContentsStyle(name(p))) out.add(p.at);
  paras.forEach((p, k) => {
    if (!out.has(p.at) || k === 0 || out.has(paras[k - 1]?.at ?? -1)) return;
    const over = paras.slice(0, k).findLast((x) => texts(x).length > 0);
    if (over !== undefined && styleHeadingLevel(sheet, over.styleId) === null) out.add(over.at);
  });
  return out;
}

/** Whether a section break after paragraph `p` starts a new page. */
function endsPage(n: Named, sections: readonly number[], p: WPara): boolean {
  const next = p.sect < 0 ? undefined : sections[sections.indexOf(p.sect) + 1];
  return next !== undefined && setupOf(n, next).start !== "continuous";
}

/** The lines of `over`, those over the first heading `head`, that a new page parts from it. */
function coverLines(wdoc: WDoc, n: Named, over: readonly WPara[], head: WPara): Set<number> {
  const sections = sectionProps(n);
  const turn = (x: Piece): boolean => x.k === "object" && x.label === "page break";
  const word = (x: Piece): boolean => x.k === "text" && x.text.trim() !== "";
  const starts = (p: WPara): boolean => {
    const first = p.pieces.findIndex(word);
    return (
      (p.para.pageBreak ?? styleParaProps(wdoc.sheet, p.styleId).pageBreak) === true ||
      p.pieces.slice(0, first < 0 ? undefined : first).some(turn)
    );
  };
  const out = new Set<number>();
  let turned = starts(head);
  for (const p of over.toReversed()) {
    turned ||= endsPage(n, sections, p) || p.pieces.slice(p.pieces.findLastIndex(word) + 1).some(turn);
    if (turned) out.add(p.at);
    turned ||= starts(p);
  }
  return out;
}

interface Lines extends Unlike {
  /** The first heading or numbered line, where the text starts; Infinity with none. */
  readonly start: number;
  /** The first heading; Infinity with none. */
  readonly head: number;
}
const read = new WeakMap<Story, Lines>();

function linesOf(wdoc: WDoc, story: Story): Lines {
  const { sheet } = wdoc;
  const paras = flat(story.blocks);
  const contents = contentsLines(wdoc, story, paras);
  const text = paras.filter((p) => !contents.has(p.at));
  const heads = (p: WPara): boolean => styleHeadingLevel(sheet, p.styleId) !== null;
  const numbered = (p: WPara): boolean =>
    (p.numPr?.numId ?? styleNumbering(sheet, p.styleId)?.numId ?? 0) !== 0;
  const start = text.find((p) => heads(p) || numbered(p))?.at ?? Infinity;
  const size = textSize(text.filter((p) => !heads(p)));
  // A heading is larger than the text by nature: by hand it stands out only among those of its style.
  const usual = (p: WPara): number =>
    heads(p) ? textSize(text.filter((x) => x.styleId === p.styleId)) : size;
  const larger = (p: WPara): boolean => {
    const first = texts(p)[0];
    return first?.direct.sz !== undefined && sizeOf(first) > usual(p);
  };
  const stands = (p: WPara): boolean => larger(p) || (p.at < start && p.para.align === "center");
  const head = text.find(heads);
  const over = head === undefined ? [] : paras.slice(0, paras.indexOf(head));
  return {
    contents,
    start,
    head: head?.at ?? Infinity,
    outstanding: new Set(text.filter(stands).map((p) => p.at)),
    front: new Set(over.map((p) => p.at)),
    cover: head === undefined ? new Set() : coverLines(wdoc, story.named, over, head),
  };
}

const NONE: ReadonlySet<number> = new Set();

/** The paragraphs of a story that a new one is not like, beside element `at`: after it, or before it. */
export function unlike(
  wdoc: WDoc,
  story: Story,
  { at, after }: { readonly at: number; readonly after: boolean },
): Unlike {
  const lines = read.get(story) ?? linesOf(wdoc, story);
  read.set(story, lines);
  const under = at > lines.head || (after && at === lines.head);
  return {
    contents: lines.contents,
    outstanding: at < lines.start ? NONE : lines.outstanding,
    front: under ? lines.front : NONE,
    cover: under ? lines.cover : NONE,
  };
}
