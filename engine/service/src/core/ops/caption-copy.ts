// The number of a new caption: a copy of the SEQ field of one with the same label before it, so "Table 3" counts with
// the tables where the document has a "Figure 3" too, and one more than any the document shows can be typed. The
// chapter's number in "Figure 2-1" is a copy of such a caption's STYLEREF field in the same way.
import { captionNumber } from "@agentic-office/contracts/marks";
import { countsIn, seriesNamed } from "../contents/captions.ts";
import { removes } from "../revisions/read/shape.ts";
import type { Piece, Story, WBlock, WPara } from "../wml/index.ts";
import { fieldName } from "../wml/index.ts";
import { copyOf, type Field } from "./field-copy.ts";
import { shown } from "./ref-written.ts";

/** The chapter's number and the sign behind it before a caption's own, "2-", as a field's token or as it shows. */
const CHAPTER = /(?:⟦field STYLEREF[^⟦⟧]*⟧|(?<=[ \u00a0])(?:\d+|\p{Lu})(?:[.-]\d+)*)[-–—.:]$/u;
/** The word before a number; "" for none. */
const wordOf = (before: string): string => /(\p{L}[\p{L}\p{M}.]*)[ \u00a0]$/u.exec(before.replace(CHAPTER, ""))?.[1] ?? "";
const labelOf = (before: string): string => wordOf(before).toLowerCase();
/** The fields that number a caption. */
const NUMBERS: ReadonlySet<string> = new Set(["SEQ", "STYLEREF"]);

export function* parasIn(blocks: readonly WBlock[]): Generator<WPara> {
  for (const b of blocks) {
    if (b.k === "p") yield b;
    else if (b.k === "sdt") yield* parasIn(b.blocks);
    else for (const row of b.rows) for (const cell of row.cells) yield* parasIn(cell.blocks);
  }
}

/** The fields that number a caption right in a paragraph, each with the word before it. */
const captionsOf = (pieces: readonly Piece[]): { readonly f: Field; readonly label: string }[] =>
  pieces.flatMap((f, k) =>
    f.k === "field" && NUMBERS.has(fieldName(f.instr)) ? [{ f, label: labelOf(shown(pieces.slice(0, k))) }] : [],
  );

/** A caption: its paragraph, the SEQ field that numbers it, its place among the paragraph's own pieces, -1 in a link or another field, and what it counts. */
export interface Caption {
  readonly p: WPara;
  readonly f: Field;
  readonly at: number;
  /** The word before its number, "" for none, and the series its field counts, each as the file writes it. */
  readonly label: string;
  readonly series: string;
}

/** The captions of a story, in reading order. */
export const captionsIn = (story: Story | undefined): Caption[] =>
  [...parasIn(story?.blocks ?? [])].flatMap((p) =>
    countsIn(p).map((f) => {
      const at = p.pieces.indexOf(f);
      return { p, f, at, label: at < 0 ? "" : wordOf(shown(p.pieces.slice(0, at))), series: seriesNamed(f.instr) };
    }),
  );

const ORDER = new WeakMap<Story, ReadonlyMap<number, number>>();
/** The paragraphs of the story that no pending change takes out, each with its place among them. */
function orderIn(story: Story): ReadonlyMap<number, number> {
  const hit = ORDER.get(story);
  if (hit !== undefined) return hit;
  const standing = [...parasIn(story.blocks)].filter((p) => p.mark === null || !removes([p.mark]));
  const order = new Map(standing.map((p, k) => [p.at, k] as const));
  ORDER.set(story, order);
  return order;
}

/** The captions `all` of the story, the nearest to the place `at` first, by the paragraphs between that no change takes out. */
export function nearestTo(story: Story, all: readonly Caption[], at: number): Caption[] {
  const nth = orderIn(story);
  const to = [...nth.keys()].filter((p) => p < at).length - 0.5;
  const far = (c: Caption): number => Math.abs((nth.get(c.p.at) ?? Number.POSITIVE_INFINITY) - to);
  return all.map((c) => [far(c), c] as const).sort(([a], [b]) => (a === b ? 0 : a - b)).map(([, c]) => c);
}

/** The labels of the story's captions, each once. */
export const captionLabels = (story: Story | undefined): string[] => [
  ...new Set(captionsIn(story).map((c) => (c.label === "" ? c.series : c.label))),
];

/** The series that captions with this label count, as the file writes it: by its name, else by the word they show; null for none. */
export function labelledAs(story: Story | undefined, label: string): string | null {
  const want = label.toLowerCase();
  const all = captionsIn(story);
  const named = all.find((c) => c.series.toLowerCase() === want.replaceAll(" ", "_")) ?? all.find((c) => c.label.toLowerCase() === want);
  return named?.series ?? null;
}

/** A copied field's markup with `text` for its result. */
function showing(xml: string, text: string): string {
  let put = false;
  return xml.replace(/<((?:[\w.-]+:)?)t(\s[^>]*)?>[^<]*<\/\1t>/gu, (_, prefix: string, attrs: string | undefined) => {
    const words = put ? "" : text;
    put = true;
    return `<${prefix}t${attrs ?? ""}>${words}</${prefix}t>`;
  });
}

/**
 * The markup of the field that `token`, "⟦field SEQ: "4"⟧", names in one of `texts`, its number a figure or letters;
 * null where the word before it is the label of no caption whose field can be copied.
 */
export function captionCopy(story: Story, token: string, texts: readonly string[]): string | null {
  const { field = "", shown: typed } = captionNumber(token) ?? {};
  const text = texts.find((t) => t.includes(token));
  if (typed === undefined || text === undefined || !/^[\p{L}\d][\p{L}\d.-]*$/u.test(typed)) return null;
  const label = labelOf(text.slice(0, text.indexOf(token)));
  if (label === "") return null;
  for (const p of parasIn(story.blocks))
    for (const c of captionsOf(p.pieces)) {
      const same = c.label === label && field.split(" ")[0] === fieldName(c.f.instr);
      const xml = same ? copyOf(story.named, c.f) : null;
      if (xml !== null) return showing(xml, typed);
    }
  return null;
}
