// A Word file's places for the search of what a change left untrue (../stale), read from its bytes: a file changed
// outside ao has no folder whose lines could name them, so each is named by what stands there.
import type { ViewBlock } from "../../core/index.ts";
import { words as plainWords } from "../../core/contents/parted.ts";
import type { Place } from "../stale/index.ts";
import { numberedByHand } from "./word-hand-heads.ts";
import type { WordRead } from "./word-read.ts";

/** The number or letter a paragraph stands under, less its brackets and stop. */
const markOf = (label: string | null): Pick<Place, "mark"> => {
  const mark = /\d+(?:\.\d+)*|(?<!\p{L})\p{L}(?!\p{L})/u.exec(label ?? "")?.[0];
  return mark === undefined ? {} : { mark };
};

const wordsAt = (b: ViewBlock | undefined): string => (b?.body.k === "text" ? plainWords(b.body.text) : "");

/** A place with where it stands in the file, by its first paragraph. */
type Placed = readonly [at: number, place: Place];
const startOf = (b: ViewBlock | undefined): number => (b?.source.k === "p" ? b.source.para.at : Number.NaN);

/** A table's rows, each with its cells and what its first row calls its columns. */
function rowPlaces(blocks: readonly ViewBlock[]): Placed[] {
  const under = new Map<number, string>();
  return blocks.flatMap((b, k): Placed[] => {
    if (b.body.k !== "row") return [];
    const cells = b.body.cells.map((held) => held.map((i) => wordsAt(blocks[i])).filter((t) => t !== "").join("\n"));
    const text = cells.join(" | ");
    const head = under.get(b.body.table) ?? text;
    under.set(b.body.table, head);
    if (text.replaceAll(" | ", "") === "") return [];
    const from = Math.min(...b.body.cells.flat().map((i) => startOf(blocks[i])).filter((at) => !Number.isNaN(at)));
    return [[from, { id: `row ${k}`, at: "a table's row", text, kind: "row", cells, table: String(b.body.table), under: head }]];
  });
}

const RUNNING: readonly (readonly [RegExp, Place["kind"], string])[] = [
  [/^hdr/u, "running", "the header"],
  [/^ftr/u, "running", "the footer"],
  [/^fn$/u, "aside", "a footnote"],
  [/^en$/u, "aside", "an endnote"],
];

export function wordReadPlaces(r: WordRead): Place[] {
  const body = r.view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const bold = numberedByHand(r);
  const lines = r.paras.flatMap((p): Placed[] => {
    if (p.cell || p.said === "") return [];
    const item = p.body?.list ?? null;
    return [
      [p.para.at, {
        ...{ id: `p ${p.index}`, at: "the text", text: p.said, ...markOf(p.label) },
        ...(p.heading === null ? { kind: "line" } : { kind: "head", level: p.heading }),
        ...(item === null || p.heading !== null ? {} : { item: item.level }),
        ...(bold.has(p) ? { byHand: true as const } : {}),
      }],
    ];
  });
  const others = r.view.stories.flatMap((s): Place[] => {
    const known = RUNNING.find(([is]) => is.test(s.scope));
    if (known === undefined) return [];
    const [, kind, at] = known;
    return s.blocks.flatMap((b, k) => (wordsAt(b) === "" ? [] : [{ id: `${s.scope} ${k}`, at, text: wordsAt(b), kind }]));
  });
  // A table's rows stand between the lines over it and those under it.
  return [...[...lines, ...rowPlaces(body)].toSorted(([a], [b]) => a - b).map(([, place]) => place), ...others];
}
