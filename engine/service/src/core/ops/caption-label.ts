// The label of a new caption that is given none. A table's is that of the file's nearest caption of a table, else
// "Table", and a picture's or a chart's, or one's beside neither, that of the nearest of a picture, else "Figure". What a
// caption is of is told by its label where that names it, "Tabelle" or "Fig.", else by what it stands beside, as for
// "Exhibit". Everything is read as it stands with its pending changes accepted.
import { removes } from "../revisions/read/shape.ts";
import { allPieces, type Story, type WBlock } from "../wml/index.ts";
import type { Caption } from "./caption-copy.ts";

type Of = "table" | "picture";

/** How the words for them start in the languages of Word's own labels; "other" for one that names neither, as an equation. */
const NAMES: readonly (readonly [Of | "other", RegExp])[] = [
  ["table", /^(?:tab|tbl|taul|tábl|табл|πίν|表|표)/iu],
  ["picture", /^(?:fig|abb|afb|bild|image|illus|pict|kuv|obr|rys|slik|şek|рис|мал|εικ|图|圖|図|그림)/iu],
  ["other", /^(?:[eé]qu|ecua|ekv|form|gleich|vergel|lign|yht|rovn|równ|уравн|форм|公式|数式|数學|수식)/iu],
  ["other", /^(?:ann?ex|append|anhang|anlage|bijlage|allegat|bilag|liite|příloh|załąc|прилож|附)/iu],
];
const named = (label: string): Of | "other" | null => NAMES.find(([, starts]) => starts.test(label))?.[0] ?? null;

/** What a block shows: a table, a picture or a chart alone, nothing, or anything else. */
function shows(b: WBlock): Of | "nothing" | "words" {
  if (b.k === "tbl") return b.rows.every((r) => r.mark !== null && removes([r.mark])) ? "nothing" : "table";
  if (b.k === "sdt") {
    const [one = "nothing", ...more] = new Set(b.blocks.map(shows).filter((x) => x !== "nothing"));
    return more.length === 0 ? one : "words";
  }
  const all = [...allPieces([b])].filter((x) => !("revs" in x && removes(x.revs)));
  if (all.some((x) => (x.k === "text" && x.text.trim() !== "") || (x.k === "object" && x.construct === "symbol"))) return "words";
  return all.some((x) => x.k === "object" && (x.construct.startsWith("drawing.") || x.construct === "textbox")) ? "picture" : "nothing";
}

/** The blocks of one container that element `at` is among, and its place there. */
function among(blocks: readonly WBlock[], at: number): { readonly all: readonly WBlock[]; readonly k: number } | null {
  const k = blocks.findIndex((b) => b.at === at || (b.k === "p" && b.held?.at === at));
  if (k >= 0) return { all: blocks, k };
  for (const b of blocks)
    for (const inner of b.k === "sdt" ? [b.blocks] : b.k === "tbl" ? b.rows.flatMap((r) => r.cells.map((c) => c.blocks)) : []) {
      const found = among(inner, at);
      if (found !== null) return found;
    }
  return null;
}

/** The table or picture first met from block `k` on, past what shows nothing. */
function met(all: readonly WBlock[], k: number, step: 1 | -1): Of | null {
  for (let i = k; all[i] !== undefined; i += step) {
    const what = shows(all[i] as WBlock);
    if (what !== "nothing") return what === "words" ? null : what;
  }
  return null;
}

/** Whether the block at `at` is a table, or a picture or chart alone. */
export function drawnAt(story: Story, at: number): boolean {
  const here = among(story.blocks, at);
  return here !== null && ["table", "picture"].includes(shows(here.all[here.k] as WBlock));
}

/** What a caption put before or after the block at `at` is of: that block, else what the caption then parts it from. */
export function ofAt(story: Story, at: number, where: "before" | "after"): Of | null {
  const here = among(story.blocks, at);
  if (here === null) return null;
  const [back, on] = where === "after" ? ([-1, 1] as const) : ([1, -1] as const);
  return met(here.all, here.k, back) ?? met(here.all, here.k + on, on);
}

/** What the caption stands beside, on one side of it or on both; null where that is not one kind. */
function besideOf(story: Story, at: number): Of | null {
  const here = among(story.blocks, at);
  const [one, two] = here === null ? [] : [met(here.all, here.k - 1, -1), met(here.all, here.k + 1, 1)];
  return one === two || two === null ? (one ?? null) : one === null ? (two ?? null) : null;
}

/** The label for what `of` says, `near` the file's counted captions, the nearest first, `others` the labels of those that no field counts yet. */
export function labelFor(story: Story, near: readonly Caption[], others: readonly string[], of: Of | null): string {
  const kind = of ?? "picture";
  const all = near.filter((x) => x.label !== "");
  const alike =
    all.find((x) => named(x.label) === kind) ??
    all.find((x) => named(x.label) === null && (of === null || besideOf(story, x.p.at) === kind));
  return alike?.label ?? others.find((label) => named(label) === kind) ?? (kind === "table" ? "Table" : "Figure");
}
