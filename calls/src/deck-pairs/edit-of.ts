// Which edit of a call a change comes from: the one that names the thing it is of, else the one whose words the line holds.
import type { Place } from "@agentic-office/service/core/deck-compare";
import { paired } from "../deck/align.ts";
import type { Numbered, Written } from "../deck/edits.ts";
import type { Laid } from "../deck/lines.ts";
import type { DeckChange, DeckEdit } from "../deck/types.ts";
import type { Told } from "./compare.ts";
import type { Side } from "./places.ts";

/** The edits of a call, and the folder's files as they left them. */
export interface Asked {
  readonly edits: Numbered;
  readonly written: Written;
}

/** Whether an edit that names the line `on` asks for this change. `from`: where the thing stood. */
function asksFor(e: DeckEdit, on: Laid, kind: DeckChange["kind"], from: Place | null, { was, now }: Told): boolean {
  const here = was.laid.length > 0 ? was : now;
  const isInBox = here.slideId === on.slideId && here.shape === on.shape;
  const isIt = was.laid.includes(on);
  if ("cell" in e) return was.cell === e.cell;
  if ("columnAfter" in e) return kind === "added" && isInBox && now.text === `| ${e.values.join(" | ")} |`;
  if ("removeColumn" in e) return kind === "removed" && from?.unit === "column" && was.laid.some((row) => row.cells?.[from.at ?? 0]?.cell === e.removeColumn);
  if ("box" in e && "line" in e) return kind === "place" && isIt;
  if ("words" in e) return kind !== "place" && kind !== "moved" && isIt;
  if ("chart" in e) return isInBox && (from?.unit.startsWith("chart ") === true || now.laid.some((l) => l.kind === "chart") || (kind === "format" && isIt));
  if ("move" in e) return kind === "moved" && isIt;
  if ("remove" in e) return kind === "removed" && isIt;
  return isIt && ("picture" in e || "line" in e);
}

/** The edit that a change comes from; undefined for one that followed from another. */
export function editsIn(now: Side, { edits, written }: Asked): (kind: DeckChange["kind"], from: Place | null, told: Told, isGone: boolean) => number | undefined {
  const of = attributed(now, written);
  const first = (laid: readonly Laid[], edit: (l: Laid) => number | undefined): number | undefined => {
    for (const l of laid) {
      const k = edit(l);
      if (k !== undefined) return k;
    }
    return undefined;
  };
  return (kind, from, told, isGone) => {
    const named = edits.find(([k, e]) => {
      const on = written.named.get(k);
      return on !== undefined && asksFor(e, on, kind, from, told);
    });
    return named?.[0] ?? (isGone ? first(told.was.laid, (l) => takenBy(l, written)) : first(told.now.laid, of));
  };
}
/** The edit that took a line out: the one that names it, one like it beside it, or what it stands under. */
function takenBy(l: Laid, { gone, named }: Written): number | undefined {
  const like = [...gone].find(([w]) => w.under === l.under && w.text === l.text && w.slideId === l.slideId);
  const holder = [...named].find(([, n]) => n.slideId === l.slideId && (n.line === l.under || (l.kind === "row" && n.under === l.under)));
  return gone.get(l) ?? like?.[1] ?? holder?.[0];
}

/** What of a line stays when a save lays it out anew: its words, without its names and places. */
const words = (text: string): string => text.replace(/\{[a-z0-9]+\} ?/gu, "").replace(/ · x \S+ y \S+ w \S+ h \S+/u, "").replace(/^# slide \d+/u, "# slide").trim();

/** The edit each line of the file given back comes from: the files written, in their order, are its slides. */
function attributed(now: Side, asked: Written): (l: Laid) => number | undefined {
  const out = new Map<Laid, number>();
  const files = [...asked.from.keys()].filter((f) => f.startsWith("slides/")).sort();
  files.forEach((f, i) => {
    const from = asked.from.get(f) ?? [];
    if (!from.some((e) => e !== undefined)) return;
    const own = now.lines(i);
    const texts = (asked.files.get(f) ?? "").replace(/\n$/u, "").split("\n").map(words);
    paired(texts, own.map((l) => words(l.text))).forEach((k, j) => {
      const [edit, l] = [k === null ? undefined : from[k], own[j]];
      if (edit !== undefined && l !== undefined) out.set(l, edit);
    });
  });
  return (l) => out.get(l);
}
