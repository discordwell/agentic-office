// What a receipt says of a chart's points a save set. A short chart's are said whole; of a long one's, which nobody
// reads through, each point that changed by its category: `series "Kiln 2": W37 12 → 15`. And what a save says of a file
// of points it cannot read, or that is no chart's.
import { CHART_POINTS } from "@agentic-office/contracts";
import { oneLine, plainOf, rowsOf, rowsRead, type ChartNode } from "@agentic-office/service/ao/deck";
import type { Problem } from "./change.ts";
import type { DeckBase } from "./folder.ts";

/** At most this many of a kind are named; the rest are counted. */
const NAMED = 6;

const few = (xs: readonly string[], one = "more"): string =>
  xs.length <= NAMED ? xs.join(", ") : `${xs.slice(0, NAMED).join(", ")} and ${xs.length - NAMED} ${one}`;

const whole = (xs: readonly string[]): string =>
  xs.length <= CHART_POINTS ? xs.join(" · ") : `${xs.slice(0, NAMED).join(" · ")} · … · ${xs.at(-1) ?? ""} (${xs.length})`;

/** The categories one list holds and the other does not, each as often as it holds it more. */
function without(a: readonly string[], b: readonly string[]): string[] {
  const left = [...b];
  return a.filter((x) => {
    const k = left.indexOf(x);
    if (k >= 0) left.splice(k, 1);
    return k < 0;
  });
}

function categoriesSaid(was: readonly string[], now: readonly string[]): string {
  const [added, gone] = [without(now, was), without(was, now)];
  if (now.length <= CHART_POINTS || added.length + gone.length === 0) return `categories set to ${whole(now)}`;
  if (added.length === now.length) return `categories set to ${whole(now)}`;
  return [
    ...(gone.length === 0 ? [] : [`categories taken out: ${few(gone)}`]),
    ...(added.length === 0 ? [] : [`categories added: ${few(added)}`]),
  ].join("; ");
}

/** A long series' changed points, by the categories both charts have; null where most of them changed. */
function changesSaid(base: ChartNode, now: ChartNode, name: string, typed: readonly string[]): string | null {
  const [cats, had] = [now.categories?.list ?? [], base.categories?.list ?? []];
  const [was, twin] = base.series.filter((s) => plainOf(s.name) === name);
  if (was === undefined || twin !== undefined || cats.length <= CHART_POINTS || had.length <= CHART_POINTS) return null;
  const same = cats.length === had.length && cats.every((c, i) => c === had[i]);
  const once = new Set(cats).size === cats.length && new Set(had).size === had.length;
  if (!same && !once) return null;
  const changed = cats.flatMap((c, i) => {
    const k = same ? i : had.indexOf(c);
    const v = typed[i] ?? "";
    return k >= 0 && was.values[k] === v ? [] : [k < 0 ? `${c} ${v}` : `${c} ${was.values[k] ?? ""} → ${v}`];
  });
  if (changed.length === 0) return "its other points as they were";
  return changed.length > cats.length / 2 ? null : few(changed);
}

/** The parts of a receipt's line for the categories and the series a save sends. */
export function pointsSaid(
  base: ChartNode,
  now: ChartNode,
  catsChanged: boolean,
  sent: readonly { readonly name: string; readonly typed: readonly string[] }[],
): string[] {
  const cats = now.categories?.list ?? [];
  return [
    ...(catsChanged ? [categoriesSaid(base.categories?.list ?? [], cats)] : []),
    ...sent.flatMap((s) => {
      const points = changesSaid(base, now, s.name, s.typed);
      return [`series "${oneLine(s.name)}"${points === null ? ` set to ${whole(s.typed)}` : `: ${points}`}`];
    }),
  ];
}

/** Each file of a chart's points no chart takes: one of no long chart, or one that holds no rows of points. */
export const rowsUnread = (base: DeckBase, files: ReadonlyMap<string, string>): Problem[] =>
  [...files].flatMap(([file, text]) => {
    const chart = rowsOf(file);
    if (chart === null || text === base.files[file]) return [];
    if (base.files[file] === undefined)
      return [{ at: { file, line: 1 }, why: `no chart of the deck has its points here: a chart's points go on its \`categories:\` and \`series "Name":\` lines` }];
    const rows = rowsRead(text);
    return "why" in rows ? [{ at: { file, line: rows.line }, why: rows.why }] : [];
  });
