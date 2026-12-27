// A deck's agenda, a slide whose lines are the titles of the slides after it, once a save gave one of those another
// title, took one out, put one in or moved one: its line still says the old title, names a slide that is gone, it lists
// every slide but the new one, or in another order than they come in.
import type { Place } from "./places.ts";

export interface OffAgenda {
  /** The line with the old title; the agenda's last line where a slide is not on it. */
  readonly place: Place;
  readonly slide: number;
  readonly title: string;
  readonly kind: "renamed" | "gone" | "missing" | "order";
}

const same = (text: string): string => text.toLowerCase().replace(/^\s*\d+(?:\.\d+)*[.):]?\s+/u, "").replace(/[^\p{L}\p{N}]+/gu, " ").trim();
const words = (text: string): number => same(text).split(" ").length;

interface Agenda {
  readonly list: string;
  readonly lines: readonly Place[];
  /** The slides it names, by the text of its line. */
  readonly named: ReadonlyMap<string, Place>;
}

/** The deck's agenda: the list with the most lines that are other slides' titles, three at least and more than half. */
function agendaOf(places: readonly Place[], titles: readonly Place[]): Agenda | null {
  const by = Map.groupBy(titles.filter((t) => t.text !== ""), (t) => same(t.text));
  const lists = Map.groupBy(places.filter((p) => p.list !== undefined && p.kind === "line" && p.text !== ""), (p) => p.list ?? "");
  const all = [...lists].map(([list, lines]): Agenda => {
    const named = new Map(lines.flatMap((l) => {
      const [t, ...more] = by.get(same(l.text)) ?? [];
      return t === undefined || more.length > 0 ? [] : [[l.id, t] as const];
    }));
    return { list, lines, named };
  });
  const [best] = all.sort((a, b) => b.named.size - a.named.size);
  return best === undefined || best.named.size < 3 || best.named.size * 2 <= best.lines.length ? null : best;
}

/** The first line whose slide comes after the next line's now, where all came in the agenda's order before. */
function outOfOrder(agenda: Agenda, after: readonly Place[]): OffAgenda[] {
  const rises = (all: readonly { readonly slide: number }[]): number => all.findIndex((x, k) => k > 0 && x.slide < (all[k - 1]?.slide ?? 0));
  const [ids, now] = [new Set(agenda.lines.map((l) => l.id)), new Map(after.map((p) => [p.id, p]))];
  if (rises(agenda.lines.flatMap((l) => { const t = agenda.named.get(l.id); return t === undefined ? [] : [{ slide: t.slide ?? 0 }]; })) >= 0) return [];
  const lines = after.filter((p) => ids.has(p.id)).flatMap((place) => {
    const old = agenda.named.get(place.id);
    const title = old === undefined ? undefined : now.get(old.id);
    return title?.slide === undefined || same(title.text) !== same(place.text) ? [] : [{ place, slide: title.slide }];
  });
  const k = rises(lines);
  const [first, next] = [lines[k - 1], lines[k]];
  return first === undefined || next === undefined ? [] : [{ place: first.place, slide: next.slide, title: next.place.text, kind: "order" }];
}

/** What the agenda says of the slides that the save made untrue. */
export function offAgenda(before: readonly Place[], after: readonly Place[]): OffAgenda[] {
  const titlesOf = (ps: readonly Place[]): Place[] => ps.filter((p) => p.slide !== undefined);
  const [olds, news] = [titlesOf(before), titlesOf(after)];
  const agenda = olds.length < 4 ? null : agendaOf(before, olds);
  if (agenda === null) return [];
  const [now, is] = [new Map(after.map((p) => [p.id, p])), new Set(news.map((t) => same(t.text)))];
  const renamed = [...outOfOrder(agenda, after), ...agenda.lines.flatMap((was): OffAgenda[] => {
    const [line, old] = [now.get(was.id), agenda.named.get(was.id)];
    const title = old === undefined ? undefined : now.get(old.id);
    if (line === undefined || old === undefined || line.text !== was.text || is.has(same(line.text))) return [];
    if (title?.slide === undefined) return [{ place: line, slide: old.slide ?? 0, title: old.text, kind: "gone" }];
    // A topic's line may stay for a slide whose title came to say what it shows.
    return title.text === "" || words(title.text) > words(line.text) * 2 ? [] : [{ place: line, slide: title.slide, title: title.text, kind: "renamed" }];
  })];
  // It lists every slide after its own but the closing one.
  const listed = new Set([...agenda.named.values()].map((t) => t.id));
  const from = Math.min(...[...agenda.named.values()].map((t) => t.slide ?? 0));
  const later = olds.filter((t) => (t.slide ?? 0) >= from);
  const last = agenda.lines.map((l) => now.get(l.id)).findLast((l) => l !== undefined);
  const lines = new Set(after.filter((p) => p.list === agenda.list).map((p) => same(p.text)));
  if (last === undefined || later.slice(0, -1).some((t) => !listed.has(t.id)) || later.length - listed.size > 1) return renamed;
  const had = new Set(olds.map((t) => t.id));
  const starts = after.slice(0, after.indexOf(last)).findLast((p) => p.slide !== undefined)?.slide ?? 0;
  const ends = Math.max(...[...listed].map((id) => now.get(id)?.slide ?? 0));
  // A slide with a title alone is a pause, "Tea, back in ten minutes".
  const isPause = (t: Place): boolean => {
    const rest = after.slice(after.indexOf(t) + 1);
    const next = rest.findIndex((p) => p.slide !== undefined);
    return rest.slice(0, next < 0 ? rest.length : next).every((p) => p.kind === "running");
  };
  const missing = news.flatMap((t): OffAgenda[] =>
    had.has(t.id) || t.text === "" || isPause(t) || lines.has(same(t.text)) || (t.slide ?? 0) < starts || (t.slide ?? 0) > ends
      ? []
      : [{ place: last, slide: t.slide ?? 0, title: t.text, kind: "missing" }],
  );
  return [...renamed, ...missing];
}
