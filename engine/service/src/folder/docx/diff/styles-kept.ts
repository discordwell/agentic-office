// styles.md after a partial save: the rendering's lines, with each line the save did not write put back exactly as
// the agent wrote it, in the agent's order, in place of the line of the file it was edited from. Only a style's line
// whose style the save gave another marker goes on that style's line under the new marker, as a move the receipt
// names, so that the next save writes it.
import { pairParts } from "./cells.ts";
import { LIST_ITEM, ROW, rowsOf, type Row } from "./styles.ts";

export interface KeptStyles {
  readonly text: string;
  /** Each line of a style and each not written, by its number in the agent's file: its number now. */
  readonly at: ReadonlyMap<number, number>;
  /** The numbers now of the lines put on their style's line under another marker than the agent wrote. */
  readonly moved: ReadonlySet<number>;
}

/**
 * Where each line of styles.md stands across layouts: a style's line by its marker and style, ao's other lines by
 * their words before a colon or a count; null for an empty line.
 */
function placesOf(text: string): (string | null)[] {
  const rows = new Map(rowsOf(text).map((r) => [r.line, r] as const));
  return text.split("\n").map((l, k) => {
    const r = rows.get(k + 1);
    if (k === 0) return "\u0000head";
    if (r !== undefined) return `${r.key}\u0000${r.style}`;
    return l.trim() === "" ? null : l.replace(/:.*$| · \d+ tables?$/u, "");
  });
}

/**
 * The place of the file's line each agent line in `refused` was edited from: its own, where the base has it or the
 * save wrote the first paragraph of its style, else that of the base line it pairs with when the agent's file shows
 * that place on no line; null for a line it added.
 */
function standIns(
  base: string,
  agent: string,
  rendered: string,
  refused: readonly number[],
): Map<number, string | null> {
  const [was, mine] = [[...placesOf(base), ...placesOf(rendered)], placesOf(agent)];
  const shown = new Set(mine);
  const pairs = pairParts(base.split("\n"), agent.split("\n"));
  return new Map(
    refused.map((n) => {
      const own = mine[n - 1] ?? null;
      if (own !== null && was.includes(own)) return [n, own];
      const b = pairs.find((p) => p.n === n - 1)?.b ?? null;
      const from = b === null ? null : (was[b] ?? null);
      return [n, from !== null && !shown.has(from) ? from : null];
    }),
  );
}

/**
 * The agent's style line `m` under the marker of the rendered line `r` of its style, its look words as it wrote them,
 * with the list's bullet or number `r` shows, which no save changes and the next save reads the line with.
 */
function rekeyed(m: Row, r: Row): string {
  const items = (ROW.exec(m.text)?.[2] ?? "").split(" · ");
  const own = items[0]?.trim() === m.style ? items.slice(1) : items;
  const head = ROW.exec(r.text);
  const list = (head?.[2] ?? "").split(" · ").filter((i) => LIST_ITEM.test(i) && !own.includes(i));
  const look = (r.key === "-" ? [...list, ...own] : [...own, ...list]).join(" · ");
  const prefix = r.text.slice(0, r.text.length - (head?.[2]?.length ?? 0));
  return r.key.startsWith("[") ? `${prefix}${look}` : `${prefix}${m.style} · ${look}`;
}

/**
 * The rendered style lines each refused agent row goes on: a row whose line the rendering no longer shows goes on the
 * rendered line of its style under a marker the agent's file shows for no line, as when the save made another style
 * the one with no marker; by the rendered line's index.
 */
function movesOf(
  rendered: string,
  agent: string,
  refused: ReadonlyMap<number, string | null>,
): Map<number, { readonly n: number; readonly text: string }> {
  const laid = new Set(placesOf(rendered));
  const shown = new Set([...placesOf(agent), ...refused.values()]);
  const rows = rowsOf(rendered);
  const mine = new Map(rowsOf(agent).map((r) => [r.line, r] as const));
  const out = new Map<number, { readonly n: number; readonly text: string }>();
  for (const [n, from] of refused) {
    const m = mine.get(n);
    if (m === undefined || (from !== null && laid.has(from))) continue;
    const r = rows.find(
      (x) => x.style === m.style && !shown.has(`${x.key}\u0000${x.style}`) && !out.has(x.line - 1),
    );
    if (r !== undefined) out.set(r.line - 1, { n, text: rekeyed(m, r) });
  }
  return out;
}

/**
 * Where each kept agent line goes: before the next line of the agent's file that the rendering draws and keeps, by
 * that line's place; `tail`, those after the last such line, go at the file's end.
 */
function placing(
  agent: string,
  kept: ReadonlySet<number>,
  drawn: ReadonlySet<string | null>,
  held: ReadonlySet<string | null>,
): { readonly before: Map<number, string>; readonly tail: number[] } {
  const before = new Map<number, string>();
  let pending: number[] = [];
  placesOf(agent).forEach((p, k) => {
    if (kept.has(k + 1)) pending.push(k + 1);
    else if (p !== null && drawn.has(p) && !held.has(p)) {
      for (const n of pending) before.set(n, p);
      pending = [];
    }
  });
  return { before, tail: pending };
}

/**
 * The rendering's styles.md (`rendered`) with each line of the agent's (`agent`) the save did not write (`unsaved`, by
 * number) kept; `base`: styles.md as the agent read it.
 */
export function keptStyles(
  rendered: string,
  agent: string,
  base: string,
  unsaved: ReadonlySet<number>,
): KeptStyles {
  const mine = agent.split("\n");
  const refused = [...unsaved].filter((n) => n >= 1 && n <= mine.length).sort((a, b) => a - b);
  if (refused.length === 0) return { text: rendered, at: new Map(), moved: new Set() };
  const stands = standIns(base, agent, rendered, refused);
  const moves = movesOf(rendered, agent, stands);
  const movedFrom = new Set([...moves.values()].map((m) => m.n));
  const places = placesOf(rendered);
  const held = new Set([...stands.values()].filter((p) => p !== null));
  const { before, tail } = placing(
    agent,
    new Set(refused.filter((n) => !movedFrom.has(n))),
    new Set(places),
    held,
  );
  const out: { readonly text: string; readonly n: number | null }[] = [];
  rendered.split("\n").forEach((text, k) => {
    const p = places[k] ?? null;
    for (const [n, b] of before)
      if (b === p) {
        out.push({ text: mine[n - 1] ?? "", n });
        before.delete(n);
      }
    const move = moves.get(k);
    if (move !== undefined) out.push({ text: move.text, n: move.n });
    else if (p === null || !held.has(p)) out.push({ text, n: null });
  });
  const end = out.findLastIndex((l) => l.text !== "") + 1;
  const lines = [
    ...out.slice(0, end),
    ...tail.map((n) => ({ text: mine[n - 1] ?? "", n })),
    ...out.slice(end),
  ];
  const now = new Map(placesOf(lines.map((l) => l.text).join("\n")).map((p, k) => [p, k + 1]));
  const at = new Map([
    ...rowsOf(agent).flatMap((r) => {
      const k = now.get(`${r.key}\u0000${r.style}`);
      return k === undefined ? [] : [[r.line, k] as const];
    }),
    ...lines.flatMap((l, k) => (l.n === null ? [] : [[l.n, k + 1] as const])),
  ]);
  return {
    text: lines.map((l) => l.text).join("\n"),
    at,
    moved: new Set([...movedFrom].map((n) => at.get(n) ?? 0)),
  };
}
