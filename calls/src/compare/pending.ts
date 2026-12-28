// Which tracked changes of one file are still pending in another. Word gives each a new id whenever it saves, so one is
// known by its author, its date, its kind and its words, and by its id only where those agree.
import { attr, textContent, type Named, type Piece, type WPara } from "@agentic-office/service/core";
import type { Layout } from "../layout.ts";
import { idAt, idsIn, storiesOf } from "../revisions.ts";
import type { Unit } from "./units.ts";

interface Rev {
  readonly id: string;
  readonly who: string;
  readonly words: string;
}

function revsIn(layout: Layout): Rev[] {
  return [...storiesOf(layout.doc).values()].flatMap((n) =>
    n.name.flatMap((name, i) => {
      const id = idAt(n, i);
      return id === "" ? [] : [{ id, who: [name, attr(n, i, "w", "author"), attr(n, i, "w", "date")].join("\u0000"), words: textIn(n, i) }];
    }),
  );
}
function textIn(n: Named, el: number): string {
  let out = "";
  const last = n.t.pair[el] ?? el;
  for (let i = el + 1; i < last; i++) if (n.name[i] === "w:t" || n.name[i] === "w:delText") out += textContent(n.t, i);
  return out;
}

export interface Kept {
  /** The newer file's ids of the revisions that were pending in the older one. */
  readonly there: ReadonlySet<string>;
  /** The older file's ids of those that are pending no more. */
  readonly gone: ReadonlySet<string>;
}

export function revisionsKept(before: Layout, after: Layout): Kept {
  const old = revsIn(before);
  if (old.length === 0) return { there: new Set(), gone: new Set() };
  const all = revsIn(after);
  const there = new Set<string>();
  const stays = new Set<string>();
  const byId = new Map(old.map((r) => [r.id, r] as const));
  for (const r of all)
    if (byId.get(r.id)?.who === r.who) {
      there.add(r.id);
      stays.add(r.id);
    }
  // One with an id the older file has not: it was given a new one, or is a half of one that new words cut in two.
  const left = new Map<string, Rev[]>();
  for (const r of old) left.set(r.who, [...(left.get(r.who) ?? []), r]);
  for (const r of all) {
    if (there.has(r.id)) continue;
    const same = left.get(r.who) ?? [];
    const was = same.find((o) => !stays.has(o.id) && o.words === r.words) ?? same.find((o) => r.words !== "" && o.words !== r.words && o.words.includes(r.words));
    if (was === undefined) continue;
    there.add(r.id);
    stays.add(was.id);
  }
  return { there, gone: new Set(idsInAll(before).filter((id) => !stays.has(id))) };
}
const idsInAll = (l: Layout): string[] => [...storiesOf(l.doc).values()].flatMap(idsIn);

/** What a line reads with the pending changes `rejected` rejected and all others accepted. */
export function wordsWith(u: Unit, rejected: ReadonlySet<string>): string {
  const out: string[] = [];
  const stands = (revs: Extract<Piece, { k: "text" }>["revs"]): boolean =>
    revs.every((r) => {
      const no = rejected.has(r.id) || rejected.has(r.change);
      return r.kind === "del" || r.kind === "moveFrom" ? no : r.kind === "format" || !no;
    });
  const walk = (pieces: readonly Piece[]): void => {
    for (const p of pieces) {
      if (p.k === "mark") continue;
      if (p.k === "link" || p.k === "control") walk(p.children);
      else if (p.k === "field") walk(p.result);
      else if (stands(p.revs)) out.push(p.k === "text" ? p.text : p.k === "object" ? `⟦${p.construct}⟧` : " ");
    }
  };
  for (const b of u.blocks) if (b.source.k === "p") walk((b.source.para as WPara).pieces);
  return out.join("");
}
