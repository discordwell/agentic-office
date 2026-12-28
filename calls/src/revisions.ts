// The tracked changes a save wrote, each on the line that shows the paragraph or row it stands in. One that struck a
// whole paragraph or row is on no line of the new file, which shows them no more: it goes to the line that is gone.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, REVISION_ELEMENTS, textContent, viewOf, type Named } from "@agentic-office/service/core";
import type { StoryScope } from "@agentic-office/types";
import type { Laid, Layout } from "./layout.ts";

const idAt = (n: Named, i: number): string =>
  REVISION_ELEMENTS.has(n.name[i] ?? "") ? (attr(n, i, "w", "id") ?? "") : "";

function storiesOf(doc: OpenDocument): Map<StoryScope, Named> {
  return new Map(viewOf(doc).wdoc.stories.map((s) => [s.scope, s.named] as const));
}

function idsIn(n: Named): string[] {
  return n.name.flatMap((_, i) => idAt(n, i) || []);
}

/** The words in an element, without spaces: those that stand, or those the revisions of `by` struck. */
function wordsIn(n: Named, el: number, by: ReadonlySet<string> | null): string {
  const out: string[] = [];
  const last = n.t.pair[el] ?? el;
  for (let i = el + 1; i < last; i++) {
    const name = n.name[i];
    if (by === null ? name !== "w:t" : name !== "w:delText" && name !== "w:t") continue;
    if (by !== null && !up(n, i).some((at) => STRIKES.has(n.name[at] ?? "") && by.has(idAt(n, at)))) continue;
    out.push(textContent(n.t, i));
  }
  return out.join("").replace(/\s+/gu, "");
}
const STRIKES = new Set(["w:del", "w:moveFrom"]);

/** The elements round one, the nearest first. */
function up(n: Named, i: number): number[] {
  const out: number[] = [];
  for (let at = n.t.parent[i] ?? -1; at >= 0; at = n.t.parent[at] ?? -1) out.push(at);
  return out;
}

/** A paragraph or row the save struck whole: its revisions, and the line round it, if any. */
interface Struck {
  readonly name: string;
  readonly words: string;
  readonly ids: string[];
  readonly round: Laid | null;
}

/** Whether a revision is of a paragraph's mark: the break after the paragraph is what it puts in or takes out. */
const ofMark = (n: Named, i: number): boolean => {
  const props = n.t.parent[i] ?? -1;
  return n.name[props] === "w:rPr" && n.name[n.t.parent[props] ?? -1] === "w:pPr";
};

/**
 * The w:id of each revision the save wrote, by the line of the new file it is on, or by the line of the old one that it
 * took out. `was`: the line of the old file each line of the new one was; `gone`: the old file's lines that are no more.
 */
export function newRevisions(
  before: Layout,
  after: Layout,
  was: ReadonlyMap<Laid, Laid>,
  gone: readonly Laid[],
): Map<Laid, number[]> {
  const out = new Map<Laid, number[]>();
  const put = (line: Laid, ids: readonly string[]): void => {
    out.set(line, [...new Set([...(out.get(line) ?? []), ...ids.map(Number)])].sort((a, b) => a - b));
  };
  const old = storiesOf(before.doc);
  const had = new Set([...old.values()].flatMap(idsIn));
  for (const [scope, n] of storiesOf(after.doc)) {
    const mine = new Set(idsIn(n).filter((id) => !had.has(id)));
    if (mine.size === 0) continue;
    const lines = after.lines.filter((l) => l.scope === scope);
    const shown = new Map(lines.map((l) => [l.el, l] as const));
    const struck = new Map<number, Struck>();
    const marks: { readonly line: Laid; readonly id: string; readonly name: string }[] = [];
    n.name.forEach((name, i) => {
      const id = idAt(n, i);
      if (id === "" || !mine.has(id)) return;
      const round = up(n, i);
      const k = round.findIndex((at) => shown.has(at));
      const line = shown.get(round[k] ?? -1) ?? null;
      const el = round.slice(0, k < 0 ? round.length : k).findLast((at) => n.name[at] === "w:p" || n.name[at] === "w:tr");
      // A paragraph struck in a cell that stays is on its row's line.
      if (el === undefined || (n.name[el] === "w:p" && line?.kind === "row")) {
        if (line === null) return;
        if (el === undefined && was.has(line) && ofMark(n, i)) marks.push({ line, id, name });
        else put(line, [id]);
        return;
      }
      const s = struck.get(el) ?? { name: n.name[el] ?? "", words: wordsIn(n, el, mine), ids: [], round: line };
      s.ids.push(id);
      struck.set(el, s);
    });
    // A paragraph put in or taken out at the end of its part has the break before it marked, on the line that stays.
    for (const { line, id, name } of marks) {
      const next = lines.slice(lines.indexOf(line) + 1).findIndex((l) => was.has(l));
      const added = lines.slice(lines.indexOf(line) + 1).slice(0, next < 0 ? undefined : next).at(-1);
      const until = lines.filter((l) => l.el > line.el && was.has(l)).reduce((least, l) => Math.min(least, l.el), n.t.count);
      const taken = [...struck].filter(([el]) => el > line.el && el < until).sort(([a], [b]) => a - b).at(-1);
      if (name === "w:ins" && added !== undefined) put(added, [id]);
      else if (name === "w:del" && taken !== undefined) taken[1].ids.push(id);
      else put(line, [id]);
    }
    const from = old.get(scope);
    const left = gone.filter((l) => l.scope === scope && l.el >= 0);
    for (const s of struck.values()) {
      const at = left.findIndex((l) => from?.name[l.el] === s.name && wordsIn(from, l.el, null) === s.words);
      const [line] = at < 0 ? [s.round] : left.splice(at, 1);
      if (line !== null && line !== undefined) put(line, s.ids);
    }
  }
  return whole(out, after);
}

/** `by` with the revisions that one decision decides on one line: the first of them's. */
function whole(by: ReadonlyMap<Laid, readonly number[]>, { lines }: Layout): Map<Laid, number[]> {
  const line = new Map([...by].flatMap(([l, ids]) => ids.map((id) => [id, l] as const)));
  for (const p of lines.flatMap((l) => l.pending)) {
    const ids = p.id.split("+").map(Number).filter((id) => line.has(id));
    const first = ids[0] === undefined ? undefined : line.get(ids[0]);
    if (first !== undefined) for (const id of ids) line.set(id, first);
  }
  const out = new Map<Laid, number[]>();
  for (const [id, l] of [...line].sort(([a], [b]) => a - b)) out.set(l, [...(out.get(l) ?? []), id]);
  return out;
}
