// The lines that wait to go, for `read(file, { struck: true })`: those that a tracked change strikes to their end, or
// takes elsewhere, which a file's lines leave out. They read as in the same file with them standing.
import { attr, countBelow, goingIn, placesOf, savePackage, viewOf, withStanding, type Named } from "@agentic-office/service/core";
import type { WordFile } from "./file.ts";
import type { Laid, Layout } from "./layout.ts";
import { hashOf, OpenFile } from "./open.ts";
import { linesOf } from "./session.ts";
import type { Pending } from "./types.ts";

export interface Struck {
  /** The file with those lines standing, in which they are laid out. */
  readonly standing: Layout;
  /** By a line of the file, or null for the start, the lines that wait to go behind it, each with its name and what waits. */
  readonly behind: ReadonlyMap<Laid | null, readonly { readonly line: Laid; readonly name: string; readonly pending: readonly Pending[] }[]>;
}

const BLOCKS: ReadonlySet<string> = new Set(["w:p", "w:tr", "w:tbl", "w:sdt"]);

/** Null where no line waits to go. */
export async function struckLines(file: WordFile, layout: Layout): Promise<Struck | null> {
  const doc = withStanding(file.doc);
  if (doc === null) return null;
  const bytes = savePackage(doc);
  // Not one of the files held open: nobody asks for it by its bytes.
  const standing = await linesOf({ open: new OpenFile(bytes, hashOf(bytes)), id: file.id, doc });

  const namedIn = (l: Layout): Map<Laid["scope"], Named> => new Map(viewOf(l.doc).wdoc.stories.map((s) => [s.scope, s.named] as const));
  const [here, there] = [namedIn(layout), namedIn(standing)];
  /** Which paragraph, row, table or object of its part a line is: the same in both. */
  const keyOf = (l: Laid, named: ReadonlyMap<Laid["scope"], Named>): string | null => {
    const n = named.get(l.scope);
    const name = l.el < 0 ? undefined : n?.name[l.el];
    return n === undefined || name === undefined ? null : `${l.scope} ${l.kind} ${name} ${String(countBelow(placesOf(n, name), l.el))}`;
  };
  const own = new Map(layout.lines.flatMap((l) => [[keyOf(l, here), l] as const]));
  /** What waits to go, by its number in its part, with its element in the file as it is. */
  const going = new Map<string, readonly [Named, number]>();
  const numbered = (scope: Laid["scope"], n: Named, el: number): string => `${scope} ${n.name[el] ?? ""} ${String(countBelow(placesOf(n, n.name[el] ?? ""), el))}`;
  for (const [scope, n] of here) for (const el of goingIn(n)) going.set(numbered(scope, n, el), [n, el]);
  /** What goes and is a line that stands again, or holds it. */
  const roundIt = ({ scope, el }: Laid): readonly [Named, number] | undefined => {
    const n = there.get(scope);
    for (let at = el; n !== undefined && at >= 0; at = n.t.parent[at] ?? -1) {
      const own = BLOCKS.has(n.name[at] ?? "") ? going.get(numbered(scope, n, at)) : undefined;
      if (own !== undefined) return own;
    }
    return undefined;
  };

  // A name is one line's: of lines that read alike one can have now what another had, and has that one's then.
  const byName = new Map(layout.lines.map((l) => [l.line as string, keyOf(l, here)] as const));
  const nameThere = new Map(standing.lines.map((l) => [keyOf(l, there), l.line as string] as const));
  const nameOf = (l: Laid): string => {
    let name: string = l.line;
    for (let k = 0; byName.has(name) && k <= layout.lines.length; k++) name = nameThere.get(byName.get(name) ?? null) ?? `${name}-struck`;
    return name;
  };

  const all = layout.lines.flatMap((l) => l.pending);
  const behind = new Map<Laid | null, { line: Laid; name: string; pending: Pending[] }[]>();
  let last: Laid | null = null;
  for (const line of standing.lines) {
    const key = keyOf(line, there);
    const same = key === null ? undefined : own.get(key);
    if (same !== undefined) {
      last = same;
      continue;
    }
    const [n, el] = roundIt(line) ?? [];
    if (n === undefined || el === undefined) continue;
    const some = behind.get(last) ?? [];
    behind.set(last, some);
    some.push({ line, name: nameOf(line), pending: [...waiting(n, el, all), ...line.pending] });
  }
  return { standing, behind };
}

/** What waits to take an element away: as a line beside it tells it, by the numbers of its tracked changes. */
function waiting(n: Named, el: number, all: readonly Pending[]): Pending[] {
  const marks = ["w:del", "w:moveFrom"].flatMap((name) => placesOf(n, name)).filter((i) => i > el && i < (n.t.pair[el] ?? el)).sort((a, b) => a - b);
  const ids = new Set(marks.map((i) => attr(n, i, "w", "id") ?? ""));
  const told = new Map(all.filter((p) => p.id.split("+").some((id) => ids.has(id))).map((p) => [p.id, p] as const));
  if (told.size > 0) return [...told.values()];
  const [first] = marks;
  return first === undefined ? [] : [{ id: [...ids].join("+"), kind: n.name[first] === "w:del" ? "deletion" : "move", author: attr(n, first, "w", "author") ?? "", date: attr(n, first, "w", "date") ?? "", text: "" }];
}
