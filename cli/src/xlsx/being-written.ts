// The lines a write is made of, as an error that stops the save names them (save-stopped.ts).
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { Lines } from "../save-stopped.ts";

const MOST = 6;

/** "3, 5 and 6", past six "3, 5, 6, 7, 8, 9 and 4 more". */
function listed(xs: readonly string[]): string {
  const [named, more] = [xs.slice(0, MOST), xs.length - MOST];
  const last = more > 0 ? `${more} more` : named.pop();
  return named.length === 0 ? (last ?? "") : `${named.join(", ")} and ${last}`;
}

/** The lines of the folder's files the edits come from: "format.md line 12 and sheets/Costs.md lines 4 and 9". */
export function linesOf(edits: readonly SheetEdit[]): Lines {
  const files = new Map<string, { readonly lines: Set<number>; gone: number }>();
  for (const { from } of edits) {
    const f = files.get(from.file) ?? { lines: new Set<number>(), gone: 0 };
    files.set(from.file, f);
    if (from.gone === true) f.gone += 1;
    else for (const n of from.lines) f.lines.add(n);
  }
  const named = [...files].flatMap(([file, { lines, gone }]) => [
    ...(lines.size === 0
      ? []
      : [`${file} ${lines.size === 1 ? "line" : "lines"} ${listed([...lines].toSorted((a, b) => a - b).map(String))}`]),
    ...(gone === 0 ? [] : [`${gone === 1 ? "the line" : `the ${gone} lines`} taken out of ${file}`]),
  ]);
  return { named: listed(named), count: [...files.values()].reduce((n, f) => n + f.lines.size + f.gone, 0) };
}
