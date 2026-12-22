// What a pending change takes out of the text.
import type { Named } from "../wml/index.ts";

/** Whether token `i` lies in a pending deletion or a deleted paragraph's run. */
export function deleted(n: Named, i: number): boolean {
  for (let a = n.t.parent[i] ?? -1; a >= 0; a = n.t.parent[a] ?? -1)
    if (n.name[a] === "w:del" || n.name[a] === "w:moveFrom") return true;
  return false;
}
