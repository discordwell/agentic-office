// A paragraph of the body that goes to another place with its markup as it stands, so the notes, pictures and controls
// among its words go along (table-move.ts writes it, directly alone). What reaches past it keeps it where it is: a
// bookmark, a comment or a field that ends in another paragraph, a section break it holds, a pending change, and the
// tables it parts or ends the body after.
import { remembering } from "@agentic-office/contracts/marks";
import { keptWith } from "../kept.ts";
import { attr, children, placesOf, type Named } from "../wml/index.ts";
import { TOKEN } from "../xml/index.ts";

/** Elements that open or close something by an id, by their name less its Start or End. */
const EDGE = /^w:(\w+)Range(Start|End)$|^w:(bookmark|perm)(Start|End)$/u;
const edgeOf = remembering((name) => EDGE.exec(name));
const CHANGED = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo"]);
const BLOCKS = new Set(["w:p", "w:tbl", "w:sdt"]);

/** Whether all that starts in element `p`, a paragraph or a row, ends in it, and none of it, but for `pending`, in a pending change. */
export function closed(n: Named, p: number, pending = false): boolean {
  const open = new Set<string>();
  let fields = 0;
  for (let i = p + 1; i < (n.t.pair[p] ?? p); i++) {
    const name = n.name[i] ?? "";
    if ((!pending && CHANGED.has(name)) || name === "w:sectPr") return false;
    if (name === "w:fldChar") {
      const type = attr(n, i, "w", "fldCharType");
      fields += type === "begin" ? 1 : type === "end" ? -1 : 0;
      if (fields < 0) return false;
    }
    const m = edgeOf(name);
    if (m === null) continue;
    const key = `${m[1] ?? m[3]} ${attr(n, i, "w", "id")}`;
    if ((m[2] ?? m[4]) === "Start") open.add(key);
    else if (!open.delete(key)) return false;
  }
  return open.size === 0 && fields === 0;
}

/** Whether element `el` is a paragraph of the body `n` itself, or a row of a table there, in which all ends that starts there. */
export function endsInItself(n: Named, el: number): boolean {
  const up = n.t.parent[el] ?? -1;
  const stands = n.name[el] === "w:tr" ? n.name[up] === "w:tbl" && n.name[n.t.parent[up] ?? -1] === "w:body" : n.name[el] === "w:p" && n.name[up] === "w:body";
  return stands && closed(n, el);
}

/** The body's next block after `el`, or -1. */
function blockAfter(n: Named, el: number): number {
  const end = n.t.pair[n.t.parent[el] ?? -1] ?? -1;
  for (let i = (n.t.pair[el] ?? el) + 1; i < end; i++) {
    if (n.t.kind[i] !== TOKEN.start && n.t.kind[i] !== TOKEN.empty) continue;
    if (BLOCKS.has(n.name[i] ?? "")) return i;
    i = n.t.pair[i] ?? i;
  }
  return -1;
}

/** The body's paragraphs that part two tables or end it after one, and its only block, by their tokens. */
export const heldByTables = (n: Named): ReadonlySet<number> => heldBy(n, [], () => heldIn(n));
const heldBy = keptWith<ReadonlySet<number>>();

function heldIn(n: Named): Set<number> {
  const body = children(n, n.t.root).find((c) => n.name[c] === "w:body");
  const first = body === undefined ? undefined : children(n, body).find((c) => BLOCKS.has(n.name[c] ?? ""));
  const out = new Set<number>(first === undefined || blockAfter(n, first) >= 0 ? [] : [first]);
  for (const t of placesOf(n, "w:tbl")) {
    const p = n.t.parent[t] === body ? blockAfter(n, t) : -1;
    const below = p < 0 ? -1 : blockAfter(n, p);
    if (p >= 0 && (below < 0 || n.name[below] === "w:tbl")) out.add(p);
  }
  return out;
}

/** Whether paragraph `p` of the body `n` can go elsewhere in it as it stands. */
export const goesAsItStands = (n: Named, p: number): boolean => endsInItself(n, p) && !heldByTables(n).has(p);
