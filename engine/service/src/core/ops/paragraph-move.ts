// A paragraph of the body that goes to another place with its markup as it stands, so the notes, pictures and controls
// among its words go along (table-move.ts writes it, directly alone). What reaches past it keeps it where it is: a
// bookmark, a comment or a field that ends in another paragraph, a section break it holds, a pending change, and the
// tables it parts or ends the body after.
import { remembering } from "@agentic-office/contracts/marks";
import { keptWith } from "../kept.ts";
import { attr, children, type Named } from "../wml/index.ts";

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

/** The paragraphs of the body `n` and the rows of its tables, by their tokens, that can go elsewhere in it as they stand. */
export const goAsTheyStand = (n: Named): ReadonlySet<number> => goingBy(n, [], () => goingIn(n));
const goingBy = keptWith<ReadonlySet<number>>();

function goingIn(n: Named): Set<number> {
  const body = children(n, n.t.root).find((c) => n.name[c] === "w:body");
  const beside = body === undefined ? [] : children(n, body).filter((c) => BLOCKS.has(n.name[c] ?? ""));
  const table = (el: number | undefined): boolean => el !== undefined && n.name[el] === "w:tbl";
  const rows = beside.filter(table).flatMap((t) => children(n, t).filter((r) => n.name[r] === "w:tr" && closed(n, r)));
  return new Set([
    ...rows,
    ...beside.filter((p, k) => {
      const below = beside[k + 1];
      const parts = table(beside[k - 1]) && (below === undefined || table(below));
      return n.name[p] === "w:p" && beside.length > 1 && !parts && closed(n, p);
    }),
  ]);
}
