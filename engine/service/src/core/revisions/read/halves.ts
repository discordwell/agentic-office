// One revision split in two, as Word writes it: sibling w:ins or w:del elements of one author and date, with
// only comment markers between them, or, for an insertion, only insertions dated after it, since words can be typed
// inside an insertion only once it exists. Each half has its own w:id, as ECMA-376 Part 1 17.13.5.18 asks, and the
// first names the change. Halves with nothing between them, or with a deletion or older words between, stay apart.
import { attr, children, type Named } from "../../wml/names.ts";

const HALVES = new Set(["w:ins", "w:del"]);
const INSERTIONS = new Set(["w:ins", "w:moveTo"]);
const MARKERS = new Set(["w:commentRangeStart", "w:commentRangeEnd"]);

const stampOf = (n: Named, el: number): string =>
  `${attr(n, el, "w", "author") ?? ""}\u0000${attr(n, el, "w", "date") ?? ""}`;

/** A run that holds a comment's reference and nothing else but its properties. */
export function referenceRun(n: Named, el: number): boolean {
  if (n.name[el] !== "w:r") return false;
  const kids = children(n, el).map((c) => n.name[c]);
  return (
    kids.includes("w:commentReference") &&
    kids.every((k) => k === "w:rPr" || k === "w:commentReference")
  );
}

/** True when element `s` may sit between two halves of insertion or deletion `at`. */
function between(n: Named, s: number, at: number): boolean {
  if (MARKERS.has(n.name[s] ?? "") || referenceRun(n, s)) return true;
  if (n.name[at] !== "w:ins" || !INSERTIONS.has(n.name[s] ?? "")) return false;
  const inner = Date.parse(attr(n, s, "w", "date") ?? "");
  const outer = Date.parse(attr(n, at, "w", "date") ?? "");
  return Number.isFinite(inner) && Number.isFinite(outer) && inner > outer;
}

/** The element whose w:id names the change revision element `at` is part of: the first half it continues, or itself. */
export function changeHead(n: Named, at: number): number {
  const name = n.name[at] ?? "";
  const parent = n.t.parent[at] ?? -1;
  if (!HALVES.has(name) || parent < 0) return at;
  const stamp = stampOf(n, at);
  const siblings = children(n, parent);
  let head = at;
  let gap = false;
  for (let k = siblings.indexOf(at) - 1; k >= 0; k--) {
    const s = siblings[k] ?? -1;
    if (n.name[s] === name && stampOf(n, s) === stamp) {
      if (!gap) break;
      head = s;
      gap = false;
    } else if (between(n, s, at)) gap = true;
    else break;
  }
  return head;
}
