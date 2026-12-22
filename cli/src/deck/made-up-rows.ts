// The anchors of the agent's own making on a row of a table that stands, where no cell of the row has one of the deck's.
// A row whose anchors are a sign or two off those of cells that are on no line now is that row, mistyped: it is read
// under its own. Any other is a new row, typed as the rows beside it stand, and is read without them.
import type { Noted } from "./change.ts";
import { isNear, listed } from "./near-anchors.ts";

const PIECE = /^\{([a-z0-9]+)\} /u;
const ROW = /^ *\| /u;
/** An anchor at the start of a cell. */
const CELL = /(?<=^ *\| |[^\\]\| )\{([a-z0-9]+)\} ?/gu;

const anchorsIn = (row: string): string[] => [...row.matchAll(CELL)].map((m) => m[1] ?? "");

/** The rows of `lines` under a piece of `pieces` that hold anchors, none of them in `anchors`, each read as it is meant. */
export function rowsMeant(
  file: string,
  lines: readonly string[],
  was: string,
  { pieces, anchors }: { readonly pieces: ReadonlySet<string>; readonly anchors: ReadonlySet<string> },
): { readonly lines: readonly string[]; readonly noted: readonly Noted[] } {
  const text = lines.join("\n");
  const gone = was.split("\n").filter((l) => ROW.test(l)).flatMap(anchorsIn).filter((a) => !text.includes(`{${a}}`));
  const noted: Noted[] = [];
  let stands = false;
  const read = lines.map((l, i) => {
    const piece = PIECE.exec(l)?.[1];
    if (piece !== undefined || /^\S/u.test(l)) stands = piece !== undefined && pieces.has(piece);
    const own = ROW.test(l) && stands ? anchorsIn(l) : [];
    if (own.length === 0 || own.some((a) => anchors.has(a))) return l;
    const at = { file, line: i + 1 };
    const meant = own.map((a) => gone.filter((g) => isNear(g, a)));
    if (meant.every((m) => m.length === 0)) {
      const are = own.length === 1 ? "is no anchor" : "are no anchors";
      noted.push({ at, note: `${listed(own.map((a) => `{${a}}`))} ${are} of this deck: read as a new row, whose cells get anchors of their own` });
      return l.replace(CELL, "");
    }
    if (!meant.every((m) => m.length === 1)) return l;
    const names = meant.map(([m = ""]) => m);
    noted.push({ at, note: `${listed(own.map((a) => `{${a}}`))} ${own.length === 1 ? "is no anchor" : "are no anchors"} of this deck: read as ${listed(names.map((a) => `{${a}}`))}, on no other line` });
    let k = 0;
    return l.replace(CELL, () => `{${names[k++] ?? ""}} `);
  });
  return { lines: read, noted };
}
