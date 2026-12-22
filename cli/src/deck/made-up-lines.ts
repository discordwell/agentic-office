// The anchors of the agent's own making before the words of a paragraph, in a box or the notes of a slide that stands.
// One a sign or two off that of a paragraph that is on no line now is that paragraph, mistyped: it is read under its
// own. Any other is a new paragraph, typed as the lines beside it stand, and is read without it.
import type { Noted } from "./change.ts";
import { isNear, listed } from "./near-anchors.ts";

const PIECE = /^\{[a-z0-9]+\} |^notes\b/u;
const PARA = /^( +)\{([a-z0-9]+)\}(?= |$)/u;
const ROW = /^ *\| /u;

interface Read {
  readonly lines: readonly string[];
  readonly noted: readonly Noted[];
}

/** The lines of `lines` under a piece or the notes that hold such an anchor, one not in `anchors`, read as they are meant. */
export function linesMeant(file: string, lines: readonly string[], was: string, anchors: ReadonlySet<string>): Read {
  const text = lines.join("\n");
  const gone = was.split("\n").flatMap((l) => (ROW.test(l) ? [] : [PARA.exec(l)?.[2] ?? ""])).filter((a) => a !== "" && !text.includes(`{${a}}`));
  const noted: Noted[] = [];
  const fresh: { readonly line: number; readonly anchor: string }[] = [];
  let under = false;
  const read = lines.map((l, i) => {
    if (/^\S/u.test(l)) under = PIECE.test(l);
    const [, gap = "", a = ""] = PARA.exec(l) ?? [];
    if (!under || a === "" || anchors.has(a)) return l;
    const near = gone.filter((g) => isNear(g, a));
    if (near.length === 1) {
      noted.push({ at: { file, line: i + 1 }, note: `{${a}} is no anchor of this deck: read as {${near[0] ?? ""}}, which is on no other line` });
      return l.replace(PARA, `$1{${near[0] ?? ""}}`);
    }
    fresh.push({ line: i + 1, anchor: a });
    return `${gap}${l.replace(PARA, "").trimStart()}`;
  });
  const [first] = fresh;
  if (first === undefined) return { lines: read, noted };
  const names = listed(fresh.map((x) => `{${x.anchor}}`));
  const said =
    fresh.length === 1
      ? `${names} is no anchor of this deck and is left out: a new line gets one of its own`
      : `${names} are no anchors of this deck and are left out: new lines get their own`;
  return { lines: read, noted: [...noted, { at: { file, line: first.line }, note: said }] };
}
