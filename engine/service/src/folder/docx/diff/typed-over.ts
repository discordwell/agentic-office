// Words typed where a line showed a form field, its token gone: they go into the field, as they do when a person types
// over its prompt in Word, and a tick typed over a check box ticks it. So a line is read with the field's token round
// them, before the diff. The field's own words typed there are how it is taken out and its words left; words typed
// where its token stood when that token stands elsewhere now are words of the line.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderLine } from "@agentic-office/contracts/folder";
import { BOX_OFF, BOX_ON, boxLabel, boxState, formText, isForm, withFormText } from "@agentic-office/contracts/marks";
import type { DocOp } from "@agentic-office/types";
import { align, isWhite, textOf, tokensOfUnits, unitsOf, type Unit } from "./units.ts";

const TICKED = new Set([BOX_ON, "☑", "✓", "✔", "x", "X", "[x]", "[X]"]);
const CLEAR = new Set([BOX_OFF, "[ ]", "[]"]);

type Line = readonly InlineToken[];

/** The field's token with these words in it, or null where they do not go into it. */
function into(token: string, words: string, can: ReadonlySet<DocOp["op"]>): string | null {
  if (isForm(token))
    return can.has("fill_place") && formText(token) !== words ? withFormText(token, words) : null;
  if (boxState(token) === null || !can.has("set_check")) return null;
  return TICKED.has(words) || CLEAR.has(words) ? `⟦${boxLabel(TICKED.has(words))}⟧` : null;
}

/** The typed units with the token of the one field that stood there round their words; null where none stood alone. */
function filled(
  was: readonly Unit[],
  typed: readonly Unit[],
  fieldOf: (token: string, words: string) => string | null,
): Unit[] | null {
  const [had, ...more] = was.filter((u) => !isWhite(u));
  const from = typed.findIndex((u) => !isWhite(u));
  const to = typed.findLastIndex((u) => !isWhite(u)) + 1;
  const words = typed.slice(Math.max(from, 0), to);
  const plain = words.every((u) => u.kind === "text" && u.marks.length === 0 && u.look === undefined);
  if (had?.kind !== "atom" || more.length > 0 || words.length === 0 || !plain) return null;
  const ch = fieldOf(had.ch, textOf(words));
  return ch === null ? null : [...typed.slice(0, from), { ...had, ch }, ...typed.slice(to)];
}

const fieldsOf = (l: Line): string[] =>
  l.flatMap((t) => (t.t === "atom" && (isForm(t.token) || boxState(t.token) !== null) ? [t.token] : []));

function paragraph(base: Line, now: Line, fieldOf: (token: string, words: string) => string | null): Line {
  if (fieldsOf(base).length <= fieldsOf(now).length) return now;
  const a = align(unitsOf(base), unitsOf(now));
  const [b, n] = [a.base, a.now];
  const out: Unit[] = [];
  let at = 0;
  for (const s of a.stretches) {
    const [from, to] = [n.from[s.n0] ?? n.units.length, n.from[s.n1] ?? n.units.length];
    const was = b.units.slice(b.from[s.b0] ?? b.units.length, b.from[s.b1] ?? b.units.length);
    const typed = n.units.slice(from, to);
    out.push(...n.units.slice(at, from), ...(filled(was, typed, fieldOf) ?? typed));
    at = to;
  }
  return at === 0 ? now : tokensOfUnits([...out, ...n.units.slice(at)]);
}

const parasOf = (l: FolderLine): readonly Line[] =>
  l.kind === "block" ? [l.text] : l.kind === "row" ? l.cells.flat() : [];

const count = (lines: readonly FolderLine[]): Map<string, number> => {
  const n = new Map<string, number>();
  for (const t of lines.flatMap(parasOf).flatMap(fieldsOf)) n.set(t, (n.get(t) ?? 0) + 1);
  return n;
};

/** A file's lines with the words typed over a form field of the base's line of the same anchor in that field. */
export function typedOver(
  lines: readonly FolderLine[],
  base: readonly FolderLine[],
  can: ReadonlySet<DocOp["op"]>,
): readonly FolderLine[] {
  const had = count(base);
  if (had.size === 0) return lines;
  const has = count(lines);
  const fieldOf = (token: string, words: string): string | null =>
    (has.get(token) ?? 0) < (had.get(token) ?? 0) ? into(token, words, can) : null;
  const was = new Map(base.flatMap((l) => ("anchor" in l ? [[l.anchor, l] as const] : [])));
  return lines.map((l) => {
    const b = "anchor" in l && l.anchor !== "new" ? was.get(l.anchor) : undefined;
    if (l.kind === "block" && b?.kind === "block") return { ...l, text: paragraph(b.text, l.text, fieldOf) };
    if (l.kind !== "row" || b?.kind !== "row") return l;
    const cells = l.cells.map((c, i) => c.map((p, k) => paragraph(b.cells[i]?.[k] ?? [], p, fieldOf)));
    return { ...l, cells };
  });
}
