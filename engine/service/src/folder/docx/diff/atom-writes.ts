// What a line's changed ⟦…⟧ tokens write: a form field's words, a check box's state, a picture's alt text and an
// equation's form each have an operation of their own, beside the text edit of the words around them. A
// cross-reference's number is typed-refs.ts's.
import {
  altAsked,
  altOf,
  boxState,
  formKind,
  formText,
  isEquation,
  isForm,
} from "@agentic-office/contracts/marks";
import type { DocOp } from "@agentic-office/types";
import { equationWrite } from "./equations.ts";
import type { Refusal } from "./problems.ts";
import type { TextInput } from "./text.ts";
import type { Unit } from "./units.ts";

const isField = (u: Unit): boolean => u.kind === "atom" && isForm(u.ch);
const isBox = (u: Unit): boolean => u.kind === "atom" && boxState(u.ch) !== null;
const isPicture = (u: Unit): boolean => u.kind === "atom" && altOf(u.ch) !== null;
const isEq = (u: Unit): boolean => u.kind === "atom" && isEquation(u.ch);

/** A changed stretch of a line, and the units of the base and of the agent's line before it. */
interface Changed {
  readonly before: readonly Unit[];
  readonly was: readonly Unit[];
  readonly after: readonly Unit[];
  readonly typed: readonly Unit[];
}

interface AtomWrites {
  readonly ops: readonly DocOp[];
  readonly refused: readonly Refusal[];
  /** Each typed atom that is refused, and the base's, which the agent's text takes back. */
  readonly back: ReadonlyMap<Unit, Unit>;
  /** The stretch's text with its atoms as the file has them. */
  readonly typed: Unit[];
}

/** What one changed token writes: an operation, nothing, a new equation in its place, or why it cannot. */
type Write =
  | { readonly op: DocOp | null }
  | { readonly remade: true }
  | { readonly refused: Refusal };

/** How many atoms of one kind stand before atom `i` of a stretch, in the line. */
const nth = (
  is: (u: Unit) => boolean,
  line: readonly Unit[],
  atoms: readonly Unit[],
  i: number,
): number => line.filter(is).length + atoms.slice(0, i).filter(is).length;

function equationOf(
  input: TextInput,
  x: Changed,
  w: readonly Unit[],
  t: readonly Unit[],
  i: number,
): Write {
  const now = t[i]?.ch ?? "";
  const parts = input.equations[nth(isEq, x.before, w, i)];
  const r = equationWrite(input.anchor, parts, now, nth(isEq, x.after, t, i) + 1);
  if ("op" in r) return { op: r };
  return parts !== null && parts !== undefined && input.copies.has(now)
    ? { remade: true }
    : { refused: r };
}

/** What atom `i` of the stretch, changed from the file's, writes; null where no operation changes such a token. */
function writeOf(
  input: TextInput,
  x: Changed,
  w: readonly Unit[],
  t: readonly Unit[],
  i: number,
): Write | null {
  const [had, now] = [w[i] as Unit, t[i] as Unit];
  const can = (op: DocOp["op"], is: (u: Unit) => boolean): boolean =>
    input.expressible.has(op) && is(had) && is(now);
  const { anchor } = input;
  if (can("set_equation", isEq)) return equationOf(input, x, w, t, i);
  if (can("set_check", isBox)) {
    const box = nth(isBox, x.before, w, i) + 1;
    return { op: { op: "set_check", anchor, box, checked: boxState(now.ch) === true } };
  }
  if (can("set_alt", isPicture)) {
    const text = altAsked(had.ch, now.ch);
    if (text === undefined) return null;
    const picture = nth(isPicture, x.before, w, i) + 1;
    return { op: text === null ? null : { op: "set_alt", anchor, picture, text } };
  }
  if (!can("fill_place", isField) || formKind(had.ch) !== formKind(now.ch)) return null;
  const place = nth(isField, x.before, w, i) + 1;
  return { op: { op: "fill_place", anchor, place, text: formText(now.ch) } };
}

/**
 * A stretch whose only change among its atoms is one these operations write: each such field filled by its place
 * (fill_place), box ticked (set_check), alt text written (set_alt) or equation rewritten (set_equation), and the
 * stretch's text with those atoms as the file has them, which the op then writes. An equation whose new form has a new
 * structure keeps its new token, a new equation in its place (TextInput.copies); one whose form a line cannot write is
 * refused, and the agent's text takes it back as it was. null when it is none of these.
 */
export function atomWrites(input: TextInput, x: Changed): AtomWrites | null {
  const w = x.was.filter((u) => u.kind === "atom");
  const t = x.typed.filter((u) => u.kind === "atom");
  if (w.length !== t.length) return null;
  const changed = w.flatMap((u, i) => (t[i]?.ch === u.ch ? [] : [i]));
  const writes = changed.map((i) => [i, writeOf(input, x, w, t, i)] as const);
  if (writes.length === 0) return null;
  const ops: DocOp[] = [];
  const refused: Refusal[] = [];
  const back = new Map<Unit, Unit>();
  /** Equations whose new form only a new equation writes: the old one is left out, so deleted, and the new made. */
  const remade = new Set<Unit>();
  for (const [i, write] of writes) {
    if (write === null) return null;
    const [had, now] = [w[i] as Unit, t[i] as Unit];
    if ("remade" in write) remade.add(now);
    else if ("refused" in write) {
      refused.push(write.refused);
      back.set(now, had);
    } else if (write.op !== null) ops.push(write.op);
  }
  const typed = x.typed.map((u) =>
    u.kind === "atom" && !remade.has(u) ? (w[t.indexOf(u)] ?? u) : u,
  );
  return { ops, refused, back, typed };
}
