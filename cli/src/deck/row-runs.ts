// The pieces a group's new lines add to its rows (diff-row.ts), as changes. A row is the members of one size on one line;
// where pieces share a box, a number over its dot, each kind is a row of its own. Rows that stand side by side at one
// step, a dot, a number and words for each piece, take their new pieces in one change (deck.place `row`), so that a
// step typed as three lines is one step.
import { chartNumber, type PieceNode, type SlideSize } from "@agentic-office/service/ao/deck";
import { change, q, sameInch, type Change, type Problem } from "./change.ts";
import { pieceName, type Card } from "./group-cards.ts";
import { pieceKey } from "./new-piece.ts";

export interface RowCtx {
  readonly file: string;
  readonly slide: string;
  /** Each piece's name in the file, by anchor. */
  readonly names: ReadonlyMap<string, string>;
  /** deck.md's usual colours of a text piece, `words X on Y`, which a line that names none has. */
  readonly usual: string | null;
  readonly size: SlideSize | null;
}

/** The members of `m`'s size, itself among them; where pieces share a box, a number over its dot, those of its kind. */
export function alikeTo(members: readonly PieceNode[], m: PieceNode): PieceNode[] {
  const b = m.box;
  if (b === null) return [];
  const alike = members.filter(
    (x) => x.anchor !== null && x.box !== null && sameInch(x.box.w, b.w) && sameInch(x.box.h, b.h),
  );
  const places = new Set(alike.map((x) => `${x.box?.x ?? 0} ${x.box?.y ?? 0}`));
  return places.size === alike.length ? alike : alike.filter((x) => pieceName(x.label) === pieceName(m.label));
}

/** The base's members of `m`'s size on its line, in order along it; empty when it has no neighbour so. */
export function rowOf(members: readonly PieceNode[], m: PieceNode): PieceNode[] {
  const b = m.box;
  if (b === null) return [];
  const sized = alikeTo(members, m);
  const across = sized.filter((x) => sameInch(x.box?.y ?? 0, b.y));
  const down = sized.filter((x) => sameInch(x.box?.x ?? 0, b.x));
  const row = across.length >= down.length ? across : down;
  const key = across.length >= down.length ? "x" : "y";
  return row.length < 2 ? [] : [...row].sort((p, r) => (p.box?.[key] ?? 0) - (r.box?.[key] ?? 0));
}

/** A card's words as an op takes them: a paragraph, or a list of them. */
export const sent = (texts: readonly string[]): string | readonly string[] =>
  texts.length > 1 ? texts : (texts[0] ?? "");

/** New lines of one row of members, each with the member it stands after. */
export interface Run {
  readonly row: readonly PieceNode[];
  /** Each new line, the member it stands after, or above where it is typed ahead of the row's first, and what it gives of its look, set once its piece is made. */
  readonly cards: { readonly x: Card; readonly after: string; readonly ahead: boolean; readonly look: readonly Change[] }[];
}

/** How far apart two places the folder prints may be and still be one, in inches. */
const NEAR = 0.02;

/** A row's line, its step and the length of a piece along it. */
function along(row: readonly PieceNode[]): { readonly key: "x" | "y"; readonly step: number; readonly long: number } {
  const [a, b] = [row[0]?.box, row.at(-1)?.box];
  if (a == null || b == null) return { key: "x", step: 0, long: 0 };
  const key = sameInch(a.y, b.y) ? "x" : "y";
  return { key, step: (b[key] - a[key]) / (row.length - 1), long: key === "x" ? a.w : a.h };
}

/** The runs whose rows stand side by side at one step, a dot, a number and words for each piece, the longest first. */
export function sideBySide(runs: readonly Run[]): Run[][] {
  const out: Run[][] = [];
  for (const r of [...runs].sort((p, q) => along(q.row).long - along(p.row).long)) {
    const mine = along(r.row);
    const with_ = out.find(([main]) => {
      const its = along(main?.row ?? []);
      const one = its.key === mine.key && Math.abs(its.step - mine.step) <= NEAR;
      return one && main?.row.length === r.row.length && main.cards.length === r.cards.length;
    });
    if (with_ === undefined) out.push([r]);
    else with_.push(r);
  }
  return out;
}

const saidIn = (r: Run): string =>
  r.cards
    .map(({ x }) => x.texts.join(" / "))
    .filter((t) => t !== "")
    .map(q)
    .join(", ");

const wordsOf = (m: PieceNode): string => [m.text ?? "", ...m.paras.map((x) => x.text)].join("").replaceAll("*", "").trim();

/** Whether a row's words are numbers at equal steps: a drawn axis, whose numbers stand where their values are. */
function isScale(row: readonly PieceNode[]): boolean {
  const values = row.flatMap((m) => chartNumber(wordsOf(m))?.n ?? []);
  if (values.length < row.length) return false;
  const by = values.slice(1).map((v, k) => v - (values[k] ?? 0));
  return by.every((d) => Math.abs(d - (by[0] ?? 0)) < 1e-9);
}

/** A member drawn across some of the row's steps and not all of them, as a column stands beside an axis's numbers; not
 * one of a row at the same step, as the lines between a timeline's dots are: that row takes a piece too. */
function acrossSome(members: readonly PieceNode[], row: readonly PieceNode[]): PieceNode | undefined {
  const { key, step, long } = along(row);
  const inStep = (m: PieceNode): boolean => {
    const its = along(rowOf(members, m));
    return its.key === key && its.step > 0 && Math.abs(its.step - step) <= NEAR;
  };
  const starts = row.map((m) => m.box?.[key] ?? 0);
  const end = (starts.at(-1) ?? 0) + long;
  return members.find((m) => {
    if (m.box === null || row.includes(m) || inStep(m)) return false;
    const [from, to] = [m.box[key], m.box[key] + (key === "x" ? m.box.w : m.box.h)];
    if (from < (starts[0] ?? 0) - NEAR || to > end + NEAR) return false;
    const over = starts.slice(1).filter((s) => from < s - NEAR && to > s + NEAR).length;
    return over > 0 && over < starts.length - 1;
  });
}

/** What keeps a new piece from standing between two of the row, as what is drawn there would be pulled apart; or null. */
function apart(members: readonly PieceNode[], row: readonly PieceNode[]): string | null {
  if (isScale(row)) return "the row's words are numbers at equal steps, a scale, which one more between them would break";
  const x = acrossSome(members, row);
  return x === undefined ? null : `{${x.anchor ?? ""}} ${pieceName(x.label)} is drawn across some of its steps and would be pulled apart`;
}

/** The row of `members` at the run's step whose pieces are longer than the run's: the words under its dots. */
function longer(members: readonly PieceNode[], r: Run): readonly PieceNode[] | undefined {
  const mine = along(r.row);
  return members
    .map((m) => rowOf(members, m))
    .find((row) => {
      const its = along(row);
      const one = row.length === r.row.length && its.key === mine.key && Math.abs(its.step - mine.step) <= NEAR;
      return one && its.long > mine.long;
    });
}

/**
 * The change that adds the first run's new pieces, the longest row's, and beside each those the other runs' lines give;
 * then the look its one new line gives. A look given among several is named: a save sets it once the pieces stand.
 */
export function rowChange(
  c: RowCtx,
  group: PieceNode,
  [main, ...beside]: readonly Run[],
  problems: Problem[],
): Change[] {
  if (main === undefined) return [];
  const a = group.anchor ?? "";
  const row = main.row.map((m) => m.anchor ?? "");
  const all = [main, ...beside].flatMap((r) => r.cards);
  const n = main.cards.length;
  const last = row.at(-1);
  const inside = main.cards.find((x) => x.after !== last);
  const why = inside === undefined ? null : apart(group.members, main.row);
  if (inside !== undefined && why !== null) {
    problems.push({
      at: { file: c.file, line: inside.x.line, lines: all.flatMap(({ x }) => x.lines) },
      why: `a new line with no box of its own adds a piece between two of a row of members where the row alone moves on for it; here ${why}, and {${inside.after}} ends no such row: give the line its box`,
    });
    return [];
  }
  const under = longer(group.members, main);
  if (under !== undefined) {
    const ends = [under[0], under.at(-1)].map((m) => `{${m?.anchor ?? ""}}`).join(" to ");
    problems.push({
      at: { file: c.file, line: main.cards[0]?.x.line ?? null, lines: all.flatMap(({ x }) => x.lines) },
      why: `each piece of this row has a ${pieceName(under[0]?.label ?? "")} at its side, ${ends}, and the new one is given none: write that one too, on a new line under the line of the one it stands after`,
    });
    return [];
  }
  const only = n === 1 ? main.cards[0] : undefined;
  for (const { x, look } of all)
    if (look.length > 0 && x !== only?.x)
      problems.push({
        at: { file: c.file, line: x.line, lines: x.lines },
        why: `a save sets the look of a row's new piece where one alone is added: write this line without ${x.head.facts.map(q).join(", ")}, save, then write that on the piece's own line`,
      });
  const given = (r: Run) => ({ after: r.cards.map((x) => x.after), add: r.cards.map(({ x }) => sent(x.texts)) });
  const words = saidIn(main);
  const more = beside.map(saidIn).filter((t) => t !== "");
  const add = change(
    { file: c.file, line: main.cards[0]?.x.line ?? null, lines: all.flatMap(({ x }) => x.lines).sort((p, r) => p - r) },
    `{${a}}'s row of ${row.length} pieces takes ${n === 1 ? "a piece" : `${n} pieces`}${words === "" ? "" : `: ${words}`}${more.length === 0 ? "" : `, with ${more.join(", ")} beside`}; the row keeps its span`,
    "deck.place",
    {
      targets: row.map((m) => ({ anchor: m, expect: c.names.get(m) ?? "" })),
      member: true,
      row: {
        add: given(main).add,
        ...(main.cards.every((x) => x.after === last) ? {} : { after: given(main).after }),
        ...(beside.length === 0 ? {} : { beside: beside.map(given) }),
        fit: true,
      },
    },
    [a, ...row],
    c.slide,
  );
  const ahead = [main, ...beside].flatMap((r) => {
    const typed = r.cards.filter((x) => x.ahead);
    return typed[0] === undefined ? [] : [{ first: typed[0].after, n: typed.length }];
  });
  const laid = { ...add, ...(ahead.length === 0 ? {} : { ahead }), lays: [main, ...beside].flatMap((r) => r.row.map((m) => m.anchor ?? "")) };
  // A line of words alone names no piece whose line they are.
  return only === undefined || only.x.kind === null ? [laid] : [{ ...laid, makes: pieceKey(c.file, only.x.line) }, ...only.look];
}
