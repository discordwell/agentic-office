// A cell's link as it is typed in the cell, `[Tide tables](https://tides.example)`: a cell of Excel holds its words and
// has one link, so the words go in the cell and the link on it, and the folder shows the two apart. The look Excel gives
// a link, blue and underlined, goes with it, and comes off with it.
import { parseA1, type ValueInput } from "@agentic-office/types";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { item, type Item } from "./calls.ts";
import type { SheetEdit, TypedCell, Under } from "./edits.ts";
import { lookOf } from "./looks.ts";
import { typedPlain } from "./text.ts";
import { typedLink } from "./typed-link.ts";

/** The colour Office gives a link. */
const BLUE = "0563C1";

type NoteEdit = Extract<SheetEdit, { kind: "note" }>;
type Insert = Extract<SheetEdit, { kind: "insert" }>;
type Row = Readonly<Record<string, TypedCell>>;

/** What a link's words are in their cell: a number or a date where they read as one. */
const valueOf = (words: string): ValueInput => {
  const t = typedPlain(words);
  return t.kind === "value" ? t.value : words;
};

const linkOn = (e: SheetEdit & { readonly sheet: string }, at: string, to: string, under: Under | undefined): SheetEdit => ({
  kind: "note",
  sheet: e.sheet,
  at,
  text: to,
  expect: null,
  link: true,
  from: { ...e.from, before: "", after: to },
  ...(under === undefined ? {} : { under }),
});

/** An insert whose rows type links, with their words in its cells, and the links that go on them once it is made. */
function insertParted(e: Insert): SheetEdit[] {
  const links: SheetEdit[] = [];
  const typed = (e.typed ?? []).map((row, k): Row =>
    Object.fromEntries(
      Object.entries(row).map(([col, x]) => {
        const l = typeof x.value === "string" ? typedLink(x.value) : null;
        if (l === null) return [col, x];
        links.push(linkOn(e, `${col}${e.after + k + 1}`, l.to, { axis: "rows", after: e.after }));
        return [col, { value: valueOf(l.words), text: l.words }];
      }),
    ),
  );
  if (links.length === 0) return [e];
  const values = typed.map((row) => Object.fromEntries(Object.entries(row).map(([col, x]) => [col, x.value])));
  return [{ ...e, typed, values }, ...links];
}

/** The edits with each cell typed as a link's words and address parted into the two. */
export const linksParted = (edits: readonly SheetEdit[]): SheetEdit[] =>
  edits.flatMap((e): SheetEdit[] => {
    if (e.kind === "insert" && e.typed !== undefined) return insertParted(e);
    const typed = e.kind === "set" && typeof e.value === "string" ? typedLink(e.value) : null;
    return e.kind !== "set" || typed === null ? [e] : [{ ...e, value: valueOf(typed.words) }, linkOn(e, e.at, typed.to, e.under)];
  });

const covers = (range: string, at: string): boolean => {
  const [r, c] = [parseA1(range), parseA1(at)];
  if (!r.ok || !c.ok) return false;
  const [a, b] = [r.range, c.range];
  return a.top <= b.top && b.top <= a.bottom && a.left <= b.left && b.left <= a.right;
};

/**
 * What a link's edit asks of its cell's look, `at` in `model`: a link put on is blue and underlined, but where the cell
 * has a colour or a fill of its own or a look of the save gives it one; one taken off takes that look with it.
 */
export function linkLook(model: WorkbookModel, edits: readonly SheetEdit[], e: NoteEdit, at: string): Item[] {
  if (e.link !== true) return [];
  const p = parseA1(at);
  const cell = p.ok ? model.sheets.find((s) => s.name === e.sheet)?.cells.get(p.range.top, p.range.left) : undefined;
  const words = cell === undefined ? [] : (lookOf(model.styles, cell.xf)?.words ?? []);
  const given = edits.flatMap((x) => (x.kind === "look" && x.sheet === e.sheet && covers(x.target.range, at) ? [x.target] : []));
  const lined = words.includes("underlined") || given.some((t) => t.underline !== undefined);
  const inked = words.some((w) => /^(?:color|fill) /u.test(w)) || given.some((t) => t.color !== undefined || t.fill !== undefined);
  if (e.text !== null)
    return e.expect !== null || lined ? [] : [item(e, "targets", { range: at, underline: true, ...(inked ? {} : { color: BLUE }) })];
  return words.includes("underlined") && given.length === 0
    ? [item(e, "targets", { range: at, underline: false, ...(words.includes(`color ${BLUE}`) ? { color: null } : {}) })]
    : [];
}
