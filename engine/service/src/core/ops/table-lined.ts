// A new table's look as its ⟦table⟧ line writes it (NewBlock.lined), over the look the document would give it: the
// line's widths in points, held as they are; its whole width, which its columns share where the line gives them none;
// its cells' face; its columns fixed; no lines, every side nil as set_table writes it (table-format.ts), whatever its
// style draws; its gutter, its cells' left and right margins (table-gutter.ts); and its first row a header row, or a
// row like the others, with no repeat, shade or first-row look. A table of no lines lays out words, two names over
// room to sign, so its first row is like the others where the line does not say, but one that names a style, or is
// made like a table that draws none itself. The receipt's note says the words it took.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import { SCRIPTS } from "@agentic-office/contracts/marks";
import type { NewBlock, TableLined } from "@agentic-office/types";
import { withFormat, type RunFormat } from "../revisions/write/format.ts";
import type { RunItem } from "../revisions/write/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import {
  bordersText,
  effectiveProps,
  SIDES,
  type Borders,
  type Condition,
  type StyleSheet,
} from "../styles/index.ts";
import { shares, type FitLook } from "./table-fit.ts";
import { EDGES, tableStyleOf, TBLPR_ORDER, widthXml } from "./table-format.ts";
import { withGutter } from "./table-gutter.ts";
import { noFirstRow, type NewLook } from "./table-look-parts.ts";
import type { TableContext } from "./table-page.ts";
import type { Target } from "./targets.ts";

/** Each top-level element of tblPr markup, with its local name. */
const KIDS = /<((?:\w+:)?)(\w+)\b[^>]*?(?:\/>|>[\s\S]*?<\/\1\2>)/gu;
const rank = (local: string): number => {
  const at = TBLPR_ORDER.indexOf(`w:${local}`);
  return at < 0 ? TBLPR_ORDER.length : at;
};

/** tblPr markup with each element `put` names set, in schema order (ECMA-376 Part 1 17.4.60). */
function withProps(tblPr: string, put: ReadonlyMap<string, string>): string {
  const kids = [...tblPr.matchAll(KIDS)].map((m) => ({ local: m[2] ?? "", xml: m[0] }));
  const kept = kids.filter((k) => !put.has(k.local));
  const all = [...kept, ...[...put].map(([local, xml]) => ({ local, xml }))];
  return all
    .map((x, k) => ({ x, k }))
    .sort((a, b) => rank(a.x.local) - rank(b.x.local) || a.k - b.k)
    .map((e) => e.x.xml)
    .join("");
}

const NIL: Borders = Object.fromEntries(
  SIDES.map((side) => [side, { val: "nil", sz: null, color: null }]),
);
/** Light lines, as a new table with nothing of the document's to follow has (table-look.ts). */
const LIGHT: Borders = Object.fromEntries(
  SIDES.map((side) => [side, { val: "single", sz: 4, color: "BFBFBF" }]),
);

/** Whether the look before its line's words draws no lines, as that of a table it is made like. */
const bare = (note: ReceiptNote): boolean =>
  note.note === "table_look" && note.borders === bordersText(NIL);

/** Whether the look draws no line at all, its table's own or its style's. */
const drawsNone = (note: ReceiptNote): boolean =>
  bare(note) || (note.note === "table_look" && note.borders === bordersText({}));

/** Whether table style `style` gives its first row's words a colour of their own. */
function inksHead(sheet: StyleSheet, cell: FitLook["cell"], style: string | null): boolean {
  const para = cell.style ?? sheet.defaultParagraph;
  const ink = (conditions: readonly Condition[]): string | undefined =>
    effectiveProps(sheet, para, null, {}, { style, conditions }).color;
  return ink(["firstRow"]) !== ink([]);
}

/**
 * A new table's cells in the face its line asks for, their words measured in it. A header row that has a colour of its
 * own, the model's or table style `style`'s, keeps it: the cells' may not show on its fill.
 */
export function faced(
  w: ReturnType<typeof wAt>,
  sheet: StyleSheet,
  fit: FitLook,
  face: TableLined["face"],
  style: string | null,
): FitLook {
  if (face === undefined) return fit;
  const { color: _cells, ...uninked } = face;
  const run = (items: readonly RunItem[], f: RunFormat): RunItem[] =>
    [...withFormat(w, items, f).matchAll(KIDS)].map((m) => ({ name: `w:${m[2]}`, xml: m[0] }));
  const inks = inksHead(sheet, fit.cell, style);
  const from = fit.head ?? (inks ? { cell: fit.cell, props: "" } : null);
  const inked = inks || from?.cell.run.some((x) => x.name === "w:color") === true;
  const own = inked ? uninked : face;
  return {
    ...fit,
    cell: { ...fit.cell, run: run(fit.cell.run, face) },
    head: from === null ? null : { ...from, cell: { ...from.cell, run: run(from.cell.run, own) } },
    points: face.size ?? fit.points,
    faces: Object.fromEntries(
      SCRIPTS.flatMap((s) => {
        const to = face.fonts?.[s] ?? face.font ?? fit.faces[s];
        return to === undefined ? [] : [[s, to]];
      }),
    ),
  };
}

/** The look of a new table at `t` with what its line asked, and its note saying so. */
export function lined(
  c: TableContext,
  t: Target,
  look: NewLook,
  { lined: asked, tableStyle, replaces }: Pick<NewBlock, "lined" | "tableStyle" | "replaces">,
): NewLook {
  const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
  if (asked === undefined || n === undefined) return look;
  const w = wAt(n.t, t.block.source.k === "p" ? t.block.source.para.at : n.t.root);
  const put = new Map<string, string>();
  if (asked.fixed === true) put.set("tblLayout", `<${w.el("tblLayout")} ${w.el("type")}="fixed"/>`);
  if (asked.width !== undefined) put.set("tblW", widthXml(w, asked.width));
  const ruled = asked.lines === true && drawsNone(look.note);
  if (asked.lines === false || ruled) {
    const edge = EDGES[ruled ? "light" : "none"].replace(/w:/gu, w.el(""));
    const sides = SIDES.map((s) => `<${w.el(s)} ${edge}/>`).join("");
    put.set("tblBorders", `<${w.el("tblBorders")}>${sides}</${w.el("tblBorders")}>`);
  }
  if (asked.gutter !== undefined) {
    const mar = /<((?:\w+:)?)tblCellMar>[\s\S]*?<\/\1tblCellMar>/u.exec(look.look.tblPr)?.[0] ?? "";
    put.set("tblCellMar", withGutter(w, mar, asked.gutter));
  }
  const unknown = tableStyle !== undefined && !tableStyleOf(c, tableStyle).ok ? tableStyle : null;
  const own = (tableStyle !== undefined && unknown === null) || replaces !== undefined || bare(look.note);
  const plain = asked.lines === false && asked.header === undefined && !own;
  const header = asked.header ?? (look.look.header && !plain);
  const props = put.size === 0 ? look.look.tblPr : withProps(look.look.tblPr, put);
  return {
    ...look,
    look: {
      ...look.look,
      tblPr: header ? props : noFirstRow(props),
      header,
      widths: columns(c, look.look.widths, asked),
      ...(header ? {} : { head: null }),
      // No lines takes off those the model's cells draw round themselves too.
      ...(asked.lines === false && look.look.cells !== undefined
        ? { cells: look.look.cells.map((r) => r.map((x) => ({ ...x, borders: "" }))) }
        : {}),
    },
    note: noteOf(look.note, asked, { header, undressed: plain && look.look.header, ruled, unknown }),
  };
}

/**
 * The columns' widths in twentieths of a point: the line's own, else `fit`'s. They share the whole width the line gives
 * where it gives them none, or some that add up to more points than it, which Word would draw squeezed.
 */
function columns(c: TableContext, fit: readonly number[], asked: TableLined): readonly number[] {
  const own = asked.widths?.map((p) => Math.round(p * 20));
  const { width } = asked;
  if (width === undefined) return own ?? fit;
  const inPoints = "points" in width;
  const whole = Math.round(inPoints ? width.points * 20 : (c.text.width * width.percent) / 100);
  const fits = !inPoints || (own ?? fit).reduce((a, b) => a + b, 0) <= whole;
  return own !== undefined && fits ? own : shares(own ?? fit, whole);
}

/**
 * `undressed`: its first row is no header row for its line's `no lines` alone; `ruled`: its line's `lines` drew them;
 * `unknown`: a name on its line that is no table style's.
 */
function noteOf(
  note: ReceiptNote,
  asked: TableLined,
  { header, undressed, ruled, unknown }: {
    readonly header: boolean;
    readonly undressed: boolean;
    readonly ruled: boolean;
    readonly unknown: string | null;
  },
): ReceiptNote {
  if (note.note !== "table_look") return note;
  const { shade, ...rest } = note;
  const taken = asked.words.filter((w) => w !== unknown);
  const left = [
    ...(unknown === null ? [] : [`"${unknown}" (no table style of this document or of Word's own)`]),
    ...(asked.left ?? []),
  ];
  return {
    ...rest,
    ...(header && shade !== undefined ? { shade } : {}),
    ...(asked.lines === false ? { borders: bordersText(NIL) } : ruled ? { borders: bordersText(LIGHT) } : {}),
    header,
    ...(undressed ? { noHead: "unlined" as const } : {}),
    ...(taken.length === 0 ? {} : { taken }),
    ...(left.length === 0 ? {} : { left }),
  };
}

/** A line's widths of the wrong count for the table's columns. */
export function linedIssue(
  asked: TableLined | undefined,
  index: number,
  width: number,
): RefusalReason | null {
  const n = asked?.widths?.length;
  if (n === undefined || n === width) return null;
  return {
    code: "invalid_input",
    issues: [
      {
        path: `ops[${index}].blocks[0].lined.widths`,
        problem: `${n} widths for ${width} columns`,
        expected: `${width} widths in points, one per column`,
        didYouMean: null,
      },
    ],
  };
}
