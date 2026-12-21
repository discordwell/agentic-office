// A new table's look as its ⟦table⟧ line writes it (NewBlock.lined), over the look the document would give it: the
// line's widths in points, held as they are; its columns fixed; no lines, every side nil as set_table writes it
// (table-format.ts), whatever its style draws; its gutter, its cells' left and right margins (table-gutter.ts); and its
// first row a header row, or a row like the others, with no repeat, shade or first-row look. The receipt's note says
// the words it took.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { TableLined } from "@agentic-office/types";
import { wAt } from "../revisions/write/xml.ts";
import { bordersText, SIDES, type Borders } from "../styles/index.ts";
import { EDGES, TBLPR_ORDER } from "./table-format.ts";
import { withGutter } from "./table-gutter.ts";
import { noFirstRow } from "./table-look.ts";
import type { NewLook } from "./table-look-parts.ts";
import type { Context, Target } from "./targets.ts";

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

/** The look of a new table at `t` with what its line asked, and its note saying so. */
export function lined(
  c: Context,
  t: Target,
  look: NewLook,
  asked: TableLined | undefined,
): NewLook {
  const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
  if (asked === undefined || n === undefined) return look;
  const w = wAt(n.t, t.block.source.k === "p" ? t.block.source.para.at : n.t.root);
  const put = new Map<string, string>();
  if (asked.fixed === true) put.set("tblLayout", `<${w.el("tblLayout")} ${w.el("type")}="fixed"/>`);
  if (asked.lines === false) {
    const edge = EDGES.none.replace(/w:/gu, w.el(""));
    const sides = SIDES.map((s) => `<${w.el(s)} ${edge}/>`).join("");
    put.set("tblBorders", `<${w.el("tblBorders")}>${sides}</${w.el("tblBorders")}>`);
  }
  if (asked.gutter !== undefined) {
    const mar = /<((?:\w+:)?)tblCellMar>[\s\S]*?<\/\1tblCellMar>/u.exec(look.look.tblPr)?.[0] ?? "";
    put.set("tblCellMar", withGutter(w, mar, asked.gutter));
  }
  const header = asked.header ?? look.look.header;
  const props = put.size === 0 ? look.look.tblPr : withProps(look.look.tblPr, put);
  return {
    ...look,
    look: {
      ...look.look,
      tblPr: header ? props : noFirstRow(props),
      header,
      ...(asked.widths === undefined
        ? {}
        : { widths: asked.widths.map((p) => Math.round(p * 20)) }),
      ...(header ? {} : { head: null }),
      // No lines takes off those the model's cells draw round themselves too.
      ...(asked.lines === false && look.look.cells !== undefined
        ? { cells: look.look.cells.map((r) => r.map((x) => ({ ...x, borders: "" }))) }
        : {}),
    },
    note: noteOf(look.note, asked, header),
  };
}

function noteOf(note: ReceiptNote, asked: TableLined, header: boolean): ReceiptNote {
  if (note.note !== "table_look") return note;
  const { shade, ...rest } = note;
  return {
    ...rest,
    ...(header && shade !== undefined ? { shade } : {}),
    ...(asked.lines === false ? { borders: bordersText(NIL) } : {}),
    header,
    taken: asked.words,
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
