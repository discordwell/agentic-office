// New rows of a Word table that lack what the other rows have: figures at the left under a column that stands at the
// right, no fill and no bold, as python-docx's `table.add_row()` with `cell.text = …` makes them. And a table whose rows
// were filled by turns and are no more, since one was put in or taken out.
import { cellFill, styleChain, type WTable } from "../../core/index.ts";
import { cut, listed, some, type Finding } from "./things.ts";
import { placeOf, placingStyles, SIDES } from "./word-lost-place.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";
import { wordsOf } from "./word-words.ts";

/** The fewest rows under a table's heading that show how it sets them, and that show that they are filled by turns. */
const [ROWS, TURNS] = [2, 3];
/** The share of a new row's cells whose words are new too: "12" stands in many a row. */
const NEW = 0.5;

interface Row {
  readonly paras: readonly TextPara[];
  /** Its cells' fill where they have one and the same, "none" for none; null where they differ. */
  readonly fill: string | null;
  readonly cells: number;
}
interface Table {
  readonly table: WTable;
  readonly name: string;
  /** Its columns' headings. */
  readonly heads: ReadonlyMap<number, string>;
  /** Those under the first one. */
  readonly rows: readonly Row[];
}

function tablesIn(read: WordRead): Map<number, Table> {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body");
  const held = Map.groupBy(read.paras.filter((p) => p.body?.cell != null && p.words !== ""), (p) => p.body?.cell?.table ?? -1);
  return new Map([...held].flatMap(([k, ps]): [number, Table][] => {
    const t = body?.blocks[k];
    if (body === undefined || t?.k !== "tbl") return [];
    const inRow = Map.groupBy(ps, (p) => (p.body?.cell?.row ?? 0) - 1);
    const rows = t.rows.map((r, i): Row => {
      const [fill, ...others] = new Set(r.cells.map((c) => cellFill(body.named, c.at)));
      return { paras: inRow.get(i) ?? [], fill: others.length === 0 ? (fill ?? null) : null, cells: r.cells.length };
    });
    const heads = rows[0]?.paras ?? [];
    return [[k, { table: t, name: heads.map((p) => p.said).join(" | "), heads: new Map(heads.map((p) => [p.body?.cell?.column ?? 0, p.said])), rows: rows.slice(1) }]];
  }));
}

/** Whether the rows are filled by turns. */
const byTurns = (rows: readonly Row[]): boolean =>
  rows.length >= TURNS && rows.every((r, k) => r.fill !== null && (k === 0 || r.fill !== rows[k - 1]?.fill) && (k < 2 || r.fill === rows[k - 2]?.fill));
/** The rows without a last one that sums them up. */
const above = (rows: readonly Row[]): readonly Row[] => rows.slice(0, -1);
const isBold = (p: TextPara): boolean => wordsOf(p).every((w) => w.look.bold === true);

export function newRows(was: WordRead, now: WordRead, { to }: ParaPairs): Finding[] {
  const [had, has] = [tablesIn(was), tablesIn(now)];
  const from = new Map([...to].map(([o, p]) => [p, o] as const));
  const placing = placingStyles(now);
  return [...has].flatMap(([, t]): Finding[] => {
    const isOld = (r: Row): boolean => r.paras.length > 0 && r.paras.filter((p) => from.has(p)).length > r.paras.length * NEW;
    const old = t.rows.filter(isOld);
    const [home] = old.flatMap((r) => r.paras.flatMap((p) => from.get(p)?.body?.cell?.table ?? []));
    const before = home === undefined ? undefined : had.get(home);
    if (before === undefined || old.length < ROWS) return [];
    const at = `the table "${cut(t.name, 48)}"`;
    const [then, there] = byTurns(before.rows) ? [true, t.rows] : [byTurns(above(before.rows)), above(t.rows)];
    const turned = then && !byTurns(there) ? there.findIndex((r, k) => k > 0 && r.fill !== null && r.fill === there[k - 1]?.fill && r.paras.length > 0) : -1;
    const [two, one] = [there[turned], there[turned - 1]];
    const saidOf = (r: Row): string => `"${cut(r.paras.map((p) => p.said).join(" | "), 40)}"`;
    const turns: Finding[] = turned < 0 || two === undefined || one === undefined || (isOld(two) && isOld(one) && t.rows.length >= before.rows.length)
      ? []
      : [{ key: `turns of fill ${t.name}`, at, seen: `its rows were filled by turns, and two of one fill stand one after the other now, ${saidOf(one)} and ${saidOf(two)}`, fix: "Fill the rows by turns again from there on", rank: 3 }];
    const hasPlace = styleChain(now.view.wdoc.sheet, t.table.styleId ?? now.view.wdoc.sheet.defaultTable).some((s) => placing.has(s.id));
    const cellsAt = (rows: readonly Row[], column: number): TextPara[] => rows.flatMap((r) => r.paras.filter((p) => p.body?.cell?.column === column));
    const filled = old.every((r) => r.fill !== null && r.fill !== "none");
    const odd = t.rows.flatMap((r) => {
      if (isOld(r) || r.paras.length < 2 || r.cells !== old[0]?.cells) return [];
      const lacks = r.paras.flatMap((p) => {
        const column = p.body?.cell?.column ?? 0;
        const others = cellsAt(old, column);
        if (others.length < ROWS) return [];
        const [side = "at the left", another] = new Set(others.map((o) => placeOf(now, o)));
        const isLeft = !hasPlace && another === undefined && side !== "at the left" && p.para.para.align === undefined && placeOf(now, p) === "at the left";
        const isPlain = others.every(isBold) && !isBold(p);
        const head = t.heads.get(column) ?? p.said;
        return [...(isLeft ? [{ column: head, side, lack: "side" as const }] : []), ...(isPlain ? [{ column: head, side, lack: "bold" as const }] : [])];
      });
      const bare = filled && r.fill === "none";
      return lacks.length === 0 && !bare ? [] : [{ row: r, lacks, bare }];
    });
    const alike = Map.groupBy(odd, (o) => JSON.stringify([o.lacks, o.bare]));
    return [
      ...[...alike.values()].flatMap((os): Finding[] => {
        const [o] = os;
        if (o === undefined) return [];
        const single = os.length === 1;
        const columns = (ls: typeof o.lacks): string => some([...new Set(ls.map((l) => `"${cut(l.column, 24)}"`))]);
        const sides = SIDES.flatMap((side) => { const ls = o.lacks.filter((l) => l.lack === "side" && l.side === side); return ls.length === 0 ? [] : [`${columns(ls)} ${ls.length === 1 ? "stands" : "stand"} at the left, where the other rows have ${ls.length === 1 ? "it" : "them"} ${side}`]; });
        const bold = o.lacks.filter((l) => l.lack === "bold");
        const what = [...sides, ...(bold.length === 0 ? [] : [`${columns(bold)} ${bold.length === 1 ? "is" : "are"} not bold as in the other rows`]), ...(o.bare ? ["the fill of the other rows is missing"] : [])];
        return [{
          key: `new rows ${t.name} ${o.row.paras.map((p) => p.words.slice(0, 20)).join(" ")}`,
          at,
          seen: `in its ${single ? "new row" : `${os.length} new rows, from`} ${saidOf(o.row)}${single ? "" : " on"}, ${listed(what)}`,
          fix: `Set ${single ? "it" : "them"} as the row above is, or put a copy of that row there and write into its runs (python-docx: copy.deepcopy(row._tr))`,
          rank: 2,
        }];
      }),
      ...turns,
    ];
  });
}
