// A table of theirs brought onto now's, by its rows and columns and not by their numbers: the cells both have merged,
// rows and columns put in behind the one they stand behind, each new row with a cell for every column now has.
import type { Act, Place } from "../deck-compare/acts.ts";
import { CELL, TABLE } from "../deck-compare/stated.ts";
import type { CellDiff, Lines, TableDiff } from "../deck-compare/table.ts";
import type { BodyAt } from "../deck-compare/text.ts";
import type { PieceAt } from "../deck-compare/pair-pieces.ts";
import { plainText } from "../pieces/text.ts";
import type { PieceModel, TableCell } from "../pml/index.ts";
import { A, descendants, kid, kids } from "../pml/xml.ts";
import { mergeBody, sourceOf, type BodyActs } from "./body.ts";
import { childNamed, elAt, withKeys, writeEl } from "./edit.ts";
import { behindOwn, isInPlace, orderIn, type Merge } from "./merge.ts";
import { wroteInBody } from "./wrote.ts";
import type { Sheet } from "../deck-compare/pieces.ts";
import { wantedKeys } from "./words.ts";

interface Grid {
  readonly sheet: Sheet;
  readonly at: PieceAt;
  readonly table: NonNullable<PieceModel["table"]>;
  readonly rows: readonly number[];
  readonly cols: readonly number[];
  readonly tbl: number;
}
function gridOf(sheet: Sheet, at: PieceAt): Grid | null {
  const t = sheet.side.tokens(sheet.part);
  const tbl = descendants(t, at.piece.src.token, "tbl", A)[0];
  if (tbl === undefined || at.piece.table === null) return null;
  const grid = kid(t, tbl, "tblGrid", A);
  return { sheet, at, table: at.piece.table, tbl, rows: kids(t, tbl, "tr", A), cols: grid === undefined ? [] : kids(t, grid, "gridCol", A) };
}
const bodyOf = (g: Grid, r: number, c: number, cell: TableCell): BodyAt => ({ side: g.sheet.side, part: g.sheet.part, slide: g.sheet.slide, at: { piece: g.at.path, cell: [r, c] }, body: cell.text });

/** Where each row or column of the base is in now; null where now took it out. */
const inNow = (l: Lines | undefined) => (a: number): number | null => (l === undefined ? a : (l.pairs.get(a) ?? null));

/** A cell with the look of one of now and no words. */
function emptyLike(g: Grid, cell: TableCell | undefined): string {
  const t = g.sheet.side.tokens(g.sheet.part);
  const pr = cell === undefined ? undefined : kid(t, cell.src.token, "tcPr", A);
  return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>${pr === undefined ? "<a:tcPr/>" : sourceOf(g.sheet, pr)}</a:tc>`;
}

export function mergeTable(m: Merge, d: TableDiff, n: TableDiff | null, format: Act | null, base: readonly [Sheet, PieceAt], theirs: readonly [Sheet, PieceAt], now: readonly [Sheet, PieceAt], slide: number | null, nowProps: Parameters<typeof wantedKeys>[3]): void {
  const [gb, gt, gn] = [gridOf(...base), gridOf(...theirs), gridOf(...now)];
  if (gb === null || gt === null || gn === null) return;
  const e = m.edit(now[0].part);
  if ([d.rows, d.cols].some((l) => l.gone.length + l.added.length + l.moved.size > 0) || d.cells.some((c) => c.props.some((p) => p.key === "cell joined"))) m.tables.push({ part: now[0].part, shape: now[1].piece.fileId });
  const [t, tt] = [gn.sheet.side.tokens(gn.sheet.part), gt.sheet.side.tokens(gt.sheet.part)];
  const carried = (xml: string): string => m.carrier.markup(xml, gt.sheet.part, gn.sheet.part);
  const [rowNow, colNow] = [inNow(n?.rows), inNow(n?.cols)];
  const place = (row: number, col: number): Place => ({ slide, unit: "cell", path: now[1].path, cell: [row, col] });
  const ofN = new Map((n?.cells ?? []).map((c) => [`${c.row} ${c.col}`, c] as const));

  /** Theirs' rows and columns that now took out and that come back with what theirs wrote in them. */
  const [rowsBack, colsBack] = [new Set<number>(), new Set<number>()];
  for (const c of d.cells) {
    const [row, col] = [rowNow(c.row), colNow(c.col)];
    const [text, look, joined] = [m.act(c, "text"), m.act(c, "format"), m.act(c, "joined")];
    if (text === null && look === null && joined === null) continue;
    const [cb, ct, cn] = [gb.table.rows[c.row]?.cells[c.col], gt.table.rows[c.rowB]?.cells[c.colB], row === null || col === null ? undefined : gn.table.rows[row]?.cells[col]];
    if (cb === undefined || ct === undefined) continue;
    if (cn === undefined || row === null || col === null) {
      // Now took its row or column out, which comes back only for words.
      const act = text ?? look;
      if (text !== null && wroteInBody(c.body) && m.clash(text, null, "theirs")) {
        if (row === null) rowsBack.add(c.rowB);
        if (col === null) colsBack.add(c.colB);
      } else if (act !== null) m.lost(act);
      continue;
    }
    const other: CellDiff | null = ofN.get(`${c.row} ${c.col}`) ?? null;
    const acts: BodyActs = { pair: (_, part) => (part === "format" ? look : text), gone: () => text, added: () => text };
    mergeBody(m, c.body, other?.body ?? null, bodyOf(gb, c.row, c.col, cb), bodyOf(gt, c.rowB, c.colB, ct), bodyOf(gn, row, col, cn), acts, () => place(row, col));
    const isJoin = (p: (typeof c.props)[number]): boolean => p.key === "cell joined";
    const keys = wantedKeys(m, look, c.props.filter((p) => !isJoin(p)), other?.props ?? [], place(row, col));
    if (wantedKeys(m, joined, c.props.filter(isJoin), other?.props ?? [], place(row, col)).size > 0)
      for (const name of ["gridSpan", "rowSpan", "hMerge", "vMerge"]) {
        const value = /^\d+$/u.exec(attrRaw(tt, ct.src.token, name) ?? "")?.[0] ?? null;
        e.attribute(cn.src.token, name, value);
      }
    if (keys.size > 0) {
      const pr = kid(t, cn.src.token, "tcPr", A);
      const xml = writeEl(withKeys(elAt(t, pr, "a:tcPr"), CELL, keys, { t: tt, el: kid(tt, ct.src.token, "tcPr", A) }, carried));
      if (pr === undefined) e.append(cn.src.token, xml);
      else e.replace(pr, xml);
    }
  }

  if (format !== null) {
    const keys = wantedKeys(m, format, d.props, nowProps, { slide, unit: "box", path: now[1].path });
    const pr = kid(t, gn.tbl, "tblPr", A);
    if (keys.size > 0) {
      const xml = writeEl(withKeys(elAt(t, pr, "a:tblPr"), TABLE, keys, { t: tt, el: kid(tt, gt.tbl, "tblPr", A) }, carried));
      if (pr === undefined) e.before(gn.rows[0] ?? gn.tbl, xml);
      else e.replace(pr, xml);
    }
    for (const c of d.widths) {
      const to = colNow(c);
      const [el, w] = [to === null ? undefined : gn.cols[to], gt.table.cols[d.cols.pairs.get(c) ?? -1]];
      if (el !== undefined && w !== undefined && !(n?.widths.includes(c) === true && !m.clash(format, { slide, unit: "box", path: now[1].path }))) e.attribute(el, "w", String(w));
    }
    for (const r of d.heights) {
      const to = rowNow(r);
      const [el, h] = [to === null ? undefined : gn.rows[to], gt.table.rows[d.rows.pairs.get(r) ?? -1]?.h];
      if (el !== undefined && h !== undefined && !(n?.heights.includes(r) === true && !m.clash(format, { slide, unit: "box", path: now[1].path }))) e.attribute(el, "h", String(h));
    }
  }

  /** The column of theirs that a column of now is, by the base's. */
  const backCols = new Map([...(n?.cols.pairs ?? gb.table.cols.map((_, k) => [k, k] as const))].map(([a, b]) => [b, a] as const));

  // Rows, then columns: a new column gives a cell to each row now has, and the rows of theirs come with theirs.
  const goneCols = new Set<number>();
  /** Where nothing would be left of the table, what is there stays, and that is told. */
  const orStays = (gone: Set<number>, all: number, coming: number, acts: readonly Act[]): void => {
    if (gone.size < all || coming > 0) return;
    gone.clear();
    for (const act of acts) m.lost(act);
  };
  const [actsC, actsR]: readonly [Act[], Act[]] = [[], []];
  for (const c of d.cols.gone) {
    const [act, to] = [m.act(d.cols, `gone ${c}`), colNow(c)];
    if (act === null || to === null) continue;
    const own = (n?.cells ?? []).filter((x) => x.col === c);
    const isIn = (n?.rows.added ?? []).some((r) => wordsOf(gn, r, to).trim() !== "");
    if ((own.length > 0 || isIn) && !m.clash(act, { slide, unit: "column", path: now[1].path, at: to }, isIn || own.some((x) => wroteInBody(x.body)) ? "now" : null)) continue;
    goneCols.add(to);
    actsC.push(act);
  }
  // A row or a column that now put in by itself, as when this join was made before, stands there already.
  const colWords = (g: Grid, c: number, rows: readonly (readonly [number, number])[], k: 0 | 1): string => rows.map((r) => wordsOf(g, r[k], c)).join("\t");
  const sharedRows = [...d.rows.pairs].flatMap(([a, b]): [number, number][] => {
    const to = rowNow(a);
    return to === null ? [] : [[b, to]];
  });
  // The words that a new row of theirs has in a column now took out, and a new column in a row.
  for (const [axis, lines, wordsAt, others, isGone] of [
    ["row", d.rows, (b: number, k: number) => wordsOf(gt, b, k), d.cols.pairs, (a: number) => colNow(a) === null],
    ["column", d.cols, (b: number, k: number) => wordsOf(gt, k, b), d.rows.pairs, (a: number) => rowNow(a) === null],
  ] as const)
    for (const b of lines.added) {
      const act = m.act(lines, `added ${b}`);
      const lost = act === null ? [] : [...others].filter(([a, k]) => isGone(a) && wordsAt(b, k).trim() !== "").map(([, k]) => k);
      if (act !== null && lost.length > 0 && m.clash(act, null, "theirs")) for (const k of lost) (axis === "row" ? colsBack : rowsBack).add(k);
    }
  /** Theirs' new rows and columns that now has already, by now's, each for one: a cell that is new in both ways is theirs. */
  const alikeIn = (own: readonly number[], news: readonly number[], said: (g: Grid, k: number, of: 0 | 1) => string): Map<number, number> => {
    const out = new Map<number, number>();
    const taken = new Set<number>();
    for (const k of own) {
      const x = news.find((y) => !taken.has(y) && said(gt, y, 0) === said(gn, k, 1));
      if (x === undefined) continue;
      out.set(k, x);
      taken.add(x);
    }
    return out;
  };
  const colAlike = alikeIn(n?.cols.added ?? [], [...d.cols.added, ...colsBack], (g, c, of) => colWords(g, c, sharedRows, of));
  const hereCols = new Set(colAlike.values());
  const newCols = [...d.cols.added.filter((c) => m.act(d.cols, `added ${c}`) !== null), ...colsBack].filter((c) => !hereCols.has(c)).sort((x, y) => x - y);
  const sharedCols = [...d.cols.pairs].flatMap(([a, b]): [number, number][] => {
    const to = colNow(a);
    return to === null ? [] : [[b, to]];
  });
  const rowSaid = (g: Grid, r: number, k: 0 | 1): string => sharedCols.map((c) => wordsOf(g, r, c[k])).join("\t");
  const rowAlike = alikeIn(n?.rows.added ?? [], [...d.rows.added, ...rowsBack], rowSaid);
  const hereRows = new Set(rowAlike.values());
  const behind = (lines: Lines, own: Lines | null, at: number, inNow_: (a: number) => number | null, gone: ReadonlySet<number>): number | null => {
    const back = new Map([...lines.pairs].map(([a, b]) => [b, a] as const));
    for (let k = at - 1; k >= 0; k--) {
      const a = back.get(k);
      const to = a === undefined ? null : inNow_(a);
      if (a !== undefined && to !== null && !gone.has(to)) return behindOwn(a, to, own);
    }
    const first = behindOwn(-1, -1, own);
    return first < 0 ? null : first;
  };
  /** Theirs' cells of a row in now's columns, with those of the columns that come over. */
  const rowOf = (r: number): string => {
    const cells = gn.table.cols.map((_, c): string => {
      if (goneCols.has(c)) return "";
      const a = backCols.get(c);
      const from = a === undefined ? colAlike.get(c) : d.cols.pairs.get(a);
      const cell = from === undefined ? undefined : gt.table.rows[r]?.cells[from];
      return cell === undefined ? emptyLike(gn, gn.table.rows.at(-1)?.cells[c]) : carried(sourceOf(gt.sheet, cell.src.token));
    });
    for (const c of newCols) {
      const [to, cell] = [behind(d.cols, n?.cols ?? null, c, colNow, goneCols), gt.table.rows[r]?.cells[c]];
      const xml = cell === undefined ? emptyLike(gn, undefined) : carried(sourceOf(gt.sheet, cell.src.token));
      if (to === null) cells[0] = `${xml}${cells[0] ?? ""}`;
      else cells[to] = `${cells[to] ?? ""}${xml}`;
    }
    const source = carried(sourceOf(gt.sheet, gt.rows[r] ?? gt.tbl));
    const open = /^<a:tr\b[^>]*>/u.exec(source)?.[0] ?? "<a:tr>";
    const list = /<a:extLst>.*<\/a:extLst>(?=<\/a:tr>$)/su.exec(source)?.[0] ?? "";
    return `${open}${cells.join("")}${list}</a:tr>`;
  };

  const goneRows = new Set<number>();
  for (const r of d.rows.gone) {
    const [act, to] = [m.act(d.rows, `gone ${r}`), rowNow(r)];
    if (act === null || to === null) continue;
    const own = (n?.cells ?? []).filter((x) => x.row === r);
    const isIn = (n?.cols.added ?? []).some((c) => wordsOf(gn, to, c).trim() !== "");
    if ((own.length > 0 || isIn) && !m.clash(act, { slide, unit: "row", path: now[1].path, at: to }, isIn || own.some((x) => wroteInBody(x.body)) ? "now" : null)) continue;
    goneRows.add(to);
    actsR.push(act);
  }
  const newRows = [...d.rows.added.filter((b) => m.act(d.rows, `added ${b}`) !== null), ...rowsBack].filter((b) => !hereRows.has(b));
  orStays(goneCols, gn.cols.length, newCols.length, actsC);
  orStays(goneRows, gn.rows.length, newRows.length, actsR);
  for (const r of goneRows) e.cut(gn.rows[r] ?? -1);
  if (goneCols.size + newCols.length > 0) {
    for (const c of goneCols) {
      e.cut(gn.cols[c] ?? -1);
      gn.table.rows.forEach((row, r) => (goneRows.has(r) || row.cells[c] === undefined ? null : e.cut(row.cells[c].src.token)));
    }
    for (const c of newCols) {
      const to = behind(d.cols, n?.cols ?? null, c, colNow, goneCols);
      const col = carried(sourceOf(gt.sheet, gt.cols[c] ?? gt.tbl));
      const first = to === null ? undefined : gn.cols[to];
      if (first === undefined) e.before(gn.cols[0] ?? gn.tbl, col);
      else e.after(first, col);
      gn.table.rows.forEach((row, r) => {
        if (goneRows.has(r)) return;
        const a = n === null ? r : ([...n.rows.pairs].find(([, b]) => b === r)?.[0] ?? null);
        const from = a === null ? rowAlike.get(r) : d.rows.pairs.get(a);
        const cell = from === undefined ? undefined : gt.table.rows[from]?.cells[c];
        const beside = row.cells[to ?? 0];
        const xml = cell === undefined ? emptyLike(gn, beside) : carried(sourceOf(gt.sheet, cell.src.token));
        if (beside === undefined) e.append(gn.rows[r] ?? -1, xml);
        else if (to === null) e.before(beside.src.token, xml);
        else e.after(beside.src.token, xml);
      });
    }
  }
  // A column that went elsewhere goes there in every row now has, with its width.
  const isThere = (a: number, lines: Lines, own: Lines | undefined): boolean => own !== undefined && isInPlace(a, orderIn(lines.pairs), orderIn(own.pairs));
  for (const a of d.cols.moved) {
    if (isThere(a, d.cols, n?.cols)) continue;
    const [act, to] = [m.act(d.cols, `moved ${a}`), colNow(a)];
    if (act === null || to === null || goneCols.has(to) || (n?.cols.moved.has(a) === true && !m.clash(act, { slide, unit: "column", path: now[1].path, at: to }))) continue;
    goneCols.add(to);
    const behindIt = behind(d.cols, n?.cols ?? null, d.cols.pairs.get(a) ?? 0, colNow, goneCols);
    const set = (els: readonly (number | undefined)[], holder: number): void => {
      const [el, beside] = [els[to], els[behindIt ?? els.findIndex((_, k) => !goneCols.has(k))]];
      if (el === undefined) return;
      const xml = e.cut(el);
      if (beside === undefined) e.append(holder, xml);
      else if (behindIt === null) e.before(beside, xml);
      else e.after(beside, xml);
    };
    set(gn.cols, gn.tbl);
    gn.table.rows.forEach((row, r) => goneRows.has(r) || set(row.cells.map((c) => c.src.token), gn.rows[r] ?? -1));
  }
  const putRow = (b: number, xml: string, gone: ReadonlySet<number>): void => {
    const to = behind(d.rows, n?.rows ?? null, b, rowNow, gone);
    if (to === null) e.before(gn.rows[0] ?? gn.tbl, xml);
    else e.after(gn.rows[to] ?? gn.tbl, xml);
  };
  const placed: { readonly b: number; readonly set: () => void }[] = [];
  for (const a of d.rows.moved) {
    if (isThere(a, d.rows, n?.rows)) continue;
    const [act, to] = [m.act(d.rows, `moved ${a}`), rowNow(a)];
    if (act === null || to === null || (n?.rows.moved.has(a) === true && !m.clash(act, { slide, unit: "row", path: now[1].path, at: to }))) continue;
    goneRows.add(to);
    const [b, xml] = [d.rows.pairs.get(a) ?? 0, e.cut(gn.rows[to] ?? -1)];
    placed.push({ b, set: () => putRow(b, xml, goneRows) });
  }
  for (const b of newRows) placed.push({ b, set: () => putRow(b, rowOf(b), goneRows) });
  for (const p of placed.sort((x, y) => x.b - y.b)) p.set();
}

const wordsOf = (g: Grid, r: number, c: number): string => (g.table.rows[r]?.cells[c]?.text.paragraphs ?? []).map(plainText).join("\n");
function attrRaw(t: Parameters<typeof childNamed>[0], el: number, name: string): string | undefined {
  return new RegExp(`\\s${name}="([^"]*)"`, "u").exec(t.source.slice(t.start[el], t.start[el + 1]))?.[1];
}
