// All that points at cells of a sheet points at the same ones once rows or columns go in or out, wherever that is. Each cell of the sheet
// holds its own place, "r5c3": a line is known by what stands in it, and where a thing should be is not worked out a second time here.
import { describe, expect, test } from "vitest";
import type { PartName } from "@agentic-office/types";
import { deleteCols, deleteRows, insertCols, insertRows, row, run, sheetData, type Book } from "./refs.fixture.ts";
import { anchor, both, drawing, extLst, note, NS, parts, SPARKLINE, X14_CF, X14_DV, type PartsSpec } from "./parts/parts.fixture.ts";
import { partSource } from "./parts/xml.ts";
import { rename, tabbed } from "../sheet-ops/tabs/tabs.fixture.ts";

const [ROWS, COLS] = [12, 8];
const upTo = (n: number): number[] => Array.from({ length: n }, (_, i) => i + 1);
const letter = (col: number): string => String.fromCharCode(64 + col);
const label = (r: number, c: number): string => `r${r}c${c}`;

/** A sheet with a thing of each kind that points at its cells, and a second one whose formulas read it in every form; `alone`: some of them read one cell alone. */
function everything(alone = true): Book {
  const grid = upTo(ROWS).map((r) =>
    row(r, upTo(COLS).map((c) => [`${letter(c)}${r}`, `<is><t>${label(r, c)}</t></is>`, 't="inlineStr"'] as const)).replace("<row ", r === 5 ? '<row ht="33" customHeight="1" ' : "<row "),
  );
  const head =
    '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="C6" sqref="C6"/></sheetView></sheetViews><cols><col min="4" max="4" width="31" customWidth="1"/></cols>';
  const tail =
    '<protectedRanges><protectedRange name="p" sqref="B9:C10"/></protectedRanges>' +
    '<autoFilter ref="A2:G9"><filterColumn colId="3"><filters><filter val="r4c4"/></filters></filterColumn><sortState ref="A3:G9"><sortCondition ref="E3:E9"/></sortState></autoFilter>' +
    '<mergeCells count="2"><mergeCell ref="G4:H6"/><mergeCell ref="B12:D12"/></mergeCells>' +
    `<conditionalFormatting sqref="C3:D7 F2"><cfRule type="expression" priority="2" dxfId="0"><formula>${alone ? "$B$8=C3" : "SUM($C$4:$D$7)&gt;1"}</formula></cfRule></conditionalFormatting>` +
    `<conditionalFormatting sqref="E4:E9"><cfRule type="colorScale" priority="3"><colorScale><cfvo type="num" val="${alone ? "$H$3" : 1}"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>` +
    '<conditionalFormatting sqref="B:C"><cfRule type="notContainsBlanks" priority="4" dxfId="0"/></conditionalFormatting>' +
    '<dataValidations count="1"><dataValidation type="list" sqref="F6:F8"><formula1>$A$4:$B$10</formula1></dataValidation></dataValidations>' +
    '<hyperlinks><hyperlink ref="B7" location="Notes!A1" display="x"/></hyperlinks>' +
    '<rowBreaks count="1" manualBreakCount="1"><brk id="6" max="16383" man="1"/></rowBreaks>' +
    '<ignoredErrors><ignoredError sqref="D8:E10" numberStoredAsText="1"/></ignoredErrors>';
  const anchors = anchor(2, 3, 4, 8) + anchor(5, 1, 7, 3, "oneCell");
  const ext = extLst(X14_CF("G7:G8", alone ? "Data!$C$11&gt;G7" : "SUM($A$7:$B$8)&gt;1"), X14_DV("H8:H9", "$B$3:$C$5"), SPARKLINE("H11", "Data!B11:F11"));
  const spec: PartsSpec = both({ tail }, both(drawing(anchors, ["Data!$C$4:$D$9", ...(alone ? ["Data!$D$2"] : [])]), both(note("D5", 4, 3), { tail: ext })));
  const thread = `<ThreadedComments xmlns="${NS.threaded}"><threadedComment ref="D5" dT="2026-11-01T00:00:00.00" personId="{1}" id="{2}"><text>why?</text></threadedComment></ThreadedComments>`;
  const forms = [...(alone ? ["Data!C4", "Data!$F$9*Data!E7"] : []), "SUM(Data!B3:D6)", "SUM(Data!$B$3:$C$10)", "SUM(Data!E:F)", "SUM(Data!$4:$6)", "SUM(Block)", "COUNTA(Data!A2:H11)"];
  // One formula down three rows, as Excel writes a filled column.
  const filled = [20, 21, 22].map((r) => row(r, [[`B${r}`, r === 20 ? '<f t="shared" ref="B20:B22" si="0">SUM(Data!C2:D3)</f><v>0</v>' : '<f t="shared" si="0"/><v>0</v>']]));
  return parts({
    ...spec,
    rels: [...(spec.rels ?? []), { id: "rIdT", type: "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment", target: "../threadedComments/threadedComment1.xml" }],
    parts: { ...spec.parts, "xl/threadedComments/threadedComment1.xml": { contentType: "application/vnd.ms-excel.threadedcomments+xml", text: thread } },
    data: `${head}${sheetData(...grid)}`,
    other: sheetData(...forms.map((f, k) => row(k + 1, [[`A${k + 1}`, `<f>${f}</f><v>0</v>`]])), ...filled),
    names:
      '<definedName name="Block">Data!$C$5:$E$8</definedName><definedName name="First">Data!$A$1:$B$2</definedName>' +
      '<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$B$2:$H$11</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$A:$A,Data!$1:$2</definedName>',
  });
}

/** Lines of the sheet, from the first to the last; null where a thing points at whole columns or rows. */
type Lines = readonly [number, number] | null;
interface Pointer {
  readonly what: string;
  readonly rows: Lines;
  readonly cols: Lines;
  /** The rule it is part of, by its place among them: what a rule reads goes with the cells it is for. */
  readonly rule?: number;
}

const column = (s: string): number => s.split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);

/** Every place of the first sheet that a text names; `own`: the text stands on that sheet. */
const named = (what: string, text: string, own = false): Pointer[] =>
  [...text.matchAll(/(?:\b(\w+)!)?(?<![A-Za-z_])\$?([A-Z]{0,2})\$?(\d*)(?::\$?([A-Z]{0,2})\$?(\d*))?(?![A-Za-z(])/gu)].flatMap(([all, on, a = "", b = "", c = "", d = ""]) => {
    if ((on === undefined ? !own : on !== "Data") || ((a === "" || b === "") && !all.includes(":"))) return [];
    const lines = (x: string, y: string, n: (s: string) => number): Lines => (x === "" ? null : [n(x), n(y === "" ? x : y)]);
    return [{ what, rows: lines(b, d, Number), cols: lines(a, c, column) }];
  });

const xmlOf = (b: Book, part: string): string => partSource(b.doc, part as PartName);
const besideCells = (b: Book): string => xmlOf(b, String(b.model.sheets[0]?.part)).replace(/<sheetData>.*<\/sheetData>/su, "");

/** All that points at cells of the first sheet, in the order the file holds it. */
function pointers(b: Book): Pointer[] {
  const out: Pointer[] = [];
  const one = (what: string, r: number | null, c: number | null): Pointer => ({ what, rows: r === null ? null : [r, r], cols: c === null ? null : [c, c] });
  const sheet = besideCells(b);
  let rule = 0;
  for (const [, tag = "", attrs = "", text = ""] of sheet.matchAll(/<([\w:]+)([^>]*)>([^<]*)/gu)) {
    if (/^(?:x14:)?(?:conditionalFormatting|dataValidation|sparkline)$/u.test(tag)) rule++;
    const ofRule = /^(?:conditionalFormatting|dataValidation|formula\d?|cfvo|xm:.*)$/u.test(tag) ? { rule } : {};
    const at = new Map([...attrs.matchAll(/([\w:]+)="([^"]*)"/gu)].map((x) => [x[1] ?? "", x[2] ?? ""]));
    for (const a of ["ref", "sqref", "activeCell"]) out.push(...named(`${tag} ${a}`, at.get(a) ?? "", true).map((p) => ({ ...p, ...ofRule })));
    if (tag === "cfvo") out.push(...named(tag, at.get("val") ?? "", true).map((p) => ({ ...p, rule })));
    if (/^(?:formula\d?|xm:f|xm:sqref)$/u.test(tag)) out.push(...named(tag, text, true).map((p) => ({ ...p, rule })));
    if (tag === "filterColumn") out.push(one(tag, null, column(/<autoFilter ref="([A-Z]+)/u.exec(sheet)?.[1] ?? "") + Number(at.get("colId"))));
    if (tag === "brk") out.push(one("page break over", Number(at.get("id")) + 1, null));
    if (tag === "pane") out.push({ what: `frozen, then ${at.get("topLeftCell") === `${letter(Number(at.get("xSplit")) + 1)}${Number(at.get("ySplit")) + 1}` ? "the next" : "others"}`, rows: [1, Number(at.get("ySplit"))], cols: [1, Number(at.get("xSplit"))] });
    if (tag === "col") out.push({ what: "width", rows: null, cols: [Number(at.get("min")), Number(at.get("max"))] });
  }
  for (const [r, l] of b.model.sheets[0]?.rows ?? []) if (l.size === 33 && b.model.sheets[0]?.cells.row(r).length) out.push(one("height", r, null));
  for (const n of b.model.names) out.push(...named(n.name, n.formula));
  for (const r of b.model.sheets[1]?.cells.rowNumbers() ?? [])
    for (const { input } of b.model.sheets[1]?.cells.row(r) ?? []) if (input.kind === "formula") out.push(...named(`formula in row ${r}`, input.text));
  for (const m of xmlOf(b, "/xl/charts/chart1.xml").matchAll(/<c:f>([^<]*)/gu)) out.push(...named("chart", m[1] ?? ""));
  // The end of a drawing that only moves with its cells is no place of its own.
  const drawn = xmlOf(b, "/xl/drawings/drawing1.xml").replace(/(<xdr:twoCellAnchor editAs="oneCell">.*?)<xdr:to>.*?<\/xdr:to>/u, "$1");
  for (const m of drawn.matchAll(/<xdr:(from|to)><xdr:col>(\d+)<.*?<xdr:row>(\d+)</gu)) out.push(one(`drawing ${m[1]}`, Number(m[3]) + 1, Number(m[2]) + 1));
  for (const p of ["/xl/comments1.xml", "/xl/threadedComments/threadedComment1.xml"]) for (const m of xmlOf(b, p).matchAll(/ ref="([^"]*)"/gu)) out.push(...named(p, m[1] ?? "", true));
  for (const m of xmlOf(b, "/xl/drawings/vmlDrawing1.vml").matchAll(/<x:Row>(\d+)<\/x:Row><x:Column>(\d+)</gu)) out.push(one("note's shape", Number(m[1]) + 1, Number(m[2]) + 1));
  return out;
}

/** What stood at first in each line of the first sheet, by its place now. */
function stood(b: Book): { readonly rows: ReadonlyMap<number, number>; readonly cols: ReadonlyMap<number, number>; readonly cells: number } {
  const [rows, cols] = [new Map<number, number>(), new Map<number, number>()];
  let cells = 0;
  for (const r of b.model.sheets[0]?.cells.rowNumbers() ?? [])
    for (const { at, input } of b.model.sheets[0]?.cells.row(r) ?? []) {
      const m = input.kind === "text" ? /^r(\d+)c(\d+)$/u.exec(input.s) : null;
      if (m === null) continue;
      cells++;
      for (const [map, now, was] of [[rows, at.row, Number(m[1])], [cols, at.col, Number(m[2])]] as const) {
        if ((map.get(now) ?? was) !== was) throw new Error(`${letter(at.col)}${at.row} holds ${m[0]}`);
        map.set(now, was);
      }
    }
  return { rows, cols, cells };
}

/** Pointers by what stands in their first and last lines. */
const seen = (ps: readonly Pointer[], s: Pick<ReturnType<typeof stood>, "rows" | "cols">): string[] => {
  const ends = (l: Lines, m: ReadonlyMap<number, number>): string => (l === null ? "all" : `${m.get(l[0]) ?? "none"} to ${m.get(l[1]) ?? "none"}`);
  // Lines put in over the frozen ones are frozen with them.
  return ps.map((p) => `${p.what}: rows ${ends(p.rows, s.rows)}, columns ${ends(p.cols, s.cols)}`).map((l) => (l.startsWith("frozen") ? l.replaceAll(/\S+ to /gu, "to ") : l));
};

/** What the pointers are with these lines gone, and whether something is worked out of cells of which none is left. */
function without(ps: readonly Pointer[], axis: "rows" | "cols", gone: readonly number[]): { readonly left: Pointer[]; readonly broken: boolean } {
  const cut = ps.map((p): Pointer | undefined => {
    const l = p[axis];
    if (l === null) return p;
    const left = upTo(l[1]).filter((n) => n >= l[0] && !gone.includes(n));
    // Where a drawing or the person's own cell stood on a line that went, it stands on the next one, and as many lines as were frozen are.
    const next = /^(?:drawing|selection|frozen)/u.test(p.what) ? (gone.at(-1) ?? 0) + 1 : undefined;
    const [first, last] = [left[0] ?? next, left.at(-1) ?? (next === undefined ? next : next + l[1] - l[0])];
    return first === undefined || last === undefined ? undefined : { ...p, [axis]: [first, last] };
  });
  const isFor = (p: Pointer): boolean => p.rule !== undefined && p.what.endsWith("sqref");
  const ruleGoes = (rule: number | undefined): boolean => rule !== undefined && ps.some((p) => isFor(p) && p.rule === rule) && !cut.some((p) => p !== undefined && isFor(p) && p.rule === rule);
  const broken = cut.some((p, i) => p === undefined && /^(?:formula|xm:f|cfvo|chart|Block|First)/u.test(ps[i]?.what ?? "") && !ruleGoes(ps[i]?.rule));
  return { left: cut.flatMap((p) => (p === undefined || ruleGoes(p.rule) ? [] : [p])), broken };
}

/** The lists beside the cells that hold nothing, or not as many as they say. */
const miscounted = (b: Book): string[] =>
  [...besideCells(b).matchAll(/<([\w:]+)((?: [^<>]*)?)>((?:(?!<\/?\1[ >]).)*)<\/\1>/gsu), ...besideCells(b).matchAll(/<((?:x14:)?(?:mergeCells|dataValidations|conditionalFormattings))((?: [^<>]*)?)>(.*?)<\/\1>/gsu)].flatMap(([, tag = "", attrs = "", inside = ""]) => {
    const [says, has] = [/ count="(\d+)"/u.exec(attrs)?.[1], (inside.match(/<(?:mergeCell|dataValidation|x14:dataValidation|brk) /gu) ?? []).length];
    return inside === "" || (says !== undefined && Number(says) !== has) ? [`${tag}${attrs}: ${inside.slice(0, 60)}`] : [];
  });

const AXES = [
  { axis: "rows", n: ROWS, put: insertRows, out: deleteRows, name: (k: number) => label(k, 1) },
  { axis: "cols", n: COLS, put: insertCols, out: deleteCols, name: (k: number) => label(1, k) },
] as const;

describe("all that points at cells of a sheet", () => {
  test.each(AXES)("points at the same ones after two $axis go in anywhere", async ({ n, put }) => {
    const b = everything();
    const was = seen(pointers(b), stood(b));
    for (const k of upTo(n + 1)) {
      const r = await run(b, [put(k, 2)]);
      if (r.back === null) throw new Error(`at ${k}: ${JSON.stringify(r.outcome)}`);
      const now = stood(r.back);
      expect([k, now.cells, r.diffs, seen(pointers(r.back), now), miscounted(r.back)]).toEqual([k, ROWS * COLS, [], was, []]);
    }
  });

  test.each(AXES)("points at those left after one or two $axis go out, which none may that a formula reads alone", async ({ axis, n, out, name }) => {
    for (const b of [everything(), everything(false)])
      for (const gone of upTo(n).flatMap((k) => (k < n ? [[k], [k, k + 1]] : [[k]]))) {
        const r = await run(b, [out(gone[0] ?? 0, gone.at(-1) ?? 0, gone.map(name))]);
        const { left, broken } = without(pointers(b), axis, gone);
        if (broken) {
          expect([gone, r.outcome.ok || r.outcome.reason.code]).toEqual([gone, "would_break_references"]);
          continue;
        }
        if (r.back === null) throw new Error(`without ${gone.join(", ")}: ${JSON.stringify(r.outcome)}`);
        expect([gone, r.diffs, seen(pointers(r.back), stood(r.back)), miscounted(r.back)]).toEqual([gone, [], seen(left, stood(b)), []]);
      }
  });

  test("points at the same ones after a save that puts in and takes out rows and columns at once", async () => {
    const b = everything(false);
    for (const k of upTo(ROWS)) {
      const gone = ((k + 4) % ROWS) + 1;
      const r = await run(b, [insertRows(k), insertCols((k % COLS) + 1, 2), deleteRows(gone, gone, [label(gone, 1)])]);
      if (r.back === null) throw new Error(`at ${k}: ${JSON.stringify(r.outcome)}`);
      const now = stood(r.back);
      expect([k, now.cells, r.diffs, seen(pointers(r.back), now)]).toEqual([k, (ROWS - 1) * COLS, [], seen(without(pointers(b), "rows", [gone]).left, stood(b))]);
    }
  });

  test("names the sheet by the name it is given, in the quotes this one needs", async () => {
    const b = everything();
    const texts = (x: Book): string[] => ["/xl/workbook.xml", "/xl/worksheets/sheet1.xml", "/xl/worksheets/sheet2.xml", "/xl/charts/chart1.xml"].map((p) => xmlOf(x, p).replaceAll("&apos;", "'"));
    const was = texts(b);
    expect(was.map((t) => t.split("Data!").length > 1)).toEqual([true, true, true, true]);
    for (const [name, as] of [["Stores", "Stores"], ["Rope 31", "'Rope 31'"], ["Dee's", "'Dee''s'"], ["B2", "'B2'"]] as const) {
      const now = await tabbed(b, [rename(1, name)]);
      expect([texts(now).map((t) => t.split(`${as}!`).length), texts(now).filter((t) => t.includes("Data!"))]).toEqual([was.map((t) => t.split("Data!").length), []]);
    }
  });
});
