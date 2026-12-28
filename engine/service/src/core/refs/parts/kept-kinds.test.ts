// Each kind of part the core does not model is shifted by its holder or refuses a structural op next to it. Every
// applied case passes the effect guard on the reopened draft.
import { describe, expect, test } from "vitest";
import type { PartName } from "@agentic-office/types";
import { partXml } from "../../opc/index.ts";
import { partSource } from "./xml.ts";
import { applied, deleteRows, insertRows, refusal, type Book } from "../refs.fixture.ts";
import {
  anchor,
  both,
  drawing,
  extLst,
  note,
  NS,
  OTHER,
  parts,
  pivot,
  SPARKLINE,
  X14_CF,
  X14_DV,
} from "./parts.fixture.ts";

function textOf(b: Book, part: string): string {
  const r = partXml(b.doc, part);
  if (r === undefined || !r.ok) throw new Error(`no XML part ${part}`);
  return r.xml.text;
}

/** The VML part's cells as the kept-part scanner reads them back, in its description. */
const vmlOf = (b: Book): string => b.model.kept.find((k) => k.kind === "vml")?.description ?? "";

describe("parts a holder shifts", () => {
  test("drawing anchors: twoCell moves and sizes, oneCell moves, absolute stays", async () => {
    const anchors =
      anchor(1, 1, 3, 5) + anchor(1, 6, 3, 8, "oneCell") + anchor(1, 1, 2, 2, "absolute");
    const b = await applied(parts(drawing(anchors)), [insertRows(3, 2), insertRows(1)]);
    const rows = [
      ...textOf(b, "/xl/drawings/drawing1.xml").matchAll(/<xdr:row>(\d+)<\/xdr:row>/gu),
    ].map((m) => Number(m[1]));
    expect(rows).toEqual([2, 8, 9, 11, 1, 2]);
  });

  test("chart series: each c:f moves with the rows it reads", async () => {
    const spec = drawing(anchor(6, 1, 9, 9), ["Data!$B$2:$B$10", "Other!$A$1"]);
    const b = await applied(parts(spec), [insertRows(4)]);
    const f = [...textOf(b, "/xl/charts/chart1.xml").matchAll(/<c:f>([^<]*)<\/c:f>/gu)].map(
      (m) => m[1],
    );
    expect(f).toEqual(["Data!$B$2:$B$11", "Other!$A$1"]);
  });

  test("notes: the comment's ref and its VML row move with the cell, and go with it", async () => {
    const moved = await applied(parts(note("C5", 4, 2)), [insertRows(2)]);
    const gone = await applied(parts(note("C5", 4, 2)), [deleteRows(5, 5, ["r5"])]);
    expect([
      moved.model.sheets[0]?.notes.map((n) => [n.at.row, n.at.col]),
      vmlOf(moved),
      gone.model.sheets[0]?.notes.length,
      gone.outcome.structure[0]?.removed,
    ]).toEqual([[[6, 3]], expect.stringContaining("Data!C6"), 0, ["note Data!C5"]]);
  });

  test("notes: the shape of one whose lines do not move stays as it is written, spaces and all", async () => {
    const spec = both(note("C5", 4, 2), {});
    const vml = spec.parts?.["xl/drawings/vmlDrawing1.vml"];
    const text = String(vml?.text ?? "").replace(/<x:Anchor>[^<]*/u, "<x:Anchor>\n    3,15, 3,2, 5,31, 7,1");
    const own = { ...spec, parts: { ...spec.parts, "xl/drawings/vmlDrawing1.vml": { contentType: vml?.contentType ?? "", text } } };
    const below = await applied(parts(own), [insertRows(9)]);
    const drawn = (b: Book): string => partSource(b.doc, "/xl/drawings/vmlDrawing1.vml" as PartName);
    expect(drawn(below)).toBe(text);
    const above = await applied(parts(own), [insertRows(2)]);
    expect(drawn(above)).toContain("<x:Anchor>3, 15, 4, 2, 5, 31, 8, 1</x:Anchor>");
  });

  test("threaded comments: the thread's ref moves with its cell, and goes with it", async () => {
    const spec = {
      rels: [
        {
          id: "rIdT",
          type: "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment",
          target: "../threadedComments/threadedComment1.xml",
        },
      ],
      parts: {
        "xl/threadedComments/threadedComment1.xml": {
          contentType: "application/vnd.ms-excel.threadedcomments+xml",
          text: `<ThreadedComments xmlns="${NS.threaded}"><threadedComment ref="D4" dT="2026-11-01T00:00:00.00" personId="{1}" id="{2}"><text>why?</text></threadedComment></ThreadedComments>`,
        },
      },
    };
    const b = await applied(parts(spec), [insertRows(2, 3)]);
    const gone = await applied(parts(spec), [deleteRows(4, 4, ["r4"])]);
    expect([
      textOf(b, "/xl/threadedComments/threadedComment1.xml").includes('ref="D7"'),
      textOf(gone, "/xl/threadedComments/threadedComment1.xml").includes('ref="D4"'),
      gone.outcome.structure[0]?.removed,
    ]).toEqual([true, false, ["threaded comment Data!D4"]]);
  });

  test("x14 conditional formats and validation: xm:sqref with its cells, xm:f by the anchored rule", async () => {
    const tail = extLst(X14_CF("B2:B10", "Other!$A$1&gt;B2"), X14_DV("C3:C10", "$E$2:$E$5"));
    const b = await applied(parts({ tail }), [deleteRows(2, 2, ["r2"])]);
    const s = b.model.sheets[0];
    expect([
      s?.conditional
        .filter((x) => x.from === "x14")
        .map((x) => [x.at[0]?.top, x.rules[0]?.formulas]),
      s?.validations.filter((x) => x.from === "x14").map((x) => [x.at[0]?.top, x.formula1]),
    ]).toEqual([[[2, ["Other!$A$1>B2"]]], [[2, "$E$2:$E$4"]]]);
  });

  test("sparklines: the cell a sparkline is drawn in and the cells it reads move", async () => {
    const b = await applied(parts({ tail: extLst(SPARKLINE("F3", "Data!B3:E3")) }), [
      insertRows(2),
    ]);
    const xml = textOf(b, b.model.sheets[0]?.part ?? "");
    expect([
      xml.includes("<xm:f>Data!B4:E4</xm:f>"),
      xml.includes("<xm:sqref>F4</xm:sqref>"),
    ]).toEqual([true, true]);
  });
});

describe("parts no holder rewrites refuse an op next to them", () => {
  test("an extLst block of another URI that holds a reference refuses an op on its sheet", async () => {
    const ext = `<ext uri="{01252117-D84E-4E92-8308-4BE1C098FCBB}" xmlns:x14="${NS.x14}"><x14:mystery sqref="B2"/></ext>`;
    const r = await refusal(parts({ tail: extLst(ext) }), [insertRows(20)], "kept_part_refers");
    expect(r.description).toContain("{01252117-D84E-4E92-8308-4BE1C098FCBB}");
  });

  test("a pivot table refuses a row put into it, and moves with one put in above it", async () => {
    const book = parts(pivot("Data", "A12:B15", "Other", "A1:A1"));
    const r = await refusal(book, [insertRows(13)], "kept_part_refers");
    expect([r.kind, r.occupies, r.free]).toEqual(["pivot_table", ["Data!A12:B15"], "16"]);
    const at = async (row: number): Promise<unknown> => (await applied(book, [insertRows(row)])).model.kept.find((k) => k.kind === "pivot_table")?.occupies[0]?.range;
    expect([await at(5), await at(16)]).toMatchObject([{ top: 13, bottom: 16 }, { top: 12, bottom: 15 }]);
  });

  test("a pivot's source grows and shrinks with its rows, and refuses to lose its headings, all its rows or a column", async () => {
    const book = parts(pivot("Other", "C3:D6", "Data", "A1:C5"));
    const counts = async (...ops: Parameters<typeof applied>[1]): Promise<unknown> => (await applied(book, ops)).model.kept.find((k) => k.kind === "pivot_cache")?.reads[0]?.range;
    expect([await counts(insertRows(3)), await counts(insertRows(1, 2)), await counts(deleteRows(4, 5, ["r4", "r5"]))]).toMatchObject([
      { top: 1, bottom: 6 }, { top: 3, bottom: 7 }, { top: 1, bottom: 3 },
    ]);
    for (const op of [deleteRows(1, 1, ["Item"]), deleteRows(2, 5, ["r2", "r3", "r4", "r5"])]) {
      const r = await refusal(book, [op], "kept_part_refers");
      expect(r.reads).toEqual(["Data!A1:C5"]);
    }
  });

  test("a VML control linked to a cell refuses an op that moves it", async () => {
    const box = `<v:shape><x:ClientData ObjectType="Checkbox"><x:Anchor>1, 0, 6, 0, 2, 0, 7, 0</x:Anchor><x:FmlaLink>$C$4</x:FmlaLink></x:ClientData></v:shape>`;
    const spec = both(note("C5", 4, 2), {});
    const vml = spec.parts?.["xl/drawings/vmlDrawing1.vml"];
    const withBox = {
      ...spec,
      parts: {
        ...spec.parts,
        "xl/drawings/vmlDrawing1.vml": {
          contentType: vml?.contentType ?? "",
          text: String(vml?.text ?? "").replace("</xml>", `${box}</xml>`),
        },
      },
    };
    const r = await refusal(parts(withBox), [insertRows(2)], "kept_part_refers");
    expect(r.kind).toBe("vml");
  });

  test("an opaque part on the sheet refuses any op on it, and none on another sheet", async () => {
    const spec = {
      rels: [
        {
          id: "rIdS",
          type: "http://schemas.microsoft.com/office/2007/relationships/slicer",
          target: "../slicers/slicer1.xml",
        },
      ],
      parts: {
        "xl/slicers/slicer1.xml": {
          contentType: "application/vnd.ms-excel.slicer+xml",
          text: `<slicers xmlns="${NS.x14}"/>`,
        },
      },
    };
    const r = await refusal(parts(spec), [insertRows(40)], "kept_part_refers");
    await applied(parts(spec), [insertRows(1, 1, { sheet: OTHER })]);
    expect([r.kind, r.free]).toEqual(["slicer", null]);
  });
});
