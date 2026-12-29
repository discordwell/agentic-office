// Each kind of part the core does not model is shifted by its holder or refuses a structural op next to it. Every
// applied case passes the effect guard on the reopened draft.
import { describe, expect, test } from "vitest";
import type { PartName } from "@agentic-office/types";
import { partXml } from "../../opc/index.ts";
import { partSource } from "./xml.ts";
import { applied, insertRows, refusal, type Book } from "../refs.fixture.ts";
import { anchor, both, drawing, note, parts, pivot } from "./parts.fixture.ts";

function textOf(b: Book, part: string): string {
  const r = partXml(b.doc, part);
  if (r === undefined || !r.ok) throw new Error(`no XML part ${part}`);
  return r.xml.text;
}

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

});

describe("parts no holder rewrites refuse an op next to them", () => {
  test("a pivot table refuses a row put into it, and moves with one put in above it", async () => {
    const book = parts(pivot("Data", "A12:B15", "Other", "A1:A1"));
    const r = await refusal(book, [insertRows(13)], "kept_part_refers");
    expect([r.kind, r.occupies, r.free]).toEqual(["pivot_table", ["Data!A12:B15"], "16"]);
    const at = async (row: number): Promise<unknown> => (await applied(book, [insertRows(row)])).model.kept.find((k) => k.kind === "pivot_table")?.occupies[0]?.range;
    expect([await at(5), await at(16)]).toMatchObject([{ top: 13, bottom: 16 }, { top: 12, bottom: 15 }]);
  });

});
