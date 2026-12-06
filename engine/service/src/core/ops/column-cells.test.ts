// A new column's cell takes what the other cells of its row agree on, so a new header cell beside bold, shaded header
// cells is not plain. Bold, size, colour, alignment and spacing come along only where every other cell of the row has
// them; a body row aligned left and right gives none.
import type { DocState } from "@agentic-office/contracts";
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { mainXml, open } from "./ops.fixture.ts";
import { rowsOf, write } from "./tables.fixture.ts";

const B = '<w:b/><w:bCs/><w:sz w:val="22"/>';
const cell = (text: string, pPr: string, rPr = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="1000" w:type="pct"/></w:tcPr><w:p><w:pPr>${pPr}</w:pPr>${r(text, rPr)}</w:p></w:tc>`;
const CENTER = '<w:spacing w:after="0"/><w:jc w:val="center"/>';
const RIGHT = '<w:spacing w:after="0"/><w:jc w:val="right"/>';
const LEFT = '<w:spacing w:after="0"/>';
const base = (): DocState =>
  open({
    body: [
      `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1872"/>'.repeat(5)}</w:tblGrid>`,
      `<w:tr>${["Option", "Rent", "Year 1", "One-off", "Five years"].map((t) => cell(t, CENTER, B)).join("")}</w:tr>`,
      `<w:tr>${cell("Renew", LEFT)}${["$14", "$582k", "None", "$3.1M"].map((t) => cell(t, RIGHT)).join("")}</w:tr>`,
      `<w:tr>${["$1", "$2", "$3", "$4", "$5"].map((t) => cell(t, RIGHT)).join("")}</w:tr>`,
      "</w:tbl>",
      p(r("After.")),
    ].join(""),
  });

/** Row `k`'s last cell as markup. */
const lastCell = (s: DocState, k: number): string => {
  const row = [...mainXml(s).matchAll(/<w:tr>.*?<\/w:tr>/gsu)][k]?.[0] ?? "";
  return [...row.matchAll(/<w:tc>.*?<\/w:tc>/gsu)].at(-1)?.[0] ?? "";
};

describe.each(["tracked", "direct"] as const)("a new column's cells, %s", (mode) => {
  test("take the bold, size, alignment and spacing their row agrees on, and no alignment a row does not", () => {
    const s = base();
    const anchor = rowsOf(s)[0]?.grid[4]?.anchor ?? "";
    const out = write(
      s,
      [
        {
          op: "insert_blocks",
          where: "after",
          anchor: anchor as never,
          blocks: [{ cells: ["Trade-off", "Lowest cost", "$6"] }],
        },
      ],
      mode,
    );
    const [head = "", body = "", numbers = ""] = [0, 1, 2].map((k) => lastCell(out.next, k));
    expect({
      head: [
        /<w:b\/>/u.test(head),
        head.includes('<w:sz w:val="22"/>'),
        head.includes('<w:jc w:val="center"/>'),
      ],
      body: [
        body.includes("<w:jc "),
        body.includes('<w:spacing w:after="0"/>'),
        /<w:b\/>/u.test(body),
      ],
      numbers: numbers.includes('<w:jc w:val="right"/>'),
    }).toEqual({ head: [true, true, true], body: [false, true, false], numbers: true });
    expect(verifyEffect(s, out.next, out.effect)).toEqual([]);
  });
});
