// ao bring of table rows: a row one copy inserts comes in whole after the row it follows in that copy, under its
// reviewer's name and date; a row another copy deletes gets that reviewer's deletion. Accepting all gives both
// copies' rows, rejecting all the file's.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ISOLDE = 'w:author="Isolde Varnham" w:date="2026-12-01T09:00:00Z"';
const TOBIN = 'w:author="Tobin Oakhurst" w:date="2026-12-02T10:30:00Z"';

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t: string): string => `<w:p>${r(t)}</w:p>`;
const cell = (body: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${body}</w:tc>`;
const row = (a: string, b: string, trPr = ""): string => `<w:tr>${trPr}${cell(a)}${cell(b)}</w:tr>`;
const table = (...rows: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.join("")}</w:tbl>`;
const typed = (id: number, who: string, t: string): string =>
  `<w:p><w:pPr><w:rPr><w:ins w:id="${id}" ${who}/></w:rPr></w:pPr><w:ins w:id="${id + 1}" ${who}><w:r><w:t>${t}</w:t></w:r></w:ins></w:p>`;
const struck = (id: number, who: string, t: string): string =>
  `<w:p><w:del w:id="${id}" ${who}><w:r><w:delText>${t}</w:delText></w:r></w:del></w:p>`;

const HEAD = p("The club's boats, by crew.");
const TAIL = p("Book a boat at the office.");
const BOATS = [
  row(p("Boat"), p("Crew")),
  row(p("Heron"), p("Pair")),
  row(p("Osprey"), p("Single")),
];

describe("ao bring, table rows", () => {
  it("brings a row one copy inserts and a row another deletes, each under its reviewer", async () => {
    const file = wordFile("Boats.docx", HEAD + table(...BOATS) + TAIL);
    const tobin = wordFile(
      "Boats (Tobin).docx",
      HEAD +
        table(
          BOATS[0] ?? "",
          BOATS[1] ?? "",
          row(
            typed(41, TOBIN, "Kestrel"),
            typed(43, TOBIN, "Four"),
            `<w:trPr><w:ins w:id="40" ${TOBIN}/></w:trPr>`,
          ),
          BOATS[2] ?? "",
        ) +
        TAIL,
    );
    const isolde = wordFile(
      "Boats (Isolde).docx",
      HEAD +
        table(
          BOATS[0] ?? "",
          BOATS[1] ?? "",
          row(
            struck(51, ISOLDE, "Osprey"),
            struck(52, ISOLDE, "Single"),
            `<w:trPr><w:del w:id="50" ${ISOLDE}/></w:trPr>`,
          ),
        ) +
        TAIL,
    );
    const said = await runAo(["bring", file, tobin, isolde], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).not.toContain("Not brought as it stood");
    const xml = mainXml(file);
    const rows = [...xml.matchAll(/<w:tr>([\s\S]*?)<\/w:tr>/gu)].map((m) => m[1] ?? "");
    expect(rows).toHaveLength(4);
    expect(rows[2]).toMatch(new RegExp(`<w:trPr><w:ins w:id="\\d+" ${TOBIN}/></w:trPr>`, "u"));
    expect(rows[2]).toContain("Kestrel");
    expect(rows[3]).toMatch(
      new RegExp(
        `<w:trPr><w:del w:id="\\d+" w:author="Isolde Varnham" w:date="2026-12-01T09:00:00Z"/></w:trPr>`,
        "u",
      ),
    );
    expect(bodyLines(file).join("\n")).toContain("Kestrel");

    editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*)↳ pending /u, "$1↳ accept ")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const accepted = mainXml(file);
    expect(accepted).toContain("Kestrel");
    expect(accepted).not.toContain("Osprey");
    expect(accepted).not.toMatch(/<w:(ins|del) /u);
  });

  it("writes the same new row from two copies once", async () => {
    const file = wordFile("Boats.docx", HEAD + table(...BOATS) + TAIL);
    const added = (who: string, id: number): string =>
      wordFile(
        `Boats (${id}).docx`,
        HEAD +
          table(
            BOATS[0] ?? "",
            BOATS[1] ?? "",
            BOATS[2] ?? "",
            row(
              typed(id + 1, who, "Kestrel"),
              typed(id + 3, who, "Four"),
              `<w:trPr><w:ins w:id="${id}" ${who}/></w:trPr>`,
            ),
          ) +
          TAIL,
      );
    const said = await runAo(["bring", file, added(TOBIN, 40), added(ISOLDE, 60)], {});
    expect(said.exit, said.text).toBe(0);
    expect(mainXml(file).match(/Kestrel/gu)).toHaveLength(1);
    expect(said.text).toContain(
      'Isolde Varnham (Boats (60).docx) made the same row change to "Kestrel|Four" as an earlier copy: brought once.',
    );
  });
});
